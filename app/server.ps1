[CmdletBinding()]
param(
    [int]$Port = 8770,
    [switch]$OpenBrowser
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
try { $Host.UI.RawUI.WindowTitle = "나라장터 변경계약 흐름 정리기" } catch {}

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$AppDir = $PSScriptRoot
$RootDir = Split-Path -Parent $AppDir
$ParsePdfScript = Join-Path $RootDir "scripts\parse_contract_pdf.ps1"
if (Test-Path -LiteralPath $ParsePdfScript) {
    . $ParsePdfScript
}
$IndexHtmlPath = Join-Path $AppDir "index.html"
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

function Find-HeaderEnd {
    param([byte[]]$Buffer, [int]$Length)
    for ($i = 0; $i -le ($Length - 4); $i++) {
        if ($Buffer[$i] -eq 13 -and $Buffer[$i + 1] -eq 10 -and $Buffer[$i + 2] -eq 13 -and $Buffer[$i + 3] -eq 10) {
            return $i
        }
    }
    return -1
}

function Parse-QueryString {
    param([string]$Query)
    $map = @{}
    if ([string]::IsNullOrWhiteSpace($Query)) { return $map }
    $q = $Query.TrimStart('?')
    foreach ($pair in ($q -split '&')) {
        if ([string]::IsNullOrEmpty($pair)) { continue }
        $idx = $pair.IndexOf('=')
        if ($idx -ge 0) {
            $k = [System.Uri]::UnescapeDataString($pair.Substring(0, $idx).Replace('+', ' '))
            $v = [System.Uri]::UnescapeDataString($pair.Substring($idx + 1).Replace('+', ' '))
            $map[$k] = $v
        }
        else {
            $k = [System.Uri]::UnescapeDataString($pair.Replace('+', ' '))
            $map[$k] = ""
        }
    }
    return $map
}

function Read-HttpRequest {
    param([System.Net.Sockets.NetworkStream]$Stream)
    $ms = New-Object System.IO.MemoryStream
    $chunk = New-Object byte[] 8192
    $headerEnd = -1
    $maxHeaderBytes = 65536

    while ($headerEnd -lt 0) {
        $n = $Stream.Read($chunk, 0, $chunk.Length)
        if ($n -le 0) {
            if ($ms.Length -eq 0) { return $null }
            break
        }
        $ms.Write($chunk, 0, $n)
        $arr = $ms.ToArray()
        $headerEnd = Find-HeaderEnd -Buffer $arr -Length $arr.Length
        if ($ms.Length -gt $maxHeaderBytes -and $headerEnd -lt 0) {
            throw "HTTP header too large"
        }
    }

    if ($headerEnd -lt 0) { return $null }
    $allBytes = $ms.ToArray()
    $headerText = [System.Text.Encoding]::ASCII.GetString($allBytes, 0, $headerEnd)
    $lines = $headerText -split "`r`n"
    if ($lines.Count -eq 0) { return $null }

    $reqParts = $lines[0] -split ' '
    if ($reqParts.Count -lt 2) { return $null }
    $method = $reqParts[0].ToUpperInvariant()
    $rawTarget = $reqParts[1]
    $qIdx = $rawTarget.IndexOf('?')
    $path = if ($qIdx -ge 0) { $rawTarget.Substring(0, $qIdx) } else { $rawTarget }
    $queryStr = if ($qIdx -ge 0) { $rawTarget.Substring($qIdx) } else { "" }
    $path = [System.Uri]::UnescapeDataString($path)

    $headers = New-Object hashtable([System.StringComparer]::OrdinalIgnoreCase)
    for ($i = 1; $i -lt $lines.Count; $i++) {
        $colon = $lines[$i].IndexOf(':')
        if ($colon -gt 0) {
            $hName = $lines[$i].Substring(0, $colon).Trim()
            $hVal = $lines[$i].Substring($colon + 1).Trim()
            $headers[$hName] = $hVal
        }
    }

    $contentLength = 0
    if ($headers.ContainsKey("Content-Length")) {
        [void][int]::TryParse($headers["Content-Length"], [ref]$contentLength)
    }
    $maxBodyBytes = 31457280 # 30 MB
    if ($contentLength -gt $maxBodyBytes) {
        throw "PAYLOAD_TOO_LARGE"
    }

    $bodyStart = $headerEnd + 4
    $bodyAlreadyRead = $allBytes.Length - $bodyStart
    $bodyMs = New-Object System.IO.MemoryStream
    if ($bodyAlreadyRead -gt 0 -and $contentLength -gt 0) {
        $toCopy = [Math]::Min($bodyAlreadyRead, $contentLength)
        if ($toCopy -gt 0) {
            $bodyMs.Write($allBytes, $bodyStart, $toCopy)
        }
    }
    while ($bodyMs.Length -lt $contentLength) {
        $remaining = $contentLength - [int]$bodyMs.Length
        $readLen = [Math]::Min($remaining, $chunk.Length)
        $n = $Stream.Read($chunk, 0, $readLen)
        if ($n -le 0) { break }
        $bodyMs.Write($chunk, 0, $n)
    }

    return [PSCustomObject]@{
        Method  = $method
        Path    = $path
        Query   = (Parse-QueryString -Query $queryStr)
        Headers = $headers
        Body    = $bodyMs.ToArray()
    }
}

function Send-HttpResponse {
    param(
        [System.Net.Sockets.NetworkStream]$Stream,
        [int]$StatusCode = 200,
        [string]$StatusText = "OK",
        [string]$ContentType = "text/plain; charset=utf-8",
        [byte[]]$BodyBytes = @(),
        [hashtable]$ExtraHeaders = $null
    )
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("HTTP/1.1 $StatusCode $StatusText`r`n")
    [void]$sb.Append("Content-Type: $ContentType`r`n")
    [void]$sb.Append("Content-Length: $($BodyBytes.Length)`r`n")
    [void]$sb.Append("Cache-Control: no-store`r`n")
    [void]$sb.Append("Connection: close`r`n")
    if ($null -ne $ExtraHeaders) {
        foreach ($k in $ExtraHeaders.Keys) {
            [void]$sb.Append("${k}: $($ExtraHeaders[$k])`r`n")
        }
    }
    [void]$sb.Append("`r`n")
    $headerBytes = [System.Text.Encoding]::ASCII.GetBytes($sb.ToString())
    $Stream.Write($headerBytes, 0, $headerBytes.Length)
    if ($BodyBytes.Length -gt 0) {
        $Stream.Write($BodyBytes, 0, $BodyBytes.Length)
    }
    $Stream.Flush()
}

function Send-JsonResponse {
    param(
        [System.Net.Sockets.NetworkStream]$Stream,
        [object]$Data,
        [int]$StatusCode = 200,
        [string]$StatusText = "OK"
    )
    $json = $Data | ConvertTo-Json -Depth 12 -Compress
    $bytes = $Utf8NoBom.GetBytes($json)
    Send-HttpResponse -Stream $Stream -StatusCode $StatusCode -StatusText $StatusText -ContentType "application/json; charset=utf-8" -BodyBytes $bytes
}

function Handle-ParsePdf {
    param(
        [System.Net.Sockets.NetworkStream]$Stream,
        [object]$Request
    )
    $bodyBytes = $Request.Body
    if ($null -eq $bodyBytes -or $bodyBytes.Length -lt 5) {
        Send-JsonResponse -Stream $Stream -StatusCode 400 -StatusText "Bad Request" -Data @{ ok = $false; error = "PDF 파일 데이터가 비어 있습니다." }
        return
    }
    $headLen = [Math]::Min(1024, $bodyBytes.Length)
    $headStr = [System.Text.Encoding]::ASCII.GetString($bodyBytes, 0, $headLen)
    if (-not $headStr.Contains("%PDF-")) {
        Send-JsonResponse -Stream $Stream -StatusCode 400 -StatusText "Bad Request" -Data @{ ok = $false; error = "올바른 PDF 파일이 아닙니다." }
        return
    }
    if (-not (Get-Command -Name "Get-PdfTextAuto" -ErrorAction SilentlyContinue)) {
        Send-JsonResponse -Stream $Stream -StatusCode 500 -StatusText "Internal Server Error" -Data @{ ok = $false; error = "PDF 분석 스크립트(parse_contract_pdf.ps1)를 찾을 수 없습니다." }
        return
    }

    $fileName = ""
    if ($Request.Headers.ContainsKey("X-File-Name")) {
        $rawFn = [string]$Request.Headers["X-File-Name"]
        try { $fileName = [System.Uri]::UnescapeDataString($rawFn) }
        catch { $fileName = $rawFn }
    }
    if ([string]::IsNullOrWhiteSpace($fileName) -and $Request.Query.ContainsKey("fileName")) {
        $fileName = [string]$Request.Query["fileName"]
    }

    $ocr = Get-PdfTextAuto -PdfBytes $bodyBytes -MaxPages 10
    $parsed = Parse-G2BContractText -Text $ocr.text -FileName $fileName

    $allWarnings = New-Object System.Collections.Generic.List[string]
    if ($ocr.method -eq "ocr") {
        $allWarnings.Add("이미지 PDF로 인식되어 Windows OCR을 사용했습니다. 금액·날짜를 한 번 확인해 주세요.")
    }
    foreach ($w in @($parsed.warnings)) {
        if (-not [string]::IsNullOrWhiteSpace($w)) {
            $allWarnings.Add([string]$w)
        }
    }

    Send-JsonResponse -Stream $Stream -Data ([ordered]@{
        ok           = $true
        fileName     = $fileName
        method       = $ocr.method
        pageCount    = $ocr.pageCount
        scannedPages = $ocr.scannedPages
        matchedCount = $parsed.matchedCount
        data         = $parsed.data
        filenameInfo = $parsed.filenameInfo
        warnings     = $allWarnings.ToArray()
        rawText      = $ocr.text
    })
}

function Handle-ParseText {
    param(
        [System.Net.Sockets.NetworkStream]$Stream,
        [byte[]]$BodyBytes
    )
    $rawJson = $Utf8NoBom.GetString($BodyBytes)
    if ([string]::IsNullOrWhiteSpace($rawJson)) {
        Send-JsonResponse -Stream $Stream -StatusCode 400 -StatusText "Bad Request" -Data @{ ok = $false; error = "요청 본문이 비어 있습니다." }
        return
    }
    $reqObj = $rawJson | ConvertFrom-Json
    $text = ""
    $fileName = ""
    if ($null -ne $reqObj.PSObject.Properties["text"] -and $null -ne $reqObj.PSObject.Properties["text"].Value) {
        $text = [string]$reqObj.PSObject.Properties["text"].Value
    }
    if ($null -ne $reqObj.PSObject.Properties["fileName"] -and $null -ne $reqObj.PSObject.Properties["fileName"].Value) {
        $fileName = [string]$reqObj.PSObject.Properties["fileName"].Value
    }

    $parsed = Parse-G2BContractText -Text $text -FileName $fileName
    Send-JsonResponse -Stream $Stream -Data ([ordered]@{
        ok           = $true
        fileName     = $fileName
        method       = "text"
        pageCount    = 1
        scannedPages = 1
        matchedCount = $parsed.matchedCount
        data         = $parsed.data
        filenameInfo = $parsed.filenameInfo
        warnings     = @($parsed.warnings)
        rawText      = $text
    })
}

# --- Bind first free loopback port ---
$listener = $null
$boundPort = 0
for ($p = $Port; $p -le ($Port + 15); $p++) {
    try {
        $candidate = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, $p)
        $candidate.Start()
        $listener = $candidate
        $boundPort = $p
        break
    }
    catch {
        # Port in use, try next
    }
}

if ($null -eq $listener) {
    Write-Error "사용 가능한 로컬 포트를 찾지 못했습니다 ($Port ~ $($Port + 15))."
    exit 1
}

$url = "http://127.0.0.1:$boundPort/"
Write-Output "READY $url"
Write-Output "나라장터 변경계약 흐름 정리기 서버가 실행되었습니다. 종료하려면 이 창을 닫거나 Ctrl+C를 누르세요."

if ($OpenBrowser) {
    try { Start-Process $url | Out-Null } catch {}
}

$running = $true
try {
    while ($running) {
        $client = $listener.AcceptTcpClient()
        $stream = $null
        try {
            $client.ReceiveTimeout = 60000
            $client.SendTimeout = 60000
            $stream = $client.GetStream()
            $req = Read-HttpRequest -Stream $stream
            if ($null -eq $req) { continue }

            if ($req.Method -eq "OPTIONS") {
                Send-HttpResponse -Stream $stream -StatusCode 204 -StatusText "No Content"
                continue
            }

            if ($req.Method -eq "GET" -and ($req.Path -eq "/" -or $req.Path -eq "/index.html")) {
                if (Test-Path -LiteralPath $IndexHtmlPath) {
                    $htmlBytes = [System.IO.File]::ReadAllBytes($IndexHtmlPath)
                    Send-HttpResponse -Stream $stream -ContentType "text/html; charset=utf-8" -BodyBytes $htmlBytes
                }
                else {
                    Send-JsonResponse -Stream $stream -StatusCode 404 -StatusText "Not Found" -Data @{ ok = $false; error = "index.html 파일을 찾을 수 없습니다." }
                }
            }
            elseif ($req.Method -eq "GET" -and $req.Path -eq "/api/health") {
                Send-JsonResponse -Stream $stream -Data @{ ok = $true; app = "contract-change-flow"; port = $boundPort }
            }
            elseif ($req.Method -eq "POST" -and $req.Path -eq "/api/parse-pdf") {
                Handle-ParsePdf -Stream $stream -Request $req
            }
            elseif ($req.Method -eq "POST" -and $req.Path -eq "/api/parse-text") {
                Handle-ParseText -Stream $stream -BodyBytes $req.Body
            }
            elseif ($req.Method -eq "POST" -and $req.Path -eq "/api/shutdown") {
                Send-JsonResponse -Stream $stream -Data @{ ok = $true }
                $running = $false
            }
            else {
                Send-JsonResponse -Stream $stream -StatusCode 404 -StatusText "Not Found" -Data @{ ok = $false; error = "Not Found: $($req.Path)" }
            }
        }
        catch {
            try {
                if ($null -ne $stream) {
                    if ($_.Exception.Message -eq "PAYLOAD_TOO_LARGE") {
                        Send-JsonResponse -Stream $stream -StatusCode 413 -StatusText "Payload Too Large" -Data @{ ok = $false; error = "파일 크기가 너무 큽니다 (최대 30MB)." }
                    }
                    else {
                        Send-JsonResponse -Stream $stream -StatusCode 500 -StatusText "Internal Server Error" -Data @{ ok = $false; error = $_.Exception.Message }
                    }
                }
            }
            catch {}
        }
        finally {
            if ($null -ne $stream) { try { $stream.Dispose() } catch {} }
            try { $client.Close() } catch {}
        }
    }
}
finally {
    try { $listener.Stop() } catch {}
}
