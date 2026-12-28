[CmdletBinding()]
param(
    [string]$PdfPath = "",
    [int]$MaxPages = 10
)

# Dot-source safe: when -PdfPath is empty, only function definitions are loaded.

$script:WinRtPdfReady = $false
$script:AsTaskGeneric = $null
$script:AsTaskAction = $null

function Initialize-WinRtPdfOcr {
    if ($script:WinRtPdfReady) { return }
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime]
    $null = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType=WindowsRuntime]
    $null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime]
    $null = [Windows.Storage.Streams.DataWriter, Windows.Storage.Streams, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]
    $null = [Windows.Globalization.Language, Windows.Globalization, ContentType=WindowsRuntime]

    $script:AsTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
    })[0]
    $script:AsTaskAction = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction'
    })[0]

    $script:WinRtPdfReady = $true
}

function Invoke-WinRtOp {
    param([object]$Op, [Type]$ResultType)
    $t = $script:AsTaskGeneric.MakeGenericMethod($ResultType).Invoke($null, @($Op))
    $t.Wait()
    return $t.Result
}

function Invoke-WinRtAction {
    param([object]$Act)
    $t = $script:AsTaskAction.Invoke($null, @($Act))
    $t.Wait()
}

# ==============================================================================
# Native PDF Text Extractor (FlateDecode + uncompressed + ToUnicode CMap)
# ==============================================================================

function Expand-PdfFlateBytes {
    param([byte[]]$RawBytes)
    if ($null -eq $RawBytes -or $RawBytes.Length -eq 0) { return [byte[]]@() }
    # Try zlib header (skip 2 bytes) first, then raw deflate from offset 0
    $offsets = @(2, 0)
    foreach ($off in $offsets) {
        if ($RawBytes.Length -le $off) { continue }
        $ms = $null
        $ds = $null
        $outMs = $null
        try {
            $ms = [System.IO.MemoryStream]::new($RawBytes, $off, ($RawBytes.Length - $off))
            $ds = New-Object System.IO.Compression.DeflateStream($ms, [System.IO.Compression.CompressionMode]::Decompress)
            $outMs = New-Object System.IO.MemoryStream
            $ds.CopyTo($outMs)
            return $outMs.ToArray()
        }
        catch {}
        finally {
            if ($null -ne $outMs) { try { $outMs.Dispose() } catch {} }
            if ($null -ne $ds) { try { $ds.Dispose() } catch {} }
            if ($null -ne $ms) { try { $ms.Dispose() } catch {} }
        }
    }
    return [byte[]]@()
}

function Convert-HexToUtf16String {
    param([string]$Hex)
    $h = ($Hex -replace '\s+', '')
    if ($h.Length -eq 0) { return "" }
    if (($h.Length % 2) -eq 1) { $h = "0" + $h }
    $byteLen = $h.Length / 2
    $bytes = New-Object byte[] $byteLen
    for ($i = 0; $i -lt $byteLen; $i++) {
        $bytes[$i] = [Convert]::ToByte($h.Substring($i * 2, 2), 16)
    }
    if ($byteLen -eq 1) {
        return [char]$bytes[0]
    }
    return [System.Text.Encoding]::BigEndianUnicode.GetString($bytes)
}

function Parse-ToUnicodeCMap {
    param([string]$CMapText)
    $map = New-Object 'System.Collections.Generic.Dictionary[int, string]'
    $is2Byte = $true

    if ($CMapText -match '(?s)begincodespacerange\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>') {
        if ($Matches[1].Length -le 2) { $is2Byte = $false }
    }

    # beginbfchar ... endbfchar
    $bfCharBlocks = [regex]::Matches($CMapText, '(?s)beginbfchar(.*?)endbfchar')
    foreach ($blk in $bfCharBlocks) {
        $pairs = [regex]::Matches($blk.Groups[1].Value, '<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>')
        foreach ($p in $pairs) {
            $src = [Convert]::ToInt32($p.Groups[1].Value, 16)
            $dst = Convert-HexToUtf16String -Hex $p.Groups[2].Value
            $map[$src] = $dst
        }
    }

    # beginbfrange ... endbfrange
    $bfRangeBlocks = [regex]::Matches($CMapText, '(?s)beginbfrange(.*?)endbfrange')
    foreach ($blk in $bfRangeBlocks) {
        $body = $blk.Groups[1].Value
        # Form 1: <lo> <hi> <dstStart>
        $ranges1 = [regex]::Matches($body, '<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>')
        foreach ($r in $ranges1) {
            $lo = [Convert]::ToInt32($r.Groups[1].Value, 16)
            $hi = [Convert]::ToInt32($r.Groups[2].Value, 16)
            $dstHex = $r.Groups[3].Value
            if ($dstHex.Length -le 4) {
                $dstStart = [Convert]::ToInt32($dstHex, 16)
                $span = $hi - $lo
                if ($span -ge 0 -and $span -le 65535) {
                    for ($k = 0; $k -le $span; $k++) {
                        $map[$lo + $k] = [char]($dstStart + $k)
                    }
                }
            }
            else {
                $prefixHex = $dstHex.Substring(0, $dstHex.Length - 4)
                $lastVal = [Convert]::ToInt32($dstHex.Substring($dstHex.Length - 4), 16)
                $prefixStr = Convert-HexToUtf16String -Hex $prefixHex
                $span = $hi - $lo
                if ($span -ge 0 -and $span -le 65535) {
                    for ($k = 0; $k -le $span; $k++) {
                        $map[$lo + $k] = $prefixStr + [char]($lastVal + $k)
                    }
                }
            }
        }
        # Form 2: <lo> <hi> [<d1> <d2> ...]
        $ranges2 = [regex]::Matches($body, '(?s)<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*\[(.*?)\]')
        foreach ($r in $ranges2) {
            $lo = [Convert]::ToInt32($r.Groups[1].Value, 16)
            $items = [regex]::Matches($r.Groups[3].Value, '<([0-9A-Fa-f]+)>')
            $k = 0
            foreach ($it in $items) {
                $map[$lo + $k] = Convert-HexToUtf16String -Hex $it.Groups[1].Value
                $k++
            }
        }
    }

    return [PSCustomObject]@{
        Is2Byte = $is2Byte
        Map     = $map
    }
}

function Decode-PdfStringBytes {
    param(
        [byte[]]$RawBytes,
        [object]$CMapInfo
    )
    if ($null -eq $RawBytes -or $RawBytes.Length -eq 0) { return "" }
    $sb = New-Object System.Text.StringBuilder
    if ($null -ne $CMapInfo -and $CMapInfo.Map.Count -gt 0) {
        $map = $CMapInfo.Map
        if ($CMapInfo.Is2Byte) {
            for ($i = 0; $i -lt ($RawBytes.Length - 1); $i += 2) {
                $cid = ([int]$RawBytes[$i] -shl 8) -bor [int]$RawBytes[$i + 1]
                $val = $null
                if ($map.TryGetValue($cid, [ref]$val)) {
                    [void]$sb.Append($val)
                }
            }
        }
        else {
            for ($i = 0; $i -lt $RawBytes.Length; $i++) {
                $cid = [int]$RawBytes[$i]
                $val = $null
                if ($map.TryGetValue($cid, [ref]$val)) {
                    [void]$sb.Append($val)
                }
                else {
                    [void]$sb.Append([char]$cid)
                }
            }
        }
        return $sb.ToString()
    }
    return [System.Text.Encoding]::GetEncoding(28591).GetString($RawBytes)
}

function Read-PdfLiteralString {
    param(
        [string]$Text,
        [ref]$Pos
    )
    $i = $Pos.Value + 1
    $len = $Text.Length
    $depth = 1
    $bytes = New-Object System.Collections.Generic.List[byte]

    while ($i -lt $len -and $depth -gt 0) {
        $ch = $Text[$i]
        if ($ch -eq '\') {
            $i++
            if ($i -ge $len) { break }
            $esc = $Text[$i]
            switch ($esc) {
                'n' { $bytes.Add(10) }
                'r' { $bytes.Add(13) }
                't' { $bytes.Add(9) }
                'b' { $bytes.Add(8) }
                'f' { $bytes.Add(12) }
                '(' { $bytes.Add(40) }
                ')' { $bytes.Add(41) }
                '\' { $bytes.Add(92) }
                "`r" {
                    if (($i + 1) -lt $len -and $Text[$i + 1] -eq "`n") { $i++ }
                }
                "`n" { }
                default {
                    if ($esc -ge '0' -and $esc -le '7') {
                        $oct = [string]$esc
                        for ($k = 0; $k -lt 2 -and ($i + 1) -lt $len; $k++) {
                            $nx = $Text[$i + 1]
                            if ($nx -ge '0' -and $nx -le '7') { $oct += $nx; $i++ } else { break }
                        }
                        $val = [Convert]::ToInt32($oct, 8) -band 0xFF
                        $bytes.Add([byte]$val)
                    }
                    else {
                        $bytes.Add([byte]([int]$esc -band 0xFF))
                    }
                }
            }
        }
        elseif ($ch -eq '(') {
            $depth++
            $bytes.Add(40)
        }
        elseif ($ch -eq ')') {
            $depth--
            if ($depth -gt 0) { $bytes.Add(41) }
        }
        else {
            $bytes.Add([byte]([int]$ch -band 0xFF))
        }
        $i++
    }
    $Pos.Value = $i
    return ,($bytes.ToArray())
}

function Read-PdfHexString {
    param(
        [string]$Text,
        [ref]$Pos
    )
    $i = $Pos.Value + 1
    $end = $Text.IndexOf('>', $i)
    if ($end -lt 0) {
        $Pos.Value = $Text.Length
        return ,[byte[]]@()
    }
    $hex = ($Text.Substring($i, $end - $i)) -replace '\s+', ''
    $Pos.Value = $end + 1
    if ($hex.Length -eq 0) { return ,[byte[]]@() }
    if (($hex.Length % 2) -eq 1) { $hex += "0" }
    $bLen = $hex.Length / 2
    $bytes = New-Object byte[] $bLen
    for ($k = 0; $k -lt $bLen; $k++) {
        $bytes[$k] = [Convert]::ToByte($hex.Substring($k * 2, 2), 16)
    }
    return ,$bytes
}

function Get-EstimatedTokenWidth {
    param([string]$Text, [double]$FontSize)
    $w = 0.0
    foreach ($ch in $Text.ToCharArray()) {
        if ([int]$ch -ge 0x1100) {
            $w += ($FontSize * 0.882)
        }
        elseif ($ch -eq ' ') {
            $w += ($FontSize * 0.25)
        }
        else {
            $w += ($FontSize * 0.50)
        }
    }
    return $w
}

function Convert-PdfContentStreamToLines {
    param(
        [string]$ContentText,
        [hashtable]$FontCMapDict
    )
    $tokens = New-Object System.Collections.Generic.List[object]
    $btBlocks = [regex]::Matches($ContentText, '(?s)\bBT\b(.*?)\bET\b')

    foreach ($bt in $btBlocks) {
        $body = $bt.Groups[1].Value
        $x = 0.0
        $y = 0.0
        $lineX = 0.0
        $lineY = 0.0
        $leading = 0.0
        $fontSize = 10.0
        $curFont = ""

        $i = 0
        $len = $body.Length
        $operandStack = New-Object System.Collections.Generic.List[object]

        while ($i -lt $len) {
            $ch = $body[$i]
            if ($ch -eq ' ' -or $ch -eq "`t" -or $ch -eq "`r" -or $ch -eq "`n" -or $ch -eq "`f" -or $ch -eq [char]0) {
                $i++
                continue
            }
            if ($ch -eq '%') {
                while ($i -lt $len -and $body[$i] -ne "`n" -and $body[$i] -ne "`r") { $i++ }
                continue
            }
            if ($ch -eq '(') {
                $pRef = [ref]$i
                $strBytes = Read-PdfLiteralString -Text $body -Pos $pRef
                $operandStack.Add([PSCustomObject]@{ Kind = "str"; Bytes = $strBytes })
                continue
            }
            if ($ch -eq '<') {
                if (($i + 1) -lt $len -and $body[$i + 1] -eq '<') {
                    $i += 2
                    continue
                }
                $pRef = [ref]$i
                $hexBytes = Read-PdfHexString -Text $body -Pos $pRef
                $operandStack.Add([PSCustomObject]@{ Kind = "str"; Bytes = $hexBytes })
                continue
            }
            if ($ch -eq '>') {
                $i++
                continue
            }
            if ($ch -eq '[') {
                $i++
                $arrItems = New-Object System.Collections.Generic.List[object]
                while ($i -lt $len -and $body[$i] -ne ']') {
                    $ac = $body[$i]
                    if ($ac -eq ' ' -or $ac -eq "`t" -or $ac -eq "`r" -or $ac -eq "`n") { $i++; continue }
                    if ($ac -eq '(') {
                        $pRef = [ref]$i
                        $sb = Read-PdfLiteralString -Text $body -Pos $pRef
                        $arrItems.Add([PSCustomObject]@{ Kind = "str"; Bytes = $sb })
                    }
                    elseif ($ac -eq '<') {
                        $pRef = [ref]$i
                        $hb = Read-PdfHexString -Text $body -Pos $pRef
                        $arrItems.Add([PSCustomObject]@{ Kind = "str"; Bytes = $hb })
                    }
                    else {
                        $start = $i
                        while ($i -lt $len -and $body[$i] -ne ']' -and $body[$i] -ne ' ' -and $body[$i] -ne "`t" -and $body[$i] -ne "`r" -and $body[$i] -ne "`n" -and $body[$i] -ne '(' -and $body[$i] -ne '<') {
                            $i++
                        }
                        $numStr = $body.Substring($start, $i - $start)
                        $nv = 0.0
                        if ([double]::TryParse($numStr, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$nv)) {
                            $arrItems.Add([PSCustomObject]@{ Kind = "num"; Value = $nv })
                        }
                    }
                }
                if ($i -lt $len -and $body[$i] -eq ']') { $i++ }
                $operandStack.Add([PSCustomObject]@{ Kind = "arr"; Items = $arrItems.ToArray() })
                continue
            }
            if ($ch -eq '/') {
                $start = $i
                $i++
                while ($i -lt $len -and $body[$i] -notmatch '[\s\(\)<>\[\]{}/%]') { $i++ }
                $name = $body.Substring($start + 1, $i - $start - 1)
                $operandStack.Add([PSCustomObject]@{ Kind = "name"; Value = $name })
                continue
            }
            $start = $i
            while ($i -lt $len -and $body[$i] -notmatch '[\s\(\)<>\[\]{}/%]') { $i++ }
            $tok = $body.Substring($start, $i - $start)
            $numVal = 0.0
            if ([double]::TryParse($tok, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$numVal)) {
                $operandStack.Add([PSCustomObject]@{ Kind = "num"; Value = $numVal })
                continue
            }

            switch ($tok) {
                'Tf' {
                    if ($operandStack.Count -ge 2) {
                        $fObj = $operandStack[$operandStack.Count - 2]
                        $sObj = $operandStack[$operandStack.Count - 1]
                        if ($fObj.Kind -eq "name") { $curFont = $fObj.Value }
                        if ($sObj.Kind -eq "num" -and $sObj.Value -gt 0) { $fontSize = $sObj.Value }
                    }
                    $operandStack.Clear()
                }
                'TL' {
                    if ($operandStack.Count -ge 1 -and $operandStack[$operandStack.Count - 1].Kind -eq "num") {
                        $leading = $operandStack[$operandStack.Count - 1].Value
                    }
                    $operandStack.Clear()
                }
                'Tm' {
                    if ($operandStack.Count -ge 6) {
                        $tx = $operandStack[$operandStack.Count - 2].Value
                        $ty = $operandStack[$operandStack.Count - 1].Value
                        $x = $tx; $y = $ty
                        $lineX = $tx; $lineY = $ty
                    }
                    $operandStack.Clear()
                }
                'Td' {
                    if ($operandStack.Count -ge 2) {
                        $tx = $operandStack[$operandStack.Count - 2].Value
                        $ty = $operandStack[$operandStack.Count - 1].Value
                        $lineX += $tx; $lineY += $ty
                        $x = $lineX; $y = $lineY
                    }
                    $operandStack.Clear()
                }
                'TD' {
                    if ($operandStack.Count -ge 2) {
                        $tx = $operandStack[$operandStack.Count - 2].Value
                        $ty = $operandStack[$operandStack.Count - 1].Value
                        $leading = -$ty
                        $lineX += $tx; $lineY += $ty
                        $x = $lineX; $y = $lineY
                    }
                    $operandStack.Clear()
                }
                'T*' {
                    $lineY -= $leading
                    $x = $lineX; $y = $lineY
                    $operandStack.Clear()
                }
                'Tj' {
                    if ($operandStack.Count -ge 1 -and $operandStack[$operandStack.Count - 1].Kind -eq "str") {
                        $cmap = if ($FontCMapDict.ContainsKey($curFont)) { $FontCMapDict[$curFont] } else { $null }
                        $decoded = Decode-PdfStringBytes -RawBytes $operandStack[$operandStack.Count - 1].Bytes -CMapInfo $cmap
                        if (-not [string]::IsNullOrEmpty($decoded)) {
                            $wEst = Get-EstimatedTokenWidth -Text $decoded -FontSize $fontSize
                            $tokens.Add([PSCustomObject]@{ X = $x; Y = $y; Size = $fontSize; EndX = ($x + $wEst); Text = $decoded })
                            $x += $wEst
                        }
                    }
                    $operandStack.Clear()
                }
                'TJ' {
                    if ($operandStack.Count -ge 1 -and $operandStack[$operandStack.Count - 1].Kind -eq "arr") {
                        $cmap = if ($FontCMapDict.ContainsKey($curFont)) { $FontCMapDict[$curFont] } else { $null }
                        $sb = New-Object System.Text.StringBuilder
                        $startX = $x
                        foreach ($it in $operandStack[$operandStack.Count - 1].Items) {
                            if ($it.Kind -eq "str") {
                                $dec = Decode-PdfStringBytes -RawBytes $it.Bytes -CMapInfo $cmap
                                [void]$sb.Append($dec)
                                $x += (Get-EstimatedTokenWidth -Text $dec -FontSize $fontSize)
                            }
                            elseif ($it.Kind -eq "num") {
                                $shift = (-$it.Value / 1000.0) * $fontSize
                                if ($it.Value -lt -180) { [void]$sb.Append(" ") }
                                $x += $shift
                            }
                        }
                        $joined = $sb.ToString()
                        if ($joined.Trim().Length -gt 0) {
                            $tokens.Add([PSCustomObject]@{ X = $startX; Y = $y; Size = $fontSize; EndX = $x; Text = $joined })
                        }
                    }
                    $operandStack.Clear()
                }
                default {
                    $operandStack.Clear()
                }
            }
        }
    }

    if ($tokens.Count -eq 0) { return "" }

    $sorted = @($tokens | Sort-Object @{ Expression = { -$_.Y } }, X)
    $rows = New-Object System.Collections.Generic.List[object]
    $curRow = New-Object System.Collections.Generic.List[object]
    $rowY = 0.0

    foreach ($t in $sorted) {
        if ($curRow.Count -eq 0) {
            $curRow.Add($t)
            $rowY = $t.Y
        }
        elseif ([Math]::Abs($t.Y - $rowY) -le 3.5) {
            $curRow.Add($t)
        }
        else {
            $rows.Add($curRow.ToArray())
            $curRow = New-Object System.Collections.Generic.List[object]
            $curRow.Add($t)
            $rowY = $t.Y
        }
    }
    if ($curRow.Count -gt 0) {
        $rows.Add($curRow.ToArray())
    }

    $outLines = New-Object System.Collections.Generic.List[string]
    foreach ($r in $rows) {
        $ordered = @($r | Sort-Object X)
        $lineSb = New-Object System.Text.StringBuilder
        $prevEndX = $null
        $pendingSpace = $false
        foreach ($tok in $ordered) {
            if ([string]::IsNullOrWhiteSpace($tok.Text)) {
                if ($lineSb.Length -gt 0) { $pendingSpace = $true }
                $prevEndX = $tok.EndX
                continue
            }
            $txt = $tok.Text.Trim()
            if ($lineSb.Length -gt 0) {
                $gap = if ($null -ne $prevEndX) { $tok.X - $prevEndX } else { 0.0 }
                if ($pendingSpace -or $gap -gt [Math]::Max(1.6, $tok.Size * 0.20)) {
                    [void]$lineSb.Append(" ")
                }
            }
            [void]$lineSb.Append($txt)
            $pendingSpace = $false
            $prevEndX = $tok.EndX
        }
        $lineStr = ($lineSb.ToString() -replace '\s{2,}', ' ').Trim()
        if ($lineStr.Length -gt 0) {
            $outLines.Add($lineStr)
        }
    }
    return ($outLines -join "`n")
}

function Get-PdfNativeText {
    param(
        [Parameter(Mandatory = $true)]
        [byte[]]$PdfBytes,

        [int]$MaxPages = 10
    )
    $iso = [System.Text.Encoding]::GetEncoding(28591)
    $pdfStr = $iso.GetString($PdfBytes)

    $objects = @{}
    $objMatches = [regex]::Matches($pdfStr, '(?s)(\d+)\s+\d+\s+obj\b(.*?)endobj')
    foreach ($m in $objMatches) {
        $objId = [int]$m.Groups[1].Value
        $body = $m.Groups[2].Value
        $dict = $body
        $streamBytes = $null
        $isFlate = $false

        $stMatch = [regex]::Match($body, 'stream\r?\n')
        if ($stMatch.Success) {
            $dict = $body.Substring(0, $stMatch.Index)
            $isFlate = ($dict -match '/FlateDecode\b')
            $dataStart = $stMatch.Index + $stMatch.Length
            $endSt = $body.LastIndexOf("endstream")
            if ($endSt -gt $dataStart) {
                $dataEnd = $endSt
                if ($dataEnd -gt $dataStart -and $body[$dataEnd - 1] -eq "`n") { $dataEnd-- }
                if ($dataEnd -gt $dataStart -and $body[$dataEnd - 1] -eq "`r") { $dataEnd-- }
                if ($dataEnd -gt $dataStart) {
                    $streamStr = $body.Substring($dataStart, $dataEnd - $dataStart)
                    $streamBytes = $iso.GetBytes($streamStr)
                }
            }
        }
        $objects[$objId] = [PSCustomObject]@{
            Id          = $objId
            Dict        = $dict
            StreamBytes = $streamBytes
            IsFlate     = $isFlate
        }
    }

    $fontCMaps = @{}
    foreach ($kv in $objects.GetEnumerator()) {
        $o = $kv.Value
        if ($o.Dict -match '/ToUnicode\s+(\d+)\s+\d+\s+R') {
            $tuId = [int]$Matches[1]
            if ($objects.ContainsKey($tuId)) {
                $tuObj = $objects[$tuId]
                $tuBytes = $tuObj.StreamBytes
                if ($null -ne $tuBytes -and $tuBytes.Length -gt 0) {
                    if ($tuObj.IsFlate) {
                        $tuBytes = Expand-PdfFlateBytes -RawBytes $tuBytes
                    }
                    if ($tuBytes.Length -gt 0) {
                        $cmapText = $iso.GetString($tuBytes)
                        $fontCMaps[$o.Id] = Parse-ToUnicodeCMap -CMapText $cmapText
                    }
                }
            }
        }
    }

    $pageIds = New-Object System.Collections.Generic.List[int]
    $seenPages = New-Object System.Collections.Generic.HashSet[int]
    foreach ($id in ($objects.Keys | Sort-Object)) {
        $d = $objects[$id].Dict
        if ($d -match '/Type\s*/Page\b' -and $d -notmatch '/Type\s*/Pages\b') {
            if (-not $seenPages.Contains($id)) {
                [void]$seenPages.Add($id)
                $pageIds.Add($id)
            }
        }
    }

    $totalPages = $pageIds.Count
    $scanCount = [Math]::Min($totalPages, [Math]::Max(1, $MaxPages))
    $pageTexts = New-Object System.Collections.Generic.List[string]

    for ($pIdx = 0; $pIdx -lt $scanCount; $pIdx++) {
        $pageObj = $objects[$pageIds[$pIdx]]
        $pDict = $pageObj.Dict

        $resDict = $pDict
        if ($pDict -match '/Resources\s+(\d+)\s+\d+\s+R') {
            $resId = [int]$Matches[1]
            if ($objects.ContainsKey($resId)) {
                $resDict = $objects[$resId].Dict
            }
        }

        $localFonts = @{}
        if ($resDict -match '(?s)/Font\s*<<([^>]*)>>') {
            $fMapStr = $Matches[1]
            $fRefs = [regex]::Matches($fMapStr, '/([^\s/]+)\s+(\d+)\s+\d+\s+R')
            foreach ($fr in $fRefs) {
                $alias = $fr.Groups[1].Value
                $fObjId = [int]$fr.Groups[2].Value
                if ($fontCMaps.ContainsKey($fObjId)) {
                    $localFonts[$alias] = $fontCMaps[$fObjId]
                }
            }
        }

        $contentIds = New-Object System.Collections.Generic.List[int]
        if ($pDict -match '/Contents\s*\[([^\]]+)\]') {
            foreach ($cm in [regex]::Matches($Matches[1], '(\d+)\s+\d+\s+R')) {
                $contentIds.Add([int]$cm.Groups[1].Value)
            }
        }
        elseif ($pDict -match '/Contents\s+(\d+)\s+\d+\s+R') {
            $contentIds.Add([int]$Matches[1])
        }

        $pageContentSb = New-Object System.Text.StringBuilder
        foreach ($cid in $contentIds) {
            if (-not $objects.ContainsKey($cid)) { continue }
            $cObj = $objects[$cid]
            if ($null -eq $cObj.StreamBytes -or $cObj.StreamBytes.Length -eq 0) { continue }
            $decBytes = if ($cObj.IsFlate) { Expand-PdfFlateBytes -RawBytes $cObj.StreamBytes } else { $cObj.StreamBytes }
            if ($decBytes.Length -gt 0) {
                [void]$pageContentSb.AppendLine($iso.GetString($decBytes))
            }
        }

        $pageText = Convert-PdfContentStreamToLines -ContentText $pageContentSb.ToString() -FontCMapDict $localFonts
        $pageTexts.Add($pageText)
    }

    $fullText = ($pageTexts -join "`n`n--- 페이지 구분 ---`n`n")
    return [PSCustomObject]@{
        pageCount    = $totalPages
        scannedPages = $scanCount
        text         = $fullText
        pages        = $pageTexts.ToArray()
        method       = "native"
    }
}

# ==============================================================================
# Fallback: Windows Native WinRT Korean OCR (for scanned image PDFs)
# ==============================================================================

function Convert-OcrResultToRowsText {
    param([object]$OcrResult)
    $words = New-Object System.Collections.Generic.List[object]
    foreach ($line in $OcrResult.Lines) {
        foreach ($w in $line.Words) {
            $rect = $w.BoundingRect
            $words.Add([PSCustomObject]@{
                Text = [string]$w.Text
                X    = [double]$rect.X
                Y    = [double]$rect.Y
                H    = [double]$rect.Height
                YC   = [double]($rect.Y + ($rect.Height / 2.0))
            })
        }
    }
    if ($words.Count -eq 0) { return "" }

    $heights = @($words | ForEach-Object { $_.H } | Sort-Object)
    $midIdx = [int][Math]::Floor($heights.Count / 2)
    $medH = [double]$heights[$midIdx]
    $tol = [Math]::Max(10.0, $medH * 0.55)

    $sortedByY = @($words | Sort-Object YC, X)
    $rows = New-Object System.Collections.Generic.List[object]
    $currentRow = New-Object System.Collections.Generic.List[object]
    $rowMeanYC = 0.0

    foreach ($w in $sortedByY) {
        if ($currentRow.Count -eq 0) {
            $currentRow.Add($w)
            $rowMeanYC = $w.YC
        }
        elseif ([Math]::Abs($w.YC - $rowMeanYC) -le $tol) {
            $currentRow.Add($w)
            $cnt = $currentRow.Count
            $rowMeanYC = (($rowMeanYC * ($cnt - 1)) + $w.YC) / $cnt
        }
        else {
            $rows.Add($currentRow.ToArray())
            $currentRow = New-Object System.Collections.Generic.List[object]
            $currentRow.Add($w)
            $rowMeanYC = $w.YC
        }
    }
    if ($currentRow.Count -gt 0) {
        $rows.Add($currentRow.ToArray())
    }

    $outLines = New-Object System.Collections.Generic.List[string]
    foreach ($r in $rows) {
        $ordered = @($r | Sort-Object X | ForEach-Object { $_.Text })
        $outLines.Add(($ordered -join " "))
    }
    return ($outLines -join "`n")
}

function Get-PdfOcrText {
    param(
        [Parameter(Mandatory = $true)]
        [byte[]]$PdfBytes,

        [int]$MaxPages = 10
    )
    Initialize-WinRtPdfOcr

    $inStream = $null
    $dw = $null
    $pdf = $null
    try {
        $inStream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
        $dw = New-Object Windows.Storage.Streams.DataWriter($inStream)
        $dw.WriteBytes($PdfBytes)
        $null = Invoke-WinRtOp -Op ($dw.StoreAsync()) -ResultType ([uint32])
        $null = Invoke-WinRtOp -Op ($dw.FlushAsync()) -ResultType ([bool])
        $null = $dw.DetachStream()
        $dw.Dispose()
        $dw = $null
        $inStream.Seek(0)

        $pdf = Invoke-WinRtOp -Op ([Windows.Data.Pdf.PdfDocument]::LoadFromStreamAsync($inStream)) -ResultType ([Windows.Data.Pdf.PdfDocument])
        $lang = [Windows.Globalization.Language]::new("ko")
        $ocr = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
        if ($null -eq $ocr) {
            $ocr = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
        }
        if ($null -eq $ocr) {
            throw "Windows 한국어 OCR 엔진을 초기화할 수 없습니다."
        }

        $totalPages = [int]$pdf.PageCount
        $scanCount = [Math]::Min($totalPages, [Math]::Max(1, $MaxPages))
        $pageTexts = New-Object System.Collections.Generic.List[string]

        for ($pIdx = 0; $pIdx -lt $scanCount; $pIdx++) {
            $page = $null
            $imgStream = $null
            $bmp = $null
            try {
                $page = $pdf.GetPage([uint32]$pIdx)
                $imgStream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
                $opts = New-Object Windows.Data.Pdf.PdfPageRenderOptions
                $destW = [uint32]([Math]::Min(2400, [Math]::Max(1200, [Math]::Round($page.Size.Width * 2.5))))
                $opts.DestinationWidth = $destW
                Invoke-WinRtAction -Act ($page.RenderToStreamAsync($imgStream, $opts))
                $imgStream.Seek(0)

                $decoder = Invoke-WinRtOp -Op ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($imgStream)) -ResultType ([Windows.Graphics.Imaging.BitmapDecoder])
                $bmp = Invoke-WinRtOp -Op ($decoder.GetSoftwareBitmapAsync()) -ResultType ([Windows.Graphics.Imaging.SoftwareBitmap])
                $ocrRes = Invoke-WinRtOp -Op ($ocr.RecognizeAsync($bmp)) -ResultType ([Windows.Media.Ocr.OcrResult])
                $pText = Convert-OcrResultToRowsText -OcrResult $ocrRes
                $pageTexts.Add($pText)
            }
            finally {
                if ($null -ne $bmp) { try { $bmp.Dispose() } catch {} }
                if ($null -ne $imgStream) { try { $imgStream.Dispose() } catch {} }
                if ($null -ne $page) { try { $page.Dispose() } catch {} }
            }
        }

        $fullText = ($pageTexts -join "`n`n--- 페이지 구분 ---`n`n")
        return [PSCustomObject]@{
            pageCount    = $totalPages
            scannedPages = $scanCount
            text         = $fullText
            pages        = $pageTexts.ToArray()
            method       = "ocr"
        }
    }
    finally {
        if ($null -ne $dw) { try { $dw.Dispose() } catch {} }
        if ($null -ne $inStream) { try { $inStream.Dispose() } catch {} }
    }
}

function Get-PdfTextAuto {
    param(
        [Parameter(Mandatory = $true)]
        [byte[]]$PdfBytes,

        [int]$MaxPages = 10
    )
    try {
        $native = Get-PdfNativeText -PdfBytes $PdfBytes -MaxPages $MaxPages
        $meaningful = ($native.text -replace '[^가-힣A-Za-z0-9]', '').Length
        if ($meaningful -ge 40) {
            return $native
        }
    }
    catch {}
    return (Get-PdfOcrText -PdfBytes $PdfBytes -MaxPages $MaxPages)
}

# ==============================================================================
# Normalization, Filename & Contract Parsing Helpers
# ==============================================================================

function Convert-OcrDateToIso {
    param([string]$Raw)
    if ([string]::IsNullOrWhiteSpace($Raw)) { return "" }
    $m = [regex]::Match($Raw, '(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*[.일]?')
    if (-not $m.Success) { return "" }
    $y = [int]$m.Groups[1].Value
    $mo = [int]$m.Groups[2].Value
    $d = [int]$m.Groups[3].Value
    if ($y -lt 1990 -or $y -gt 2100 -or $mo -lt 1 -or $mo -gt 12 -or $d -lt 1 -or $d -gt 31) { return "" }
    try {
        $dt = [DateTime]::new($y, $mo, $d)
        return $dt.ToString("yyyy-MM-dd")
    }
    catch {
        return ""
    }
}

function Convert-KoreanWordsToInt64 {
    param([string]$Raw)
    if ([string]::IsNullOrWhiteSpace($Raw)) { return $null }
    $s = ($Raw -replace '\s+', '')
    $m = [regex]::Match($s, '([일이삼사오육칠팔구십백천만억조]+)원')
    if (-not $m.Success) { return $null }
    $phrase = $m.Groups[1].Value

    $digitMap = @{ '일' = 1; '이' = 2; '삼' = 3; '사' = 4; '오' = 5; '육' = 6; '칠' = 7; '팔' = 8; '구' = 9 }
    $smallMap = @{ '십' = 10; '백' = 100; '천' = 1000 }
    $largeMap = @{ '만' = [Int64]10000; '억' = [Int64]100000000; '조' = [Int64]1000000000000 }

    [Int64]$total = 0
    [Int64]$section = 0
    [Int64]$num = 0
    foreach ($ch in $phrase.ToCharArray()) {
        $c = [string]$ch
        if ($digitMap.ContainsKey($c)) {
            $num = [Int64]$digitMap[$c]
        }
        elseif ($smallMap.ContainsKey($c)) {
            if ($num -eq 0) { $num = 1 }
            $section += ($num * [Int64]$smallMap[$c])
            $num = 0
        }
        elseif ($largeMap.ContainsKey($c)) {
            $section += $num
            if ($section -eq 0) { $section = 1 }
            $total += ($section * $largeMap[$c])
            $section = 0
            $num = 0
        }
    }
    $total += ($section + $num)
    if ($total -ge 1000) { return $total }
    return $null
}

function Convert-OcrMoneyToInt64 {
    param([string]$Raw)
    if ([string]::IsNullOrWhiteSpace($Raw)) { return $null }
    $s = $Raw -replace '\s*,\s*', ','
    $m = [regex]::Match($s, '(-?\d{1,3}(?:,\d{3})+|-?\d{4,})')
    if ($m.Success) {
        $digits = $m.Groups[1].Value -replace ',', ''
        $val = [Int64]0
        if ([Int64]::TryParse($digits, [ref]$val)) {
            return $val
        }
    }
    return (Convert-KoreanWordsToInt64 -Raw $Raw)
}

function Clean-ContractValue {
    param([string]$Raw)
    if ([string]::IsNullOrWhiteSpace($Raw)) { return "" }
    $v = $Raw.Trim()
    $v = $v -replace '^[:：·•|\-.\s]+', ''
    $stopPattern = '\s+(?:계\s*약\s*번\s*호|관\s*리\s*번\s*호|기\s*관\s*관\s*리\s*번\s*호|계\s*약\s*방\s*법|계\s*약\s*유\s*형|계\s*약\s*구\s*분|담\s*당\s*자|전\s*화\s*번\s*호|팩\s*스\s*번\s*호|사\s*업\s*자\s*등\s*록\s*번\s*호|사\s*업\s*자\s*번\s*호|법\s*인\s*등\s*록\s*번\s*호|대\s*표\s*자|주\s*소|소\s*재\s*지|수\s*요\s*기\s*관|발\s*주\s*기\s*관|발\s*주\s*처|변\s*경\s*계\s*약\s*일\s*자?|변\s*경\s*차\s*수|변\s*경\s*사\s*유|계\s*약\s*(?:체\s*결\s*)?(?:년\s*월\s*)?일\s*자?|착\s*수\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?|금\s*차\s*완\s*수\s*일\s*자?|총\s*괄?\s*완\s*수\s*일\s*자?|금\s*차\s*완\s*료\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?|총\s*괄\s*완\s*료\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?|완\s*료\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?|준\s*공\s*(?:년\s*월\s*)?일\s*자?|납\s*품\s*기\s*한|총\s*용\s*역\s*부\s*기\s*금\s*액|총\s*괄\s*계\s*약\s*금\s*액|총\s*부\s*기\s*금\s*액|금\s*차\s*계\s*약\s*금\s*액|계\s*약\s*금\s*액|계\s*약\s*보\s*증\s*금|계\s*약\s*보\s*증\s*(?:금\s*)?[률율]|지\s*체\s*상\s*금\s*[률율]|부\s*가\s*가\s*치\s*세|공\s*급\s*가\s*액)\s*[:：.].*$'
    $v = $v -replace $stopPattern, ''
    $v = $v -replace '\s{2,}', ' '
    return $v.Trim(' ', ':', '|', '·', '•', '.')
}

function Clean-CompanyName {
    param([string]$Raw)
    if ([string]::IsNullOrWhiteSpace($Raw)) { return "" }
    $s = $Raw
    $s = $s -replace '[\s/|│·,:\-(]*?(?:사\s*업\s*자\s*(?:등\s*록\s*)?번\s*호|법\s*인\s*(?:등\s*록\s*)?번\s*호|대\s*표\s*자(?:\s*명)?|지\s*분\s*[률율]|출\s*자\s*비\s*율|주\s*소|소\s*재\s*지|전\s*화(?:\s*번\s*호)?|팩\s*스|F\s*A\s*X)(?:\s*[:：.\-]|$|\s).*$', ''
    $s = $s -replace '[\s/|│·,:(\[（［-]*\d{3}\s*-\s*\d{2}\s*-\s*\d{5}[\s)\]）］]*.*$', ''
    $s = $s -replace '[\s/|│·,:(\[（［-]*\d{6}\s*-\s*\d{7}[\s)\]）］]*.*$', ''
    $s = $s -replace '[\s/|│·,:(\[（［-]+\d{10}[\s)\]）］]*.*$', ''
    $s = $s -replace '[/|│·,:\-\s]+$', ''
    return (Clean-ContractValue -Raw $s)
}

function Split-ContractNumber {
    param([string]$RawNo)
    $cleaned = Clean-ContractValue -Raw $RawNo
    $cleaned = ($cleaned -replace '\s+', '').Trim()
    if ([string]::IsNullOrWhiteSpace($cleaned)) {
        return [PSCustomObject]@{ full = ""; base = ""; revNo = $null }
    }
    # Trim trailing Korean labels accidentally glued without colon
    $cleaned = $cleaned -replace '(?:기관관리번호|관리번호|변경차수|변경계약일|계약일자|계약방법|계약유형|용역명|건명|수요기관|발주처).*$', ''
    if ($cleaned -match '^(.+?)-(\d{2,3})$') {
        $basePart = $Matches[1].Trim()
        $revPart = [int]$Matches[2]
        return [PSCustomObject]@{
            full  = $cleaned
            base  = $basePart
            revNo = $revPart
        }
    }
    return [PSCustomObject]@{
        full  = $cleaned
        base  = $cleaned
        revNo = $null
    }
}

function Remove-ChangeRevisionTokens {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return "" }
    $s = $Text
    $s = $s -replace '[\(\[\{（［]\s*(?:제\s*)?\d+\s*차\s*변\s*경\s*[\)\]\}）］]', ' '
    $s = $s -replace '[\(\[\{（［]\s*변\s*경\s*(?:제\s*)?\d+\s*차?\s*[\)\]\}）］]', ' '
    $s = $s -replace '(?:제\s*)?\d+\s*차\s*변\s*경(?:\s*계\s*약\s*서?)?', ' '
    $s = $s -replace '변\s*경\s*(?:제\s*)?\d+\s*차?(?:\s*계\s*약\s*서?)?', ' '
    $s = $s -replace '개\s*정\s*\d+\s*차?', ' '
    return $s
}

function Get-NormalizedProjectKey {
    param([string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name)) { return "" }
    $s = $Name
    # Remove change revision markers first
    $s = Remove-ChangeRevisionTokens -Text $s
    # Remove bracketed/parenthesized phase & status tags
    $s = $s -replace '[\(\[\{（［]\s*(?:제\s*)?\d+\s*차(?:\s*(?:분|년도|계약))?\s*[\)\]\}）］]', ''
    $s = $s -replace '[\(\[\{（［]\s*(?:최초|당초|원계약|변경|수정|정정|장기계속|장기계속계약|단년도|총괄)\s*[\)\]\}）］]', ''
    $s = $s -replace '\[[^\]]*\]', ''
    # Remove standalone/trailing phase markers and document type suffixes
    $s = $s -replace '(?:제\s*)?\d+\s*차\s*(?:분|년도|계약)\b', ''
    $s = $s -replace '(?:^|[\s_\-])제\s*\d+\s*차(?:$|[\s_\-])', ' '
    $s = $s -replace '(?:용역\s*표준\s*계약서|표준\s*계약서|전자\s*계약서|변경\s*계약서|수정\s*계약서|변경\s*계약|최초\s*계약|당초\s*계약|계약서)', ''
    $s = $s -replace '장기계속', ''
    $s = $s -replace '[\s_\-.,/\\·•()（）\[\]{}:：]+', ''
    return $s.ToLowerInvariant()
}

function Parse-ContractFileName {
    param([string]$FileName)
    $base = ""
    if (-not [string]::IsNullOrWhiteSpace($FileName)) {
        $base = [System.IO.Path]::GetFileNameWithoutExtension($FileName.Trim())
    }
    if ([string]::IsNullOrWhiteSpace($base)) {
        return [ordered]@{
            rawFileName      = [string]$FileName
            date             = ""
            phaseHint        = $null
            changeRevHint    = $null
            isChangeHint     = $false
            cleanProjectName = ""
        }
    }

    $work = $base
    $extractedDate = ""

    # 1) YYYY[-./_ ]?MM[-./_ ]?DD (prefer 4-digit year first)
    $mDate8 = [regex]::Match($work, '(?<!\d)((?:19|20)\d{2})[-./_\s년]?(\d{2})[-./_\s월]?(\d{2})(?:일)?(?!\d)')
    if ($mDate8.Success) {
        $y = [int]$mDate8.Groups[1].Value
        $mo = [int]$mDate8.Groups[2].Value
        $d = [int]$mDate8.Groups[3].Value
        if ($y -ge 1990 -and $y -le 2100 -and $mo -ge 1 -and $mo -le 12 -and $d -ge 1 -and $d -le 31) {
            try {
                $dt = [DateTime]::new($y, $mo, $d)
                $extractedDate = $dt.ToString("yyyy-MM-dd")
                $work = $work.Remove($mDate8.Index, $mDate8.Length).Insert($mDate8.Index, ' ')
            }
            catch {}
        }
    }
    # 2) Leading YYYY.M.D (single digit month/day)
    if ($extractedDate.Length -eq 0) {
        $mDateVar = [regex]::Match($work, '(?<!\d)((?:19|20)\d{2})[-./년]\s*(\d{1,2})[-./월]\s*(\d{1,2})(?:\s*일|\.)?(?!\d)')
        if ($mDateVar.Success) {
            $y = [int]$mDateVar.Groups[1].Value
            $mo = [int]$mDateVar.Groups[2].Value
            $d = [int]$mDateVar.Groups[3].Value
            if ($y -ge 1990 -and $y -le 2100 -and $mo -ge 1 -and $mo -le 12 -and $d -ge 1 -and $d -le 31) {
                try {
                    $dt = [DateTime]::new($y, $mo, $d)
                    $extractedDate = $dt.ToString("yyyy-MM-dd")
                    $work = $work.Remove($mDateVar.Index, $mDateVar.Length).Insert($mDateVar.Index, ' ')
                }
                catch {}
            }
        }
    }
    # 3) Leading YYMMDD (6 digits)
    if ($extractedDate.Length -eq 0) {
        $mDate6 = [regex]::Match($work, '^(\d{2})(\d{2})(\d{2})(?=[\s_\-.]|$)')
        if ($mDate6.Success) {
            $y = 2000 + [int]$mDate6.Groups[1].Value
            $mo = [int]$mDate6.Groups[2].Value
            $d = [int]$mDate6.Groups[3].Value
            if ($mo -ge 1 -and $mo -le 12 -and $d -ge 1 -and $d -le 31) {
                try {
                    $dt = [DateTime]::new($y, $mo, $d)
                    $extractedDate = $dt.ToString("yyyy-MM-dd")
                    $work = $work.Remove($mDate6.Index, $mDate6.Length).Insert($mDate6.Index, ' ')
                }
                catch {}
            }
        }
    }

    # Change revision hint FIRST (so '1차변경' is never parsed as phase 1)
    $changeRevHint = $null
    $isChangeHint = $false

    if ($base -match '(?:제\s*)?(\d+)\s*차\s*변\s*경') {
        $changeRevHint = [int]$Matches[1]
        $isChangeHint = $true
    }
    elseif ($base -match '변\s*경\s*(?:제\s*)?#?(\d+)\s*차?') {
        $changeRevHint = [int]$Matches[1]
        $isChangeHint = $true
    }
    elseif ($base -match '개\s*정\s*(\d+)') {
        $changeRevHint = [int]$Matches[1]
        $isChangeHint = $true
    }
    elseif ($base -match '(?:변경|수정계약|정정)') {
        $isChangeHint = $true
    }
    elseif ($base -match '(?:최초|당초|원계약)') {
        $changeRevHint = 0
        $isChangeHint = $false
    }

    # Phase hint AFTER stripping change-revision tokens
    $phaseHint = $null
    $phaseScan = Remove-ChangeRevisionTokens -Text $work
    if ($phaseScan -match '[\(\[\{（［]\s*(?:제\s*)?(\d+)\s*차(?:\s*(?:분|년도|계약))?\s*[\)\]\}）］]') {
        $phaseHint = [int]$Matches[1]
    }
    elseif ($phaseScan -match '(?:제\s*)?(\d+)\s*차(?:\s*(?:분|년도|계약))') {
        $phaseHint = [int]$Matches[1]
    }
    elseif ($phaseScan -match '(?:^|[\s_\-])(?:제\s*)?(\d+)\s*차(?:[\s_\-]|$)') {
        $phaseHint = [int]$Matches[1]
    }

    # Clean project name from filename
    $cleanProj = Remove-ChangeRevisionTokens -Text $work
    $cleanProj = $cleanProj -replace '[\(\[\{（［]\s*(?:제\s*)?\d+\s*차(?:\s*(?:분|년도|계약))?\s*[\)\]\}）］]', ' '
    $cleanProj = $cleanProj -replace '[\(\[\{（［]\s*(?:최초|당초|원계약|변경|수정|정정|장기계속|총괄)\s*[\)\]\}）］]', ' '
    $cleanProj = $cleanProj -replace '(?:용역\s*표준\s*계약서|표준\s*계약서|전자\s*계약서|변경\s*계약서|수정\s*계약서|계약서)', ' '
    $cleanProj = $cleanProj -replace '^[_\-.\s()]+|[_\-.\s()]+$', ''
    $cleanProj = ($cleanProj -replace '\s{2,}', ' ').Trim()

    return [ordered]@{
        rawFileName      = [string]$FileName
        date             = $extractedDate
        phaseHint        = $phaseHint
        changeRevHint    = $changeRevHint
        isChangeHint     = $isChangeHint
        cleanProjectName = $cleanProj
    }
}

function Find-LineValue {
    param(
        [string[]]$Lines,
        [string[]]$LabelPatterns
    )
    foreach ($pat in $LabelPatterns) {
        foreach ($line in $Lines) {
            $rx = "(?:^|[\s|│\[\(<①-⑮\d.])$pat\s*[:：.]?\s*(.+)$"
            $m = [regex]::Match($line, $rx)
            if ($m.Success) {
                $val = $m.Groups[1].Value.Trim()
                if ($val.Length -gt 0) {
                    return $val
                }
            }
        }
    }
    return ""
}

function Find-LineIndexAndValue {
    param(
        [string[]]$Lines,
        [string[]]$LabelPatterns
    )
    foreach ($pat in $LabelPatterns) {
        for ($idx = 0; $idx -lt $Lines.Count; $idx++) {
            $line = $Lines[$idx]
            $rx = "(?:^|[\s|│\[\(<①-⑮\d.])$pat\s*[:：.]?\s*(.*)$"
            $m = [regex]::Match($line, $rx)
            if ($m.Success) {
                return [PSCustomObject]@{
                    Index = $idx
                    Line  = $line
                    Value = $m.Groups[1].Value.Trim()
                }
            }
        }
    }
    return $null
}

function Extract-AllMoneyValues {
    param([string]$Raw)
    $list = New-Object System.Collections.Generic.List[Int64]
    if ([string]::IsNullOrWhiteSpace($Raw)) { return $list.ToArray() }
    $s = $Raw -replace '\s*,\s*', ','
    $ms = [regex]::Matches($s, '(\d{1,3}(?:,\d{3})+|\d{5,})(?:\s*원)?')
    foreach ($m in $ms) {
        $digits = $m.Groups[1].Value -replace ',', ''
        $v = [Int64]0
        if ([Int64]::TryParse($digits, [ref]$v) -and $v -ge 1000) {
            $list.Add($v)
        }
    }
    return $list.ToArray()
}

function Extract-AllDatesIso {
    param([string]$Raw)
    $list = New-Object System.Collections.Generic.List[string]
    if ([string]::IsNullOrWhiteSpace($Raw)) { return $list.ToArray() }
    $ms = [regex]::Matches($Raw, '(\d{4}\s*[-./년]\s*\d{1,2}\s*[-./월]\s*\d{1,2}\s*[.일]?)')
    foreach ($m in $ms) {
        $iso = Convert-OcrDateToIso -Raw $m.Groups[1].Value
        if ($iso.Length -gt 0) { $list.Add($iso) }
    }
    return $list.ToArray()
}

function Find-BeforeAfterValue {
    param(
        [string[]]$Lines,
        [string[]]$LabelPatterns,
        [ValidateSet('money', 'date')]
        [string]$Kind,
        [bool]$IsChangeDoc = $false,
        [bool]$HasChangeColumns = $false
    )
    $before = $null
    $after = $null

    # Pattern A: Explicit "변경전 <label>: ..." and "변경후 <label>: ..."
    foreach ($pat in $LabelPatterns) {
        $bPat = "(?:변\s*경\s*전|당\s*초)\s*$pat\s*[:：.]?\s*(.+)$"
        $aPat = "(?:변\s*경\s*후)\s*$pat\s*[:：.]?\s*(.+)$"
        foreach ($line in $Lines) {
            if ($null -eq $before -and $line -match $bPat) {
                $valStr = $Matches[1]
                if ($Kind -eq 'money') { $before = Convert-OcrMoneyToInt64 -Raw $valStr }
                else { $d = Convert-OcrDateToIso -Raw $valStr; if ($d.Length -gt 0) { $before = $d } }
            }
            if ($null -eq $after -and $line -match $aPat) {
                $valStr = $Matches[1]
                if ($Kind -eq 'money') { $after = Convert-OcrMoneyToInt64 -Raw $valStr }
                else { $d = Convert-OcrDateToIso -Raw $valStr; if ($d.Length -gt 0) { $after = $d } }
            }
        }
    }

    if ($null -ne $before -and $null -ne $after) {
        return [PSCustomObject]@{ Before = $before; After = $after; FoundPair = $true }
    }

    # Pattern B: Single row with label + inline 변경전 ... 변경후 ... OR two values in a change table
    foreach ($pat in $LabelPatterns) {
        foreach ($line in $Lines) {
            $rx = "(?:^|[\s|│\[\(<①-⑮\d.])$pat\s*[:：.]?\s*(.+)$"
            $m = [regex]::Match($line, $rx)
            if (-not $m.Success) { continue }
            $tail = $m.Groups[1].Value.Trim()

            # Explicit inline 변경전 ... 변경후 ...
            if ($tail -match '변\s*경\s*전\s*[:：]?\s*(.+?)\s*변\s*경\s*후\s*[:：]?\s*(.+)$') {
                $bPart = $Matches[1]
                $aPart = $Matches[2]
                if ($Kind -eq 'money') {
                    $bv = Convert-OcrMoneyToInt64 -Raw $bPart
                    $av = Convert-OcrMoneyToInt64 -Raw $aPart
                    if ($null -ne $bv -and $null -ne $av) {
                        return [PSCustomObject]@{ Before = $bv; After = $av; FoundPair = $true }
                    }
                }
                else {
                    $bd = Convert-OcrDateToIso -Raw $bPart
                    $ad = Convert-OcrDateToIso -Raw $aPart
                    if ($bd.Length -gt 0 -and $ad.Length -gt 0) {
                        return [PSCustomObject]@{ Before = $bd; After = $ad; FoundPair = $true }
                    }
                }
            }

            # Arrow separator: "100,000,000원 -> 120,000,000원" or "→"
            if ($tail -match '(.+?)\s*(?:->|→|⇒|▶)\s*(.+)') {
                $bPart = $Matches[1]
                $aPart = $Matches[2]
                if ($Kind -eq 'money') {
                    $bv = Convert-OcrMoneyToInt64 -Raw $bPart
                    $av = Convert-OcrMoneyToInt64 -Raw $aPart
                    if ($null -ne $bv -and $null -ne $av) {
                        return [PSCustomObject]@{ Before = $bv; After = $av; FoundPair = $true }
                    }
                }
                else {
                    $bd = Convert-OcrDateToIso -Raw $bPart
                    $ad = Convert-OcrDateToIso -Raw $aPart
                    if ($bd.Length -gt 0 -and $ad.Length -gt 0) {
                        return [PSCustomObject]@{ Before = $bd; After = $ad; FoundPair = $true }
                    }
                }
            }

            # Two values on the same row in a change document / change table
            if ($IsChangeDoc -or $HasChangeColumns) {
                if ($Kind -eq 'money') {
                    $vals = @(Extract-AllMoneyValues -Raw $tail)
                    # Exclude trailing Korean words or parenthetical VAT-like single duplicates when clearly a pair
                    if ($vals.Count -eq 2 -and ($HasChangeColumns -or $tail -notmatch '공\s*급\s*가\s*액|부\s*가\s*가\s*치\s*세')) {
                        return [PSCustomObject]@{ Before = $vals[0]; After = $vals[1]; FoundPair = $true }
                    }
                }
                else {
                    $dates = @(Extract-AllDatesIso -Raw $tail)
                    if ($dates.Count -ge 2 -and ($HasChangeColumns -or $tail -notmatch '~')) {
                        return [PSCustomObject]@{ Before = $dates[0]; After = $dates[1]; FoundPair = $true }
                    }
                }
            }
        }
    }

    return [PSCustomObject]@{ Before = $before; After = $after; FoundPair = ($null -ne $before -and $null -ne $after) }
}

function Parse-G2BContractText {
    param(
        [string]$Text,
        [string]$FileName = ""
    )
    $fnInfo = Parse-ContractFileName -FileName $FileName
    $warnings = New-Object System.Collections.Generic.List[string]
    $data = [ordered]@{}

    $norm = ""
    if (-not [string]::IsNullOrWhiteSpace($Text)) {
        $norm = ($Text -replace "`r", "") -replace '：', ':'
        $norm = $norm -replace '[–—−]', '-'
    }
    $lines = @($norm -split "`n" | ForEach-Object { $_.Trim() } | Where-Object { $_.Length -gt 0 })
    $topLinesText = (@($lines | Select-Object -First 20) -join " ")
    $compactText = $norm -replace '\s+', ''

    # Detect change / amendment contract
    $hasChangeColumns = ($norm -match '변\s*경\s*전.*변\s*경\s*후' -or $norm -match '당\s*초.*변\s*경')
    $isChangeByText = (
        $topLinesText -match '변\s*경\s*계\s*약|계\s*약\s*변\s*경' -or
        $compactText -match '변경계약서|변경계약|계약변경|변경차수|변경전|변경후'
    )

    # Known table label start regex (for multi-line continuation checks)
    $knownLabelStartRx = '^(?:[<〈\[(]|기\s*관\s*명|계\s*약\s*관|담\s*당|주\s*소|소\s*재\s*지|전\s*화|F\s*A\s*X|팩\s*스|사\s*업\s*자|법\s*인\s*등\s*록|대\s*표\s*자|상\s*호|업\s*체\s*명|계\s*약\s*번\s*호|관\s*리\s*번\s*호|계\s*약\s*방\s*법|계\s*약\s*유\s*형|계\s*약\s*구\s*분|계\s*약\s*건\s*명|용\s*역\s*명|계\s*약\s*명|총\s*용\s*역|총\s*공\s*사|총\s*물\s*품|총\s*부\s*기|총\s*괄|금\s*차|계\s*약\s*금\s*액|계\s*약\s*보\s*증|지\s*체\s*상\s*금|계\s*약\s*(?:체\s*결\s*)?일|변\s*경\s*계\s*약|변\s*경\s*차\s*수|변\s*경\s*사\s*유|변\s*경\s*내\s*역|변\s*경\s*내\s*용|착\s*수|완\s*수|완\s*료|준\s*공|납\s*품|이\s*행\s*기\s*한|계\s*약\s*기\s*간|용\s*역\s*기\s*간|과\s*업\s*기\s*간|특\s*기\s*사\s*항|부\s*가\s*가\s*치\s*세|공\s*급\s*가\s*액|수\s*요\s*기\s*관|발\s*주\s*기\s*관|발\s*주\s*처|현\s*장|검\s*사\s*기\s*관|검\s*수\s*기\s*관|완\s*수\s*기\s*한|공\s*동\s*도\s*급|조\s*항\s*호|계\s*약\s*법\s*구\s*분|계\s*약\s*해\s*지|하\s*자\s*보\s*수|하\s*자\s*담\s*보|채\s*권|인\s*지\s*세|차\s*수\s*[:：]|일\s*금\s*|\d+\s*\.\s*(?:계|용|발|수|금|총))'

    # --- Section-aware extraction: 발주처 / 계약상대자 / 사업자번호 ---
    $currentSection = ""
    $clientFromDemand = ""
    $clientFromIssuer = ""
    $contractorName = ""
    $contractorBizNo = ""
    for ($li = 0; $li -lt $lines.Count; $li++) {
        $ln = $lines[$li]
        $lnNoSpace = $ln -replace '\s+', ''
        if ($lnNoSpace -match '^[<〈\[(]수요기관[>〉\])]$') { $currentSection = "demand"; continue }
        if ($lnNoSpace -match '^[<〈\[(]발주처[>〉\])]$' -or $lnNoSpace -match '^[<〈\[(]발주기관[>〉\])]$') { $currentSection = "issuer"; continue }
        if ($lnNoSpace -match '^[<〈\[(](?:계약상대자|계약업체|계약자)[>〉\])]') { $currentSection = "contractor"; continue }

        if ($ln -match '^\s*기\s*관\s*명\s*[:：.]?\s*(.*)$') {
            $val = $Matches[1].Trim()
            if ($val.Length -eq 0 -and ($li + 1) -lt $lines.Count) {
                $nextLn = $lines[$li + 1]
                if ($nextLn -notmatch $knownLabelStartRx) { $val = $nextLn.Trim() }
            }
            if ($currentSection -eq "demand" -and $val.Length -ge 2 -and $clientFromDemand.Length -eq 0) {
                $clientFromDemand = $val
            }
            elseif ($currentSection -eq "issuer" -and $val.Length -ge 2 -and $clientFromIssuer.Length -eq 0) {
                if (($li + 1) -lt $lines.Count) {
                    $nextLn = $lines[$li + 1].Trim()
                    if ($nextLn -notmatch $knownLabelStartRx -and $nextLn -match '지사$|청$|공사$|공단$|부$|처$') {
                        $val = ($val + $nextLn)
                    }
                }
                $clientFromIssuer = $val
            }
        }
        elseif ($currentSection -eq "contractor") {
            if ($contractorName.Length -eq 0 -and $ln -match '^\s*(?:상\s*호(?:\s*명)?|업\s*체\s*명|법\s*인\s*명)\s*[:：.]?\s*(.+)$') {
                $contractorName = Clean-CompanyName -Raw $Matches[1]
            }
            if ($contractorBizNo.Length -eq 0 -and $ln -match '(\d{3})\s*-\s*(\d{2})\s*-\s*(\d{5})') {
                $contractorBizNo = "$($Matches[1])-$($Matches[2])-$($Matches[3])"
            }
        }
    }

    $chosenClient = if ($clientFromDemand.Length -gt 0) { $clientFromDemand } elseif ($clientFromIssuer.Length -gt 0) { $clientFromIssuer } else { "" }
    if ($chosenClient.Length -eq 0) {
        $rawClient = Find-LineValue -Lines $lines -LabelPatterns @(
            '수\s*요\s*기\s*관\s*명',
            '발\s*주\s*기\s*관\s*명',
            '수\s*요\s*기\s*관',
            '발\s*주\s*기\s*관',
            '발\s*주\s*처',
            '계\s*약\s*기\s*관',
            '발\s*주\s*자'
        )
        $cand = Clean-ContractValue -Raw $rawClient
        if ($cand.Length -ge 2 -and $cand -notmatch '^[<〈\[>]') {
            $chosenClient = $cand
        }
    }
    if ($chosenClient.Length -ge 2) {
        $data["발주처"] = (Clean-ContractValue -Raw $chosenClient) -replace '\s*\.\s*', '.'
    }

    if ($contractorName.Length -eq 0) {
        $rawContractor = Find-LineValue -Lines $lines -LabelPatterns @(
            '계\s*약\s*상\s*대\s*자',
            '수\s*급\s*인\s*상\s*호',
            '상\s*호\s*명',
            '상\s*호'
        )
        $cCand = Clean-CompanyName -Raw $rawContractor
        if ($cCand.Length -ge 2 -and $cCand -notmatch '^[<〈\[>]') {
            $contractorName = $cCand
        }
    }
    if ($contractorName.Length -ge 2) { $data["계약상대자"] = $contractorName }

    if ($contractorBizNo.Length -eq 0) {
        $bm = [regex]::Match($norm, '(\d{3})\s*-\s*(\d{2})\s*-\s*(\d{5})')
        if ($bm.Success) {
            $contractorBizNo = "$($bm.Groups[1].Value)-$($bm.Groups[2].Value)-$($bm.Groups[3].Value)"
        }
    }
    if ($contractorBizNo.Length -gt 0) { $data["수급인_사업자번호"] = $contractorBizNo }

    # --- 용역명 (with multi-line continuation) ---
    $projHit = Find-LineIndexAndValue -Lines $lines -LabelPatterns @(
        '계\s*약\s*건\s*명',
        '용\s*역\s*건\s*명',
        '용\s*역\s*명',
        '계\s*약\s*명',
        '건\s*명',
        '사\s*업\s*명',
        '과\s*업\s*명'
    )
    $proj = ""
    if ($null -ne $projHit) {
        $pRaw = $projHit.Value
        $stopHit = ($pRaw -match '\s+(?:계\s*약\s*번\s*호|관\s*리\s*번\s*호|계\s*약\s*금\s*액|총\s*용\s*역|금\s*차)\s*[:：]')
        $pClean = Clean-ContractValue -Raw $pRaw
        # Check continuation line(s) if not cut by a sibling label on the same row
        if (-not $stopHit) {
            for ($cOff = 1; $cOff -le 2; $cOff++) {
                $ni = $projHit.Index + $cOff
                if ($ni -ge $lines.Count) { break }
                $nl = $lines[$ni].Trim()
                if ($nl.Length -eq 0 -or $nl.Length -ge 80) { break }
                if ($nl -match $knownLabelStartRx) { break }
                if ($nl -match '^\s*(?:\d{4}[-./년]\s*\d{1,2}|금\s*[\d,]+|[\d,]{5,}\s*원?|일\s*금)') { break }
                if ($nl -match '^[=─\-_*]{3,}$') { break }
                if ($pClean.Length -eq 0) { $pClean = $nl }
                else { $pClean = ($pClean + " " + $nl) }
            }
        }
        $proj = (Clean-ContractValue -Raw $pClean)
    }
    if ($proj.Length -lt 2 -and $fnInfo.cleanProjectName.Length -ge 2) {
        $proj = $fnInfo.cleanProjectName
        $warnings.Add("문서 본문에서 용역명을 찾지 못해 파일명에서 추정했습니다.")
    }
    if ($proj.Length -ge 2) { $data["용역명"] = $proj }

    # --- 현장 (site location) ---
    $rawSite = Find-LineValue -Lines $lines -LabelPatterns @(
        '현\s*장(?:\s*위\s*치)?',
        '사\s*업\s*위\s*치',
        '과\s*업\s*위\s*치'
    )
    $site = Clean-ContractValue -Raw $rawSite
    if ($site.Length -ge 2) { $data["현장"] = $site }

    # --- 계약번호 (never fall through to 기관관리번호) ---
    $rawContractNo = Find-LineValue -Lines $lines -LabelPatterns @(
        '(?<!기\s*관\s*)계\s*약\s*번\s*호'
    )
    $cnInfo = Split-ContractNumber -RawNo $rawContractNo
    if ($cnInfo.full.Length -lt 4) {
        $top40 = (@($lines | Select-Object -First 40) -join " ")
        $g2bMatch = [regex]::Match($top40, '\b([A-Z]\d{2}[A-Z]{2}\d{6,}-\d{2,3}|\d{9,}-\d{2,3})\b')
        if ($g2bMatch.Success) {
            $cnInfo = Split-ContractNumber -RawNo $g2bMatch.Groups[1].Value
        }
    }
    if ($cnInfo.full.Length -lt 2) {
        $rawMgmtNo = Find-LineValue -Lines $lines -LabelPatterns @(
            '(?<!기\s*관\s*)관\s*리\s*번\s*호'
        )
        $cnInfo = Split-ContractNumber -RawNo $rawMgmtNo
    }
    if ($cnInfo.full.Length -ge 2) {
        $data["계약번호"] = $cnInfo.full
        $data["계약번호_기본"] = $cnInfo.base
        if ($null -ne $cnInfo.revNo) { $data["계약번호_변경순번"] = $cnInfo.revNo }
    }

    # --- Amounts (with before/after pair detection) ---
    $totAmtPatterns = @(
        '총\s*용\s*역\s*부\s*기\s*금\s*액',
        '총\s*공\s*사\s*부\s*기\s*금\s*액',
        '총\s*물\s*품\s*부\s*기\s*금\s*액',
        '총\s*부\s*기\s*계\s*약\s*금\s*액',
        '총\s*괄\s*부\s*기\s*금\s*액',
        '총\s*부\s*기\s*금\s*액',
        '총\s*괄\s*계\s*약\s*금\s*액',
        '총\s*계\s*약\s*금\s*액',
        '총\s*괄\s*금\s*액',
        '총\s*용\s*역\s*금\s*액'
    )
    $totPair = Find-BeforeAfterValue -Lines $lines -LabelPatterns $totAmtPatterns -Kind 'money' -IsChangeDoc $isChangeByText -HasChangeColumns $hasChangeColumns
    if ($null -ne $totPair.Before) { $data["변경전_총괄계약금액"] = $totPair.Before }
    if ($null -ne $totPair.After) {
        $data["총괄계약금액"] = $totPair.After
    }
    else {
        $rawTotAmt = Find-LineValue -Lines $lines -LabelPatterns $totAmtPatterns
        $totAmt = Convert-OcrMoneyToInt64 -Raw $rawTotAmt
        if ($null -ne $totAmt) { $data["총괄계약금액"] = $totAmt }
    }

    $curAmtPatterns = @(
        '금\s*차\s*계\s*약\s*금\s*액',
        '차\s*수\s*계\s*약\s*금\s*액'
    )
    $curPair = Find-BeforeAfterValue -Lines $lines -LabelPatterns $curAmtPatterns -Kind 'money' -IsChangeDoc $isChangeByText -HasChangeColumns $hasChangeColumns
    if ($null -ne $curPair.Before) { $data["변경전_금차계약금액"] = $curPair.Before }
    if ($null -ne $curPair.After) {
        $data["금차계약금액"] = $curPair.After
    }
    else {
        $rawCurAmt = Find-LineValue -Lines $lines -LabelPatterns @(
            '변\s*경\s*후\s*금\s*차\s*계\s*약\s*금\s*액',
            '금\s*차\s*계\s*약\s*금\s*액',
            '차\s*수\s*계\s*약\s*금\s*액',
            '변\s*경\s*후\s*계\s*약\s*금\s*액'
        )
        $curAmt = Convert-OcrMoneyToInt64 -Raw $rawCurAmt
        if ($null -ne $curAmt) { $data["금차계약금액"] = $curAmt }
    }

    $baseAmtPatterns = @(
        '(?<!총\s*괄\s*)(?<!금\s*차\s*)(?<!총\s*)(?<!차\s*수\s*)(?<!변\s*경\s*전\s*)(?<!변\s*경\s*후\s*)계\s*약\s*금\s*액',
        '계\s*약\s*총\s*액'
    )
    $basePair = Find-BeforeAfterValue -Lines $lines -LabelPatterns $baseAmtPatterns -Kind 'money' -IsChangeDoc $isChangeByText -HasChangeColumns $hasChangeColumns
    if ($null -ne $basePair.Before -and (-not $data.Contains("변경전_금차계약금액"))) {
        $data["변경전_금차계약금액"] = $basePair.Before
    }
    if ($null -ne $basePair.After) {
        if (-not $data.Contains("금차계약금액")) { $data["금차계약금액"] = $basePair.After }
        if (-not $data.Contains("계약금액")) { $data["계약금액"] = $basePair.After }
    }
    else {
        $rawBaseAmt = Find-LineValue -Lines $lines -LabelPatterns $baseAmtPatterns
        $baseAmt = Convert-OcrMoneyToInt64 -Raw $rawBaseAmt
        if ($null -ne $baseAmt) {
            if (-not $data.Contains("금차계약금액")) { $data["금차계약금액"] = $baseAmt }
            if (-not $data.Contains("계약금액")) { $data["계약금액"] = $baseAmt }
        }
    }

    # Page 2 [계약금액 변경 정보] table rows:
    # "변경전계약금액 <금차> <총부기>" / "변경후계약금액 <금차> <총부기>"
    foreach ($ln in $lines) {
        if ($ln -match '^\s*변\s*경\s*전\s*계\s*약\s*금\s*액\s*[:：]?\s*(.+)$') {
            $vals = @(Extract-AllMoneyValues -Raw $Matches[1])
            if ($vals.Count -ge 1 -and (-not $data.Contains("변경전_금차계약금액"))) {
                $data["변경전_금차계약금액"] = $vals[0]
            }
            if ($vals.Count -ge 2 -and (-not $data.Contains("변경전_총괄계약금액"))) {
                $data["변경전_총괄계약금액"] = $vals[1]
            }
        }
        elseif ($ln -match '^\s*변\s*경\s*후\s*계\s*약\s*금\s*액\s*[:：]?\s*(.+)$') {
            $vals = @(Extract-AllMoneyValues -Raw $Matches[1])
            if ($vals.Count -ge 1 -and (-not $data.Contains("금차계약금액"))) {
                $data["금차계약금액"] = $vals[0]
            }
            if ($vals.Count -ge 2 -and (-not $data.Contains("총괄계약금액"))) {
                $data["총괄계약금액"] = $vals[1]
            }
        }
    }

    # Ensure 계약금액 and 금차계약금액 stay mirrored if one is missing
    if ($data.Contains("금차계약금액") -and (-not $data.Contains("계약금액"))) {
        $data["계약금액"] = $data["금차계약금액"]
    }
    elseif ($data.Contains("계약금액") -and (-not $data.Contains("금차계약금액"))) {
        $data["금차계약금액"] = $data["계약금액"]
    }

    $rawDeposit = Find-LineValue -Lines $lines -LabelPatterns @('(?:변\s*경\s*후\s*)?(?:총\s*)?계\s*약\s*보\s*증\s*금(?!\s*[률율])')
    $deposit = Convert-OcrMoneyToInt64 -Raw $rawDeposit
    if ($null -ne $deposit) { $data["계약보증금"] = $deposit }

    $rawDepRate = Find-LineValue -Lines $lines -LabelPatterns @('계\s*약\s*보\s*증\s*(?:금\s*)?[률율]')
    if ($rawDepRate -match '(\d+(?:\.\d+)?)\s*(?:%|0/0)') {
        $data["계약보증률"] = [double]$Matches[1]
    }

    $rawDelayRate = Find-LineValue -Lines $lines -LabelPatterns @('지\s*체\s*상\s*금\s*[률율]')
    if ($rawDelayRate -match '(\d+(?:\.\d+)?)\s*(?:%|0/0|/\s*1000)') {
        $data["지체상금률"] = [double]$Matches[1]
    }

    # --- Dates (with before/after pair detection) ---
    $rawChangeDate = Find-LineValue -Lines $lines -LabelPatterns @(
        '변\s*경\s*계\s*약\s*(?:체\s*결\s*)?(?:년\s*월\s*)?일\s*자?',
        '변\s*경\s*(?:년\s*월\s*)?일\s*자?'
    )
    $dChange = Convert-OcrDateToIso -Raw $rawChangeDate
    if ($dChange.Length -gt 0) { $data["변경계약일"] = $dChange }

    $rawContractDate = Find-LineValue -Lines $lines -LabelPatterns @(
        '(?:당\s*초|최\s*초)\s*계\s*약\s*(?:체\s*결\s*)?(?:년\s*월\s*)?일\s*자?',
        '(?<!변\s*경\s*)계\s*약\s*체\s*결\s*(?:년\s*월\s*)?일\s*자?',
        '(?<!변\s*경\s*)계\s*약\s*(?:년\s*월\s*)?일\s*자?'
    )
    $dContract = Convert-OcrDateToIso -Raw $rawContractDate
    if ($dContract.Length -gt 0) { $data["계약일"] = $dContract }

    # Effective date (기준일)
    if ($data.Contains("변경계약일")) {
        $data["기준일"] = $data["변경계약일"]
        $data["기준일_출처"] = "변경계약일"
    }
    elseif ($data.Contains("계약일")) {
        $data["기준일"] = $data["계약일"]
        $data["기준일_출처"] = "계약일"
    }
    elseif ($fnInfo.date.Length -gt 0) {
        $data["기준일"] = $fnInfo.date
        $data["기준일_출처"] = "파일명"
    }

    $startPatterns = @(
        '착\s*수\s*예\s*정\s*(?:년\s*월\s*)?일\s*자?',
        '착\s*수\s*(?:년\s*월\s*)?일\s*자?'
    )
    $startPair = Find-BeforeAfterValue -Lines $lines -LabelPatterns $startPatterns -Kind 'date' -IsChangeDoc $isChangeByText -HasChangeColumns $hasChangeColumns
    if ($null -ne $startPair.Before) { $data["변경전_착수일"] = $startPair.Before }
    if ($null -ne $startPair.After) {
        $data["착수일"] = $startPair.After
    }
    else {
        $rawStart = Find-LineValue -Lines $lines -LabelPatterns @(
            '변\s*경\s*후\s*착\s*수\s*일\s*자?',
            '(?<!변\s*경\s*전\s*)착\s*수\s*예\s*정\s*(?:년\s*월\s*)?일\s*자?',
            '(?<!변\s*경\s*전\s*)착\s*수\s*(?:년\s*월\s*)?일\s*자?'
        )
        $dStart = Convert-OcrDateToIso -Raw $rawStart
        if ($dStart.Length -gt 0) { $data["착수일"] = $dStart }
    }

    $totEndPatterns = @(
        '총\s*괄?\s*완\s*수\s*일\s*자?',
        '총\s*괄?\s*완\s*수\s*기\s*한',
        '총\s*괄?\s*완\s*성\s*일\s*자?',
        '총\s*괄?\s*완\s*료\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?',
        '총\s*괄?\s*준\s*공\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?',
        '총\s*계\s*약\s*종\s*료\s*일\s*자?'
    )
    $totEndPair = Find-BeforeAfterValue -Lines $lines -LabelPatterns $totEndPatterns -Kind 'date' -IsChangeDoc $isChangeByText -HasChangeColumns $hasChangeColumns
    if ($null -ne $totEndPair.Before) { $data["변경전_총괄완료일"] = $totEndPair.Before }
    if ($null -ne $totEndPair.After) {
        $data["총괄완료일"] = $totEndPair.After
    }
    else {
        $rawTotEnd = Find-LineValue -Lines $lines -LabelPatterns @(
            '변\s*경\s*후\s*총\s*괄?\s*완\s*수\s*일\s*자?',
            '(?<!변\s*경\s*전\s*)총\s*괄?\s*완\s*수\s*일\s*자?',
            '(?<!변\s*경\s*전\s*)총\s*괄?\s*완\s*수\s*기\s*한',
            '(?<!변\s*경\s*전\s*)총\s*괄?\s*완\s*성\s*일\s*자?',
            '(?<!변\s*경\s*전\s*)총\s*괄?\s*완\s*료\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?',
            '(?<!변\s*경\s*전\s*)총\s*괄?\s*준\s*공\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?',
            '총\s*계\s*약\s*종\s*료\s*일\s*자?',
            '홍\s*완\s*수\s*일\s*자?'
        )
        $dTotEnd = Convert-OcrDateToIso -Raw $rawTotEnd
        if ($dTotEnd.Length -gt 0) { $data["총괄완료일"] = $dTotEnd }
    }

    $endPatterns = @(
        '금\s*차\s*완\s*수\s*일\s*자?',
        '금\s*차\s*완\s*성\s*일\s*자?',
        '금\s*차\s*완\s*료\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?',
        '금\s*차\s*준\s*공\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?',
        '(?<!총\s*)(?<!총\s*괄\s*)완\s*수\s*일\s*자?',
        '(?<!총\s*)(?<!총\s*괄\s*)완\s*수\s*기\s*한',
        '(?<!총\s*)(?<!총\s*괄\s*)완\s*성\s*기\s*한',
        '(?<!총\s*)(?<!총\s*괄\s*)완\s*료\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?',
        '(?<!총\s*)(?<!총\s*괄\s*)완\s*료\s*기\s*한',
        '(?<!총\s*)(?<!총\s*괄\s*)준\s*공\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?',
        '(?<!총\s*)(?<!총\s*괄\s*)준\s*공\s*기\s*한',
        '납\s*품\s*기\s*한',
        '이\s*행\s*기\s*한',
        '(?<!총\s*)계\s*약\s*종\s*료\s*일\s*자?'
    )
    $endPair = Find-BeforeAfterValue -Lines $lines -LabelPatterns $endPatterns -Kind 'date' -IsChangeDoc $isChangeByText -HasChangeColumns $hasChangeColumns
    if ($null -ne $endPair.Before) { $data["변경전_완료일"] = $endPair.Before }
    if ($null -ne $endPair.After) {
        $data["완료일"] = $endPair.After
    }
    else {
        $rawEnd = Find-LineValue -Lines $lines -LabelPatterns @(
            '변\s*경\s*후\s*금\s*차\s*완\s*수\s*일\s*자?',
            '(?<!변\s*경\s*전\s*)금\s*차\s*완\s*수\s*일\s*자?',
            '(?<!변\s*경\s*전\s*)금\s*차\s*완\s*성\s*일\s*자?',
            '(?<!변\s*경\s*전\s*)금\s*차\s*완\s*료\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?',
            '(?<!변\s*경\s*전\s*)금\s*차\s*준\s*공\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?',
            '(?<!총\s*)(?<!총\s*괄\s*)(?<!변\s*경\s*전\s*)완\s*수\s*일\s*자?',
            '(?<!총\s*)(?<!총\s*괄\s*)(?<!변\s*경\s*전\s*)완\s*수\s*기\s*한',
            '(?<!총\s*)(?<!총\s*괄\s*)(?<!변\s*경\s*전\s*)완\s*성\s*기\s*한',
            '(?<!총\s*)(?<!총\s*괄\s*)(?<!변\s*경\s*전\s*)완\s*료\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?',
            '(?<!총\s*)(?<!총\s*괄\s*)(?<!변\s*경\s*전\s*)완\s*료\s*기\s*한',
            '(?<!총\s*)(?<!총\s*괄\s*)(?<!변\s*경\s*전\s*)준\s*공\s*(?:예\s*정\s*)?(?:년\s*월\s*)?일\s*자?',
            '(?<!총\s*)(?<!총\s*괄\s*)(?<!변\s*경\s*전\s*)준\s*공\s*기\s*한',
            '납\s*품\s*기\s*한',
            '이\s*행\s*기\s*한',
            '(?<!총\s*)계\s*약\s*종\s*료\s*일\s*자?'
        )
        $dEnd = Convert-OcrDateToIso -Raw $rawEnd
        if ($dEnd.Length -gt 0) { $data["완료일"] = $dEnd }
    }

    # Fallback: 계약기간 / 용역기간 / 과업기간 range
    if ((-not $data.Contains("착수일")) -or (-not $data.Contains("완료일"))) {
        $rawPeriod = Find-LineValue -Lines $lines -LabelPatterns @(
            '변\s*경\s*후\s*계\s*약\s*기\s*간',
            '계\s*약\s*기\s*간',
            '용\s*역\s*기\s*간',
            '과\s*업\s*기\s*간'
        )
        if ($rawPeriod.Length -gt 0) {
            $dates = @(Extract-AllDatesIso -Raw $rawPeriod)
            if ($dates.Count -ge 2) {
                if (-not $data.Contains("착수일")) { $data["착수일"] = $dates[0] }
                if (-not $data.Contains("완료일")) { $data["완료일"] = $dates[1] }
            }
        }
    }

    # --- Change reason (변경사유 / 변경내역 / 변경내용) ---
    $reasonHit = Find-LineIndexAndValue -Lines $lines -LabelPatterns @(
        '계\s*약\s*변\s*경\s*사\s*유',
        '변\s*경\s*사\s*유',
        '변\s*경\s*내\s*역',
        '변\s*경\s*내\s*용',
        '특\s*기\s*사\s*항'
    )
    if ($null -ne $reasonHit) {
        $rText = $reasonHit.Value
        for ($rOff = 1; $rOff -le 2; $rOff++) {
            $ri = $reasonHit.Index + $rOff
            if ($ri -ge $lines.Count) { break }
            $rl = $lines[$ri].Trim()
            if ($rl.Length -eq 0) { break }
            if ($rl -match $knownLabelStartRx) { break }
            if ($rl -match '^[=─\-_*]{3,}$|^위\s*와\s*같\s*이|^---') { break }
            if ($rText.Length -eq 0) { $rText = $rl }
            else { $rText = ($rText + " " + $rl) }
        }
        $rClean = Clean-ContractValue -Raw $rText
        if ($rClean.Length -ge 2) {
            $data["변경사유"] = $rClean
        }
    }

    # --- Change revision number (변경차수) ---
    $changeRev = $null
    $rawChangeRev = Find-LineValue -Lines $lines -LabelPatterns @(
        '변\s*경\s*차\s*수',
        '변\s*경\s*회\s*차'
    )
    if ($rawChangeRev -match '(?:제\s*)?(\d+)\s*차?') {
        $changeRev = [int]$Matches[1]
    }
    elseif ($null -ne $cnInfo.revNo) {
        $changeRev = [int]$cnInfo.revNo
    }
    elseif ($null -ne $fnInfo.changeRevHint) {
        $changeRev = [int]$fnInfo.changeRevHint
    }

    $hasBeforeField = $false
    foreach ($bk in @("변경전_금차계약금액", "변경전_총괄계약금액", "변경전_착수일", "변경전_완료일", "변경전_총괄완료일")) {
        if ($data.Contains($bk)) { $hasBeforeField = $true; break }
    }

    $isChangeContract = (
        ($null -ne $changeRev -and $changeRev -gt 0) -or
        $data.Contains("변경계약일") -or
        $isChangeByText -or
        $hasBeforeField -or
        $fnInfo.isChangeHint
    )

    if (-not $isChangeContract -and $null -eq $changeRev) {
        $changeRev = 0
    }
    if ($null -ne $changeRev) {
        $data["변경차수"] = $changeRev
    }
    $data["계약구분"] = if ($isChangeContract) { "변경계약" } else { "최초계약" }

    # --- Long-term contract phase (장기계속차수) ---
    $phase = $null
    if ($data.Contains("용역명")) {
        $projNoRev = Remove-ChangeRevisionTokens -Text ([string]$data["용역명"])
        if ($projNoRev -match '[\(\[\{（［]\s*(?:제\s*)?(\d+)\s*차(?:\s*(?:분|년도|계약))?\s*[\)\]\}）］]') {
            $phase = [int]$Matches[1]
        }
        elseif ($projNoRev -match '(?:제\s*)?(\d+)\s*차\s*(?:분|년도|계약)') {
            $phase = [int]$Matches[1]
        }
        elseif ($projNoRev -match '(?:^|[\s_\-])(?:제\s*)?(\d+)\s*차(?:[\s_\-]|$)') {
            $phase = [int]$Matches[1]
        }
    }
    if ($null -eq $phase) {
        $rawPhase = Find-LineValue -Lines $lines -LabelPatterns @(
            '(?<!변\s*경\s*)계\s*약\s*차\s*수',
            '(?<!변\s*경\s*)차\s*수'
        )
        if ($rawPhase -match '(?:제\s*)?(\d+)\s*차') {
            $phase = [int]$Matches[1]
        }
    }
    if ($null -eq $phase -and $null -ne $fnInfo.phaseHint) {
        $phase = [int]$fnInfo.phaseHint
    }
    if ($null -ne $phase) {
        $data["장기계속차수"] = $phase
    }

    $amtDiffers = (
        $data.Contains("총괄계약금액") -and
        $data.Contains("금차계약금액") -and
        ([Int64]$data["총괄계약금액"] -ne [Int64]$data["금차계약금액"])
    )
    $isLongTerm = (
        $amtDiffers -or
        $data.Contains("총괄완료일") -or
        ($compactText -match '장기계속') -or
        ($null -ne $phase)
    )
    $data["장기계속여부"] = [bool]$isLongTerm

    # --- 공동도급(협정) 방식 및 [계약업체 정보] 대표사/도급사/지분율 추출 ---
    $rawJointMode = Find-LineValue -Lines $lines -LabelPatterns @('공\s*동\s*도\s*급\s*방\s*식')
    $jointMode = Clean-ContractValue -Raw $rawJointMode
    if ($jointMode.Length -ge 2) {
        $data["공동도급방식"] = $jointMode
    }

    $members = New-Object System.Collections.Generic.List[object]
    $seenMemberNames = New-Object System.Collections.Generic.HashSet[string]
    $inMemberSection = $false
    $roleHint = ""
    $curMember = $null

    foreach ($ln in $lines) {
        $lnNs = $ln -replace '\s+', ''
        if ($lnNs -match '^[\[<〈]계약업체정보[\]>〉]') {
            $inMemberSection = $true
            continue
        }
        if (-not $inMemberSection) { continue }
        if ($ln -match '위\s*용\s*역\s*계\s*약' -or $lnNs -match '^[\[<〈]첨부문서[\]>〉]') {
            break
        }
        if ($ln -match '(?:^|[\s|│])대\s*표(?:\s*사)?(?:$|[\s|│:])' -and $ln -notmatch '대\s*표\s*자') {
            $roleHint = "대표사"
        }
        elseif ($ln -match '(?:^|[\s|│])(?:구\s*성\s*원|도\s*급\s*사|공\s*동|분\s*담)(?:$|[\s|│:])') {
            $roleHint = "도급사"
        }

        if ($ln -match '(?:상\s*호(?:\s*명)?|업\s*체\s*명|법\s*인\s*명)\s*[:：.]?\s*(.+)$') {
            $mTail = $Matches[1].Trim()
            $mBiz = ""
            if ($mTail -match '(\d{3}\s*-\s*\d{2}\s*-\s*\d{5})') {
                $mBiz = ($Matches[1] -replace '\s+', '')
            }
            $mName = Clean-CompanyName -Raw $mTail
            if ($mName.Length -ge 2) {
                $mKey = ($mName -replace '\s+', '').ToLowerInvariant()
                if (-not $seenMemberNames.Contains($mKey)) {
                    [void]$seenMemberNames.Add($mKey)
                    $mRole = if ($roleHint.Length -gt 0) { $roleHint } elseif ($members.Count -eq 0) { "대표사" } else { "도급사" }
                    $curMember = [ordered]@{
                        role  = $mRole
                        name  = $mName
                        share = $null
                        bizNo = $mBiz
                    }
                    $members.Add($curMember)
                    $roleHint = ""
                }
            }
        }
        if ($null -ne $curMember) {
            if ($ln -match '(?:지\s*분\s*[률율]|출\s*자\s*비\s*율)\s*[:：.]?\s*(\d+(?:\.\d+)?)\s*%') {
                $curMember["share"] = [double]$Matches[1]
            }
            if ([string]::IsNullOrWhiteSpace($curMember["bizNo"]) -and $ln -match '(\d{3}\s*-\s*\d{2}\s*-\s*\d{5})') {
                $curMember["bizNo"] = ($Matches[1] -replace '\s+', '')
            }
        }
    }

    if ($members.Count -gt 0) {
        $data["공동수급체"] = $members.ToArray()
    }
    $data["공동도급여부"] = [bool](($members.Count -ge 2) -or ($jointMode.Length -ge 2 -and $jointMode -notmatch '단독'))

    # --- Normalized project key ---
    $keySource = if ($data.Contains("용역명")) { [string]$data["용역명"] } else { $fnInfo.cleanProjectName }
    $data["정규화_사업명"] = Get-NormalizedProjectKey -Name $keySource

    # --- Warnings ---
    if (-not $data.Contains("용역명")) {
        $warnings.Add("용역명을 인식하지 못했습니다. 수정 버튼으로 직접 입력해 주세요.")
    }
    if (-not $data.Contains("기준일")) {
        $warnings.Add("계약일/변경계약일을 찾지 못해 정렬 순서가 정확하지 않을 수 있습니다.")
    }
    if (-not $data.Contains("금차계약금액") -and -not $data.Contains("계약금액")) {
        $warnings.Add("계약금액을 찾지 못했습니다. 스캔 품질을 확인하거나 직접 입력해 주세요.")
    }

    return [PSCustomObject]@{
        data         = $data
        filenameInfo = $fnInfo
        warnings     = $warnings.ToArray()
        matchedCount = $data.Count
    }
}

# --- CLI entry point ---
if (-not [string]::IsNullOrWhiteSpace($PdfPath)) {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    if (-not (Test-Path -LiteralPath $PdfPath)) {
        Write-Error "PDF 파일을 찾을 수 없습니다: $PdfPath"
        exit 1
    }
    $fullPath = (Resolve-Path -LiteralPath $PdfPath).Path
    $fName = [System.IO.Path]::GetFileName($fullPath)
    $bytes = [System.IO.File]::ReadAllBytes($fullPath)
    $ocr = Get-PdfTextAuto -PdfBytes $bytes -MaxPages $MaxPages
    $parsed = Parse-G2BContractText -Text $ocr.text -FileName $fName
    $allWarnings = @($parsed.warnings)
    if ($ocr.method -eq "ocr") {
        $allWarnings = @("이미지 PDF로 인식되어 Windows OCR을 사용했습니다. 금액·날짜를 한 번 확인해 주세요.") + $allWarnings
    }
    $result = [ordered]@{
        ok           = $true
        fileName     = $fName
        method       = $ocr.method
        pageCount    = $ocr.pageCount
        scannedPages = $ocr.scannedPages
        matchedCount = $parsed.matchedCount
        data         = $parsed.data
        filenameInfo = $parsed.filenameInfo
        warnings     = $allWarnings
        rawText      = $ocr.text
    }
    $result | ConvertTo-Json -Depth 10
}
