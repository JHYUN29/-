[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$RootDir = Split-Path -Parent $PSScriptRoot
$ParserPath = Join-Path $PSScriptRoot "parse_contract_pdf.ps1"
$ServerPath = Join-Path $RootDir "app\server.ps1"
$IndexHtmlPath = Join-Path $RootDir "app\index.html"

$passed = 0
$failed = 0

function Assert-True {
    param([bool]$Cond, [string]$Label, [string]$Detail = "")
    if ($Cond) {
        Write-Output "PASS: $Label"
        $script:passed++
    }
    else {
        Write-Output "FAIL: $Label $(if ($Detail) { "-> $Detail" })"
        $script:failed++
    }
}

# 1. PowerShell syntax check
foreach ($f in @($ParserPath, $ServerPath, $PSCommandPath)) {
    $tokens = $null
    $errs = $null
    $null = [System.Management.Automation.Language.Parser]::ParseFile($f, [ref]$tokens, [ref]$errs)
    $fname = [System.IO.Path]::GetFileName($f)
    Assert-True ($errs.Count -eq 0) "Syntax check: $fname" ($errs | ForEach-Object { $_.Message } | Out-String)
}

# 2. Dot-source parser
. $ParserPath

# 3. Filename parsing tests
$fn1 = Parse-ContractFileName -FileName "20250315_OO지구 타당성조사 용역.pdf"
Assert-True ($fn1.date -eq "2025-03-15") "Filename1 date == 2025-03-15" "got '$($fn1.date)'"
Assert-True ($null -eq $fn1.phaseHint) "Filename1 phaseHint is null" "got '$($fn1.phaseHint)'"
Assert-True ($null -eq $fn1.changeRevHint) "Filename1 changeRevHint is null" "got '$($fn1.changeRevHint)'"

$fn2 = Parse-ContractFileName -FileName "2025.06.20_OO지구 타당성조사 용역(2차)(1차변경).pdf"
Assert-True ($fn2.date -eq "2025-06-20") "Filename2 date == 2025-06-20" "got '$($fn2.date)'"
Assert-True ($fn2.phaseHint -eq 2) "Filename2 phaseHint == 2 (not confused with 1차변경)" "got '$($fn2.phaseHint)'"
Assert-True ($fn2.changeRevHint -eq 1) "Filename2 changeRevHint == 1" "got '$($fn2.changeRevHint)'"
Assert-True ($fn2.isChangeHint -eq $true) "Filename2 isChangeHint == true"

$fn3 = Parse-ContractFileName -FileName "250910 OO용역 변경계약서.pdf"
Assert-True ($fn3.date -eq "2025-09-10") "Filename3 6-digit YYMMDD date == 2025-09-10" "got '$($fn3.date)'"
Assert-True ($fn3.isChangeHint -eq $true) "Filename3 isChangeHint == true"

# 4. Contract text parsing tests
$sampleSingleInit = @"
용역표준계약서
계약번호 : 20250312345-00
<수요기관>
기관명 : 경기도 수원시
<계약상대자>
상호 : (주)엔브이엔지니어링
사업자등록번호 : 608-86-07403
용역명 : 광교지구 교통영향평가 수립 용역
계약금액 : 100,000,000원
계약일자 : 2025-03-10
착수일자 : 2025-03-15
완수일자 : 2025-09-30
계약보증금 : 10,000,000원
"@
$pSingleInit = Parse-G2BContractText -Text $sampleSingleInit -FileName "20250310_광교지구 교통영향평가 수립 용역.pdf"
Assert-True ($pSingleInit.data["발주처"] -eq "경기도 수원시") "Single init 발주처" "got '$($pSingleInit.data['발주처'])'"
Assert-True ($pSingleInit.data["계약상대자"] -eq "(주)엔브이엔지니어링") "Single init 계약상대자" "got '$($pSingleInit.data['계약상대자'])'"
Assert-True ($pSingleInit.data["계약구분"] -eq "최초계약") "Single init 계약구분" "got '$($pSingleInit.data['계약구분'])'"
Assert-True ($pSingleInit.data["금차계약금액"] -eq 100000000) "Single init 금차계약금액" "got '$($pSingleInit.data['금차계약금액'])'"
Assert-True ($pSingleInit.data["계약번호_기본"] -eq "20250312345") "Single init 계약번호_기본"
Assert-True ($pSingleInit.data["계약번호_변경순번"] -eq 0) "Single init 계약번호_변경순번"

$sampleSingleChange = @"
용역변경계약서
계약번호 : 20250312345-01
<수요기관>
기관명 : 경기도 수원시
용역명 : 광교지구 교통영향평가 수립 용역
변경계약일자 : 2025-07-01
구분   변경전   변경후
계약금액 : 100,000,000원  118,500,000원
완수일자 : 2025-09-30  2025-11-14
변경사유 : 관계기관 심의 보완 과업 추가 및 기간 45일 연장
"@
$pSingleChange = Parse-G2BContractText -Text $sampleSingleChange -FileName "20250701_광교지구 교통영향평가 수립 용역_변경계약서.pdf"
Assert-True ($pSingleChange.data["계약구분"] -eq "변경계약") "Single change 계약구분"
Assert-True ($pSingleChange.data["변경차수"] -eq 1) "Single change 변경차수 == 1"
Assert-True ($pSingleChange.data["변경전_금차계약금액"] -eq 100000000) "Single change 변경전_금차계약금액" "got '$($pSingleChange.data['변경전_금차계약금액'])'"
Assert-True ($pSingleChange.data["금차계약금액"] -eq 118500000) "Single change 금차계약금액" "got '$($pSingleChange.data['금차계약금액'])'"
Assert-True ($pSingleChange.data["변경전_완료일"] -eq "2025-09-30") "Single change 변경전_완료일" "got '$($pSingleChange.data['변경전_완료일'])'"
Assert-True ($pSingleChange.data["완료일"] -eq "2025-11-14") "Single change 완료일" "got '$($pSingleChange.data['완료일'])'"
Assert-True ($pSingleChange.data["변경사유"] -match "심의 보완") "Single change 변경사유" "got '$($pSingleChange.data['변경사유'])'"

# Multi-year (장기계속) tests including multi-line 용역명
$sampleLT1Init = @"
용역표준계약서 (장기계속)
계약번호 : 20240100111-00
<수요기관>
기관명 : 서울특별시
계약건명 : 한강수변 생태축 복원
기본계획 수립 용역(1차)
총용역부기금액 : 380,000,000원
금차계약금액 : 150,000,000원
계약일자 : 2024-03-10
착수일자 : 2024-03-15
금차완수일자 : 2024-12-20
총괄완수일자 : 2026-03-31
"@
$sampleLT1Chg = @"
용역변경계약서 (장기계속)
계약번호 : 20240100111-01
<수요기관>
기관명 : 서울특별시
용역명 : 한강수변 생태축 복원 기본계획 수립 용역(1차)
총용역부기금액 : 390,000,000원
금차계약금액 : 162,000,000원
변경계약일자 : 2024-10-15
착수일자 : 2024-03-15
금차완수일자 : 2025-01-20
총괄완수일자 : 2026-06-30
변경사유 : 협의 지연 기간 연장
"@
$sampleLT2Init = @"
용역표준계약서 (장기계속)
계약번호 : 20250100222-00
<수요기관>
기관명 : 서울특별시
용역명 : 한강수변 생태축 복원 기본계획 수립 용역(2차)
총용역부기금액 : 390,000,000원
금차계약금액 : 155,000,000원
계약일자 : 2025-01-28
착수일자 : 2025-02-03
금차완수일자 : 2025-10-31
총괄완수일자 : 2026-06-30
"@
$sampleLT2Chg = @"
용역변경계약서 (장기계속)
계약번호 : 20250100222-01
<수요기관>
기관명 : 서울특별시
용역명 : 한강수변 생태축 복원 기본계획 수립 용역(2차)(1차변경)
총용역부기금액 : 415,000,000원
금차계약금액 : 175,000,000원
변경계약일자 : 2025-09-18
착수일자 : 2025-02-03
금차완수일자 : 2025-11-30
총괄완수일자 : 2026-06-30
"@

$lt1i = Parse-G2BContractText -Text $sampleLT1Init -FileName "20240310_한강수변 생태축 복원 기본계획 수립 용역(1차).pdf"
$lt1c = Parse-G2BContractText -Text $sampleLT1Chg -FileName "20241015_한강수변 생태축 복원 기본계획 수립 용역(1차)(1차변경).pdf"
$lt2i = Parse-G2BContractText -Text $sampleLT2Init -FileName "20250128_한강수변 생태축 복원 기본계획 수립 용역(2차).pdf"
$lt2c = Parse-G2BContractText -Text $sampleLT2Chg -FileName "20250918_한강수변 생태축 복원 기본계획 수립 용역(2차)(1차변경).pdf"

Assert-True ($lt1i.data["용역명"] -match "기본계획 수립 용역") "Multi-line 용역명 continuation" "got '$($lt1i.data['용역명'])'"
Assert-True ($lt1i.data["장기계속차수"] -eq 1 -and $lt1i.data["장기계속여부"] -eq $true) "LT1 init phase == 1"
Assert-True ($lt1c.data["장기계속차수"] -eq 1 -and $lt1c.data["변경차수"] -eq 1) "LT1 chg phase == 1, rev == 1"
Assert-True ($lt2i.data["장기계속차수"] -eq 2 -and $lt2i.data["변경차수"] -eq 0) "LT2 init phase == 2, rev == 0"
Assert-True ($lt2c.data["장기계속차수"] -eq 2 -and $lt2c.data["변경차수"] -eq 1) "LT2 chg phase == 2, rev == 1"
Assert-True ($lt1i.data["총괄계약금액"] -eq 380000000 -and $lt2c.data["총괄계약금액"] -eq 415000000) "LT total amounts"
Assert-True ($lt1i.data["총괄완료일"] -eq "2026-03-31" -and $lt2c.data["총괄완료일"] -eq "2026-06-30") "LT total end dates"

$k1 = $lt1i.data["정규화_사업명"]
$k2 = $lt1c.data["정규화_사업명"]
$k3 = $lt2i.data["정규화_사업명"]
$k4 = $lt2c.data["정규화_사업명"]
Assert-True (($k1.Length -gt 4) -and ($k1 -eq $k2) -and ($k2 -eq $k3) -and ($k3 -eq $k4)) "All 4 LT versions share same 정규화_사업명" "k1='$k1' k2='$k2' k3='$k3' k4='$k4'"

# 4b. Real-world G2B regression tests: 지평면 2단계 vs 양동면 (shared client & 기관관리번호)
$realJPInit = @"
용역계약서
<수요기관>
기 관 명 한국농어촌공사 경기지역본부 양평.광주.서울지사
<계약상대자>
상 호 주식회사 엔브이 사업자등록번호 608-86-07403
계약유형 : 용역 계약방법 : 일반경쟁
계약번호 : R26TA01940533-00 관리번호 : 기관관리번호 :
계약일자 : 2026/06/11 공동도급방식 : 단독계약
계약건명 : 지평면 2단계 기초생활거점조성사업 지역역량강화용역(1차년도)
계약금액 : 사억칠천칠십만원 ( \ 470,700,000)
총용역부기금액 : 일십삼억사천일백만원 ( \ 1,341,000,000)
현장 : 경기도 양평군 경기도 양평군 지평면 일원
착수일자 : 2026/06/17 금차완수일자 : 2026/11/30 총완수일자 : 2028/11/10
총계약보증금 : 일억삼천사백일십만원 ( \ 134,100,000) 계약보증금율 : 10 %
"@
$realJPChg = @"
용역변경계약서
<수요기관>
기 관 명 한국농어촌공사 경기지역본부 양평.광주.서울지사
<계약상대자>
상 호 주식회사 엔브이 사업자등록번호 608-86-07403
계약유형 : 용역변경 계약방법 : 일반경쟁
계약번호 : R26TA01940533-01 관리번호 : 기관관리번호 :
양평광주서울농지관리-4942
계약일자 : 2026/06/11 변경계약일자 : 2026/12/02 공동도급방식 : 단독계약
계약건명 : 지평면 2단계 기초생활거점조성사업 지역역량강화용역(1차년도)
계약금액 : 사억칠천칠십만 원 ( \ 470,700,000)
총용역부기금액 : 일십삼억사천일백만 원 ( \ 1,341,000,000)
현장 : 경기도 양평군 경기도 양평군 지평면 일원
착수일자 : 2026/06/17 금차완수일자 : 2026/12/24 총완수일자 : 2028/11/10
총계약 보증금 : 일억삼천사백일십만 원 ( \ 134,100,000) 계약보증금율 : 10 %
[ 계약변경 정보 ]
변 경 구 분 내용변경
변 경 사 유 용역계약일반조건 제19조(계약기간의 연장)
변 경 계 약 증 감 액 0원 (수정전: 470,700,000 원 )
[ 기간변경 정보 ]
변 경 전 착 수 일 자 2026/06/17 변 경 후 착 수 일 자 2026/06/17
변 경 전 금 차 완 수 일 자 2026/11/30 변 경 후 금 차 완 수 일 자 2026/12/24
변 경 전 총 완 수 일 자 2028/11/10 변 경 후 총 완 수 일 자 2028/11/10
[ 계약금액 변경 정보 ]
- 금차계약금액 총부기계약금액
변경전계약금액 470,700,000 원 1,341,000,000 원
변경금액 0 원 0 원
변경후계약금액 470,700,000 원 1,341,000,000 원
"@
$realYDInit = @"
용역계약서
<수요기관>
기 관 명 한국농어촌공사 경기지역본부 양평.광주.서울지사
<계약상대자>
상 호 주식회사 엔브이 사업자등록번호 608-86-07403
계약번호 : R26TA01980507-00 관리번호 : 기관관리번호 :
계약일자 : 2026/06/19 공동도급방식 : 단독계약
계약건명 : 양동면 기초생활거점조성사업 지역역량강화용역(1차년도)
계약금액 : 일억칠천육백이십만원 ( \ 176,200,000)
총용역부기금액 : 삼억사백만원 ( \ 304,000,000)
현장 : 경기도 양평군 경기도 양평군 양동면 일원
착수일자 : 2026/06/24 금차완수일자 : 2026/11/30 총완수일자 : 2027/11/10
총계약보증금 : 삼천사십만원 ( \ 30,400,000) 계약보증금율 : 10 %
"@
$realYDChg = @"
용역변경계약서
<수요기관>
기 관 명 한국농어촌공사 경기지역본부 양평.광주.서울지사
<계약상대자>
상 호 주식회사 엔브이 사업자등록번호 608-86-07403
계약번호 : R26TA01980507-01 관리번호 : 기관관리번호 :
양평광주서울농지관리-4942
계약일자 : 2026/06/19 변경계약일자 : 2026/12/02 공동도급방식 : 단독계약
계약건명 : 양동면 기초생활거점조성사업 지역역량강화용역(1차년도)
계약금액 : 일억칠천육백이십만 원 ( \ 176,200,000)
총용역부기금액 : 삼억사백만 원 ( \ 304,000,000)
현장 : 경기도 양평군 경기도 양평군 양동면 일원
착수일자 : 2026/06/24 금차완수일자 : 2026/12/24 총완수일자 : 2027/11/10
[ 계약변경 정보 ]
변 경 구 분 내용변경
변 경 사 유 용역계약일반조건 제19조(계약기간의 연장)
[ 기간변경 정보 ]
변 경 전 착 수 일 자 2026/06/24 변 경 후 착 수 일 자 2026/06/24
변 경 전 금 차 완 수 일 자 2026/11/30 변 경 후 금 차 완 수 일 자 2026/12/24
변 경 전 총 완 수 일 자 2027/11/10 변 경 후 총 완 수 일 자 2027/11/10
[ 계약금액 변경 정보 ]
- 금차계약금액 총부기계약금액
변경전계약금액 176,200,000 원 304,000,000 원
변경금액 0 원 0 원
변경후계약금액 176,200,000 원 304,000,000 원
"@

$rJP0 = Parse-G2BContractText -Text $realJPInit -FileName "20260611_지평면 2단계 기초생활거점조성사업 지역역량강화용역(1차년도).pdf"
$rJP1 = Parse-G2BContractText -Text $realJPChg -FileName "20261202_지평면 2단계 기초생활거점조성사업 지역역량강화용역(1차년도).pdf"
$rYD0 = Parse-G2BContractText -Text $realYDInit -FileName "20260619_양동면 기초생활거점조성사업 지역역량강화용역(1차년도).pdf"
$rYD1 = Parse-G2BContractText -Text $realYDChg -FileName "20261202_양동면 기초생활거점조성사업 지역역량강화용역(1차년도).pdf"

Assert-True ($rJP0.data["계약번호_기본"] -eq "R26TA01940533" -and $rJP1.data["계약번호_기본"] -eq "R26TA01940533") "Real JP base contract no R26TA01940533 (not 기관관리번호)" "got '$($rJP0.data['계약번호_기본'])' / '$($rJP1.data['계약번호_기본'])'"
Assert-True ($rYD0.data["계약번호_기본"] -eq "R26TA01980507" -and $rYD1.data["계약번호_기본"] -eq "R26TA01980507") "Real YD base contract no R26TA01980507 (not 기관관리번호)" "got '$($rYD0.data['계약번호_기본'])' / '$($rYD1.data['계약번호_기본'])'"
Assert-True ($rJP1.data["현장"] -match "지평면" -and $rYD1.data["현장"] -match "양동면") "Real JP & YD 현장 extracted distinctly" "JP='$($rJP1.data['현장'])' YD='$($rYD1.data['현장'])'"
Assert-True ($rJP1.data["변경전_완료일"] -eq "2026-11-30" -and $rJP1.data["완료일"] -eq "2026-12-24") "Real JP change dates extracted" "got '$($rJP1.data['변경전_완료일'])' -> '$($rJP1.data['완료일'])'"
Assert-True ($rJP1.data["변경전_금차계약금액"] -eq 470700000 -and $rJP1.data["변경전_총괄계약금액"] -eq 1341000000) "Real JP Page 2 변경전계약금액 extracted" "cur='$($rJP1.data['변경전_금차계약금액'])' tot='$($rJP1.data['변경전_총괄계약금액'])'"
Assert-True ($rYD1.data["변경전_금차계약금액"] -eq 176200000 -and $rYD1.data["변경전_총괄계약금액"] -eq 304000000) "Real YD Page 2 변경전계약금액 extracted" "cur='$($rYD1.data['변경전_금차계약금액'])' tot='$($rYD1.data['변경전_총괄계약금액'])'"
Assert-True ($rJP1.data["계약보증금"] -eq 134100000) "Real JP 총계약 보증금 (with space) extracted" "got '$($rJP1.data['계약보증금'])'"
Assert-True ($rJP1.data["변경사유"] -match "제19조") "Real JP 변경사유 extracted" "got '$($rJP1.data['변경사유'])'"
Assert-True ($rJP0.data["정규화_사업명"] -ne $rYD0.data["정규화_사업명"]) "Real JP and YD have distinct 정규화_사업명" "JP='$($rJP0.data['정규화_사업명'])' YD='$($rYD0.data['정규화_사업명'])'"

# 4c. Consortium (공동도급 협정) parsing test
$sampleConsortium = @"
용역표준계약서
계약번호 : R26TA02000111-00
공동도급방식 : 공동이행방식
계약건명 : 테스트 공동도급 기본계획 수립 용역
계약금액 : 200,000,000원
계약일자 : 2026-05-01
[ 계약업체 정보 ]
대표
상 호 주식회사 엔브이 사업자등록번호 608-86-07403
지 분 율 60 %
구성원
상 호 주식회사 지오플랜 사업자등록번호 123-45-67890
지 분 율 40 %
위 용역계약을 체결함에 있어
"@
$pCons = Parse-G2BContractText -Text $sampleConsortium -FileName "20260501_테스트 공동도급 기본계획 수립 용역.pdf"
Assert-True ($pCons.data["공동도급방식"] -eq "공동이행방식") "Consortium 공동도급방식" "got '$($pCons.data['공동도급방식'])'"
Assert-True ($pCons.data["공동도급여부"] -eq $true) "Consortium 공동도급여부 == true"
Assert-True (@($pCons.data["공동수급체"]).Count -eq 2) "Consortium has 2 members" "count=$(@($pCons.data['공동수급체']).Count)"
Assert-True ($pCons.data["공동수급체"][0].role -eq "대표사" -and $pCons.data["공동수급체"][0].name -eq "주식회사 엔브이" -and $pCons.data["공동수급체"][0].share -eq 60) "Consortium member 1 (대표사 60%)"
Assert-True ($pCons.data["공동수급체"][1].role -eq "도급사" -and $pCons.data["공동수급체"][1].name -eq "주식회사 지오플랜" -and $pCons.data["공동수급체"][1].share -eq 40) "Consortium member 2 (도급사 40%)"
Assert-True ($pCons.data["계약상대자"] -eq "주식회사 엔브이") "Consortium 계약상대자 strips 사업자등록번호" "got '$($pCons.data['계약상대자'])'"
$cleanedSpaced = Clean-CompanyName -Raw "(주)알이디 사 업 자 등 록 번 호 : 123-45-67890 대표자 홍길동"
Assert-True ($cleanedSpaced -eq "(주)알이디") "Clean-CompanyName strips spaced 사업자등록번호 label" "got '$cleanedSpaced'"
$cleanedParen = Clean-CompanyName -Raw "주식회사 엔브이 (608-86-07403)"
Assert-True ($cleanedParen -eq "주식회사 엔브이") "Clean-CompanyName strips parenthesized bizNo" "got '$cleanedParen'"

# 5. Synthetic minimal valid PDF native extraction test
$pdfContentStream = "BT /F1 12 Tf 72 720 Td (Contract No: 20250501234-00) Tj 0 -18 Td (Amount: 55,000,000) Tj 0 -18 Td (Date: 2025-05-01) Tj ET"
$streamBytes = [System.Text.Encoding]::ASCII.GetBytes($pdfContentStream)
$msZ = New-Object System.IO.MemoryStream
# Write zlib header (0x78, 0x9C) + deflate bytes (no adler needed for DeflateStream)
$msZ.WriteByte(0x78)
$msZ.WriteByte(0x9C)
$dsZ = New-Object System.IO.Compression.DeflateStream($msZ, [System.IO.Compression.CompressionMode]::Compress, $true)
$dsZ.Write($streamBytes, 0, $streamBytes.Length)
$dsZ.Dispose()
$flateBytes = $msZ.ToArray()
$msZ.Dispose()

$iso = [System.Text.Encoding]::GetEncoding(28591)
$flateIso = $iso.GetString($flateBytes)
$fakePdfStr = "%PDF-1.4`n" +
    "1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj`n" +
    "2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj`n" +
    "3 0 obj << /Type /Page /Parent 2 0 R /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >> endobj`n" +
    "4 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj`n" +
    "5 0 obj << /Filter /FlateDecode /Length $($flateBytes.Length) >> stream`n$flateIso`nendstream endobj`n%%EOF"
$fakePdfBytes = $iso.GetBytes($fakePdfStr)

$nativeRes = Get-PdfNativeText -PdfBytes $fakePdfBytes -MaxPages 2
Assert-True ($nativeRes.method -eq "native") "Native PDF method == native"
Assert-True ($nativeRes.text -match "20250501234-00" -and $nativeRes.text -match "55,000,000") "Native PDF extracted FlateDecode text" "got '$($nativeRes.text)'"

# 6. Live HTTP Server end-to-end test
$testPort = 8779
$proc = $null
try {
    $proc = Start-Process -FilePath "powershell" -ArgumentList @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File", "`"$ServerPath`"", "-Port", "$testPort") -PassThru -WindowStyle Hidden
    $baseUrl = "http://127.0.0.1:$testPort"
    $health = $null
    for ($i = 0; $i -lt 30; $i++) {
        Start-Sleep -Milliseconds 200
        try {
            $health = Invoke-RestMethod -Uri "$baseUrl/api/health" -Method GET -TimeoutSec 2
            if ($health.ok -eq $true) { break }
        }
        catch {}
    }
    Assert-True ($null -ne $health -and $health.ok -eq $true) "HTTP GET /api/health returns ok:true"

    $htmlResp = Invoke-WebRequest -Uri "$baseUrl/" -Method GET -UseBasicParsing -TimeoutSec 5
    $htmlText = [System.Text.Encoding]::UTF8.GetString($htmlResp.RawContentStream.ToArray())
    Assert-True ($htmlResp.StatusCode -eq 200 -and $htmlText -match "나라장터 변경계약 흐름 정리기") "HTTP GET / serves Korean dashboard HTML"

    # POST /api/parse-text
    $payloadObj = @{
        fileName = "20250701_테스트용역_1차변경.pdf"
        text     = $sampleSingleChange
    }
    $payloadBytes = [System.Text.Encoding]::UTF8.GetBytes(($payloadObj | ConvertTo-Json))
    $ptResp = Invoke-RestMethod -Uri "$baseUrl/api/parse-text" -Method POST -Body $payloadBytes -ContentType "application/json; charset=utf-8" -TimeoutSec 5
    Assert-True ($ptResp.ok -eq $true -and $ptResp.data.'금차계약금액' -eq 118500000 -and $ptResp.data.'변경전_금차계약금액' -eq 100000000) "HTTP POST /api/parse-text UTF-8 round-trip"

    # POST /api/parse-pdf rejects invalid payload with 400
    $badStatus = 0
    try {
        $null = Invoke-WebRequest -Uri "$baseUrl/api/parse-pdf" -Method POST -Body ([System.Text.Encoding]::ASCII.GetBytes("NOTAPDF")) -ContentType "application/pdf" -UseBasicParsing -TimeoutSec 5
    }
    catch {
        if ($_.Exception.Response) {
            $badStatus = [int]$_.Exception.Response.StatusCode
        }
    }
    Assert-True ($badStatus -eq 400) "HTTP POST /api/parse-pdf rejects non-PDF with 400" "got '$badStatus'"

    # POST /api/parse-pdf accepts valid synthetic PDF with 200
    $encFn = [System.Uri]::EscapeDataString("20250501_테스트PDF.pdf")
    $pdfResp = Invoke-RestMethod -Uri "$baseUrl/api/parse-pdf" -Method POST -Body $fakePdfBytes -ContentType "application/pdf" -Headers @{ "X-File-Name" = $encFn } -TimeoutSec 10
    Assert-True ($pdfResp.ok -eq $true -and $pdfResp.method -eq "native" -and $pdfResp.rawText -match "20250501234-00") "HTTP POST /api/parse-pdf parses synthetic PDF"

    # POST /api/shutdown
    $sdResp = Invoke-RestMethod -Uri "$baseUrl/api/shutdown" -Method POST -TimeoutSec 3
    Assert-True ($sdResp.ok -eq $true) "HTTP POST /api/shutdown returns ok:true"
    $null = $proc.WaitForExit(3000)
    Assert-True ($proc.HasExited) "Server exited cleanly after shutdown"
}
catch {
    Assert-True $false "Live HTTP Server test exception" $_.Exception.Message
}
finally {
    if ($null -ne $proc -and (-not $proc.HasExited)) {
        try { $proc.Kill() } catch {}
    }
}

Write-Output ""
Write-Output "SUMMARY: $passed PASSED, $failed FAILED"
if ($failed -gt 0) { exit 1 }
exit 0
