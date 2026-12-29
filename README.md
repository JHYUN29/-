# 나라장터 변경계약 흐름 정리기

나라장터에서 출력한 전자계약서 PDF(최초계약·변경계약·장기계속 차수계약)를 **순서 상관없이 한꺼번에** 올려도, 사업(용역)별로 자동 묶고 **차수(1차·2차…) → 변경 이력(최초→변경1→변경2)** 순서로 금액·기간 변화와 변경사유를 정리해 주는 로컬 웹 앱입니다.

> Python, Node.js 등 별도 설치 없이 **Windows 기본 PowerShell 5.1 + .NET**만으로 오프라인 동작합니다.

## 실행 방법

1. 폴더 안의 **[변경계약_흐름정리기.bat](file:///c:/Users/dhchl/OneDrive/바탕%20화면/antigravity/변경계약%20흐름/변경계약_흐름정리기.bat)** 파일을 더블클릭합니다.
2. 검은 콘솔 창이 열리고 잠시 후 기본 브라우저가 자동으로 열립니다. (`http://127.0.0.1:8770/`)
3. 전자계약서 PDF 여러 개를 화면에 끌어다 놓거나 **+ PDF 파일 추가** / **폴더째 불러오기** 버튼을 눌러 분석합니다.
4. 바로 기능을 체험해 보고 싶다면 우측 상단 **샘플 체험** 버튼을 눌러보세요.

## 주요 기능

- **텍스트·스캔본 자동 인식**: 텍스트가 포함된 전자계약서 PDF는 즉시 추출하고, 이미지(스캔본) PDF는 Windows 내장 한국어 OCR로 자동 전환해 읽습니다.
- **파일명 + 본문 결합 인식**: 계약일과 용역명이 담긴 파일명(예: `20250620_OO용역(2차)(1차변경).pdf`)과 PDF 본문의 `계약번호`, `발주처`, `용역명`, `총괄/금차 계약금액`, `착수일/완료일/총괄완료일`, `변경전/변경후` 값, `변경사유`를 함께 추출합니다.
- **자동 사업 그룹화 & 장기계속 차수 분리**:
  - 1순위: 기본 계약번호(`-00`, `-01` 제거) 일치
  - 2순위: 정규화 사업명 일치 및 유사도 매칭
  - 사업 내부에서 `1차`, `2차` 등 장기계속 차수를 구분하고, 각 차수 안에서 `최초 → 1차 변경 → 2차 변경` 흐름을 정렬합니다.
- **3가지 보기 모드**:
  - **흐름 타임라인**: 변경 전 → 변경 후 비교표와 증감 배지(금액 증감, 기간 연장/단축), 변경사유 표시
  - **한눈에 비교표**: 차수·변경단계별 금액/기간/직전대비 증감을 매트릭스로 비교 (변경된 셀 색상 강조)
  - **파일·분류 관리**: 잘못 묶이거나 분리된 PDF를 수동으로 분리·이동·병합
- **수동 수정 / 원문 확인 / 내보내기**:
  - 인식 오류가 있는 항목은 카드의 **수정** 버튼으로 고치면 즉시 그룹과 증감이 재계산됩니다.
  - **원문 보기**로 추출된 PDF 텍스트와 파일명 힌트를 확인할 수 있습니다.
  - **CSV(엑셀) 내보내기**, **JSON 저장/불러오기**, **인쇄 / PDF 저장** 지원 및 브라우저 `localStorage` 자동 저장

## 폴더 구성

- `변경계약_흐름정리기.bat` — 더블클릭 실행 파일 (로컬 Windows 앱)
- `app/server.ps1` — 로컬 HTTP 서버 (PowerShell 5.1 `TcpListener`)
- `app/index.html` — 로컬용 웹 대시보드 UI
- `web/index.html` — **URL 공유용 순수 브라우저 웹 버전** (서버 불필요, PDF가 외부로 전송되지 않음)
- `scripts/parse_contract_pdf.ps1` — PDF 텍스트/OCR 추출 및 나라장터 계약서 파서
- `scripts/test_parser.ps1` — 파서·서버 자동 검증 스크립트
- `supabase/setup.sql` — 팀 클라우드 공유(Supabase) 초기 DB 및 비밀번호 검증 RPC 설정 SQL

## URL로 다른 사람과 공유하기 (웹 버전)

`web/index.html`은 서버 없이 **브라우저 안에서 PDF를 직접 읽어** 분석하는 단일 파일입니다.
상대방은 아무것도 설치하지 않고 링크(URL)만 열어 PDF를 올려 사용할 수 있으며, **PDF 파일은 외부 서버로 절대 업로드되지 않습니다.**

### 무료 HTTPS 링크 만드는 가장 빠른 방법 (10초)
1. **Netlify Drop**: https://app.netlify.com/drop 접속 → `web` 폴더를 그대로 끌어다 놓기 → 생성된 URL 공유
2. **Cloudflare Pages**: 대시보드 → Workers & Pages → Create → Upload assets → `web` 폴더 업로드 → 생성된 URL 공유
3. **GitHub Pages**: GitHub 저장소에 `index.html`(`web/index.html` 내용) 업로드 → Settings → Pages → 배포 URL 공유

> 참고: 웹 버전은 PDF.js(텍스트 추출) 및 Tesseract.js(스캔본 OCR, 필요 시 자동 로드)를 CDN에서 불러오므로 인터넷 연결이 필요합니다. 오프라인 환경이나 빠른 Windows 내장 OCR이 필요할 때는 기존 `변경계약_흐름정리기.bat` 로컬 버전을 사용하세요.

## 팀원들과 실시간 데이터 공유 (Supabase 클라우드 연동)

JSON 파일을 따로 주고받지 않고 **URL 하나로 팀원 모두가 같은 계약 데이터를 비밀번호 없이 즉시 조회·추가·수정**할 수 있습니다. (원하면 나중에 DB에서 비밀번호 보호를 켤 수 있습니다.)

1. **Supabase 무료 프로젝트 생성**: https://supabase.com 접속 → 회원가입 → `New Project` 생성
2. **DB 초기 설정 실행**: 좌측 **SQL Editor** → `New query` → [`supabase/setup.sql`](file:///c:/Users/dhchl/OneDrive/바탕%20화면/antigravity/변경계약%20흐름/supabase/setup.sql) 내용을 그대로 붙여넣기 → **Run** 클릭
3. **연결 정보 입력 후 배포**:
   - Supabase **Project Settings → API Keys**에서 `Project URL`과 `Publishable key` (`sb_publishable_...`) 또는 Legacy `anon public` 키(`eyJhbGci...`)를 복사
   - `web/index.html` 상단의 `DEFAULT_CLOUD_CONFIG`에 두 값을 붙여넣기
   - 갱신된 `index.html`을 GitHub Pages / Netlify Drop / Cloudflare Pages에 업로드
4. **팀원 사용 방법**: URL 접속 즉시 기존 데이터 자동 로드 및 이후 PDF 업로드·선금/기성·공동도급 수정 사항 자동 저장 (동시 수정 충돌 시 자동 병합 지원)

## 종료 방법

- 실행 중 열린 콘솔 창을 닫거나 `Ctrl + C`를 누르면 서버가 종료됩니다.
