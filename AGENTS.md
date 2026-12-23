# AGENTS.md — 열린변환 (OpenConvert) 프로젝트 기준서

이 문서는 `D:\열린변환` 워크스페이스에서 작업하는 AI 에이전트와 운영자가 **열린변환(OpenConvert)**의 목적, 핵심 속도·저용량 최적화 구조, v1.0 기능 범위, C# 5 단일 `.exe` 빌드 규격, 보안·검증 기준을 첫 턴에 즉시 파악할 수 있도록 정리한 기준서입니다.

---

## 1. 프로젝트 개요 및 배포 규격

- **서비스명**: 열린변환 (`OpenConvert`) — Word(`.docx` · `.doc` · `.rtf`) → 저용량 PDF 고속 일괄 변환기
- **브랜드 / 소속**: 열린사람 랩 (`https://openpersonlab.com`)
- **배포 대상**: `openpersonlab.com` (**유형 A — Windows PC 단일 무설치 `.exe`**). 전체 배포·허브 등록 절차는 `D:\openperson\OPENPERSONLAB_PUBLISHING_GUIDE.md`를 기준서로 따릅니다.
- **최종 산출물**: `dist\OpenConvert-v1.0.exe` (영문 ASCII 파일명, 목표 크기 200~400 KB) + `dist\SHA256.txt` → 공개 GitHub 저장소(`niky4759/open-convert` 예정) **GitHub Releases (`v1.0`)** 업로드.
- **기술 스택**: `C# (.NET Framework 4.8 · WinForms + Late-bound Word COM + System.IO.Compression + GDI+)` — Windows 10/11 기본 내장 `C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe`로 단일 `.exe` 빌드(외부 NuGet·Python·Office Interop DLL 의존성 0개).
  - **문법 주의 (필수)**: Windows 기본 내장 `csc.exe`는 **C# 5 문법까지만 지원**합니다. `$"..."`, `?.`, `nameof()`, 식 본문(`=>`), `out var`, 패턴 매칭 등 C# 6+ 문법을 절대 사용하지 마십시오.
  - 참조 어셈블리: `System.dll`, `System.Core.dll`, `System.Drawing.dll`, `System.Windows.Forms.dll`, `System.IO.Compression.dll`, `System.IO.Compression.FileSystem.dll`, `System.Xml.dll`, `Microsoft.CSharp.dll`.

---

## 2. 왜 빠르고 가벼운가? (핵심 최적화 아키텍처)

이 도구의 최우선 사용 시나리오는 **(1) 수백 페이지에 달하는 텍스트·표 중심 대용량 Word 보고서**와 **(2) 파일 여러 개(수십 건)의 일괄 변환**입니다. 사진이 많은 일반 보고서까지 함께 대응합니다.

### 핵심 속도 · 저용량 4대 메커니즘
1. **Word 프로세스 1회 실행 · 재사용 (배치 가속)**:
   - 파일마다 Word를 껐다 켜지 않고, 변환 작업 시작 시 백그라운드 `Word.Application` 인스턴스를 **딱 1번만 생성**해 대기열 전체를 연속 처리합니다.
   - `Visible = false`, `ScreenUpdating = false`, `DisplayAlerts = 0` (`wdAlertsNone`)로 UI 렌더링 오버헤드를 제거합니다.
   - 문서별 맞춤법·문법 실시간 검사 부하를 막기 위해 열린 문서에 `ShowSpellingErrors = false`, `ShowGrammaticalErrors = false`, `SpellingChecked = true`, `GrammarChecked = true`를 설정합니다. (**주의**: 사용자의 전역 `wordApp.Options` 레지스트리 설정은 영구 변경하지 마십시오.)
2. **텍스트·표 대용량 문서 PDF 경량화 핵심 옵션 (`ExportAsFixedFormat`)**:
   - 수백 페이지 텍스트·표 문서는 기본 Word PDF 저장 시 **접근성 구조 태그(`DocStructureTags = true`)**가 모든 표 셀·문단마다 거대한 구조 트리를 생성해 변환 시간과 용량을 크게 늘립니다.
   - `초저용량` 및 `표준` 프리셋에서는 아래 조합을 적용해 **텍스트 선명도·서식 100% 유지 + 속도·용량 대폭 절감**을 동시에 달성합니다:
     - `ExportFormat = 17` (`wdExportFormatPDF`)
     - `OpenAfterExport = false`
     - `OptimizeFor = 1` (`wdExportOptimizeForOnScreen`) *(고화질 프리셋만 `0` Print)*
     - `Item = 0` (`wdExportDocumentContent` — 변경 내용 추적·메모 제외)
     - `IncludeDocProps = false` (문서 속성 메타데이터 제외)
     - `KeepIRM = false`
     - `CreateBookmarks = 0` (`wdExportCreateNoBookmarks`, 사용자가 `제목 책갈피 포함` 체크 시에만 `1` Heading)
     - **`DocStructureTags = false`** *(고화질 프리셋만 `true`)*
     - **`BitmapMissingFonts = false`** (글꼴 부재 시 비트맵 래스터화 폭증 방지)
     - **`UseISO19005_1 = false`** (PDF/A 강제 전체 글꼴 임베딩·압축 제한 해제)
3. **로컬 임시 복사(`%TEMP%`) 스테이징**:
   - 원본 파일을 절대 직접 열지 않고, 각 파일을 `%TEMP%\OpenConvert_<guid>\`로 복사한 뒤 변환합니다.
   - **효과**: (a) 네트워크 드라이브(NAS·공유폴더) 위 대용량 파일의 SMB 지연 제거, (b) 원본 파일이 이미 Word에 열려 있어도 충돌 없이 읽기 가능, (c) 변환 중 취소·오류가 나도 원본 및 대상 폴더에 깨진 PDF를 남기지 않음(로컬에서 PDF 완성 후 최종 경로로 이동).
   - 작업 완료·취소·예외 발생 시 `finally`에서 임시 폴더를 즉시 삭제합니다.
4. **`.docx` 내 대형 래스터 이미지 선택적 전처리 (사진 포함 문서 대응)**:
   - 입력이 `.docx`이고 프리셋이 `초저용량` 또는 `표준`인 경우, `%TEMP%` 복사본 ZIP의 `word/media/*`를 검사합니다.
   - 대형 래스터 이미지(`.jpg`, `.jpeg`, `.png`, `.bmp`, `.tif`, `.tiff`)가 없으면 즉시 통과(< 5ms, 텍스트 전용 문서 속도 손실 0).
   - 기준 해상도/용량 초과 이미지가 있으면 `초저용량(긴 변 1200px · JPEG 65)` / `표준(긴 변 1600px · JPEG 78)`로 축소합니다.
   - **벡터 도면(`.emf`, `.wmf`, `.svg`)과 투명도 포함 PNG는 절대 손상시키지 않습니다.** (확장자 변경 없이 동일 형식 재인코딩을 기본으로 하여 `.rels`·`[Content_Types].xml` 깨짐 위험을 원천 차단합니다.)
   - 구형 `.doc` 및 `.rtf`는 이미지 전처리를 건너뛰고 Word COM 경량 내보내기로 바로 변환합니다.

---

## 3. v1.0 필수 기능 범위 (단일 화면 · 군더더기 제거)

> **v1.0에서 일부러 제외할 기능**: PDF 합치기·분할·회전·워터마크·암호화, Excel/PPT 변환, 외부 웹/클라우드 전송, 트레이 상주/자동 실행. 딱 **"Word → 저용량 PDF 고속 일괄 변환"** 하나만 완벽하게 합니다.

### 화면 구성 (PC 청진기 · 열린캡처 패밀리 룩)
- **상단 브랜드 바**: 3px 좌우 50:50 분할 바(`#0077B6` / `#29B6F6`) + 헤더(`[심볼] 열린변환` + `v1.0` 배지 + 우측 MS Word 연동 상태 배지).
- **1) 파일 입력 영역 (드래그 앤 드롭 지원)**:
  - 파일 여러 개 또는 폴더를 창 어디에나 드래그 앤 드롭 가능.
  - 버튼: `[파일 추가]` · `[폴더 추가]` *(하위 폴더 포함 여부 확인 또는 기본 포함)* · `[선택 제거]` · `[목록 비우기]`.
  - 지원 확장자: `.docx`, `.doc`, `.rtf`. Word 임시 잠금 파일(`~$*`)과 중복 경로는 자동 제외.
- **2) 변환 옵션 바 (한 줄 간결 구성)**:
  - **화질 프리셋 (3단 라디오 또는 콤보)**:
    - `초저용량` — 텍스트·메일 발송 권장 (`OnScreen`, 구조 태그 끔, 대형 이미지 1200px)
    - `표준 (권장)` — 기본 선택 (`OnScreen`, 구조 태그 끔, 대형 이미지 1600px)
    - `고화질 (인쇄용)` — 인쇄·보관용 (`Print`, 구조 태그 켬, 이미지 원본 유지)
  - **부가 체크박스 (2개만)**:
    - `제목 책갈피 포함` (기본 해제 — 대용량 텍스트 속도·용량 우선)
    - `기존 PDF 덮어쓰기` (기본 해제 — 해제 시 `파일명_1.pdf`, `파일명_2.pdf`로 안전 저장)
  - **저장 위치**: `원본과 같은 폴더` (기본) / `지정 폴더` (`[폴더 선택]`).
- **3) 대기열 표 (`ListView`, 더블 버퍼링 적용)**:
  - 컬럼: `파일명` · `원본 크기` · `상태` (`대기 / 변환 중 / 완료 / 실패 / 중지됨`) · `PDF 크기` · `절감률` · `소요 시간` · `비고(오류 사유)`.
  - 완료된 항목 더블클릭 시 해당 PDF 위치 탐색기 열기(`/select,경로`).
- **4) 하단 실행 바**:
  - 전체 진행률 바 + 건수 표시(`3 / 15 완료`), 누적 요약(`원본 합계 → PDF 합계 · 절감률 · 총 소요 시간`).
  - 버튼: `[변환 시작]` (진행 중에는 `[중지]`로 전환) · `[결과 폴더 열기]`.

---

## 4. 절대 준수할 안정성 · 보안 · 프라이버시 규칙

1. **좀비 `WINWORD.EXE` 원천 방지 + 기존 열린 Word 보호**:
   - **절대 `Process.GetProcessesByName("WINWORD").Kill()` 같은 강제 종료를 쓰지 마십시오.** 사용자가 작업 중인 다른 Word 문서가 날아갑니다.
   - 변환은 전용 **STA 백그라운드 스레드**(`ApartmentState.STA`)에서 실행하고, 단일 `Word.Application` 인스턴스를 생성해 사용합니다.
   - 매 파일마다 `doc.Close(false)` → `Marshal.FinalReleaseComObject(doc)`를 `try/finally`로 보장하고, 배치 종료·취소·창 닫기 시 `wordApp.Quit(false)` → `Marshal.FinalReleaseComObject(wordApp)` → `GC.Collect(); GC.WaitForPendingFinalizers();`를 반드시 호출합니다.
2. **매크로·대화상자 차단 (보안 & 무중단 배치)**:
   - `wordApp.AutomationSecurity = 3` (`msoAutomationSecurityForceDisable`)로 악성 매크로 자동 실행을 차단합니다.
   - `Documents.Open` 호출 시 `ReadOnly = true`, `ConfirmConversions = false`, `AddToRecentFiles = false`, `NoEncodingDialog = true`, `OpenAndRepair = false`, `PasswordDocument = ""`로 설정해 암호 걸린 문서·손상 문서에서 Word 팝업이 멈추지 않고 예외로 즉시 잡혀 다음 파일로 넘어가게 합니다.
3. **100% 오프라인 · 무설치**:
   - 네트워크 호출, 광고, 텔레메트리, 자동 업데이트 팝업 절대 금지.
   - 환경설정(최근 프리셋·저장 폴더)만 선택적으로 `%AppData%\OpenConvert\settings.ini`에 저장.
4. **회사 업무 · 개인정보 완전 분리**:
   - 코드·주석·기본 경로·테스트·미리보기 스크린샷에 특정 회사명·현장명·사내 프로그램명·실제 업무 문서명·개인 경로를 절대 포함하지 마십시오.
   - 미리보기 스크린샷은 **100% 가상 샘플 파일**(예: `월간_업무보고서_2026.docx`, `기술검토서_초안.docx`, `회의록_모음.rtf`)로만 촬영하십시오.
5. **브랜드 & UI 규칙**:
   - 컬러 토큰: `#FFFFFF`, `#F4F7FA`, `#EAF1F8`, `#0B1E38`, `#4A5D75`, `#DCE5EF`, `#0077B6`, `#29B6F6` + 상단 3px 분할 바.
   - DPI: `Program.cs` 진입 시 `PerMonitorV2` 활성화 + `app.manifest` 포함 (`D:\열린캡쳐\app.manifest` 참고).
   - UI 문구: 버튼·라벨은 짧은 명사형, 안내·경고·오류는 격식체(`~합니다 / ~하십시오`), AI식 과장 수식어 금지.
   - Git 커밋 이메일은 반드시 `317474252+niky4759@users.noreply.github.com`을 사용합니다.

---

## 5. 권장 폴더 구조

```text
D:\열린변환\
├── AGENTS.md                   # 본 기준서
├── build.ps1                   # csc.exe로 dist\OpenConvert-v1.0.exe 단일 빌드 + 멀티 아이콘 + SHA256.txt 생성
├── app.manifest                # Per-Monitor DPI Awareness v2 매니페스트
├── assets\
│   └── openperson-symbol.png   # 열린사람 랩 브랜드 심볼 (복사 완료)
├── src\
│   ├── Program.cs              # 단일 인스턴스(또는 일반 실행), DPI v2 초기화, 전역 예외 처리, AppVersion
│   ├── Models.cs               # ConversionPreset, ConversionOptions, QueueItem, ConversionResult
│   ├── DocxImageOptimizer.cs   # .docx ZIP 내 대형 래스터 이미지 선택적 축소 (벡터·투명 PNG 보호, 텍스트 전용 즉시 통과)
│   ├── WordPdfConverter.cs     # STA 스레드 · 단일 Word COM 재사용 · 경량 ExportAsFixedFormat · %TEMP% 스테이징 · 안전한 COM 해제
│   ├── Settings.cs             # %AppData%\OpenConvert\settings.ini 로드/저장, 내장 심볼 로더
│   └── MainForm.cs             # 드래그 앤 드롭 · 프리셋 · 진행률 · ListView 대기열 · 취소 · 결과 폴더 열기
├── tests\
│   └── SmokeCheck.ps1          # 빌드 검증 + 가상 대용량 텍스트 .docx/.rtf 생성 → 실제 변환 → PDF 헤더(%PDF-)/크기/임시폴더 정리/Word 미잔류 검증
├── dist\
│   ├── OpenConvert-v1.0.exe    # 최종 단일 실행 파일
│   └── SHA256.txt              # 무결성 해시
├── README.md                   # 공개 배포용 안내 (기능·MS Word 필요 안내·오프라인 안전성·SmartScreen 안내)
├── LICENSE                     # MIT
└── .gitignore                  # dist/*.ico, temp 파일 등 제외
```

---

## 6. 빌드 및 필수 검증 명령

```powershell
# 1) 단일 .exe + SHA256.txt 빌드
powershell -ExecutionPolicy Bypass -File .\build.ps1

# 2) 빌드 + 실제 가상 문서 변환·경량화·임시폴더 정리 자가 검증
powershell -ExecutionPolicy Bypass -File .\tests\SmokeCheck.ps1

# 3) 실행 확인
Start-Process .\dist\OpenConvert-v1.0.exe
```

`tests\SmokeCheck.ps1`은 최소 아래 6가지를 자동 검증해야 합니다:
1. **빌드 & 산출물 확인**: `dist\OpenConvert-v1.0.exe` 생성 성공, 파일 크기 확인, `dist\SHA256.txt` 해시 일치.
2. **필터·중복·잠금파일 방어**: `~$temp.docx` 제외, 비지원 확장자(`.txt`) 제외, 덮어쓰기 해제 시 `_1.pdf` 충돌 회피 파일명 생성 검증.
3. **이미지 전처리 단위 검증**: 순수 텍스트 `.docx` 즉시 통과, 대형 사진 `.docx` 이미지 용량 감소 + ZIP 무결성 유지 + `.emf` 벡터 파일 무변조 검증.
4. **실제 Word COM 변환 E2E 검증** *(PC에 MS Word 설치 시)*:
   - 가상 **대용량 텍스트·표 `.docx`(예: 100페이지+ 반복 텍스트·표)**와 `.rtf` 샘플을 임시 폴더에 생성.
   - `고화질` vs `초저용량/표준`으로 각각 변환해 `%PDF-` 시그니처 유효성, 실제 용량 절감 및 소요 시간 측정 결과를 출력.
   - 변환 전후 `WINWORD` 프로세스 수 변화가 0(좀비 프로세스 미잔류)이고 `%TEMP%\OpenConvert_*` 임시 폴더가 0개인지 확인.
5. **보안·프라이버시 스캔**: 소스 코드 내 네트워크 API(`HttpClient`, `WebClient`, `WebRequest`), `Process.Kill`, 금지 문자열(회사·개인 경로) 0건 확인.
6. **C# 5 문법 준수**: 경고 0 / 오류 0 컴파일 확인.
