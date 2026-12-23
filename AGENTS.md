# AGENTS.md — 열린변환 (OpenConvert) 프로젝트 기준서

이 문서는 `D:\열린변환` 워크스페이스에서 작업하는 AI 에이전트와 운영자가 **열린변환(OpenConvert) v2.0**의 목적, 6개 탭 통합 구조, 하이브리드 초고속·오피스·PDFium 아키텍처, C# 5 단일 `.exe` 빌드 규격, 라이선스·보안·검증 기준을 첫 턴에 즉시 파악할 수 있도록 정리한 기준서입니다.

---

## 1. 프로젝트 개요 및 배포 규격

- **서비스명**: 열린변환 (`OpenConvert`) — 서버 전송 없는 100% 오프라인 문서·이미지·PDF 통합 변환기
- **브랜드 / 소속**: 열린사람 랩 (`https://openpersonlab.com`)
- **배포 대상**: `openpersonlab.com` (**유형 A — Windows PC 단일 무설치 `.exe`**). 전체 배포·허브 등록 절차는 `D:\openperson\OPENPERSONLAB_PUBLISHING_GUIDE.md`를 기준서로 따릅니다.
- **최종 산출물**: `dist\OpenConvert-v2.0.exe` (x64 단일 무설치 실행 파일, 내장 `pdfium.dll.gz` 포함) + `dist\SHA256.txt`.
- **기술 스택**: `C# (.NET Framework 4.8 · WinForms + 자체 스트리밍 PDF 1.4 엔진 + Type.InvokeMember Office COM + 순수 C# GDI+ 이미지 PDF 엔진 + 내장 Apache-2.0/BSD pdfium.dll x64)` — Windows 10/11 기본 내장 `C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe`로 `/platform:x64` 단일 `.exe` 빌드(외부 .NET SDK·NuGet·Python·Office Interop DLL 의존성 0개).
  - **문법 주의 (필수)**: Windows 기본 내장 `csc.exe`는 **C# 5 문법까지만 지원**합니다. `$"..."`, `?.`, `nameof()`, 식 본문(`=>`), `out var`, 패턴 매칭 등 C# 6+ 문법을 절대 사용하지 마십시오.
  - **COM 호출 주의 (필수)**: Office 16 Click-to-Run 환경에서 .NET 4.8 DLR(`dynamic`)은 `0x80010114` (`RPC_E_INVALID_OBJECT`) 예외를 유발할 수 있으므로, Word·Excel·PowerPoint COM 호출은 반드시 `Type.InvokeMember` 기반 헬퍼(`ComGet`/`ComSet`/`ComInvoke`)로 직접 호출합니다.
  - **라이선스 규칙 (필수)**: 저장소는 MIT 라이선스이므로 **AGPL 라이브러리(MuPDF, Ghostscript 등) 절대 금지**. PDF 엔진은 Apache-2.0 / BSD 라이선스의 `pdfium.dll`(x64, `bblanchon/pdfium-binaries` 공식 릴리스)만 빌드 시점에 받아 `.gz` 리소스로 내장하고, `THIRD_PARTY_NOTICES.txt`에 라이선스를 고지합니다.

---

## 2. 아키텍처 핵심 메커니즘

1. **자체 스트리밍 PDF 1.4 엔진 (`FastDocxPdfEngine` · `FastTextReportPdfEngine`)**:
   - `초고속 경량 (자체 엔진)` 모드의 순수 텍스트·표 `.docx` 및 모든 모드의 `.out`/`.txt` 보고서를 최대 6스레드 병렬 처리합니다.
   - 3레이어 스트림(채우기 → 세로 격자선 병합 → 단일 `BT..ET` + 상대좌표 `Td`) + `FlateDecode` 압축 + 선택적 `Type3` 벡터 한글(`/ToUnicode` CMap) 내장.
   - `.docx` 목차(`<w:webHidden/>`·우측 점선 탭·`<w:hyperlink>`·`<w:bookmarkStart>`)와 `.out`/`.txt` 다중 섹션 보고서의 클릭 이동 목차(`/Subtype /Link`) 및 좌측 책갈피(`/Outlines`)를 자동 생성합니다.
   - 원본이 MS Word에 열려 있어도 `FileShare.ReadWrite | FileShare.Delete` 공유 읽기로 정상 판별·변환합니다.
2. **Word · Excel · PowerPoint COM 단일 인스턴스 재사용 (`WordPdfConverter`)**:
   - 전용 STA 스레드에서 앱별(`Word.Application`, `Excel.Application`, `PowerPoint.Application`) COM 인스턴스를 **배치당 최대 1회만 생성·재사용**합니다.
   - `AutomationSecurity = 3` (`msoAutomationSecurityForceDisable`) 매크로 차단, 대화상자 억제, PowerPoint `WithWindow = 0`, `%TEMP%\OpenConvert_<guid>\` 로컬 스테이징, `try/finally` `Close`/`Quit` + `Marshal.FinalReleaseComObject` + `GC.Collect/WaitForPendingFinalizers` 후 배치 임시 폴더 정리.
   - `.docx` 내 대형 래스터 이미지는 `DocxImageOptimizer`로 선택 축소(벡터 `.emf`/`.wmf`/`.svg` 및 투명 PNG 보호).
3. **순수 C# 이미지 → PDF 및 JPEG PDF 스트리밍 엔진 (`ImagePdfEngine`)**:
   - GDI+ EXIF 회전(`0x0112`) 자동 보정, 다중 프레임 TIFF 지원, 베이스라인 RGB/Gray JPEG 무재인코딩 직결, A4 맞춤 / 원본 크기 · 방향 · 여백 배치.
   - 공용 `JpegPdfWriter`를 `PDF 압축` 탭에서도 재사용해 O(1) 메모리로 스트리밍 PDF 1.4를 기록합니다.
4. **내장 PDFium 네이티브 엔진 (`PdfiumEngine`)**:
   - 빌드 시 내장된 `OpenConvert.pdfium.dll.gz`를 런타임 PDF 탭 최초 사용 시에만 `%LocalAppData%\OpenConvert\native\<sha256>\pdfium.dll`로 원자적 추출 후 `LoadLibrary`로 로드합니다(런타임 네트워크 호출 0건).
   - `FPDF_LoadCustomDocument` + `FileStream(FileShare.ReadWrite | FileShare.Delete)`로 한글 경로와 열려 있는 PDF를 안전하게 읽으며, 프로세스 전역 `PdfiumLock`으로 스레드 안전성을 보장합니다.
   - PDF 병합(`FPDF_ImportPages`), 분할·회전(`FPDF_ImportPagesByIndex` + `FPDFPage_SetRotation`), 페이지 렌더링 기반 압축(`150/110 DPI`, 원본보다 커지면 원본 유지), PDF → JPG/PNG 렌더링(`150/200/300 DPI`)을 수행합니다.

---

## 3. v2.0 기능 범위 — 상단 6개 탭

> **의도적 제외 기능**: `PDF → Word/Excel/PPT`, `PDF 텍스트/주석 편집`, 클라우드 연동, 트레이 상주/자동 실행.

1. **`문서 → PDF`** *(기본 탭)*: `.docx`/`.doc`/`.rtf`/`.xlsx`/`.xls`/`.pptx`/`.ppt`/`.out`/`.txt` → PDF, 3단 변환 모드, 대용량 표 `.docx` 전환 안전 안내, 책갈피·덮어쓰기·저장 위치.
2. **`이미지 → PDF`**: `.jpg`/`.png`/`.bmp`/`.tif` 순서 이동(`위로`/`아래로`), 묶기/개별, A4 맞춤/원본 크기, 방향, 여백, EXIF 보정.
3. **`PDF 합치기`**: 다중 PDF 페이지 수 표시, 순서 이동, 벡터 무손실 병합, 암호 보호 PDF 안전 건너뛰기.
4. **`PDF 분할`**: 단일 PDF 총 페이지 표시, 3종 모드(`원하는 페이지 추출` / `페이지별 개별 파일` / `N페이지씩 분할`), 페이지 회전(`0°/90°/180°/270°`).
5. **`PDF 압축`**: 일괄 PDF 압축, `표준 압축(150 DPI)` / `강력 압축(110 DPI)`, 원본보다 커지면 원본 유지, 재렌더링 안내 1줄 표기.
6. **`PDF → JPG`**: 단일/다중 PDF → `JPG`/`PNG`, `150/200/300 DPI`, 페이지 범위, 다중 페이지 `원본명_이미지` 하위 폴더 자동 생성.

---

## 4. 절대 준수할 안정성 · 보안 · 프라이버시 규칙

1. **좀비 Office 프로세스 원천 방지**: **`Process.Kill()` 절대 금지**. 생성한 COM 인스턴스만 `Close`/`Quit` + `FinalReleaseComObject`로 해제해 사용자가 작업 중인 Word/Excel/PowerPoint 문서를 보호합니다.
2. **100% 오프라인 런타임**: `src\*.cs`에 어떠한 네트워크 API(`HttpClient`, `WebClient`, `WebRequest`, `TcpClient`)도 포함하지 않습니다.
3. **회사 업무 · 개인정보 완전 분리**: 코드·주석·테스트·문서에 특정 회사명·현장명·사내 프로그램명·실제 업무 문서명·개인 경로(`C:\Users\...`) 절대 금지.
4. **브랜드 & UI 규칙**: 상단 3px 분할 바(`#0077B6` / `#29B6F6`), 컬러 토큰(`#FFFFFF`, `#F4F7FA`, `#EAF1F8`, `#0B1E38`, `#4A5D75`, `#DCE5EF`), `PerMonitorV2` DPI, 짧은 명사형 버튼·라벨 + 격식체(`~합니다 / ~하십시오`) 안내 문구.
5. **Git 커밋 이메일**: `317474252+openpersonlab@users.noreply.github.com` 사용.

---

## 5. 폴더 구조

```text
D:\열린변환\
├── AGENTS.md                   # 본 기준서
├── THIRD_PARTY_NOTICES.txt     # 내장 pdfium.dll(Apache-2.0 / BSD) 라이선스 고지
├── build.ps1                   # pdfium.dll.gz 내장 + csc.exe /platform:x64 단일 빌드 + SHA256.txt
├── app.manifest                # Per-Monitor DPI Awareness v2 매니페스트 (v2.0.0.0)
├── assets\
│   └── openperson-symbol.png   # 열린사람 랩 브랜드 심볼
├── third_party\                # (.gitignore) 빌드 시 자동 캐시되는 pdfium-win-x64 바이너리
├── src\
│   ├── Program.cs              # DPI v2 초기화, 전역 예외 처리, v2.0, 종료 시 PdfiumEngine.Shutdown
│   ├── Models.cs               # ConversionPreset, QueueItem, FileFilterHelper(문서·이미지·PDF·페이지 범위)
│   ├── DocxImageOptimizer.cs   # .docx ZIP 대형 래스터 이미지 선택 축소
│   ├── FastDocxPdfEngine.cs    # 순수 C# 5 .docx -> PDF 1.4 엔진 + Type3 벡터 한글 + /Link + /Outlines
│   ├── FastTextReportPdfEngine.cs # 순수 C# 5 .out/.txt 보고서 파서 + 클릭 목차 + 책갈피
│   ├── WordPdfConverter.cs     # 하이브리드 병렬 라우터 + Word/Excel/PowerPoint STA COM 재사용
│   ├── ImagePdfEngine.cs       # 순수 C# 5 이미지 -> PDF (EXIF 보정·다중 TIFF) + 공용 JpegPdfWriter
│   ├── PdfiumNative.cs         # 내장 pdfium.dll 지연 추출 + 병합/분할/회전/압축/PDF->이미지 엔진
│   ├── Settings.cs             # %AppData%\OpenConvert\settings.ini 로드/저장, 내장 심볼 로더
│   ├── MainForm.cs             # 브랜드 셸 + 탭 1(문서->PDF) + 공통 드래그앤드롭/진행바
│   ├── MainForm.HomeHub.cs     # 중앙 3x2 벡터 아이콘 카드 홈 허브 + 카드별 드래그앤드롭 진입
│   └── MainForm.PdfTabs.cs     # 탭 2~6(이미지->PDF, PDF 합치기/분할/압축/JPG) UI 및 비동기 작업
├── tests\
│   └── SmokeCheck.ps1          # 전 기능 9단계 자동 E2E·회귀·보안 검증 스크립트
├── dist\
│   ├── OpenConvert-v2.0.exe    # 최종 x64 단일 실행 파일
│   └── SHA256.txt              # 무결성 해시
├── README.md
├── LICENSE                     # MIT
└── .gitignore
```

---

## 6. 빌드 및 필수 검증 명령

```powershell
# 1) 단일 .exe + SHA256.txt 빌드
powershell -ExecutionPolicy Bypass -File .\build.ps1

# 2) 전 기능 9단계 자동 검증
powershell -ExecutionPolicy Bypass -File .\tests\SmokeCheck.ps1
```
