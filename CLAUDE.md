# 네이버 지면뉴스 크롤러 (naver_news_craw)

네이버 뉴스에서 지면(신문 게재) 기사를 수집해 엑셀/PDF로 정리하는 개인용 도구.
**소스는 main.py 단일 파일**이며 GUI(tkinter)와 콘솔(CLI)을 모두 포함한다.

## ⚠️ 같은 앱이 셋이다

| 저장소 | 구현 |
|---|---|
| `py\naver_news_craw_py` | 여기 (파이썬 + tkinter, PC). 엑셀·키워드 검색까지 있는 원본 |
| `cs\naver_news_craw_CS` | .NET MAUI (안드로이드). 수집 + PDF만 |
| `cs\naver_news_craw_KT` | 코틀린 (안드로이드). CS판과 기능 동일 |

**셋이 기능을 서로 옮겨가며 맞춰 왔다.** URL·셀렉터·딜레이 규칙이 같다.
⚠️ **고칠 게 생기면 한쪽만 고치지 말고 해당되는 판을 전부 같이 고친다**(사용자 지시, 2026-08-20).

## 실행 방법

| 방법 | 동작 |
|---|---|
| `python main.py` (인자 없음/더블클릭) | tkinter GUI |
| `python main.py --cli` | 콘솔 모드, dates.txt(설명 주석 포함) 또는 오늘 날짜 |
| `python main.py --range 20260701-20260703 --pdf` | 기간 + PDF |
| `python main.py --today` | dates.txt 무시하고 오늘만 (스케줄러 자동 실행용) |
| `python main.py --help` | 전체 옵션 |

필요 패키지: `requests beautifulsoup4 pandas openpyxl fpdf2` (+ tkinter는 표준 내장)

## exe 빌드

- `build_exe.bat` — **Nuitka** (디컴파일 방지, 10~30분) → `dist_nuitka\naver_news_crawler_nuitka.exe`
- `build_exe_basic.bat` — **PyInstaller** (빠름 1~3분, 디컴파일 가능, 테스트용) → `dist_basic\`
- VSCode: Ctrl+Shift+B (tasks.json에 Nuitka 등록됨)
- exe/수집 데이터는 .gitignore로 저장소에서 제외 — 각 PC에서 재빌드

## 주요 기능 (2026-07 기준 완성 상태)

- 지면기사 목록 → 엑셀 (시트: 많이본뉴스/랭킹TOP20/단어분석/의제비교/신문사별/ALL)
- `--pdf`: 랭킹 상위 기사 본문 → PDF. 랭킹 데이터를 엑셀과 공유해 중복 요청 없음
  - 저장 방식 2종: 묶음(날짜별 1개) / `--pdf-split` 기사별 개별 파일(`기사별_날짜_시각\NNN_신문사_제목.pdf`)
  - `--pdf-font`(ttf 직접 지정), `--pdf-font-size`(본문 pt, 제목+3/메타-2 비례)
  - `--pdf-ratio` 용지 비율 A4(기본)/4:3/16:9/21:9 — A4 외에는 가로 297mm 고정 가로형
  - `--pdf-2col` 본문 2단 조판(제목·메타는 전폭). 16:9/21:9에서 권장.
    마지막 페이지 잔량이 오른쪽 단까지 안 넘어가면 그 페이지만 전폭 1단으로 흘린다
    (`PDF_TAIL_FULLWIDTH_RATIO`, `build_pdf.split_tail`)
  - 수집 대상: 기본은 랭킹(신문사당 최대 20건 — 네이버 제공량이 상한).
    `--pdf-paper N`으로 지면기사를 신문사당 N건 합산, `--pdf-no-ranking`으로 랭킹 제외
  - `--pdf-split-press` 신문사마다 PDF 분리(파일명 끝에 `_신문사`),
    `--pdf-merge-range` 기간 전체를 하나로 통합. `--pdf-split`(기사별)이 이 둘보다 우선
- 지면 제공 언론사 30곳 지원(`PAPER_PRESS_GROUPS`, officeList.naver의 신문 아이콘 기준 2026-07 조사), 기본 8곳, `--oids all`
- `--out-dir` 저장 기준 폴더 지정, `--name-today` 파일명을 오늘 날짜로
- 파일명에 실행 시각 태그: `naver_news_all_YYYYMMDD_HHMM.xlsx` (실행마다 새 파일)
- 월별 하위 폴더는 `YYYY_MM`(예: `뉴스\2026_07\`, `month_dir_name()`). 2026-07-27 이전 결과물은 `202607` 형식
- GUI: 출력 3모드(Excel만/Excel+PDF/PDF만), 날짜 범위, 언론사 그룹 체크박스,
  설정 자동 저장/복원(`gui_settings.json`), 실시간 진행 상태줄(파란 라벨),
  시작프로그램 등록/해제(레지스트리 Run 키), 작업 스케줄러 등록/해제(schtasks)

## 설계 결정 (변경 시 주의)

- **본문 요청 딜레이는 자동** (`pick_body_delay`/`body_delay_range`): 8곳 이하 1.2초, 9곳부터 비례해 1.5~2.0초.
  여기에 총량 가중 — 100건 초과분 100건마다 +0.3초(최대 +1.5초). 지면기사까지 담으면 수백 건이 되므로 필요.
  8곳 랭킹만(160건) 1.38~1.68초, 8곳+지면50(560건) 2.58~2.88초, 30곳 3.5~3.8초.
  고정 간격은 봇 패턴이라 피함. 사용자 설정 옵션은 일부러 없앰.
- **본문 수집은 랭킹 상위 N건만** (`--pdf-top`): 전체 기사 본문 수집은 요청 폭증 + 저작권 문제로 하지 않기로 함.
  수집물은 개인 소장용 한정(배포 금지) 합의.
- 목록/랭킹 요청 딜레이는 0.3초(`DEFAULT_DELAY`), 재시도+백오프 세션(`build_session`).

## 함정 모음 (재발 방지)

1. **fpdf2 `multi_cell`**: 기본 `new_x=RIGHT`라 연속 호출 시 가용 폭 0 → **무한루프**.
   반드시 `new_x="LMARGIN"` (build_pdf의 line() 헬퍼가 처리). URL 등 공백 없는 긴 문자열은 `wrapmode=CHAR`.
2. **onefile exe에서 `__file__`은 임시 폴더** (실행마다 새로 생성·종료 시 삭제) → 설정 파일이 사라짐.
   `app_base_dir()`(frozen이면 `sys.executable` 기준) 사용. frozen 판별은 `is_frozen()` (PyInstaller=sys.frozen, Nuitka=__compiled__).
3. **bat 파일은 CP949로 저장** (UTF-8이면 cmd에서 한글 깨짐/오동작). 수정 시 인코딩 유지.
4. **Nuitka `--remove-output` 금지**: Nuitka 4.1.2+Py3.14 조합에서 빌드 성공 후 간헐 크래시(exit 1)로
   성공을 실패로 오판. bat이 중간 폴더를 직접 삭제하는 방식 사용. 빌드 동시 실행 금지(출력 폴더 충돌).
5. **schtasks 출력은 `encoding="oem"`으로 디코딩** (한국어 Windows CP949, UTF-8 모드에서 크래시 방지).
6. **본문 파싱 셀렉터**: `#title_area`, `#dic_area` (n.news.naver.com). 노이즈 제거는 `BODY_NOISE_SELECTORS`.
7. fpdf2는 TrueType(.ttf)만 지원 — CFF 기반 OTF(Noto CJK)와 TTC는 폰트 후보에서 제외.
8. 이식성: 폰트는 `find_korean_font()` OS별 탐색, 폴더 열기는 `open_folder()` 분기,
   tkinter는 try-import(없으면 콘솔만 동작). exe는 OS별 재컴파일 필요.

## 진행 이력 요약

- 원본 main.py(엑셀 전용, 8개 신문사)에 PDF/GUI/30곳 확장을 단계적으로 추가한 뒤
  **main.py 하나로 전부 통합** (구 MAIN_PDF.py/main2.py/MAIN_PDF_GUI.py는 흡수 후 삭제, 2026-07-07)
- 삭제된 기능: URL 목록 파일로 선택 기사만 PDF 만들기(`--urls-file`) — 통합 때 제외, git에도 없음
- **보류/중단**: 언론사별 키워드 검색 *수집* — 네이버 검색 Open API(무료 키 필요) 방식으로 설계까지 논의 후
  사용자 결정으로 중단 (재개하려면 developers.naver.com에서 검색 API 키 발급 필요)
- **대신 구현됨 — 키워드 추출** (제목 매칭, 오프라인). 두 경로:
  - **저장본 전체 검색**: `--search "키워드"` / GUI '키워드 검색' 작업. 저장 엑셀(naver_news_all_*.xlsx,
    예전 news_02/03 포함, 빌드 폴더는 `_SEARCH_SKIP_DIRS`로 제외)의 제목 검색.
    `--range`=파일 날짜 제한, `--oids`=언론사 필터, `--pdf`=매칭 본문 PDF. `뉴스\검색\검색_키워드_날짜_시각.xlsx`.
  - **이번 수집분에서 추림**: GUI '뉴스 수집' 작업에 "이번 수집분에서 키워드로도 추리기" 체크 →
    방금 수집한 지면기사 제목에서 필터해 같은 `뉴스\검색\` 엑셀 생성(본문 PDF는 검색 모드에서).
- **GUI 구조 개편(2026-07-13)**: '출력 옵션' 라디오 4개(excel/excel_pdf/pdf_only/keyword)를
  **작업(라디오: 수집/검색) + 출력형식(체크박스: Excel/PDF)**으로 분리. 설정 키도 output_mode →
  task_mode/out_excel/out_pdf로 바뀜(`_migrate_task`가 예전 설정 자동 변환). `--oids` 기본값 None(검색=전체/크롤=8곳).
