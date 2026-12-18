# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.6.3] - 2026-12-19

0.6.2 출력의 화살표 관계를 내부 슬라이드 덱 3벌에서 전수 점검해 찾은 오류를 고쳤다. 기본 설정의
`extract_text` 출력은 0.6.2(= 0.5.2)와 바이트 단위로 같다.

### Fixed
- 그림 위에 그린 화살표: 끝점을 찾을 때 선 전체를 감싼 요소는 후보에서 빠지므로, 그림 속 한 곳을 가리키는
  화살표는 그 그림을 찾지 못해 끝이 비었다(`connector_unresolved`). 양끝이 모두 그림 안이면 관계는 IR 에만 남고
  레이아웃 글에서는 줄이 통째로 빠졌다. 이제 화살촉이 있는 선의 끝이 다른 요소에 닿지 않고 선 전체가 한 그림
  안에 있으면 그 그림으로 잇고, 그림 안 위치를 `source_at` / `target_at`(그림 상자 안 비율 [x, y])으로 남긴다.
  방법은 `inside`, 신뢰도는 `RuleConfig.connector_inside_confidence`(기본 0.5), 경고는 `connector_inferred`.
  글에서는 `[Arrow] figure 1-f1 at (0.25,0.25) -> figure 1-f1 at (0.50,0.75) [inferred 0.50]` 처럼 묶음 안 비율
  좌표로 적는다.
- 짧은 화살표: 길이가 끝점 반경(`connector_snap`, 0.3인치) 남짓이면 양끝이 같은 라벨 근처로 잡혀 한쪽 끝을
  버렸다. 양끝이 근접 추정으로 같은 요소에 잡히면 그 요소에서 먼 끝을 그 요소를 빼고 다시 찾는다(그림 안 위치
  포함). 다시 찾아도 없으면 전처럼 `[unresolved]` 다.
- 화살촉 없는 선과, 글 상자 · 표 안에 그린 화살표(치수 표시 등)는 바꾸지 않았다.

### Tests
- `tests/test_pptx_layout.py` 에 그림 위 화살표 · 라벨에서 그림 속을 가리키는 화살표 · 짧은 화살표 · 바꾸지 않는
  경우 4건.

## [0.6.2] - 2026-12-19

0.6.1 출력을 내부 슬라이드 덱 3벌에서 다시 전수 점검해 찾은 오류를 고쳤다. 기본 설정의 `extract_text` 출력은
0.6.1(= 0.5.2)과 바이트 단위로 같다.

### Fixed
- 캡션 오검출: 슬라이드 제목과 같은 높이 띠에 놓인 글(작성자 · 분석일 · 출처 같은 머리 정보)이 바로 아래 그림 ·
  표의 캡션(`[Caption]`)으로 잡혔다. 0.6.1 에서 이런 줄이 제목 후보에서 빠지면서 드러났다. 이제 제목(level 0)과
  세로로 자기 높이의 절반 이상 겹치는 글은 캡션 후보에서 뺀다(제목 상자가 슬라이드 높이의 1/4 이상이면 적용하지 않음).
  글 자체는 그대로 나오고 `[Caption]` 표식만 붙지 않는다.
- 필드(`fields`): 괄호 한 쌍으로 감싼 `[작성자: 홍길동]` 같은 줄이 키 `[작성자`, 값 `홍길동]` 처럼 괄호를 단 채
  나왔다. 글 전체를 감싼 괄호(`[ ]` `【 】` `( )` `< >` 등)는 벗기고 읽는다. 여는 괄호의 짝이 맨 끝 글자일 때만
  벗기므로 `(a) 값: (b)` 같은 글은 그대로다.

### Tests
- `tests/test_pptx_layout.py` 에 제목 띠 캡션 · 괄호 필드 1건, `unwrap_brackets` 7건.

## [0.6.1] - 2026-12-19

0.6.0 레이아웃 규칙을 내부 슬라이드 덱 3벌에 돌려 찾은 오류와 `extract_text_fast` 결함을 고쳤다. 기본 설정의
`extract_text` 출력은 0.6.0(= 0.5.2)과 바이트 단위로 같다.

### Fixed
- `DocumentProcessor.extract_text_fast` 가 모든 형식에서 `AttributeError` 를 냈다. 핸들러 등록부에 든 bound
  method 에서 `extract_text_fast` 를 찾았기 때문이다. 이제 그 메서드의 핸들러 객체로 부르고, 함수로 등록된
  핸들러는 `extract_text(extract_metadata=False)` 로 넘긴다. 실패 파일에서 예외 · 실패 표식은 `extract_text` 와 같다.
- 레이아웃 글 `[Arrow]`: 한 그림 묶음 안의 조각끼리 이은 화살표가 `figure 2-f1 -> figure 2-f1` 처럼 보였다.
  여러 조각으로 된 묶음의 그림은 `figure 2-f1 piece (0.00,0.00)-(1.00,0.50)`(묶음 안 비율 좌표, 묶음 전체를 덮는
  조각은 생략)로 쓴다.
- 레이아웃 글 `[Arrow]`: 한쪽 끝을 찾지 못한 화살표가 `[inferred 0.00]` 으로 쓰였다. 이제 `[unresolved]`.
- 길이가 0 인 커넥터(시작점 = 끝점, 같은 도형의 같은 연결점)가 자기 자신을 잇는 관계를 만들었다. 관계를 만들지 않는다.
- 제목 · 섹션 오검출: 다음은 `【 】` 같은 always 규칙이 아니면 제목으로 보지 않는다.
  - 순서도 · 도식 노드(양끝이 확정된 화살표의 끝, 양끝이 연결점에 붙은 선의 끝, 커넥터가 2개 이상 든 그룹 안의 글).
    화살촉 없는 근접 추정 선(밑줄 · 구분선)은 노드로 보지 않는다.
  - 날짜(`2024. 10. 15` · `24.01.15` · `2024-01-05`: 네 자리 연도, 점 뒤 공백, `0` 으로 채운 두 자리 중 하나).
    `1.2.3` · `13.1.2` · `1.0.1` 같은 절 번호는 그대로 제목.
  - `□` · 굵은 한 줄 규칙의 `라벨: 값` · `=` 꼴, 마침표(`.` · `。`)로 끝나는 문장, 글자가 2개 미만인 굵은 줄(숫자 · 기호).

### Tests
- `tests/test_pptx_layout.py` 에 13건(길이 0 커넥터, 조각 표기, 미해결 표기, 제목 제외, 날짜 판별 8건,
  공개 `extract_text_fast`). 13건 모두 0.6.0 코드에서는 실패한다.

## [0.6.0] - 2026-12-19

프레젠테이션(PPTX)을 글만이 아니라 배치 그대로 읽는 레이아웃 IR(`DocumentProcessor.extract_layout`)과, 그 IR 로
본문을 쓰는 선택지를 더했다. 모든 선택지는 기본값이 꺼져 있고, 기본 설정에서 `extract_text` 출력은 0.5.2 와
바이트 단위로 같다(내부 슬라이드 덱 3벌과 기존 테스트로 확인).

### Added
- `DocumentProcessor.extract_layout(path)`: `.pptx` 를 dict(`format` "xgen-layout", `version` 1, `unit` "emu")로
  읽는다. 요소마다 종류(text · picture · table · chart · diagram · ole · media · connector · shape · group · ink)와
  슬라이드 좌표, z 순서, 그룹 경로, 채우기 · 선 색, 글자 서식을 남기고, 규칙으로 다음을 찾는다.
  - 커넥터: 도형에 붙은 끝(`stCxn`/`endCxn`)은 그대로, 붙지 않은 끝은 가장 가까운 도형으로 잇고 `confidence`
    와 `connector_inferred` 경고를 남긴다. 화살촉(`headEnd`/`tailEnd`)으로 방향을, 뒤집기 · 회전으로 끝점을 정한다.
  - 그림: 그림 위 글(라벨), 그림 위 테두리 상자(표시 영역, 그림 안 비율 좌표와 색), 조각 그림 묶음
    (`image_fragmented` 경고), 캡션.
  - 표: 병합 셀(rowspan · colspan), 머리글 행 수와 병합 머리글 경로(`위 > 아래`), 셀 위에 얹은 글(셀 위치),
    다음 슬라이드로 이어지는 표(같은 머리글).
  - 제목 · 섹션(제목 자리표시자, 번호 · 괄호 · 로마 숫자 · 한글 순서 · 기호 패턴, 굵은 한 줄), XY-cut 읽기 순서,
    테두리 없는 격자 표, 색 범례와 그 색을 쓴 요소, 강조(굵게 · 색 · 형광), 키:값 항목(`fields`), 경고.
  - 그림은 `extract_text` 와 같은 이미지 처리기로 저장해 태그가 같다.
- `config["presentation"]`: `layout_text`(기본 False. 본문을 IR 규칙 결과로 쓴다. 실패하면 기존 경로로 쓴다),
  `compose_figures`(기본 False. 조각 그림 묶음마다 그림과 테두리 상자만 합친 그림 하나를 저장한다. 글자는
  그리지 않는다), `layout_rules`(기본 {}. `RuleConfig` 기준값과 `section_patterns` 를 덮어쓴다. 모르는 키와 잘못된
  값은 무시한다).
- `layout_text` 는 규칙이 어디에도 넣지 않은 글 · 그림도 슬라이드 끝에 남겨, 기본 경로의 글을 잃지 않는다.
  슬라이드 태그 · 메타데이터 머리 · `[Slide Notes]` · `[Empty Slide]` 형식은 기본 경로와 같다.
- `LayoutExtractionError`(`ValueError` 하위)와 코드 `legacy_format`(바이너리 `.ppt`) · `corrupt` ·
  `unsupported_format` · `parser_exception`.
- `detect_failure_marker(text)`: `extract_text` 가 돌려주는 `[... processing failed: ...]` 표식을 찾는다(첫 줄만).
  `extract_text` 의 동작은 바꾸지 않았다.
- 테스트 39개(`tests/test_pptx_layout.py`, 합성 PPTX).

### Docs
- `ChunkResult.chunks_with_metadata` 설명에 `page_end` 를 넣었다.

## [0.5.2] - 2026-12-18

프레젠테이션(PPTX)의 그룹 도형 처리를 바로잡고, 청크를 페이지·슬라이드 단위로 끊는 선택지를 더했다.
기본 설정에서 출력이 달라지는 것은 그룹 안 글이 늘어나고 그룹 안 도형의 순서가 슬라이드 위치를 따르는 것뿐이다.

### Fixed
- 그룹 안의 그룹(2단 이상)에 든 글·그림·표를 버렸다. 32단까지 펼친다. `PPTHandler.extract_text_fast`와
  단순 추출(폴백) 경로도 그룹을 펼친다.
- 그룹 안 도형 하나에서 오류가 나면 그 그룹의 나머지 도형을 모두 버렸다. 그 도형만 건너뛴다.
- 그룹 안 차트는 미리 뽑은 차트 목록에만 들어가고 본문에서는 쓰이지 않아, 그 뒤 차트들이 하나씩 앞 차트의
  데이터를 받았다. 차트는 그 차트 도형에서 바로 읽는다.
- 그룹 안 도형의 위치를 그룹의 자식 좌표(`chOff`·`chExt`) 그대로 써서, 옮기거나 크기를 바꾼 그룹의 글이
  슬라이드의 엉뚱한 자리 순서로 나왔다. 슬라이드 좌표로 바꿔 정렬한다.

### Added
- `config["presentation"]`: `include_hidden_slides`(기본 True. False 이면 숨긴 슬라이드를 빼고, 나머지
  슬라이드는 파일의 슬라이드 번호를 그대로 쓴다), `cell_fill`(기본 False. 셀에 직접 지정한 단색 채우기를
  `data-fill='#RRGGBB'` 또는 테마 색 이름으로 남긴다. 6자리 16진수와 정해진 테마 색 이름만 받는다).
- 위치 메타데이터의 `page_end`: 청크 마지막 줄의 페이지(`page_number` 이상).
- `respect_page_boundaries`(`create_chunks`·`DocumentProcessor.chunk_text`·`extract_chunks`, 기본 False):
  두 페이지·슬라이드를 한 청크에 넣지 않는다. 페이지를 합치지 않고, 페이지 사이 겹침을 넣지 않고, 작은
  청크를 앞 페이지 청크에 붙이지 않는다. `chunk_size` 의 2.25배를 넘는 페이지는 그 페이지 안에서 나눈다.
- 테스트 17개(`tests/test_pptx_structure.py`, `tests/test_page_boundaries.py`).

## [0.5.0] - 2026-10-06

워크시트(엑셀·CSV) 처리를 다시 짰다. 시트는 격자 모델(`excel_helper/sheet_grid.py`)로 읽고, 표 감지와
마크다운 렌더링(`excel_helper/sheet_layout.py`)은 xlsx·xls·HTML 엑셀이 함께 쓴다.

### Fixed
- 엑셀이 앞 1,000행·100열만 읽고 나머지를 경고 없이 버렸다. 사용 범위 끝까지 읽는다.
- CSV 가 빈 칸을 병합으로 보고 앞 셀·윗 셀에 합쳐, 사번이 빈 사람이 윗사람 사번을 받았다. 빈 칸은 빈 칸으로 둔다.
  CSV 의 100,000행·1,000열 상한도 없앴다.
- 병합 머리글 표는 둘째 청크부터 머리글이 없었다. 여러 줄 머리글을 한 줄로 펴고(`1월 목표`) 모든 청크에 머리글과
  표 제목(`[Table N] 제목`)을 다시 단다.
- 빈 열·빈 행으로 표가 쪼개지거나, 양식(라벨|빈칸|값)과 드문 셀 표가 깨지거나 겹쳐 나왔다.
- 표시 서식(0.153 → 15.3%, 날짜, 통화, 천 단위)을 무시했다. 계산값 없이 저장된 수식은 빈칸이었다(이제 `=B2*C2`).
- 시트 이미지를 못 읽어(`str(anchor)` 예외) 모든 이미지가 시트마다 붙었다. 이미지가 있는 시트에 한 번만 붙는다.
- `page_number`: 엑셀은 늘 1이었다(시트 표지 패턴이 숫자만 받았다). 시트 순서를 쓴다. PDF·DOCX 는 페이지 표지로
  시작하는 청크가 앞 페이지 번호를 받았다.
- 표 청크가 `chunk_size` 의 1.5배까지 채워졌다(HTML·마크다운 모두). `chunk_size` 를 넘는 것은 행 하나가 그보다 클 때뿐이다.
- 위치 메타데이터 계산이 청크 수에 대해 제곱으로 느렸다(2만 행 3.6초 → 0.2초).
- `.tsv` 확장자를 점 붙은 꼴로만 비교해 구분자 지정이 안 됐다.

### Added
- `.xlsm`, `.xltx`, `.xltm` 지원.
- 시트 XML 이 20 MiB 를 넘는 워크북은 openpyxl read_only 로 스트리밍한다(병합·숨김·수식은 시트 XML 에서 읽는다).
- `config["spreadsheet"]`: `include_hidden`(기본 True, 숨긴 시트·행·열 포함), `streaming_threshold_bytes`.
- `chunk_size` 의 3배를 넘는 표 행은 가장 긴 셀을 나눠 여러 행으로 낸다(나머지 칸은 반복, 열 수 유지).
- 테스트(`tests/`, 61개)와 CI(`.github/workflows/test.yml`).

### Changed
- 스프레드시트 표는 언제나 마크다운이다(병합이 있어도 HTML 로 바꾸지 않는다). 행마다 열 수가 같고 셀의 `|` 는 `\|` 다.
- 엑셀 확장자로 저장된 HTML 표는 파일 이름의 시트 하나로 내며 일반 엑셀과 같은 렌더러를 쓴다.
- 한 줄짜리 글 덩어리는 칸을 ` · ` 로 잇는다(파이프 표로 오인되지 않게).

## [0.4.5] - 2026-10-06

### Security
- python-multipart 0.0.30 → 0.0.32(PYSEC-2026-3040, 0.0.31 에서 고침), pydantic-settings 2.12.0 → 2.14.2(CVE-2026-58203).

## [0.4.4] - 2026-10-06

### Security
- python-multipart 0.0.27 → 0.0.30, langsmith 0.8.0 → 0.8.18 — 소비 서비스 이미지 점검(Trivy)에서 나온 HIGH 취약점의
  수정판. psutil 7.0.0 → 7.2.2 — xgen-documents 가 unstructured 를 보안 수정판(0.24.0, psutil>=7.2.2)으로 올릴 수 있게.
- uv.lock 을 pyproject 의 고정 판으로 다시 맞췄다(0.4.2 에서 고정할 때 따라오지 않았다).

## [0.4.3] - 2026-10-02

### Fixed
- PDF extraction is serialized per process (`pdf_helpers/pdfium_lock.PDFIUM_LOCK`). pdfium is not
  thread-safe: two PDFs extracted at the same time garbled the text, left later extractions failing
  with "broken document", and could crash the process with a segmentation fault. Both
  `PDFHandler.extract_text` and `extract_text_fast` take the lock, so every caller sharing a process
  is covered.

## [0.4.2] - 2026-09-30

### Changed
- 의존성을 정확한 버전으로 고정했다(27개) — 소비 서비스(xgen-workflow·xgen-documents)가 지금 설치하는 버전.
  두 서비스가 서로 다른 버전을 쓰는 7개(python-dotenv·orjson·pdfplumber·chardet·pi-heif·pdfminer-six·striprtf)는
  범위로 두고 각 서비스의 잠금 파일이 고정한다.
- `xgen-pdf>=0.1.1` → `xgen-pdf==0.1.2`(이름 참조는 PyPI 규칙, 소비자가 같은 버전의 URL 을 직접 참조한다).

## [0.4.1] - 2026-09-23

### Fixed
- **HWP text decoding** (`HwpRecord.get_text`), per the HWP 5.0 spec table 6:
  - TAB is an 8-word inline control. It was read as one word, so the tab's 7 data words
    came out as stray characters (Cyrillic, Arabic, Syriac, ... - up to 200 per real
    document).
  - Ordinary characters are decoded as UTF-16LE runs, so a surrogate pair (Hancom PUA
    symbols such as U+F02B1) stays one character. It was split into two lone surrogates
    (552 across 23 real documents), which break UTF-8 encoding downstream
    (`surrogates not allowed`).
  - Hyphen (24), non-breaking space (30) and fixed-width space (31) are now text
    (`▪수소` → `▪ 수소`).
  - Output otherwise unchanged; extended-control markers (`\x0b`) are placed as before.

### Removed
- **pyhwp dependency** (AGPL-3.0). It was declared from the first release but never
  imported: HWP is read by the package's own parser (`hwp_helper`, olefile + zlib).
  Extraction output is byte-identical with and without pyhwp installed (8 HWP files,
  including real press releases and reports).
- `uv.lock` regenerated; it still carried pymupdf and pyhwp from before 0.4.0.

## [0.4.0] - 2026-09-21

### Changed
- **PDF handling moved from PyMuPDF (AGPL-3.0) to xgen-pdf** (pdfium-based, Apache-2.0).
  All `fitz` consumers import `xgen_pdf as fitz`; the call surface is unchanged.
  End-to-end extraction on six real PDFs keeps plain-text similarity 0.97-1.00 with
  identical page and image counts. xgen-pdf ships as a GitHub Release wheel.

## [0.3.71] - 2026-09-18

### Fixed
- **DOCX**: A package whose zip entries use the host path separator
  (`word\\document.xml` instead of `word/document.xml`) failed with the same
  message 0.3.7 addressed -
  `no relationship of type '...officeDocument' in collection` - but for a different
  reason, so 0.3.7 did not help. The package wiring is intact; only the **names the
  parts are filed under** are wrong. APPNOTE 4.4.17.1 requires `/`, so such a file is
  malformed, but it is produced by real generators and Word opens it.
  - **Why it surfaced now**: CPython normalised `\` to `/` in `zipfile` up to 3.12.
    From 3.13 `namelist()` returns the name verbatim, so `_rels/.rels` is no longer
    found and every OPC reader reports a missing root relationship. The same file
    therefore reads on 3.12 and fails on 3.14 - the document was always malformed.
  - **Why 0.3.7 missed it**: `diagnose_ooxml_package()` looked parts up by their
    literal names, so `_find_main_part()` matched nothing and the diagnosis stopped at
    `no_main_part` (not repairable) before any of the 0.3.7 repairs were considered.
- `diagnose_ooxml_package()` now resolves every part by its **normalised** name, and
  reports the new kind `backslash_paths` so the symptom names the cause instead of
  being mistaken for `missing_root_rels`.
- `repair_ooxml_package()` rewrites the entry names on the way out. Part **bytes are
  untouched**; only the name each part is filed under changes.

### Notes
- A file that already reads today follows the identical path as in 0.3.7: repair is
  still attempted only after python-docx has raised.
- `backslash_paths` combines with the other repairs - a package that is both Strict and
  backslash-named is handled in one pass.

## [0.3.7] - 2026-09-16

### Fixed
- **DOCX**: A document that python-docx could not open was indexed as a chunk whose
  *content* was the error message itself -
  `[DOCX file processing failed: no relationship of type '...officeDocument' in collection]`.
  The upload reported success, and the error string then surfaced in search results.
  `DOCXHandler._extract_docx_simple_text()` now raises `RuntimeError` instead of
  returning that marker, matching `_extract_simple_text_fallback()`, which has always
  raised. The message carries a diagnosis rather than the raw exception.
  **Behaviour change**: a DOCX that cannot be extracted now fails the upload instead of
  silently indexing its own failure.
- **DOCX**: Three unrelated file states produced that one identical message, so the
  symptom never identified the cause. All three are now read correctly:
  - **ISO 29500 Strict** packages - Word's "Strict Open XML Document" save option,
    mandated by some public-sector document policies. Strict is a standard, not a
    malformed file; python-docx simply only knows the Transitional namespaces.
  - **Missing `_rels/.rels`** - an incomplete package from a third-party generator or
    a truncated transfer.
  - **Missing or dangling `officeDocument` relationship** - root relationships that do
    not point at a part present in the package.
  In each case `word/document.xml` is intact and only the package wiring is unreadable.
  Verified against all three, plus a main part typed as `application/xml`: every one now
  extracts byte-identical text and tables to the healthy original.

### Added
- `xgen_doc2chunk/core/functions/ooxml_repair.py`: rebuilds an unreadable OOXML package
  **in memory** - the input bytes are never modified - and hands the reader a package it
  can open.
  - `open_docx_document()` opens normally first and repairs only after that raised, so a
    file that reads correctly today follows the identical code path as in 0.3.6. Wired
    into `DOCXFileConverter.convert()`, `DOCXHandler.extract_text_fast()` and
    `DOCFileConverter._convert_docx()`.
  - `diagnose_ooxml_package()` / `describe_ooxml_failure()` name the cause
    (`strict`, `missing_root_rels`, `dangling_office_relationship`, `ole2`,
    `no_main_part`, ...) instead of leaving one message to mean five things.
  - `python -m xgen_doc2chunk.core.functions.ooxml_repair <file>` reports that diagnosis
    from the command line for support triage.
- Strict -> Transitional mapping covering 104 namespace and relationship-type pairs,
  taken verbatim from the Microsoft Open XML SDK (`OpenXmlNamespaceResolver`) rather
  than derived by hand. A missing pair does not fail loudly - it silently drops the
  content that uses it - so anything left unmapped after a rewrite is reported through
  `OoxmlDiagnosis.unmapped_strict_uris` and logged as a warning.
  Verified by round-tripping every XML part of a real document Transitional -> Strict ->
  Transitional: zero byte differences, zero unmapped URIs.
- Pre-release Office 2007 namespaces (`wordprocessingml/2006/3/main` and siblings) are
  mapped as well; they break the same reader in the same way.

### Compatibility
- Strict is a *subset* of Transitional, so mapping in this direction cannot lose
  constructs. The reverse direction is unsafe and is not attempted.
- Repair runs only after a normal open has raised, so no file that works in 0.3.6 takes
  a different path in 0.3.7.
- Relationship-type substitution is ordered longest-key-first. This is required, not
  cosmetic: `.../officeDocument/relationships` is a prefix of every relationship type,
  and `extendedProperties` / `customProperties` map to the hyphenated
  `extended-properties` / `custom-properties`, which prefix replacement would get wrong.
- Packages that are genuinely something else - an XLSX or PPTX renamed to `.docx`, a
  legacy OLE2 `.doc`, a ZIP with no main part - are not "repaired" into nonsense. They
  raise with a message naming what the file actually is.
- Only the DOCX read paths are wired up. `ooxml_repair` itself is format-agnostic and
  already recognises `xl/workbook.xml` and `ppt/presentation.xml`, but the XLSX and PPTX
  handlers are untouched in this release.

## [0.3.6] - 2026-09-10

### Fixed
- **PDF/DOCX/HWPX**: An image placed inside a table cell (typically a screenshot of
  text pasted into the cell) was dropped entirely. The cell extracted as empty **and**
  no `[Image:...]` tag was produced anywhere, so the OCR pass never saw the content -
  it was unrecoverable regardless of which OCR model was configured. Such a cell now
  receives an inline image tag at its own position, so OCR replaces it in place and
  the text lands in the correct `<td>`.
  - PDF: images were excluded by the table-bbox filter in
    `pdf_image_processor.extract_images_from_page()` (70% overlap rule) and the
    document-level size filters (`min_image_size=50`, `min_image_area=2500`) discarded
    cell-sized images.
  - DOCX: `DOCXTableExtractor._extract_cell_text()` read `w:t` only, ignoring
    `w:drawing` / `w:pict`.
  - HWPX: `hwpx_section._process_table()` did not pass the zip / BinItem context to
    the extractor, so `hp:pic` inside `hp:tc` could not be resolved.
- **OCR**: `process_text_with_ocr()`, `process_text_with_ocr_progress()` and
  `BaseOCR.process_text()` passed the model output straight to `re.sub()` as the
  *replacement* string, so backslashes and group references (`\1`, `\g<name>`) in the
  output were interpreted - corrupting the text or raising `re.error`. Replacement is
  now literal.

### Added
- `xgen_doc2chunk/ocr/table_cell_ocr.py`: table-cell aware tag replacement.
  `replace_image_tags()` resolves each distinct image once, keeps the original tag on
  failure, and flattens output that lands inside a `<td>`/`<th>` via
  `sanitize_ocr_text_for_table_cell()` - the default OCR prompt asks the VL model for
  HTML tables, which would otherwise break `chunking/table_parser.py`.
- `xgen_doc2chunk/core/functions/table_cell_image.py`: shared `CellImageConfig`,
  `merge_cell_image_tag()` and `match_images_to_cells()` used by the format extractors.
  `min_cell_coverage` (default 0.25) separates content from decoration: a screenshot
  pasted as cell content fills most of its cell, while a checkbox or bullet icon covers
  a few percent of it. Pixel size alone cannot tell them apart, so coverage is the
  gate - without it, 16x16 icons in a calendar table would each trigger a VL model call.
- `xgen_doc2chunk/core/processor/pdf_helpers/pdf_cell_image.py`: matches image
  placements to the table cell containing them.
- `DOCXTableExtractor.configure_images()` and `HWPXTableExtractor.configure_images()`
  enable cell image extraction; without them both extractors behave exactly as before.

### Compatibility
- Only cells that extract as **empty** receive a tag (`only_empty_cells`), so tables
  that already extract correctly follow the identical code path as 0.3.5.
- The document-level image pass is unchanged, including the PDF table-bbox exclusion,
  so an image outside a table is still emitted exactly as before and is never tagged
  twice. Dedup sets are shared with the handlers.
- OCR output *outside* a table cell is inserted verbatim as before; flattening applies
  only inside a cell.
- Charts inside DOCX cells are deliberately not resolved: chart content is consumed
  from a document-ordered queue and pulling from it out of order would misalign the
  remaining charts.
- HWP already routed cell content through the image-aware traversal callback, and
  XLSX/XLS already emitted image tags at sheet level, so neither format is changed.

## [0.3.5] - 2026-09-01

### Fixed
- **Excel**: A single cell (or a single-row / single-column block) was detected as a
  table, so one stray value occupied an entire chunk. Blocks smaller than 2x2 are now
  emitted as plain text, matching the minimum table size DOCX/HWPX/PDF already enforce.
  No values are dropped - a small block keeps its cell values as text.
- **Chunking**: `chunk_multi_sheet_content()` emitted one chunk per segment regardless
  of size, so `chunk_size` acted only as an upper bound and never as a fill target.
  Segments that fit are now packed into a shared chunk. Occupancy is measured on
  segment bodies, because the context prefix (metadata + sheet marker) is written once
  per chunk rather than once per segment. Oversized segments keep their previous
  handling, and the buffer is always flushed at a sheet boundary so segments from
  different sheets are never merged.
- **Chunking**: Long plain-text segments in multi-sheet content exceeded `chunk_size`
  by the context prefix length - the full `chunk_size` was passed to the text splitter
  before the prefix was prepended to every resulting chunk.
- **Chunking**: `extract_content_segments()` raised `NameError` when called with the
  default image pattern (`IMAGE_TAG_PATTERN` was referenced but never imported).

### Added
- **Excel**: `convert_xlsx_objects_to_blocks()` / `convert_xls_objects_to_blocks()`
  classify each detected object as `table` or `text`.
- **Excel**: `convert_xlsx_object_to_text()` / `convert_xls_object_to_text()` render a
  block smaller than the minimum table size as plain text.
- **Excel**: `LayoutRange.is_table_like()` plus `MIN_TABLE_ROWS` / `MIN_TABLE_COLS`
  constants in `excel_layout_detector`.

### Compatibility
- `convert_xlsx_objects_to_tables()` / `convert_xls_objects_to_tables()` keep their
  previous behavior (every detected object becomes a table) and remain exported.
- Non-Excel formats (PDF/DOCX/DOC/HWP/HWPX/PPTX) are unaffected; extraction and
  chunking output is byte-identical to 0.3.4.

## [0.3.4] - 2026-08-09

### Fixed
- **Chunking**: Rowspan blocks larger than the chunk limit produced a single
  oversized chunk that exceeded embedding model input limits. With
  `force_chunking` enabled, such blocks are now split at row boundaries
  (rows are never cut) and the spanning merged cells are re-issued into each
  continuation chunk with adjusted rowspan, so every chunk remains a
  self-contained, structurally valid table.
- **Chunking**: `force_chunking` was silently ignored for table-based files
  (CSV/TSV/XLSX/XLS); it is now propagated to the table chunking path.
  Default behavior (`force_chunking=False`) is unchanged.

### Added
- **Chunking**: `SpanningCell` dataclass and `extract_spanning_cells()` helper
  for rowspan-aware cell extraction with content.

## [0.2.26] - 2026-04-03

### Added
- **HWPX**: Extract text from shapes and improve section processing
- **HWPX**: Improve header/footer handling

### Changed
- Bump version to 0.2.26

## [0.2.25] - 2026-03-28

### Added
- **DOCX**: Clean field codes and improve run element extraction
- **DOC/DOCX**: Add header and footer extraction
- **Excel**: HTML content detection in Excel cell processing

### Changed
- **PDF**: Refine text extraction logic to exclude lines within table bounding boxes

## [0.2.24] - 2026-03-20

### Added
- **Chunking**: Implement small chunk merging to prevent table-title isolation
- **Chunking**: Allow backward merging when blocked by page boundaries

## [0.2.23] - 2026-03-15

### Improved
- **Excel**: Enhance merged cell handling in XLS and XLSX HTML conversion

## [0.2.22] - 2026-03-10

### Changed
- Update version retrieval mechanism in `__init__.py`

## [0.2.21] - 2026-03-05

### Changed
- Minor internal improvements and stabilization

## [0.2.20] - 2026-02-28

### Improved
- **Excel**: Enhance XLSX and XLS layout detection to consider cells with borders as valid

## [0.2.18] - 2026-02-22

### Changed
- **Excel**: Update HTML conversion to treat all cells as data cells without header distinction

## [0.2.17] - 2026-02-18

### Changed
- **Excel**: Remove textbox and image segment extraction from `sheet_processor` to prevent each image/textbox from occupying a separate chunk

### Added
- **Excel**: XLS and XLSX textbox extraction support
- **Excel**: Separate XLS and XLSX image handler refactoring

## [0.2.14] - 2026-02-12

### Fixed
- **Chunking**: Enhance `clean_chunks` to merge page-marker-only chunks with next chunk (solves skipped page numbers)

## [0.2.13] - 2026-02-08

### Added
- **Chunking**: Support for nested tables (tables within tables within tables) in protected region detection

## [0.2.12] - 2026-02-05

### Fixed
- **PDF**: Adjust Y gap threshold for table merging in `TableDetectionEngine` to prevent merging of separate tables

## [0.2.11] - 2026-02-02

### Changed
- **PDF**: Refactor import statements in `pdf_table_detection.py`

## [0.2.1] - 2026-01-30

### Fixed
- **PDF**: Enhance text extraction logic to handle table region extraction duplication problem

## [0.2.0] - 2026-01-28

### Changed
- Improve file extension handling in `DocumentProcessor`
- Major version bump: stabilization of core API

## [0.1.5x] - 2026-01-24 ~ 2026-01-27

### Added
- **PDF**: CJK compatibility handling and fragmented text reconstruction
- **Excel**: Table processing with context extraction and improved chunking logic (respects `chunk_size`)
- **Chunking**: Enhanced chunking logic for handling chunk size constraints

### Fixed
- **PDF**: Table quality validation criteria adjustment for paragraph text detection

## [0.1.4] - 2026-01-22

### Changed
- Refactor: Adjust validation criteria for paragraph text detection in `TableQualityValidator`
- Improve comments and documentation across processors (Korean → English)

## [0.1.2] - 2026-01-20

### Added
- **BedrockOCR**: AWS Bedrock Vision model support for OCR processing
  - Supports Claude 3.5 Sonnet and other Bedrock vision models
  - Full AWS credential configuration (access key, secret key, session token, region)
  - Configurable timeouts and retry settings
- **ImageFileHandler**: New handler for standalone image files (jpg, png, gif, bmp, webp)
  - Automatically uses OCR engine when available
  - Returns image tag format when OCR is not configured for later processing
- **PageTagProcessor**: Centralized page/slide/sheet tag processing system
  - Unified tag generation across all document handlers
  - Configurable tag prefixes and suffixes
- **Image pattern support for OCR**: Custom image tag patterns now passed to OCR engine
  - `ImageProcessor.get_pattern_string()` method for regex pattern generation
  - `BaseOCR.set_image_pattern()` and `set_image_pattern_from_string()` methods
  - OCR engines now recognize custom image tag formats

### Changed
- **DocumentProcessor**: OCR engine setter now invalidates handler registry for proper refresh
- **Handler registry**: ImageFileHandler automatically registered with OCR engine support
- **QUICKSTART.md**: Complete rewrite with comprehensive documentation
  - 3-stage processing pipeline documentation (File → Text → OCR → Chunks)
  - Detailed OCR configuration guide for all 5 engines
  - Tag customization examples (image, page, slide, sheet)
  - Complete API reference with all parameters

### Improved
- All Korean comments and docstrings in `img_processor.py` converted to English
- Enhanced OCR integration with custom pattern matching support
- Better separation of concerns with PageTagProcessor

## [0.1.0] - 2026-01-19

### Added
- Initial release of xgen_doc2chunk
- Multi-format document support (PDF, DOCX, DOC, XLSX, XLS, PPTX, PPT, HWP, HWPX)
- Intelligent text extraction with structure preservation
- Table detection and extraction with HTML formatting
- OCR integration (OpenAI, Anthropic, Google Gemini, vLLM)
- Smart chunking with semantic awareness
- Metadata extraction
- Support for 20+ code file formats
- Korean document support (HWP, HWPX)

### Features
- `DocumentProcessor` class for easy document processing
- Configurable chunk size and overlap
- Protected regions for code blocks
- Pluggable OCR engine architecture
- Automatic encoding detection for text files
- Chart and image extraction from Office documents

[0.2.26]: https://github.com/master0419/doc2chunk/compare/v0.2.25...v0.2.26
[0.2.25]: https://github.com/master0419/doc2chunk/compare/v0.2.24...v0.2.25
[0.2.24]: https://github.com/master0419/doc2chunk/compare/v0.2.23...v0.2.24
[0.2.23]: https://github.com/master0419/doc2chunk/compare/v0.2.22...v0.2.23
[0.2.22]: https://github.com/master0419/doc2chunk/compare/v0.2.21...v0.2.22
[0.2.21]: https://github.com/master0419/doc2chunk/compare/v0.2.20...v0.2.21
[0.2.20]: https://github.com/master0419/doc2chunk/compare/v0.2.18...v0.2.20
[0.2.18]: https://github.com/master0419/doc2chunk/compare/v0.2.17...v0.2.18
[0.2.17]: https://github.com/master0419/doc2chunk/compare/v0.2.14...v0.2.17
[0.2.14]: https://github.com/master0419/doc2chunk/compare/v0.2.13...v0.2.14
[0.2.13]: https://github.com/master0419/doc2chunk/compare/v0.2.12...v0.2.13
[0.2.12]: https://github.com/master0419/doc2chunk/compare/v0.2.11...v0.2.12
[0.2.11]: https://github.com/master0419/doc2chunk/compare/v0.2.1...v0.2.11
[0.2.1]: https://github.com/master0419/doc2chunk/compare/v0.2.0...v0.2.1
[0.2.0]: https://github.com/master0419/doc2chunk/compare/v0.1.5...v0.2.0
[0.1.5x]: https://github.com/master0419/doc2chunk/compare/v0.1.4...v0.1.5
[0.1.4]: https://github.com/master0419/doc2chunk/compare/v0.1.2...v0.1.4
[0.1.2]: https://github.com/master0419/doc2chunk/compare/v0.1.0...v0.1.2
[0.1.0]: https://github.com/master0419/doc2chunk/releases/tag/v0.1.0
