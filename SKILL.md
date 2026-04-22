---
name: hwpx
description: "한글 문서(.hwp/.hwpx/OWPML) 편집·추출·자동화 스킬. '한글 문서 편집해줘', 가정통신문·공문·한글 양식 작성, HWP/HWPX 편집, 한글 파일/OWPML 분석, 플레이스홀더 치환, 문서 자동화, 레거시 HWP 파싱, 문서 비교, 폼 추출/자동입력 요청이면 이 스킬을 반드시 사용하세요."
---

# hwpx (HWP / HWPX / OWPML)

한글 문서 작업에는 두 가지 도구를 목적에 따라 조합한다.

| 도구 | 포맷 | 주 용도 |
|------|------|---------|
| **kordoc** (Node.js) | `.hwp` `.hwpx` `.hwpml` `.pdf` `.docx` `.xlsx` | 읽기·파싱·추출·비교·폼 추출·MCP 서버 |
| **python-hwpx** (Python) | `.hwpx` | 새 문서 생성·편집·플레이스홀더 치환·저장 |
| **HwpxReport** (Python) | `.hwpx` | 보고서·분석문서 구조화 생성 (XML 불필요) |
| **HwpCom** (Python + COM) | `.hwp` `.hwpx` `.pdf` `.docx` | 한컴오피스 설치 환경에서 가장 빠르고 오류 없는 생성·편집·포맷 변환 |

- kordoc 레포: `https://github.com/chrisryugj/kordoc`
- python-hwpx 버전: `python-hwpx 2.8+`
- 상세 python-hwpx API는 [`references/api.md`](references/api.md)에서 확인한다.
- HwpxReport API는 [`references/api.md`](references/api.md)의 **HwpxReport** 섹션에서 확인한다.

---

## 설치

### kordoc (Node.js)

```bash
npm install -g kordoc      # CLI 전역 설치
# 또는 npx kordoc 로 바로 실행
```

MCP 서버로 Claude Code에 통합:

```bash
kordoc-mcp                 # stdio MCP 서버 실행
```

`~/.claude/settings.json`에 MCP 서버 등록:

```json
{
  "mcpServers": {
    "kordoc": {
      "command": "kordoc-mcp"
    }
  }
}
```

### python-hwpx (Python)

```bash
pip install -U python-hwpx lxml
```

### HwpCom (한컴오피스 COM 자동화, Windows)

한컴오피스가 설치된 Windows 환경에서 가장 빠르고 오류 없는 경로.
한글 엔진이 직접 저장하므로 OWPML 스키마 오류가 구조적으로 발생하지 않는다.

```bash
pip install pywin32
```

첫 실행 시 보안 경고를 막기 위해 `FilePathCheckerModule`이 자동 등록된다. 등록이
실패하면 `SetMessageBoxMode` 폴백이 적용된다.

---

## 빠른 의사결정

### 한컴오피스가 설치된 Windows에서 hwpx를 빠르게·오류 없이 만든다

→ **HwpCom (COM 자동화)** 를 최우선 사용한다. 한글이 직접 저장하므로 OWPML 스키마
오류가 구조적으로 불가능하고, python-hwpx보다 복잡한 레이아웃(헤더/푸터·스타일·
이미지·표 복합 구조)에서 훨씬 안정적이다.

```python
import sys
sys.path.insert(0, r"C:\Users\User\.claude\skills\hwpx-skill\scripts")
from hwp_com import HwpCom, create_hwpx

# 1) 한 줄 생성
create_hwpx("안녕하세요\n두 번째 문단", r"C:\out\hello.hwpx")

# 2) 편집·저장
with HwpCom(visible=False) as hwp:
    hwp.new()
    hwp.insert_text("제목\n\n본문입니다.")
    hwp.save_as(r"C:\out\doc.hwpx", fmt="HWPX")

# 3) docx → hwpx 변환 (템플릿을 Word로 만들고 한번에 변환)
with HwpCom() as hwp:
    hwp.convert(r"C:\in\draft.docx", r"C:\out\final.hwpx", dst_fmt="HWPX")

# 4) 템플릿 플레이스홀더 치환 (표 셀 포함 전역 치환)
with HwpCom() as hwp:
    hwp.open(r"C:\tpl\template.hwpx")
    hwp.replace_all("{이름}", "홍길동")
    hwp.replace_all("{날짜}", "2026-04-22")
    hwp.save_as(r"C:\out\filled.hwpx", fmt="HWPX")
```

- 스크립트: [`scripts/hwp_com.py`](scripts/hwp_com.py)
- 요구사항: Windows + 한컴오피스 설치 + `pip install pywin32`
- 헤드리스로 돌리려면 `HwpCom(visible=False)` (기본값).
- 보안 모듈 등록이 실패해도 자동으로 `SetMessageBoxMode` 폴백이 적용된다.

### 파일을 읽거나 파싱한다

→ **kordoc** 사용.

```bash
kordoc document.hwp          # HWP → 마크다운
kordoc document.hwpx         # HWPX → 마크다운
kordoc document.hwp --format json   # JSON 구조 출력
kordoc document.hwp --pages 1-3     # 페이지 범위
```

또는 Node.js API:

```js
import { parse } from 'kordoc'
const result = await parse('document.hwp')   // 자동 포맷 감지
console.log(result.markdown)
```

### 레거시 `.hwp` (바이너리) 파일을 다룬다

→ **kordoc만** 가능. python-hwpx는 `.hwpx`(OWPML)만 지원한다.

```bash
kordoc legacy.hwp
```

### 보고서·분석문서를 구조화해서 만든다

→ **HwpxReport 빌더** 사용. XML을 직접 다루지 않아 AI 생성 오류가 없다.

```python
import sys; sys.path.insert(0, "path/to/hwpx-skill/scripts")
from hwpx_report import HwpxReport

report = HwpxReport("제목", subtitle="부제목", meta="날짜·출처")
report.heading1("1. 개요")
report.body("본문...")
report.table(["열1", "열2"], [["값A", "값B"]])
report.key_value_table({"항목": "내용"})
report.bullet(["항목1", "항목2"])
report.numbered(["순서1", "순서2"])
report.save("결과.hwpx")
```

예제: [`examples/04_report_builder.py`](examples/04_report_builder.py)

### 새 문서를 만들거나 HWPX를 편집한다

→ **python-hwpx** 사용 (보고서 구조가 필요 없는 단순 편집).

`HwpxDocument.new()`로 시작하거나 기존 파일을 열어 문단·표를 수정하고 `save_to_path(path)`로 저장한다.  
예제: [`examples/01_create_and_save.py`](examples/01_create_and_save.py)

### 표 포함 전역 플레이스홀더 치환

→ **python-hwpx** + 번들 스크립트 사용.

```bash
python scripts/zip_replace_all.py input.hwpx output.hwpx \
  --replace "{기관명}=OO구청" "{담당자}=홍길동" --auto-fix-ns
```

### 폼 필드를 추출한다

→ **kordoc** 사용.

```bash
kordoc parse-form template.hwpx        # 필드 목록 출력 (dry-run)
```

Node.js API:

```js
import { parseForm } from 'kordoc'
const fields = await parseForm('template.hwpx')
console.log(fields)
```

### 폼을 자동으로 채운다

→ **kordoc** 사용.

```bash
kordoc fill template.hwpx output.hwpx \
  --values '{"이름":"홍길동","날짜":"2026-04-17"}'
```

또는 JSON 파일로:

```bash
kordoc fill template.hwpx output.hwpx --values-file data.json
```

### 두 문서를 비교한다

→ **kordoc** 사용.

```bash
kordoc compare old.hwpx new.hwpx
```

Node.js API:

```js
import { compareDocuments } from 'kordoc'
const diff = await compareDocuments('old.hwpx', 'new.hwpx')
console.log(diff.markdown)
```

### 디렉터리를 감시해 자동 변환한다

→ **kordoc watch** 사용.

```bash
kordoc watch ./incoming --out ./converted --webhook http://localhost:3000/hook
```

### 텍스트만 빠르게 추출한다 (Python 경로)

→ 번들 스크립트 사용.

```bash
python scripts/text_extract.py input.hwpx
python scripts/text_extract.py input.hwpx --format json --include-nested --out output.json
```

### 문서 구조를 조사한다 (Python 경로)

→ `ObjectFinder`를 사용한다. 예제: [`examples/02_extract_and_inspect.py`](examples/02_extract_and_inspect.py)

---

## kordoc MCP 도구 (Claude Code 통합 시)

kordoc-mcp 서버가 등록되어 있으면 아래 8개 도구를 직접 호출할 수 있다.

| 도구 | 설명 |
|------|------|
| `parse_document` | 한글/Word/PDF 문서를 마크다운으로 변환 |
| `detect_format` | magic bytes로 파일 포맷 감지 |
| `parse_metadata` | 메타데이터 빠른 추출 (50MB 제한) |
| `parse_pages` | 특정 페이지·섹션 범위만 처리 |
| `parse_table` | 인덱스로 특정 표만 추출 |
| `compare_documents` | 두 버전 간 diff 생성 |
| `parse_form` | 폼 필드를 JSON으로 구조화 |
| `fill_form` | 템플릿 문서에 값 자동 입력 |

---

## 작업 패턴

### 보고서·분석 문서 작성 (HwpxReport 빌더)

AI가 데이터를 분석한 뒤 HWPX로 출력하는 경우 이 패턴을 사용한다.
XML을 직접 생성하지 않으므로 네임스페이스 오류가 발생하지 않는다.

```python
import sys
from pathlib import Path
sys.path.insert(0, str(Path("hwpx-skill/scripts")))  # 스킬 경로 조정
from hwpx_report import HwpxReport

report = HwpxReport(title="보고서 제목", subtitle="부제목", meta="출처·날짜")
report.heading1("1. 섹션")
report.heading2("1-1. 소섹션")
report.body("본문 내용")
report.bullet(["항목1", "항목2"])
report.numbered(["순서1", "순서2"])
report.table(["열1", "열2", "열3"], [["A", "B", "C"], ["D", "E", "F"]])
report.key_value_table({"키": "값", "항목": "내용"})
report.blank()
report.divider()
report.save("결과.hwpx")
```

관련 파일:
- [`scripts/hwpx_report.py`](scripts/hwpx_report.py) — HwpxReport 빌더 모듈
- [`examples/04_report_builder.py`](examples/04_report_builder.py) — 피지컬AI 보고서 전체 예제
- [`references/api.md`](references/api.md) — HwpxReport API 레퍼런스

### 가정통신문·공문·한글 양식 작성

1. 새 파일이면 `HwpxDocument.new()`로 시작한다.
2. 기존 양식을 채우는 작업이면 kordoc으로 폼 필드를 먼저 확인하고, 채우기는 `kordoc fill` 또는 python-hwpx로 처리한다.
3. 표 셀 입력은 `doc.add_table(...)` 반환값에서 `set_cell_text(...)`를 호출한다.
4. 저장은 `save_to_path(path)`를 사용한다. `save()`는 deprecated다.

관련 예제:
- [`examples/01_create_and_save.py`](examples/01_create_and_save.py)
- [`references/api.md`](references/api.md)

### 레거시 HWP 문서 처리 파이프라인

레거시 `.hwp`는 OLE2 바이너리 컨테이너다. python-hwpx로는 직접 편집이 불가능하므로 kordoc으로 마크다운·JSON으로 변환 후 작업한다.

```bash
# 1. 파싱 및 마크다운 추출
kordoc legacy.hwp --out converted.md

# 2. 필요시 HWPX로 재생성 (python-hwpx)
python examples/01_create_and_save.py
```

DRM/암호화된 `.hwp`는 kordoc이 거부하므로 한컴오피스에서 직접 해제 후 처리한다.

### 플레이스홀더 치환 전략

- **본문 런(run) 수준 치환만 필요하다**  
  `replace_text_in_runs()`를 사용한다.

- **표 셀까지 포함한 전역 치환이 필요하다**  
  `scripts/zip_replace_all.py`를 사용한다. `mimetype` 엔트리를 `ZIP_STORED`로 유지하고 임시 파일로 안전하게 처리한다.

- **치환 키에 XML 조각이 들어 있다**  
  `<`, `>`, `</`가 포함된 치환 키는 문서를 깨뜨릴 수 있다. 텍스트 플레이스홀더로 바꾼 뒤 치환한다.

관련 예제:
- [`scripts/zip_replace_all.py`](scripts/zip_replace_all.py)
- [`examples/03_template_replace.py`](examples/03_template_replace.py)

### 불안정한 영역

- `set_header_text()`와 `set_footer_text()`는 문서/버전 조합에 따라 레이아웃이 흔들릴 수 있다.
- DRM/암호화된 HWP 파일은 kordoc이 자동 감지하고 거부한다.
- 자동화 파이프라인에서는 결과 파일을 반드시 검수한다.
- 헤더/푸터가 문제를 일으키면 템플릿에서 고정하고 본문·표·메모만 자동화한다.

---

## 번들 리소스 (python-hwpx)

- [`references/api.md`](references/api.md) — `HwpxDocument`, `HwpxReport`, `TextExtractor`, `ObjectFinder`, `HwpxPackage` API 레퍼런스
- [`scripts/hwp_com.py`](scripts/hwp_com.py) — **HwpCom** (한컴오피스 COM 자동화: 생성·편집·포맷 변환, Windows 전용)
- [`scripts/hwpx_report.py`](scripts/hwpx_report.py) — **HwpxReport 빌더** (보고서·분석문서 구조화 생성)
- [`scripts/text_extract.py`](scripts/text_extract.py) — 원커맨드 텍스트 추출 CLI
- [`scripts/zip_replace_all.py`](scripts/zip_replace_all.py) — 표 포함 전역 치환 CLI
- [`scripts/fix_namespaces.py`](scripts/fix_namespaces.py) — ZIP-level 수정 후 namespace 정리
- [`examples/01_create_and_save.py`](examples/01_create_and_save.py) — 새 문서 생성·저장
- [`examples/02_extract_and_inspect.py`](examples/02_extract_and_inspect.py) — 텍스트 추출·구조 조사
- [`examples/03_template_replace.py`](examples/03_template_replace.py) — 템플릿 치환 전체 파이프라인
- [`examples/04_report_builder.py`](examples/04_report_builder.py) — **HwpxReport 보고서 생성 전체 예제**

---

## 실행 전 체크리스트

- `.hwp` (레거시 바이너리) 파일이면 kordoc을 먼저 시도한다.
- `.hwpx` 편집/생성이면 `python-hwpx`와 `lxml`이 설치되어 있는지 확인한다.
- 결과 파일을 덮어쓸 때는 `--backup`을 사용한다.
- DRM 파일은 kordoc이 거부 메시지를 반환하므로 한컴오피스에서 먼저 해제한다.
- 자동화 결과물은 가능한 한 한 번 다시 열어 검수한다.
- API 세부 옵션이나 최신 시그니처가 필요하면 항상 [`references/api.md`](references/api.md)를 먼저 읽는다.
