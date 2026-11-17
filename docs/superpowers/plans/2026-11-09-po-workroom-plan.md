# PO 작업실 1차판 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Claude Code 프로젝트 「PO 작업실」 — Claude 가 양식이 제각각인 PO PDF 를 읽어 추출 JSON 을 쓰고, 작은 파이썬 스크립트가 검산 · 마크업 계산(반올림 없음) · 결과 4가지(파일 1 · 파일 2 · PO 값 장부 · 마크업 값 장부)를 만든다.

**Architecture:** 저장소 `C:\dev\po-workroom` = Code 탭 프로젝트 = 예약 작업 실행 폴더. 회사 자료는 저장소 밖 데이터 폴더(기본 `C:\PO작업실`). 패키지 `workroom` 의 CLI(`uv run python -m workroom <명령>`)가 모든 계산 · 쓰기 · 판정을 하고, 스킬(`.claude/skills/*`)이 Claude 의 읽기 · 실행 순서를 정한다.

**Tech Stack:** Python ≥3.13 (uv), openpyxl, PyYAML, pytest, reportlab(dev, 가짜 PDF 만들기 전용).

**Spec:** `docs/superpowers/specs/2026-11-09-po-workroom-design.md` (이하 「설계」). 옛 프로그램 참고: `C:\dev\office-automation-kr\app\markup.py`(마크업표 규칙 정본) · `app\ledger.py`(`amount_format`) · `app\outputs.py`(`excel_digit_problem`). **읽기만 하고 고치지 않는다.**

## Global Constraints

- 어떤 금액 · 수량 · 율도 반올림하지 않는다. 계산은 `Decimal`, 정밀도 60, `Inexact` 트랩(정확하지 않으면 예외). `float` 를 거치지 않는다.
- 엑셀 숫자 칸은 유효 15자리(`EXCEL_DIGITS = 15`)까지. 넘는 값이 결과에 들어가면 그 PO 는 확인필요, 파일을 쓰지 않는다. 글자로 쓰는 대안 없음.
- 숫자 칸 표시 형식은 값의 소수 자리를 전부 보인다: 소수 ≤2 → `#,##0.00`, 그보다 많으면 `#,##0.` + 0 × 자리 수. 수량 · 율처럼 돈이 아닌 정수는 일반 서식. 날짜 `yyyy-mm-dd`, 일시 `yyyy-mm-dd hh:mm:ss`.
- 마크업: 차감 값 = 값 × (100 − 율) ÷ 100. 율 0~10. Installation fee = PO 합계 − 차감 금액 합. 파일 2 Total = PO 합계.
- 사용자 메시지 · 주석 · 커밋은 쉬운 한국어. 코드 식별자만 영어. 커밋 첫 줄 「작업번호 제목」, 끝에 `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`.
- 회사명 · 실제 고객명 · 실제 양식 · 개인정보를 코드 · 샘플 · 문서 · 커밋에 쓰지 않는다. 샘플은 가짜 ACME. 대표 이름의 영문 머리글자 두 글자를 어디에도 쓰지 않는다.
- 저장소에 PDF · xlsx 를 커밋하지 않는다(가짜 자료는 시험 중 tmp 에 만든다).
- Python 은 uv 로만. 전역 pip 금지. 완료 전 `uv run pytest` 전체 녹색.
- 데이터 폴더: OneDrive 경로(경로에 `OneDrive` 포함) · 네트워크(`\\` 로 시작) · 상대 경로 거절.

## Review Focus

1. 금액 글자 모양이 여러 가지(`$1,234.50`, `USD 1,234.50`, `1 234.50`, `1.234,50`, `(12.00)`) — 정상 모양만 정확히 읽고, 애매한 모양은 확인필요(절대 다른 값으로 읽지 않음). → Task 1 `test_parse_amount_*`
2. 장부나 결과 파일이 엑셀에 열려 있음 — 그 PO 는 보류, 어떤 파일 · 장부 줄도 반쯤 쓰지 않음. → Task 6 `test_locked_ledger_holds_without_partial_write`
3. 같은 PDF 를 다른 이름으로 다시 저장해 입력 폴더에 넣음 — 지문이 같아 다시 처리하지 않음. → Task 5 `test_pending_skips_same_content_other_name`
4. 마크업표 파트넘버의 대소문자 · 앞뒤 공백 · 숫자 칸(12345.0) 차이 — 같은 파트로 맞춤. → Task 2 `test_part_key_*`
5. 확인필요였던 PO — 다음 날 또는 마크업표 · 설정 · 고객메모가 바뀌면 다시 대기목록에 오고, 같은 날 같은 조건이면 오지 않음. → Task 5 `test_pending_retry_*`

---

## 파일 구조

```
pyproject.toml · .gitignore · README.md · CLAUDE.md · 설치.ps1
workroom/__init__.py
workroom/__main__.py        CLI 진입(명령 분기만)
workroom/numbers.py         금액 글자 읽기 · 정확 계산 · 자리 수 · 표시 형식
workroom/markup.py          마크업표 읽기 · 율 적용
workroom/extraction.py      추출 JSON 읽기 · 모양 검사
workroom/compute.py         검산 + 마크업 계산 → Result
workroom/config.py          데이터 폴더 위치 · 작업실설정.yaml
workroom/records.py         지문 · 처리기록.csv · 대기목록 판정
workroom/excel_out.py       파일 1 · 2 쓰기, 장부 두 개 덧붙이기 · 줄 지우기, 잠김 검사
workroom/process.py         한 PO 처리 · 다시처리(위 모듈 조합)
workroom/samples.py         가짜 ACME PO PDF 만들기(reportlab, dev)
tests/test_*.py
.claude/settings.json
.claude/skills/po-process/SKILL.md · references/extraction-rules.md
.claude/skills/po-reprocess/SKILL.md
.claude/skills/markup-check/SKILL.md
.claude/skills/customer-po-learn/SKILL.md
```

---

### Task 1: 프로젝트 뼈대와 숫자 모듈

**Files:**
- Create: `pyproject.toml`, `.gitignore`, `workroom/__init__.py`, `workroom/numbers.py`, `tests/test_numbers.py`

**Interfaces:**
- Produces:
  - `class AmountError(ValueError)` — 메시지는 쉬운 한국어(사용자에게 그대로 보임)
  - `parse_amount(text: str) -> Decimal`
  - `exact(compute: Callable[[], Decimal]) -> Decimal` — 정밀도 60, Inexact 트랩
  - `significant_digits(value: Decimal) -> int`
  - `EXCEL_DIGITS = 15`
  - `display_format(value: Decimal, money: bool) -> str | None` — None = 일반 서식
  - `DATE_FORMAT = "yyyy-mm-dd"`, `DATETIME_FORMAT = "yyyy-mm-dd hh:mm:ss"`

- [ ] **Step 1: 뼈대.** `pyproject.toml`: name `po-workroom`, `requires-python = ">=3.13"`, dependencies `openpyxl`, `pyyaml`; dependency-group dev `pytest`, `reportlab`; `[tool.pytest.ini_options] testpaths=["tests"] pythonpath=["."]`. `.gitignore`: `.venv/`, `__pycache__/`, `작업실위치.txt`, `.claude/settings.local.json`, `*.pdf`, `*.xlsx`, `.superpowers/`. `git add` 후 `uv sync`.

- [ ] **Step 2: 실패하는 시험 작성** (`tests/test_numbers.py`)

```python
from decimal import Decimal
import pytest
from workroom.numbers import parse_amount, AmountError, significant_digits, display_format, exact

@pytest.mark.parametrize("text,expected", [
    ("1,234.50", Decimal("1234.50")), ("$1,234.50", Decimal("1234.50")),
    ("USD 1,234.50", Decimal("1234.50")), ("US$ 9,875.00", Decimal("9875.00")),
    (" 18 ", Decimal("18")), ("0.3745", Decimal("0.3745")), ("€ 12.5", Decimal("12.5")),
])
def test_parse_amount_accepts_plain_forms(text, expected):
    assert parse_amount(text) == expected and str(parse_amount(text)) == str(expected)

@pytest.mark.parametrize("text", ["1.234,50", "1 234.50", "(12.00)", "-5", "12.3.4", "", "abc", "1,23.4", "12e3"])
def test_parse_amount_rejects_ambiguous(text):
    with pytest.raises(AmountError):
        parse_amount(text)

def test_parse_amount_keeps_trailing_zeros():
    assert str(parse_amount("9,875.00")) == "9875.00"

def test_significant_digits():
    assert significant_digits(Decimal("9578.7500")) == 6      # 앞뒤 0 은 세지 않음
    assert significant_digits(Decimal("123456789012.3456")) == 16

def test_display_format_shows_every_place():
    assert display_format(Decimal("1234.5"), money=True) == "#,##0.00"
    assert display_format(Decimal("22632.525"), money=True) == "#,##0.000"
    assert display_format(Decimal("18"), money=False) is None
    assert display_format(Decimal("2.5"), money=False) == "0.0"

def test_exact_raises_when_inexact():
    with pytest.raises(Exception):
        exact(lambda: Decimal(1) / Decimal(3))
```

- [ ] **Step 3: 실패 확인.** Run: `uv run pytest tests/test_numbers.py -v` · Expected: FAIL (ModuleNotFoundError).

- [ ] **Step 4: 구현.** `parse_amount`: 앞뒤 공백과 통화 표시(`$`, `US$`, `USD`, `€`, `EUR`, `₩`, `KRW`, 그 사이 공백)를 뗀 뒤 정규식 `^\d{1,3}(,\d{3})*(\.\d+)?$|^\d+(\.\d+)?$` 에 맞을 때만 콤마를 빼고 `Decimal(text)`. 음수 · 괄호 · 지수 · 공백 천 단위 · 콤마 소수는 `AmountError("금액 '…' 를 정확히 읽을 수 없습니다")`. `display_format`: 돈이면 소수 ≤2 → `#,##0.00` 아니면 `#,##0.` + "0"×자리; 돈이 아니면 정수 → None, 소수 → `"0." + "0"×자리`. `significant_digits` 는 옛 `app/markup.py:_significant` 와 같은 정의.

- [ ] **Step 5: 통과 확인.** Run: `uv run pytest tests/test_numbers.py -v` · Expected: PASS.

- [ ] **Step 6: 커밋** `git add -A && git commit -m "1 뼈대와 숫자 모듈"` (+ Co-Authored-By 줄).

---

### Task 2: 마크업표

**Files:**
- Create: `workroom/markup.py`, `tests/test_markup.py`

**Interfaces:**
- Consumes: `numbers.exact`
- Produces:
  - `MARKUP_FILE = "마크업표.xlsx"`, `PART_COLUMN = "파트넘버"`, `RATE_COLUMN = "마크업%"`, `MAX_RATE = Decimal(10)`
  - `class MarkupError(Exception)`
  - `part_key(value) -> str`
  - `load_markup(path: Path) -> dict[str, Decimal]` — 열쇠 part_key, 값 율(3 = 3%)
  - `deduct(value: Decimal, rate: Decimal) -> Decimal` — value × (100 − rate) ÷ 100, exact
  - `write_example_markup(path: Path) -> None` — 가짜 ACME 파트 8줄(옛 `EXAMPLE_ROWS` 와 같은 값)

옛 `app/markup.py` 의 `markup_from_bytes` · `_rate` · `is_percent_format` · `_plain` 규칙을 그대로 옮긴다(정본). 반올림자리 열은 없다.

- [ ] **Step 1: 실패하는 시험** — 시험 안에서 openpyxl 로 tmp 마크업표를 만든다(헬퍼 `make_markup(tmp_path, rows, formats=None)`).

```python
def test_part_key_ignores_case_and_spaces():
    assert part_key("  vts-cdu-300 ") == part_key("VTS-CDU-300")
def test_part_key_numeric_cell():
    assert part_key(12345.0) == "12345"
def test_rates_text_and_percent(tmp_path):      # "3" · "3%" · 퍼센트 서식 0.03 → 모두 3
    ...; assert table[part_key("A")] == Decimal("3") and table[part_key("B")] == Decimal("3") and table[part_key("C")] == Decimal("3")
def test_rate_below_one_without_percent_rejected(tmp_path):   # 0.03(서식 없음) → MarkupError, 메시지에 "0.5%"
def test_rate_over_ten_rejected(tmp_path):                    # 10.5 → MarkupError
def test_duplicate_part_rejected(tmp_path):                   # "A" 와 " a" → MarkupError, 메시지에 "한 파트는 한 줄만"
def test_missing_header_rejected(tmp_path):                   # 머리글 "Part" → MarkupError
def test_extra_columns_ignored(tmp_path):                     # 비고 열 있어도 정상
def test_deduct_three_percent():
    assert deduct(Decimal("9875.00"), Decimal("3")) == Decimal("9578.7500")
def test_deduct_zero_percent():
    assert deduct(Decimal("950"), Decimal("0")) == Decimal("950")
```

- [ ] **Step 2: 실패 확인** `uv run pytest tests/test_markup.py -v` → FAIL.
- [ ] **Step 3: 구현** (위 Interfaces).
- [ ] **Step 4: 통과 확인** → PASS.
- [ ] **Step 5: 커밋** `"2 마크업표"`.

---

### Task 3: 추출 JSON

**Files:**
- Create: `workroom/extraction.py`, `tests/test_extraction.py`

**Interfaces:**
- Consumes: `numbers.parse_amount`, `AmountError`
- Produces:
  - `class ExtractionError(ValueError)` — 사유 글자
  - `@dataclass Line: no: int, part: str, desc: str, qty: Decimal, price: Decimal, amount: Decimal`
  - `@dataclass Extraction: source: str, fingerprint: str, po_no: str, date_text: str, date: datetime.date | None, customer: str, currency: str, lines: list[Line], total: Decimal, others: list[tuple[str, Decimal]], extra: dict[str, str], memo: str`
  - `@dataclass Unreadable: source: str, fingerprint: str, reason: str`
  - `load_extraction(path: Path) -> Extraction | Unreadable`
  - `SCHEMA_EXAMPLE: dict` — 스킬 문서에 그대로 싣는 예시

**JSON 모양 (정본, 키는 한국어):**

```json
{
  "원본파일": "ACME_PO_1001.pdf",
  "원본지문": "<sha256 hex 64자>",
  "읽기상태": "읽음",
  "읽지못한이유": "",
  "PO번호": "PO-1001",
  "발주일_원문": "Nov 3, 2026",
  "발주일": "2026-11-03",
  "고객명": "ACME Cooling",
  "통화": "USD",
  "품목": [
    {"파트넘버": "VTS-CDU-300", "품명": "Coolant unit", "수량": "18", "단가": "9,875.00", "금액": "177,750.00"}
  ],
  "PO합계": "177,750.00",
  "기타금액": [{"이름": "Freight", "금액": "120.00"}],
  "납기": "", "납품처": "", "담당": "",
  "메모": ""
}
```

- `읽기상태` 는 `"읽음"` 또는 `"읽지 못함"`. 읽지 못함이면 `원본파일` · `원본지문` · `읽지못한이유` 만 본다 → `Unreadable`.
- 필수: 원본파일 · 원본지문(64자 16진) · PO번호 · 발주일_원문 · 고객명 · 통화 · 품목(1줄 이상, 각 줄 5칸) · PO합계. `발주일` 은 비어도 되고, 있으면 `YYYY-MM-DD` 실제 날짜여야 한다. `기타금액` 없으면 빈 목록. 납기 · 납품처 · 담당은 `extra` 로.
- 수량 > 0, 단가 ≥ 0, 금액 ≥ 0 (parse_amount 가 음수를 막음; 수량 0 은 사유 「수량이 0 입니다」).
- 줄번호 `no` 는 1부터 품목 순서.

- [ ] **Step 1: 실패하는 시험** — 헬퍼 `write_json(tmp_path, **overrides)` 로 위 예시를 바꿔 가며:
  - `test_valid_extraction_loads` — po_no, lines[0].amount == Decimal("177750.00"), date == date(2026,11,3)
  - `test_unreadable_returns_reason`
  - `test_missing_required_field_names_field` — 고객명 빠짐 → ExtractionError, 메시지에 "고객명"
  - `test_bad_amount_names_line` — 2번째 줄 금액 "1.234,50" → 메시지에 "2번째 품목"
  - `test_bad_iso_date_rejected` — "2026-13-01"
  - `test_empty_iso_date_allowed` — date is None, date_text 유지
  - `test_zero_qty_rejected`
  - `test_bad_fingerprint_rejected` — 63자
  - `test_not_json_rejected` — 깨진 파일 → ExtractionError("추출 파일이 JSON 이 아닙니다…")
- [ ] **Step 2: 실패 확인** → FAIL. **Step 3: 구현.** **Step 4: 통과.** **Step 5: 커밋** `"3 추출 JSON"`.

---

### Task 4: 검산과 계산

**Files:**
- Create: `workroom/compute.py`, `tests/test_compute.py`

**Interfaces:**
- Consumes: `Extraction`, `Line`, `markup.deduct`, `markup.part_key`, `numbers.exact`, `numbers.significant_digits`, `EXCEL_DIGITS`
- Produces:
  - `@dataclass DeductLine: line: Line, rate: Decimal, in_table: bool, price: Decimal, amount: Decimal`
  - `@dataclass Result: ex: Extraction, deducted: list[DeductLine], fee: Decimal, zero_parts: list[str]`
  - `check(ex: Extraction) -> list[str]` — 검산 사유 목록(빈 목록 = 통과)
  - `compute(ex: Extraction, table: dict[str, Decimal]) -> Result`
  - `digit_problems(result: Result) -> list[str]` — 15자리 초과 칸 사유(값은 넣지 않고 「n번째 품목 차감 단가 17자리」)

검산(`check`, 설계 6절 1~4): ① 줄마다 수량 × 단가 = 금액(아니면 「n번째 품목: 수량 × 단가가 금액과 다릅니다」) ② 금액 합 = PO 합계(「품목 금액 합과 PO 합계가 다릅니다」) ③ 기타금액이 있으면 「PO 에 품목이 아닌 금액(Freight 등)이 있어 만들지 않습니다」. 중복 PO번호는 Task 7 에서(처리기록이 필요).

- [ ] **Step 1: 실패하는 시험**

```python
def test_check_passes_good_po(): assert check(ex_good()) == []
def test_check_line_mismatch(): ...  # 18 × 9875.00 ≠ 177750.01 → 사유에 "1번째 품목"
def test_check_total_mismatch(): ...
def test_check_other_amounts(): ...   # 기타금액 Freight → 사유에 "Freight"
def test_compute_known_values():
    # 옛 프로그램 실사용 확인 값: PO 4줄 합 111,590 → 차감 94,090 · 7,252 · 6,052.8 · 950, fee 3,245.2
    r = compute(ex_four_lines(), table_four())
    assert [d.amount for d in r.deducted] == [Decimal("94090"), Decimal("7252"), Decimal("6052.8"), Decimal("950")]
    assert r.fee == Decimal("3245.2")
    assert sum(d.amount for d in r.deducted) + r.fee == r.ex.total
def test_compute_missing_part_is_zero_and_listed():
    r = compute(ex_good(), {}); assert r.deducted[0].rate == 0 and not r.deducted[0].in_table and r.zero_parts == ["VTS-CDU-300"]
def test_digit_problems_flags_over_fifteen(): ...  # 단가 "123456789012.345" × 3% → 사유 1개
```

`ex_four_lines()`: 금액 97,000 · 7,400 · 6,240 · 950 (율 3 · 2 · 3 · 0), 합 111,590 — 옛 확인 값과 같은지 시험이 증명한다(차감 94,090 = 97,000 × 0.97 등). 단가는 금액 ÷ 수량이 정확히 떨어지게 정한다.

- [ ] **Step 2~4:** 실패 확인 → 구현 → 통과. **Step 5: 커밋** `"4 검산과 계산"`.

---

### Task 5: 설정 · 처리기록 · 대기목록

**Files:**
- Create: `workroom/config.py`, `workroom/records.py`, `tests/test_config.py`, `tests/test_records.py`

**Interfaces:**
- Produces (config):
  - `LOCATION_FILE = "작업실위치.txt"` (저장소 루트), `SETTINGS_FILE = "작업실설정.yaml"`
  - `SUBFOLDERS = ["입력", "출력", "확인필요", "추출", "고객메모", "백업"]`
  - `class ConfigError(Exception)`
  - `check_data_folder(path: Path) -> None` — 절대 경로 · `OneDrive` 포함 · `\\` 시작이면 ConfigError
  - `data_folder(repo: Path) -> Path` — 작업실위치.txt 읽기(없으면 ConfigError「먼저 설치(init)를 하세요」)
  - `@dataclass Column: header: str, source: str` — source 어휘: `PO번호 발주일 고객명 통화 줄번호 파트넘버 품명 수량 단가 금액 마크업% 처리일시 원본파일 납기 납품처 담당 빈칸` 또는 `고정:<글자>`
  - `@dataclass OutputSpec: file_name: str, sheet: str, columns: list[Column]` — file_name 에 `{PO번호}` 가능(파일 1 · 2 는 필수)
  - `@dataclass Settings: file1, file2, ledger_po, ledger_markup: OutputSpec`
  - `DEFAULT_SETTINGS_YAML: str` — 기본값(아래)
  - `load_settings(data: Path) -> Settings` — 어휘 밖 source · 파일 1 · 2 에 `{PO번호}` 없음 · 파일 1 · 2 에 `품명` 과 `금액` 열 없음(fee · Total 행을 쓸 곳) → ConfigError
- 기본 열: 파일 1 · 2 = `PO No←PO번호, Order Date←발주일, Customer←고객명, Line←줄번호, Part No←파트넘버, Description←품명, Qty←수량, Unit Price←단가, Amount←금액, Currency←통화`. 파일 이름 `PO_{PO번호}.xlsx` · `PO_{PO번호}_마크업.xlsx`, 시트 `PO`. 장부 PO 값 `누적장부_PO값.xlsx` · 마크업 값 `누적장부_마크업값.xlsx`, 시트 `품목`, 열 = `Processed At←처리일시, Source File←원본파일` + 파일 열 (+ 마크업 장부만 `Markup %←마크업%`).
- Produces (records):
  - `fingerprint(path: Path) -> str` — 파일 내용 sha256 hex
  - `RECORD_FILE = "처리기록.csv"`, 열: `처리일시, 원본파일, 원본지문, 상태, PO번호, 고객명, 마크업지문, 설정지문, 고객메모지문, 사유`. UTF-8 BOM, 줄 끝 `\r\n`, 덧붙이기만.
  - 상태: `성공 확인필요 보류 취소`
  - `append_record(data: Path, row: dict) -> None`
  - `latest_by_fingerprint(data: Path) -> dict[str, dict]`
  - `context_prints(data: Path, customer: str) -> dict` — `마크업지문`(마크업표 파일 sha256, 없으면 "") · `설정지문` · `고객메모지문`(`고객메모\<안전한 고객명>.md`, 없으면 "")
  - `@dataclass Pending: path: Path, fingerprint: str, previous: str` (previous = "" · 확인필요 · 보류 · 취소)
  - `pending(data: Path, today: date) -> list[Pending]` — 입력 폴더의 `*.pdf`(대소문자 무시, 하위 폴더 제외), 같은 지문은 하나만
  - `success_by_po(data: Path, po_no: str) -> list[dict]`
  - `safe_name(text: str) -> str` — 파일 이름에 못 쓰는 `\/:*?"<>|` 와 끝 마침표 · 공백을 `_` 로

대기 판정: 지문 기록 없음 · 보류 · 취소 → 대기. 성공 → 제외. 확인필요 → 기록 날짜 < today 이거나, 기록의 마크업지문 · 설정지문 · 고객메모지문(기록의 고객명 기준) 중 하나가 지금과 다르면 대기, 아니면 제외.

- [ ] **Step 1: 실패하는 시험**
  - config: `test_rejects_onedrive_path`, `test_rejects_network_path`, `test_rejects_relative_path`, `test_default_settings_load`, `test_settings_unknown_source_rejected`, `test_settings_file_name_needs_po_no`, `test_settings_needs_desc_and_amount_columns`, `test_fixed_value_column`(`고정:KR`)
  - records: `test_pending_new_files`, `test_pending_skips_success`, `test_pending_skips_same_content_other_name`(같은 바이트 두 파일 → 1건), `test_pending_includes_hold_and_cancel`, `test_pending_retry_next_day`, `test_pending_retry_after_markup_change`, `test_pending_retry_after_memo_change`, `test_pending_no_retry_same_day_same_context`, `test_record_csv_bom_and_crlf`, `test_safe_name`
- [ ] **Step 2~4.** **Step 5: 커밋** `"5 설정과 처리기록"`.

---

### Task 6: 엑셀 쓰기와 장부

**Files:**
- Create: `workroom/excel_out.py`, `tests/test_excel_out.py`

**Interfaces:**
- Consumes: `Result`, `DeductLine`, `Settings`, `OutputSpec`, `Column`, `numbers.display_format`, `DATE_FORMAT`, `DATETIME_FORMAT`
- Produces:
  - `FEE_PART = "INSTALL-FEE"`, `FEE_DESC = "Installation fee"`, `TOTAL_DESC = "Total Amount"`, `FINGERPRINT_HEADER = "원본지문"`(장부 맨 끝 고정 열)
  - `is_locked(path: Path) -> bool` — 있으면 쓰기 모드로 열어 보고 PermissionError 면 True
  - `file1_rows(result, spec, now) -> list[list]`, `file2_rows(result, spec, now) -> list[list]` — 머리글 제외. 파일 1 = 품목 + Total 행. 파일 2 = 차감 품목 + fee 행(파트넘버 INSTALL-FEE, 품명 Installation fee, 수량 1, 단가 = 금액 = fee) + Total 행(품명 Total Amount, 금액 = PO 합계, 나머지 빈칸)
  - `ledger_po_rows(result, spec, now, source) -> list[list]`, `ledger_markup_rows(...)` — 품목마다 한 줄. 마크업 장부는 fee 줄 포함(율 빈칸). 두 장부 모두 끝에 원본지문 칸
  - `write_table(path: Path, sheet: str, header: list[str], rows: list[list], money_headers: set[str]) -> None` — 임시 파일에 쓰고 `os.replace`. Decimal 은 그대로 숫자로, date 는 날짜로, 서식은 Global Constraints
  - `append_ledger(path: Path, sheet: str, header: list[str], rows: list[list], money_headers: set[str]) -> None` — 없으면 만듦, 있으면 머리글 확인(다르면 `LedgerError`) 후 끝에 덧붙여 임시 파일 → `os.replace`
  - `remove_ledger_rows(path: Path, sheet: str, fingerprint: str) -> int`
  - `class LedgerError(Exception)`
- 돈 열 = source 가 `단가` · `금액` 인 열.

- [ ] **Step 1: 실패하는 시험** (openpyxl 로 다시 읽어 확인)
  - `test_file1_has_items_and_total` — 마지막 행 Description == "Total Amount", Amount == PO 합계
  - `test_file2_fee_and_total` — fee 행 Part No == "INSTALL-FEE", Amount == fee; Total 행 Amount == PO 합계; 차감 금액 + fee == 합계
  - `test_number_format_shows_all_places` — 차감 단가 9578.75 의 서식 `#,##0.00`, 22632.525 는 `#,##0.000`, 값은 Decimal 문자열과 같음(`str(Decimal(str(cell.value)))`)
  - `test_date_cell_is_date` — 발주일 칸이 날짜, 서식 `yyyy-mm-dd`; date None 이면 원문 글자
  - `test_append_ledger_adds_rows_and_keeps_old`
  - `test_ledger_header_mismatch_raises`
  - `test_remove_ledger_rows_by_fingerprint`
  - `test_is_locked_detects_open_file` — 시험에서 파일을 `open(path, "r+b")` 로 열고 `msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)` 로 잠그면 `is_locked` 가 True, 풀면 False. 잠김 처리 전체 시험은 Task 7
  - `test_markup_ledger_has_fee_row_and_rate`
- [ ] **Step 2~4.** **Step 5: 커밋** `"6 엑셀 쓰기와 장부"`.

---

### Task 7: 한 PO 처리 · 다시처리 · CLI

**Files:**
- Create: `workroom/process.py`, `workroom/__main__.py`, `tests/test_process.py`, `tests/test_cli.py`

**Interfaces:**
- Consumes: 앞 모든 모듈
- Produces:
  - `@dataclass Outcome: status: str, po_no: str, reasons: list[str], zero_parts: list[str], files: list[Path]`
  - `process_one(repo: Path, extraction_path: Path, now: datetime) -> Outcome`
  - `reprocess(repo: Path, po_no: str, now: datetime) -> str` — 결과 문장
  - CLI `uv run python -m workroom <명령>`:
    - `init --data <폴더>`: check_data_folder → 하위 폴더 · 기본 설정(없을 때만) · 예시 마크업표(없을 때만) · `작업실위치.txt` · `.claude/settings.local.json`(아래). 다시 실행해도 기존 자료를 덮지 않는다. 끝에 `작업실 준비: <폴더>`
    - `pending`: 대기목록을 JSON 배열로 출력(`[{"파일": 전체경로, "지문": ..., "이전상태": ...}]`), 그 뒤 줄에 `대기 n건`
    - `process <추출JSON>`: 첫 줄 `결과: 성공|확인필요|보류`, 그다음 PO번호 · 사유 · 0% 파트 · 만든 파일 이름
    - `reprocess <PO번호>`
    - `check-markup`: `마크업표 정상: 파트 n개` 또는 MarkupError 문장
    - `samples --out <폴더>` (Task 8)
  - `.claude/settings.local.json` (init 이 씀): `{"permissions": {"additionalDirectories": ["<데이터 폴더>"]}}` — 기존 파일이 있으면 additionalDirectories 만 합친다.

`process_one` 순서(설계 4절 · 6 · 7절):
1. `load_extraction` 실패 → 확인필요(사유). `Unreadable` → 확인필요(읽지못한이유).
2. 입력 폴더의 `원본파일` 지문을 다시 계산해 `원본지문` 과 다르면 확인필요(「읽는 사이 파일이 바뀌었습니다」).
3. `load_markup` 실패 → 보류(사유 = MarkupError 문장. 마크업표를 고치면 다시 함).
4. `check` 사유 · 같은 PO번호 성공 기록이 다른 지문으로 있음(「같은 PO번호 ○○ 가 이미 처리됐습니다. 다시 만들려면 「PO번호 ○○ 다시 처리해 줘」」) · `digit_problems` → 확인필요.
5. 결과 파일 둘 중 이미 있는 것 → 확인필요(「같은 이름의 결과 파일이 이미 있습니다」).
6. 결과 파일 둘 · 장부 둘 중 `is_locked` → 보류(「엑셀에 열려 있어 다음에 다시 합니다」), 아무것도 쓰지 않음.
7. 파일 1 → 파일 2 → PO 장부 → 마크업 장부 쓰기. 중간 실패 시 이번에 쓴 결과 파일을 지우고 이미 덧붙인 장부 줄을 `remove_ledger_rows` 로 되돌린 뒤 보류.
8. 처리기록에 상태 · 지문들 기록. 확인필요면 `확인필요\<원본파일>.txt`(원본 경로 · 시각 · 사유) 쓰기, 성공이면 그 txt 가 있으면 지움.
9. 데이터 폴더의 `실행기록.txt` 에 한 줄 덧붙임(`<시각> <상태> <원본파일> <PO번호> <사유 첫 줄>`, UTF-8 BOM · CRLF).

`reprocess`: 성공 기록 중 그 PO번호의 가장 최근 것 → 장부 두 개를 `백업\<파일명>_<YYYYMMDD_HHMMSS>.xlsx` 로 복사 → 두 장부에서 그 지문 줄 삭제 → 결과 파일 둘 삭제 → 그 지문과, 같은 PO번호로 확인필요인 지문들에 `취소` 기록. 성공 기록이 없으면 「PO번호 ○○ 로 처리된 기록이 없습니다」. 잠긴 파일이 있으면 아무것도 안 하고 잠김 문장.

- [ ] **Step 1: 실패하는 시험** — tmp 데이터 폴더(init 으로 만듦) + 입력 폴더에 가짜 PDF 바이트(내용은 아무 바이트, 지문만 중요) + 손으로 만든 추출 JSON:
  - `test_process_success_writes_four_outputs` — 출력 폴더에 파일 둘 · 장부 둘, 처리기록 성공
  - `test_process_check_failure_writes_reason_and_no_files`
  - `test_process_unreadable`
  - `test_process_fingerprint_changed`
  - `test_process_bad_markup_holds`
  - `test_process_duplicate_po_number`
  - `test_process_existing_output_file`
  - `test_locked_ledger_holds_without_partial_write` — 장부를 열어 잡은 상태로 process → 보류, 결과 파일 없음, 장부 줄 수 그대로
  - `test_success_removes_old_check_note`
  - `test_run_log_line_appended`
  - `test_reprocess_backs_up_and_cancels` — 이후 `pending` 에 그 지문이 다시 나옴, 백업 파일 2개
  - `test_cli_pending_outputs_json` · `test_cli_process_first_line` · `test_cli_init_twice_keeps_data` · `test_cli_init_writes_settings_local`
- [ ] **Step 2~4.** **Step 5: 커밋** `"7 처리와 CLI"`.

---

### Task 8: 가짜 ACME PO PDF

**Files:**
- Create: `workroom/samples.py`, `tests/test_samples.py`

**Interfaces:**
- Produces: `make_samples(out: Path) -> list[Path]` — reportlab 으로 5개: 양식이 서로 다른 정상 PO 3개(① 표가 위, 합계 아래 ② 머리 정보가 오른쪽 상자, 품목 표 2쪽에 걸침 ③ 품명이 두 줄로 감김) + 합계가 틀린 PO 1개 + Freight 줄이 있는 PO 1개. 고객 · 회사명은 ACME 계열 가짜, 파트넘버는 예시 마크업표의 VTS-… 와 마크업표에 없는 파트 1개. 금액은 소수 자리가 섞이게(예: 단가 1,234.5, 0.3745). CLI `samples --out`.
- reportlab 이 없으면 「samples 는 개발용입니다(uv sync --group dev)」.

- [ ] **Step 1: 실패하는 시험** `test_make_samples_creates_five_pdfs`(파일 5개, 각각 `%PDF` 로 시작, 서로 지문이 다름).
- [ ] **Step 2~4.** **Step 5: 커밋** `"8 가짜 PO PDF"`.

---

### Task 9: CLAUDE.md · 스킬 · 허용 설정

**Files:**
- Create: `CLAUDE.md`, `.claude/settings.json`, `.claude/skills/po-process/SKILL.md`, `.claude/skills/po-process/references/extraction-rules.md`, `.claude/skills/po-reprocess/SKILL.md`, `.claude/skills/markup-check/SKILL.md`, `.claude/skills/customer-po-learn/SKILL.md`, `tests/test_docs.py`

**내용 (설계 8 · 9절):**
- `CLAUDE.md`: 사용자(친구, 비개발자, 쉬운 한국어) · 하는 일 · 금액은 절대 머리로 계산하지 않고 `uv run python -m workroom` 출력만 전한다 · 반올림 금지 · 데이터 폴더 자료를 저장소에 넣지 않는다 · `workroom/` 코드와 `.claude/` 를 고치지 않는다(고칠 일은 대표에게) · 스킬 목록과 부르는 말.
- `po-process` (description 에 트리거: 「PO 정리해 줘」, 「오늘 PO 처리」, 「정리해 줘」, 예약 실행): ① `pending` ② 대기 파일마다: 그 PDF 를 읽기 → `고객메모\<고객명>.md` 있으면 먼저 읽기 → `references/extraction-rules.md` 대로 추출 JSON 을 `<데이터>\추출\<원본파일 이름>.json` 에 쓰기 → `process <json>` ③ 끝에 요약(성공 n · 확인필요 n(사유 한 줄씩) · 보류 n · 마크업표에 없어 0% 로 계산한 파트). 규칙을 본문에 다시 적는다: 금액 글자 그대로 · 계산 금지 · 확신 없으면 비우고 메모 · PO 여러 개면 읽지 못함 · 스캔이면 읽지 못함 · 대기 0건이면 「오늘 새 PO 가 없습니다」만.
- `extraction-rules.md`: Task 3 의 JSON 모양 전체(예시 그대로) · 필드별 설명 · 금액은 원본 글자 그대로 · 날짜 원문 + 확실할 때만 `YYYY-MM-DD` · 여러 쪽 · 감긴 품명 합치기 · 운임 · 보험 · 세금 · 할인은 `기타금액` · `원본지문` 은 `pending` 출력의 지문을 그대로 옮김.
- `po-reprocess` (트리거: 「PO번호 ○○ 다시 처리해 줘」): `reprocess <PO번호>` → 그 결과 전달 → 이어서 po-process 흐름.
- `markup-check` (트리거: 「마크업표 점검해 줘」): `check-markup` 결과 전달. 잘못된 줄은 그 문장 그대로.
- `customer-po-learn` (트리거: 「새 고객 PO 익혀 줘」, 처음 보는 고객): 그 PO 를 읽고 `고객메모\<고객명>.md` 에 양식 특징(합계 위치 · 품번 칸 이름 · 운임 표기 · 날짜 모양 · 여러 쪽 여부)을 쓴다. 금액 · 실제 값은 쓰지 않는다.
- `.claude/settings.json`: `{"permissions": {"allow": ["Bash(uv run python -m workroom *)"]}}`.
- frontmatter `name` · `description` 값은 따옴표로 감싼다. 파일은 LF 줄 끝(CR 0).

- [ ] **Step 1: 실패하는 시험** `tests/test_docs.py`: 각 SKILL.md 가 있고 frontmatter 에 name · description, po-process 본문에 「계산하지」 · 「반올림」 · `pending` · `process` 가 있음, extraction-rules.md 의 JSON 예시를 파싱하면 `load_extraction` 이 받는 키와 같음(키 집합 비교), 저장소 전체 텍스트에 금지 머리글자 없음, 모든 .md 에 CR 없음, settings.json 이 JSON.
- [ ] **Step 2~4.** **Step 5: 커밋** `"9 지침과 스킬"`.

---

### Task 10: 설치 스크립트와 README

**Files:**
- Create: `설치.ps1`, `README.md`, `tests/test_install_script.py`

**내용:**
- `설치.ps1` (Windows PowerShell 5.1 에서도 돌게, UTF-8 BOM): 매개변수 `-Data` (기본 `C:\PO작업실`), `-Target` (기본 `C:\dev\po-workroom`). ① uv 확인(없으면 「먼저 uv 를 설치하세요」로 멈춤) ② GitHub zip(`https://github.com/<계정>/<저장소>/archive/refs/heads/main.zip`, 계정 · 저장소는 스크립트 맨 위 변수 — 저장소 이름이 정해지면 채움, 지금은 `REPLACE_ME`)을 받아 Target 에 풀기(업데이트면 `.venv` · `작업실위치.txt` · `.claude/settings.local.json` 보존) ③ `uv sync` ④ `uv run python -m workroom init --data <Data>` ⑤ 끝 안내: Code 탭에서 Target 폴더 열기 → 「예정됨」 새 작업(폴더 Target, 매일 16:00, 프롬프트 「po-process 스킬로 오늘 PO 를 정리해 줘」) → Run now 로 허용 창이 남지 않는지 확인 → Keep computer awake 켜기 → `C:\PO작업실\마크업표.xlsx` 채우기.
- `README.md`: 무엇 · 설치 한 줄(`irm …/설치.ps1 | iex`) · 매일 쓰는 법 · 결과 4가지 · 폴더 · 막혔을 때. 쉬운 한국어.

- [ ] **Step 1: 실패하는 시험** `test_install_script.py`: 설치.ps1 이 UTF-8 BOM 으로 시작, `uv sync` · `workroom init` · `REPLACE_ME` 포함, 보존 목록에 `작업실위치.txt` 포함. (Windows 에서 `powershell -NoProfile -Command "[ScriptBlock]::Create((Get-Content 설치.ps1 -Raw)) | Out-Null"` 로 문법 검사 — 실패하면 시험 실패.)
- [ ] **Step 2~4.** **Step 5: 커밋** `"10 설치 스크립트와 README"`.

---

### Task 11: 대표 PC 인수 시험 (손 시험)

자동 시험이 닿지 않는 부분(설계 11절). 구현자가 할 수 있는 것은 하고, 대표가 해야 하는 화면 조작은 단계로 안내한다.

- [ ] **Step 1:** `uv run pytest` 전체 녹색(출력 끝 줄 붙여 넣기).
- [ ] **Step 2:** 시험용 데이터 폴더 `C:\PO작업실_시험` 으로 `init` → `samples --out C:\PO작업실_시험\입력`.
- [ ] **Step 3 (이 세션의 Claude 가 직접):** po-process 스킬 순서대로 5개 PDF 를 읽어 추출 JSON 을 쓰고 `process` → 기대: 정상 3개 성공(결과 4가지 · 마크업표에 없는 파트 0% 알림), 합계 틀린 1개 · Freight 1개 확인필요. 결과 엑셀을 openpyxl 로 다시 읽어 fee + 차감 합 = PO 합계를 확인.
- [ ] **Step 4:** 같은 명령을 한 번 더 → `대기 0건`.
- [ ] **Step 5 (대표 화면 조작):** Code 탭에서 `C:\dev\po-workroom` 열기 → 「예정됨」 새 작업 → 폴더 지정, 수동(Manual) → Run now. 허용 창이 뜨면 무엇이 떴는지 적고 「항상 허용」. 결과가 같은지 확인. 허용 창 내용으로 `.claude/settings.json` 에 더할 규칙이 생기면 그 변경을 시험과 함께 커밋.
- [ ] **Step 6:** 시험 폴더 정리 여부를 대표에게 묻는다. 커밋 `"11 인수 시험 반영"`(바뀐 것이 있을 때만).
