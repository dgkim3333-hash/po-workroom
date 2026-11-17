# 폴더 나누기 · 키인 파일 · PO누적 · 공장 서류로 고객 서류 · 고객표 — 작업 계획

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 설계 23절대로, PO 정리가 T&C 묶음 · 키인 파일 · PO누적을 만들고, 공장코드 · TP · 공장 CI/DN/PL 이 올 때 키인 파일 · PO누적 · 고객 CI/DN/PL 을 이어서 만든다.

**Architecture:** 지금 구조(Claude 가 PDF 를 읽어 추출 JSON → `uv run python -m workroom <명령>` 이 계산 · 엑셀)를 그대로 쓴다. 새 표 세 개(`공장코드.xlsx` · `PO누적\PO누적.xlsx` · 키인 파일)는 각자 모듈이 읽고 쓰고, 새 PDF 두 종류(Approved TP · 공장 CI/DN/PL)는 각자 추출 JSON 모양과 명령을 가진다. 고객 CI · DN 은 지금의 `make_cidn` 을 수량만 넘겨 다시 쓴다.

**Tech Stack:** Python 3.13 · uv · pytest · openpyxl · Decimal · PowerShell + Excel COM(`workroom/cidn_fill.ps1`, CI · DN · PL 의 PDF)

**Spec:** `docs/superpowers/specs/2026-11-09-po-workroom-design.md` 23절(23.1~23.11). 21절(「모델-코드」 같은 품목)도 쓴다.

## Global Constraints

- 금액 · 수량은 `Decimal` 정확한 값. **반올림하지 않는다.** 예외 하나: TP 단가 = TP 줄 합계 ÷ 수량을 **소수 3자리 ROUND_HALF_UP**(23.6).
- Claude 는 계산하지 않는다. 추출 JSON 의 숫자는 원본 글자 그대로의 문자열이고, 표기 해석은 `workroom/numbers.py` 의 `parse_amount(text, style)` 로 한다.
- 폴더 이름(글자 그대로): `PO입력` · `Approved TP` · `Factory CIDN` · `T&C출력` · `키인파일출력` · `CIDN출력` · `PO누적` · `확인필요` · `추출` · `고객메모` · `백업`. 옛 `입력` · `출력` 은 만들지도 지우지도 않는다.
- 파일 이름: `공장코드.xlsx` · `PO누적\PO누적.xlsx` · `키인_{PO번호}.xlsx` · `PL_{PO번호}.xlsx/.pdf` · 기록 `TP기록.csv` · `공장서류기록.csv`.
- 프로그램이 표(고객표 · 공장코드 · PO누적 · 키인 파일)를 고치기 전에 `백업\<이름>_YYYYMMDD_HHMMSS.xlsx` 사본을 남기고, 엑셀에 열려 있으면(`excel_out.is_locked`) 아무것도 쓰지 않고 「닫고 다시 하세요」 오류. 쓰기는 `.tmp` 에 저장 후 `os.replace`.
- 회사 양식 `CIDN양식.xlsx` 와 사용자가 준 CIDN 파일은 읽기만 한다.
- 코드 · 시험 · 문서 · 커밋에 실제 회사 · 고객 이름 · 주소 · 품목코드를 쓰지 않는다. 시험 값은 ACME · `ACMEMODEL1-00000001` · `01234567` 같은 가짜.
- 사용자에게 보이는 글은 쉬운 한국어. 출력 첫 줄 「결과: …」 모양은 지금 명령들과 같게.
- 한 작업 = 시험 먼저(실패 확인) → 구현 → `uv run pytest` 전체 녹색 → 커밋 1회. 커밋 첫 줄 「작업번호 제목」, 끝에 `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`. push 하지 않는다.
- 예약 실행 · 무인 실행 규칙은 만들지 않는다(23.2).

## Review Focus

1. **엑셀에 열린 표**(PO누적 · 공장코드 · 키인 파일): 한 표라도 잠겨 있으면 그 명령은 아무 표도 고치지 않고 멈춰야 한다 — 반쯤 고친 상태가 남으면 안 된다. → 작업 9 · 10 시험.
2. **공장코드.xlsx 에 같은 고객 품목코드가 다른 공장 코드로 두 줄**: 짐작하지 않고 오류. → 작업 6 시험.
3. **TP 가 PO 두 개에 맞거나 일부 품목만 맞음**: 업데이트하지 않는다. → 작업 10 시험.
4. **공장 CI 수량 ≠ DN 출하 수량, 또는 남은 수량보다 많이 출하**: 고객 서류를 만들지 않는다. → 작업 11 시험.
5. **옛 `입력` 폴더에 PDF 가 남은 채로 「PO 정리」**: 처리하지 않고 「PO입력 으로 옮겨 주세요」를 알린다. → 작업 1 시험.

---

### Task 1 — 작업 1 (커밋 35): 폴더 나누기

**Files:**
- Modify: `workroom/config.py` (폴더 상수 · `SUBFOLDERS`), `workroom/init_data.py`, `workroom/records.py` (`pending`), `workroom/process.py` (`output_paths` · 확인필요 메모의 원본 경로), `workroom/cidn.py` (결과 · 취소 경로), `workroom/tc_block.py` (tc-fill 이 찾는 곳), `workroom/__main__.py` (`pending` 출력)
- Test: `tests/test_records.py`, `tests/test_process.py`, `tests/test_cidn.py`, `tests/test_tc_fill.py`, `tests/test_cli.py`

**Interfaces:**
- Produces (config.py): `PO_IN = "PO입력"`, `TP_IN = "Approved TP"`, `FACTORY_IN = "Factory CIDN"`, `TC_OUT = "T&C출력"`, `KEYIN_OUT = "키인파일출력"`, `CIDN_OUT = "CIDN출력"`, `ACCUM_DIR = "PO누적"`, `OLD_IN = "입력"`, `OLD_OUT = "출력"`. `SUBFOLDERS = [PO_IN, TP_IN, FACTORY_IN, TC_OUT, KEYIN_OUT, CIDN_OUT, ACCUM_DIR, "확인필요", "추출", "고객메모", "백업"]`.
- Produces (records.py): `old_inbox_pdfs(data: Path) -> list[Path]` — 옛 `입력` 폴더 바로 아래의 PDF(폴더가 없으면 빈 목록).

- [ ] **Step 1: 시험 먼저**
```python
def test_init_makes_new_folders(tmp_path):            # tests/test_cli.py 또는 test_records.py
    init_workroom(tmp_path / "repo", tmp_path / "data")
    for name in ("PO입력", "Approved TP", "Factory CIDN", "T&C출력", "키인파일출력", "CIDN출력", "PO누적"):
        assert (tmp_path / "data" / name).is_dir()
    assert not (tmp_path / "data" / "입력").exists() and not (tmp_path / "data" / "출력").exists()

def test_pending_reads_po_inbox_only(tmp_path):        # 옛 입력의 PDF 는 대기에 넣지 않는다
    ...  # data/PO입력/a.pdf, data/입력/b.pdf
    assert [p.path.name for p in pending(data, today)] == ["a.pdf"]
    assert [p.name for p in old_inbox_pdfs(data)] == ["b.pdf"]

def test_cli_pending_warns_old_inbox(...):             # __main__ pending 끝줄 앞에 알림
    assert "알림: 옛 입력 폴더에 PDF 1개가 있습니다. PO입력 으로 옮겨 주세요" in out

def test_tc_block_goes_to_tc_out(work):                # test_process.py 의 work fixture
    assert (data / "T&C출력" / "T&C_PO-1001.xlsx").exists()

def test_cidn_goes_to_cidn_out(...)                     # test_cidn 의 실제 엑셀 시험에서 결과 경로만 바꿈
def test_tc_fill_finds_file_in_tc_out(...)              # T&C출력 에서 먼저, 없으면 옛 출력에서
```
기존 시험의 `data / "입력"` · `data / "출력"` 은 새 이름으로 바꾼다.

- [ ] **Step 2:** `uv run pytest tests/test_records.py tests/test_process.py tests/test_cli.py -q` → 새 시험 FAIL
- [ ] **Step 3: 구현.** 결과 쓰는 곳은 새 폴더만. 찾는 곳(tc-fill · `cidn-cancel` · `shipment_files` · reprocess 가 지울 파일)은 새 폴더 → 옛 `출력` 순서로 본다(옛 결과를 다시 처리 · 취소할 수 있게). 확인필요 메모의 「원본:」 줄은 `PO입력\<파일>`.
- [ ] **Step 4:** `uv run pytest -q` → 전체 PASS
- [ ] **Step 5:** 커밋 `35 데이터 폴더 나누기(PO입력 · T&C출력 · CIDN출력 등)`

---

### Task 2 — 작업 2 (커밋 36): PO 정리에서 CI · DN 빼기 · 예약 실행 문구 빼기

**Files:**
- Modify: `workroom/flow.py` (`run_one` 은 `process_one` 만), `workroom/config.py` (`CidnSpec.auto` 와 기본 YAML 의 `자동:` 줄 삭제 — 옛 설정 파일에 남은 `자동:` 은 읽고 무시), `workroom/__main__.py` (process 출력에서 CI · DN 줄 삭제)
- Modify (문서 · 스킬): `.claude/skills/po-process/SKILL.md`(description · 순서에서 CI · DN · 예약 실행 · 「예정됨」 · 「16시」 삭제), `.claude/skills/cidn-make/SKILL.md`(「PO 정리 때 자동」 문장 → 「공장 서류를 못 읽을 때 손으로」), `CLAUDE.md`(스킬 표의 「예정됨 · 매일 16시」 삭제), `README.md` · `pc-setup/PC준비_안내.md` · `pc-setup/업무지침.md` · `docs/인수인계.md`(예약 작업 등록 절 삭제, 「Code 에서 말할 때만 실행」 한 줄)
- Test: `tests/test_flow.py`, `tests/test_config.py`, `tests/test_docs.py`

- [ ] **Step 1: 시험 먼저**
```python
def test_run_one_makes_no_cidn(work):          # test_flow.py
    flow = run_one(repo, js, NOW)
    assert flow.outcome.status == "성공" and not list((data / "CIDN출력").iterdir())

def test_old_settings_with_cidn_auto_still_load(tmp_path):   # 「자동: 켬」이 남은 옛 설정
    assert load_settings(tmp_path).cidn.template == "CIDN양식.xlsx"

def test_docs_have_no_scheduled_run():         # test_docs.py
    for path in (ROOT / "README.md", ROOT / "CLAUDE.md", ROOT / "pc-setup" / "PC준비_안내.md",
                 SKILLS / "po-process" / "SKILL.md", SKILLS / "cidn-make" / "SKILL.md"):
        text = path.read_text(encoding="utf-8")
        assert "16시" not in text and "예정됨" not in text and "예약 작업" not in text, path.name
```
`FlowResult` 의 `cidn` · `cidn_problem` 을 쓰는 기존 시험은 지운다.
- [ ] **Step 2:** 해당 시험 FAIL 확인
- [ ] **Step 3: 구현** — `FlowResult` 는 `outcome` 하나만 남긴다. 확인필요의 `CIDN_<PO>.txt` 메모 쓰기도 지운다.
- [ ] **Step 4:** `uv run pytest -q` PASS
- [ ] **Step 5:** 커밋 `36 PO 정리에서 CI · DN 빼고 예약 실행 안내 지움`

---

### Task 3 — 작업 3 (커밋 37): 고객표를 CIDN 숨은 시트로 새로 만들기

**Files:**
- Modify: `workroom/customers.py`, `workroom/__main__.py` (명령 `customers-import`)
- Create: `.claude/skills/customer-import/SKILL.md`(트리거 「이 파일로 고객표 만들어 줘」 · 「고객표 업데이트해 줘」)
- Test: `tests/test_customers_import.py`

**Interfaces:**
- Produces: `PARTNER_SHEET = "Sheet1"`, `PARTNER_COLUMNS = ("partner name", "address 1", "address 2")`
- Produces: `@dataclass ImportReport: added: list[str]; same: list[str]; different: list[str]; kept: list[str]; backup: Path | None`
- Produces: `read_partners(cidn_file: Path) -> list[tuple[str, str, str]]` — 숨은 시트(이름 `Sheet1`, 머리글 `partner name · address 1 · address 2`)의 줄. 시트가 없거나 머리글이 다르면 `CustomerError`.
- Produces: `import_partners(table: Path, cidn_file: Path, shorts: dict[str, str], now: datetime, backup_dir: Path, dry_run: bool) -> ImportReport`
  - 고객표가 없거나 **가짜 예시 줄만** 있으면(`EXAMPLE_ROWS` 와 같은 줄) 새로 만든다. 예시가 아닌 줄(예: 자동 입력된 고객)은 `kept` 로 옮겨 살린다.
  - 이미 고객표가 있으면 **새 영문 상호만** 더한다. 같은 상호에 주소가 같으면 `same`, 다르면 `different`(바꾸지 않음).
  - 약칭: `shorts[영문 상호]` 가 있으면 그것, 없으면 `short_from_english(영문 상호)` + 확인 칸 「약칭 확인 필요」.
  - 「고객명에 들어가는 글자」: 주소가 적힌 줄에는 `short_from_english(영문 상호)`(PO 의 영문 고객명에 들어 있게). 약칭이 그것과 다르면 같은 약칭으로 「글자 = 약칭」인 줄을 하나 더 둔다(`short_name` 은 「글자가 들어 있으면」 맞추므로).
  - `dry_run` 이면 쓰지 않고 보고만.
- CLI: `customers-import <CIDN파일> [--short "영문 상호=약칭" ...] [--write]` — `--write` 가 없으면 미리 보기(첫 줄 「결과: 미리보기」, 줄마다 「약칭 | 영문 상호 | 주소 1 | 주소 2 | 확인」), 있으면 쓰고 「결과: 고객표를 만들었습니다 …」.

- [ ] **Step 1: 시험 먼저** (가짜 CIDN 엑셀: 시트 `CI` · 숨긴 `Sheet1` 에 `ACME COOLING CO., LTD` · `BETA POWER CO., LTD` 두 줄)
```python
def test_read_partners_from_hidden_sheet(tmp_path):
    assert read_partners(make_cidn_file(tmp_path)) == [("ACME COOLING CO., LTD", "1, Sample-ro, Sample-gu,", "Seoul"),
                                                       ("BETA POWER CO., LTD", "2, Test-ro,", "Busan")]

def test_import_replaces_example_and_keeps_auto_rows(tmp_path):
    # 고객표 = 예시 2줄 + 자동 입력 1줄(GAMMA)
    report = import_partners(table, cidn, {"ACME COOLING CO., LTD": "ACME"}, NOW, backup, dry_run=False)
    assert report.added == ["ACME COOLING CO., LTD", "BETA POWER CO., LTD"] and report.kept == ["GAMMA"]
    assert find_address(table, "ACME COOLING CO., LTD").short == "ACME"
    beta = find_address(table, "BETA POWER CO., LTD")
    assert beta.short == "BETA POWER" and beta.note == "약칭 확인 필요"
    assert list(backup.iterdir())                       # 옛 고객표 백업

def test_import_again_adds_only_new_and_reports_different(tmp_path): ...
    assert report.added == ["DELTA CO., LTD"] and report.different == ["ACME COOLING CO., LTD"]
def test_import_dry_run_writes_nothing(tmp_path): ...
def test_import_locked_table_raises(tmp_path, monkeypatch): ...   # is_locked → True
def test_cidn_file_without_hidden_sheet_raises(tmp_path): ...
def test_cli_customers_import_preview_and_write(tmp_path): ...
```
- [ ] **Step 2:** FAIL 확인 → **Step 3:** 구현 → **Step 4:** `uv run pytest -q` PASS
- [ ] **Step 5:** 커밋 `37 고객표를 CIDN 숨은 시트로 새로 만들기(customers-import)`

---

### Task 4 — 작업 4 (커밋 38): 고객 CI · DN 은 고객표만 · 보내는 엑셀에서 숨은 시트 빼기 · 새 고객 주소를 PO 정리 때 저장

**Files:**
- Modify: `workroom/cidn.py` (`resolve_address` 에서 ② 양식 숨은 주소표 단계 삭제, `address_block` 삭제, `fill_operations` 끝에 두 op), `workroom/cidn_fill.ps1` (op `delete_sheet` · `break_links`), `workroom/process.py` (성공 직전에 주소 저장), `.claude/skills/po-process/SKILL.md` (주소 안내 문구)
- Test: `tests/test_address.py`, `tests/test_cidn.py`, `tests/test_process.py`

**Interfaces:**
- Produces (cidn.py): `remember_address(data: Path, ex: Extraction) -> list[str]` — 고객표에 그 고객 주소가 없고 추출 JSON 에 영문 주소가 있으면 `save_address(…, "자동 입력(<출처>), 확인 필요")` 하고 알림 글을 돌려준다. 있으면 `[]`. `resolve_address` 의 ③ 단계 코드를 이 함수로 옮기고 `resolve_address` 는 이것을 부른다.
- `fill_operations` 의 마지막 두 op: `{"op": "delete_sheet", "sheet": "Sheet1"}`, `{"op": "break_links"}`. ps1: `delete_sheet` 는 그 시트가 있으면 `DisplayAlerts=$false` 로 지운다(없으면 넘어감). `break_links` 는 `$wb.LinkSources(1)` 의 모든 링크를 `BreakLink(…, 1)`.

- [ ] **Step 1: 시험 먼저**
```python
def test_resolve_address_ignores_template_hidden_sheet(tmp_path):   # 고객표에 없으면 숨은 시트에 있어도 주소 없음
    block, notes = resolve_address(data, template_with_partner, ex_good(customer="ACME Cooling"))
    assert block is None and "주소가 없어" in notes[0] and "양식" not in notes[0]

def test_fill_operations_strip_hidden_sheet_and_links():
    ops = fill_operations(plan, "PO-1001", "X")
    assert ops[-2:] == [{"op": "delete_sheet", "sheet": "Sheet1"}, {"op": "break_links"}]

def test_ps1_knows_new_ops():
    text = SCRIPT.read_text(encoding="utf-8")
    assert "delete_sheet" in text and "break_links" in text and "BreakLink" in text

def test_make_cidn_with_real_excel_has_no_hidden_sheet(tmp_path):   # 기존 실제 엑셀 시험에 단언 추가(엑셀 없으면 skip 그대로)
    assert "Sheet1" not in openpyxl.load_workbook(result.xlsx).sheetnames

def test_process_saves_new_customer_address(work):                 # PO 정리 때 고객표에 저장 + 알림
    pdf, js = put_po(data, 고객명="Gamma Corp", 고객영문명="GAMMA CORP", 고객영문주소1="9, Test-ro,", 고객영문주소2="Busan", 주소출처="주소변환")
    outcome = process_one(repo, js, NOW)
    assert find_address(data / "고객표.xlsx", "Gamma Corp").line1 == "9, Test-ro,"
    assert any("고객표" in n and "확인" in n for n in outcome.notes)
```
`test_address_block_*` 시험 두 개는 지운다.
- [ ] **Step 2:** FAIL → **Step 3:** 구현 → **Step 4:** PASS
- [ ] **Step 5:** 커밋 `38 고객 CI · DN 은 고객표만 보고, 보내는 엑셀에서 숨은 시트를 뺌`

---

### Task 5 — 작업 5 (커밋 39): 처음 보는 고객 이름을 고객표 줄에 잇기

**Files:**
- Modify: `workroom/customers.py`, `workroom/__main__.py` (명령 `customers-list` · `customer-link`), `.claude/skills/po-process/SKILL.md` (순서: `customer-address` 가 `주소 없음` 이면 먼저 `customers-list` 를 보고, 비슷한 줄이 있으면 사용자에게 「'○○'은 고객표의 △△ 인가요?」를 묻고, 예이면 `customer-link`)
- Test: `tests/test_customers_import.py`

**Interfaces:**
- Produces: `list_customers(table: Path) -> list[Address]` (약칭마다 주소가 있는 줄 하나)
- Produces: `link_name(table: Path, short: str, keyword: str, now: datetime, backup_dir: Path) -> None` — 그 약칭으로 「고객명에 들어가는 글자」 줄을 하나 더한다(이미 있으면 그대로). 없는 약칭이면 `CustomerError`.
- CLI: `customers-list` (줄마다 「약칭 | 영문 상호 | 주소 1」), `customer-link <약칭> <고객명>`.

- [ ] **Step 1: 시험 먼저**
```python
def test_link_name_makes_short_name_match(tmp_path):
    link_name(table, "ACME", "에이씨엠이 냉각", NOW, backup)
    assert short_name(load_customers(table), "주식회사 에이씨엠이 냉각") == "ACME"
def test_link_unknown_short_raises(tmp_path): ...
def test_cli_customers_list_and_link(tmp_path): ...
```
- [ ] **Step 2-4:** FAIL → 구현 → PASS
- [ ] **Step 5:** 커밋 `39 처음 보는 고객 이름을 고객표 줄에 잇기(customer-link)`

---

### Task 6 — 작업 6 (커밋 40): 공장코드.xlsx 읽기

**Files:**
- Create: `workroom/factory_codes.py`
- Modify: `workroom/init_data.py` (없을 때 가짜 예시 만들기), `workroom/__main__.py` (명령 `check-factory`)
- Test: `tests/test_factory_codes.py`

**Interfaces:**
- Produces: `FACTORY_FILE = "공장코드.xlsx"`, 열 `CUSTOMER_COLUMN = "고객 품목코드"`, `FACTORY_COLUMN = "공장 품목코드"`, `SPEC_COLUMN = "공장 사양 코드"`, `DESC_COLUMN = "품명"`, `SOURCE_COLUMN = "출처"`, `DATE_COLUMN = "넣은 날"`, `NOTE_COLUMN = "확인"`, `MEMO_COLUMN = "메모"`. 앞 두 열은 꼭 있어야 하고 나머지는 없어도 된다.
- Produces: `@dataclass(frozen=True) FactoryCode: customer: str; factory: str; spec: str`
- Produces: `class FactoryError(Exception)`
- Produces: `load_factory(path: Path) -> dict[str, FactoryCode]` — 열쇠는 `markup.item_code(고객 품목코드)`. 없는 파일은 `{}`. 같은 열쇠에 공장 코드가 다른 줄이 있으면 `FactoryError("공장코드.xlsx 에 같은 품목이 다른 공장 코드로 여러 줄 있습니다: …")`. 공장 코드가 빈 줄은 건너뛴다.
- Produces: `factory_for(table: dict[str, FactoryCode], part: str) -> FactoryCode | None`
- Produces: `spec_key(text: str) -> str` — 사양 코드 비교용(앞의 `\\` 와 공백을 떼고 대문자).
- Produces: `customers_for(table: dict[str, FactoryCode], factory_code: str) -> list[FactoryCode]` — 공장 품목코드(대소문자 · 공백 무시)가 같은 줄들. 작업 11 이 공장 코드 → 고객 품목코드에 쓴다.
- Produces: `write_example_factory(path: Path) -> None` (가짜 `01234567 → ACMEMODEL1-00000001`, 사양 `ACMEMODEL1/A/B/C`)

- [ ] **Step 1: 시험 먼저**
```python
def test_load_factory_matches_model_code_form(tmp_path):   # 「모델-코드」로 적힌 고객 코드도 같은 품목
    table = load_factory(make(tmp_path, [("MODEL-01234567", "ACMEMODEL1-00000001", "ACMEMODEL1/A")]))
    assert factory_for(table, "01234567").factory == "ACMEMODEL1-00000001"
def test_load_factory_conflict_raises(tmp_path): ...       # Review Focus 2
    with pytest.raises(FactoryError, match="다른 공장 코드"): load_factory(...)
def test_load_factory_missing_file_is_empty(tmp_path): ...
def test_spec_key_ignores_backslash_and_spaces():
    assert spec_key("\\\\ACMEMODEL1/A/B/ 0001") == spec_key("ACMEMODEL1/A/B/0001")
def test_init_writes_example_factory(tmp_path): ...
```
- [ ] **Step 2-4:** FAIL → 구현 → PASS
- [ ] **Step 5:** 커밋 `40 공장코드.xlsx 읽기`

---

### Task 7 — 작업 7 (커밋 41): 키인 파일

**Files:**
- Create: `workroom/keyin.py`
- Modify: `workroom/process.py` (T&C 묶음 다음에 키인 파일, `Outcome.files` 에 더함, 공장코드 없는 품목 알림), `workroom/process.py` `reprocess` (키인 파일도 백업 후 지움)
- Test: `tests/test_keyin.py`, `tests/test_process.py`

**Interfaces:**
- Consumes: `compute.Result` (차감 줄 · `fee` · `ex`), `factory_codes.FactoryCode`
- Produces: `KEYIN_NAME = "키인_{PO번호}.xlsx"`, `KEYIN_SHEET = "키인"`, `MISSING = "공장코드 없음"`
- Produces: 칸 배치 상수 — 1행 제목 「키인 파일」, 2~5행 A 열 이름 · B 열 값: `PO번호` · `고객` · `발주일` · `TP`(Q 번호 · 요청일 · 유효기간 글, 없으면 빈칸). 7행 머리글, 8행부터 품목, 그 아래 `Installation fee` 줄 · `Total` 줄. 열: A 줄 · B 고객 품목코드 · C 품명 · D 수량 · E 고객 단가 · F 고객 금액 · G 마크업% · H 마크업 뺀 단가 · I 마크업 뺀 금액 · J 공장 품목코드 · K 공장 사양 코드 · L TP 단가 EUR · M TP 금액 EUR · N 메모. 상수 이름 `HEADER_ROW = 7`, `FIRST_ROW = 8`, `COLUMNS = [...]`.
- Produces: `write_keyin(path: Path, result: Result, factory: dict[str, FactoryCode], tp: "TpFill | None", now: datetime) -> list[str]` — 공장코드가 없는 고객 품목코드 목록을 돌려준다. 숫자 칸 서식은 tc_block 처럼 소수 자리가 모두 보이게(정확한 값). B · J 칸은 글자(`@`).
- Produces: `@dataclass TpFill: label: str; lines: dict[str, tuple[Decimal, Decimal, bool]]` — 고객 품목코드 열쇠 → (TP 단가, TP 금액, 반올림했나). 작업 10 이 만든다.
- Produces: `read_keyin(path: Path) -> KeyinFile` (`po_no`, `rows: list[KeyinRow(part, qty, factory, spec)]`, `has_tp: bool`) — 작업 9 · 10 · 11 이 쓴다.

- [ ] **Step 1: 시험 먼저**
```python
def test_write_keyin_layout(tmp_path):
    missing = write_keyin(path, compute(ex_four_lines(), table_four()), {item_code("VTS-CDU-300"): FactoryCode("VTS-CDU-300", "ACMEMODEL1-00000001", "ACMEMODEL1/A")}, None, NOW)
    ws = openpyxl.load_workbook(path)["키인"]
    assert ws["B2"].value == "PO-1001" and ws["A7"].value == "줄" and ws["B8"].value == "VTS-CDU-300"
    assert ws["J8"].value == "ACMEMODEL1-00000001" and ws["J9"].value == "공장코드 없음"
    assert missing == ["VTS-MFD-12", "VTS-QD-DN25", "VTS-SENS-LEAK"]
    assert Decimal(str(ws["H8"].value)) == Decimal("9409")           # 마크업 뺀 단가(9700 × 97%)는 프로그램 계산값 그대로
    assert ws["L8"].value is None                                        # TP 없음
    assert [ws.cell(r, 1).value for r in (12, 13)] == ["Installation fee", "Total"]

def test_read_keyin_roundtrip(tmp_path): ...
def test_process_writes_keyin_and_notes_missing(work):
    outcome = process_one(repo, js, NOW)
    assert (data / "키인파일출력" / "키인_PO-1001.xlsx").exists()
    assert any("공장코드 없음" in n and "캡처" in n for n in outcome.notes)
def test_reprocess_removes_keyin_with_backup(work): ...
```
(H8 기대값은 `table_four()` 의 VTS-CDU-300 율 3% 기준: 9700 × 97 / 100. 구현 전에 `compute` 결과로 확인해 시험에 적는다 — 머리로 정하지 않는다.)
- [ ] **Step 2-4:** FAIL → 구현 → PASS
- [ ] **Step 5:** 커밋 `41 PO 정리 때 키인 파일 만들기(공장코드 없음 표시)`

---

### Task 8 — 작업 8 (커밋 42): PO누적

**Files:**
- Create: `workroom/po_ledger.py`
- Modify: `workroom/process.py` (성공 때 PO누적에 줄 추가 — 잠겨 있으면 그 PO 는 「보류」, 결과 파일을 되돌림), `reprocess` (그 PO 의 PO누적 줄 지움, 백업)
- Test: `tests/test_po_ledger.py`, `tests/test_process.py`

**Interfaces:**
- Produces: `ACCUM_FILE = "PO누적.xlsx"` (폴더 `config.ACCUM_DIR`), 시트 `PO누적`, 열 `ACCUM_COLUMNS = ["PO번호", "고객", "발주일", "줄", "고객 품목코드", "공장 품목코드", "공장 사양 코드", "주문 수량", "출하 수량", "남은 수량", "TP", "공장 주문번호", "키인 파일", "마지막 출하", "상태"]`, 상태 값 `OPEN = "진행 중"`, `DONE = "출하 완료"`.
- Produces: `@dataclass LedgerRow` (위 열마다 필드: `po_no, customer, po_date, line, part, factory, spec, ordered: Decimal, shipped: Decimal, left: Decimal, tp, factory_order, keyin, last_ship, status`)
- Produces: `class LedgerError(Exception)`
- Produces: `read_ledger(data: Path) -> list[LedgerRow]`
- Produces: `update_ledger(data: Path, now: datetime, change: Callable[[list[LedgerRow]], list[LedgerRow]]) -> None` — 잠김 확인 → 백업 → 읽기 → `change` → `.tmp` 저장 → 교체. 모든 쓰기는 이것 하나로 한다.
- Produces: `rows_for_po(result: Result, factory: dict[str, FactoryCode], keyin_name: str) -> list[LedgerRow]`

- [ ] **Step 1: 시험 먼저**
```python
def test_process_adds_ledger_rows(work):
    rows = read_ledger(data)
    assert [(r.po_no, r.part, r.ordered, r.left, r.status) for r in rows][:1] == [("PO-1001", "VTS-CDU-300", Decimal("10"), Decimal("10"), "진행 중")]
    assert rows[0].keyin == "키인_PO-1001.xlsx"
def test_update_ledger_locked_writes_nothing(tmp_path, monkeypatch): ...   # Review Focus 1
def test_update_ledger_keeps_backup(tmp_path): ...
def test_reprocess_removes_po_rows(work): ...
def test_process_ledger_locked_holds_and_removes_outputs(work, monkeypatch):
    outcome = process_one(...)
    assert outcome.status == "보류" and not (data / "T&C출력" / "T&C_PO-1001.xlsx").exists()
```
- [ ] **Step 2-4:** FAIL → 구현 → PASS
- [ ] **Step 5:** 커밋 `42 PO누적 — PO 를 품목 한 줄씩 쌓기`

---

### Task 9 — 작업 9 (커밋 43): 캡처로 공장코드 넣기 → 키인 파일 · PO누적 자동 고침

**Files:**
- Modify: `workroom/factory_codes.py` (`add_codes`), `workroom/keyin.py` (`fill_factory`), `workroom/__main__.py` (명령 `factory-add`), `.claude/skills/screen-update/SKILL.md` (공장 코드 화면 캡처 → 표로 보여 주고 확인 → `factory-add`)
- Test: `tests/test_factory_codes.py`, `tests/test_keyin.py`, `tests/test_cli.py`

**Interfaces:**
- Produces: `parse_factory_entry(text: str) -> tuple[str, str, str]` — `고객코드=공장코드[:사양코드]`
- Produces: `add_codes(path: Path, entries: list[tuple[str, str, str]], source: str, now: datetime, backup_dir: Path) -> AddReport` (`markup.AddReport` 와 같은 모양: added · same · different · backup). 이미 있는 값은 바꾸지 않는다.
- Produces: `fill_factory(path: Path, table: dict[str, FactoryCode], backup_dir: Path, now: datetime) -> list[str]` — J 칸이 「공장코드 없음」인 줄 가운데 표에 생긴 것을 채우고 K 도 채운다. 고친 고객 품목코드 목록.
- CLI `factory-add 고객코드=공장코드[:사양코드] ... [--source 캡처]`: ① 공장코드.xlsx · PO누적 · 고칠 키인 파일이 하나라도 잠겨 있으면 아무것도 안 함 ② add_codes ③ `키인파일출력` 의 키인 파일마다 fill_factory ④ PO누적의 공장 품목코드 · 사양 코드 칸 채움 ⑤ 출력: 「넣음 …」, 「키인 파일을 고쳤습니다: 키인_….xlsx」.

- [ ] **Step 1: 시험 먼저**
```python
def test_factory_add_fills_keyin_and_ledger(work_with_keyin):
    main(["factory-add", "VTS-MFD-12=ACMEMODEL2-00000002:ACMEMODEL2/X", "--source", "캡처"])
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx")["키인"]
    assert ws["J9"].value == "ACMEMODEL2-00000002" and ws["K9"].value == "ACMEMODEL2/X"
    assert [r.factory for r in read_ledger(data) if r.part == "VTS-MFD-12"] == ["ACMEMODEL2-00000002"]
def test_factory_add_keeps_existing_value(...)        # different 로 보고, 바꾸지 않음
def test_factory_add_locked_keyin_changes_nothing(...) # Review Focus 1: 공장코드.xlsx 도 그대로
```
- [ ] **Step 2-4:** FAIL → 구현 → PASS
- [ ] **Step 5:** 커밋 `43 캡처로 공장코드 넣고 키인 파일 · PO누적 자동 고침(factory-add)`

---

### Task 10 — 작업 10 (커밋 44): Approved TP 읽기 · 「새 TP 왔어」 · PO 정리 때 TP 반영

**Files:**
- Create: `workroom/tp.py`, `.claude/skills/tp-update/SKILL.md` (트리거 「새 TP 왔어」 · 「TP 받았어」), `.claude/skills/tp-update/references/tp-rules.md` (TP 추출 JSON 칸마다 적는 법)
- Modify: `workroom/keyin.py` (`fill_tp`), `workroom/process.py` (키인 파일을 쓰기 전에 아직 쓰지 않은 TP 가운데 맞는 것 찾기), `workroom/__main__.py` (명령 `tp-pending` · `tp-apply`)
- Test: `tests/test_tp.py`

**Interfaces:**
- Produces: `TP_RECORD = "TP기록.csv"`, 열 `["처리일시", "원본파일", "원본지문", "상태", "PO번호", "사유"]`, 상태 `USED = "넣음"`, `WAIT = "아직 쓰지 않음"`, `CHECK = "확인필요"`.
- Produces: `TP_SCHEMA_EXAMPLE` (가짜 값): `{"원본파일", "원본지문", "읽기상태", "읽지못한이유", "SPR번호", "Q번호", "요청일": "YYYY-MM-DD", "유효기간": "YYYY-MM-DD", "통화": "EUR", "숫자표기": "1,234.56", "품목": [{"공장사양코드", "수량", "정가", "승인계수", "승인TP"}], "메모"}`
- Produces: `@dataclass TpDoc: source, fingerprint, spr, q_no, requested: date, valid_until: date, lines: list[TpLine(spec, qty: Decimal, total: Decimal)]`; `load_tp(path) -> TpDoc` (모양이 틀리면 `TpError`).
- Produces: `unit_price(total: Decimal, qty: Decimal) -> tuple[Decimal, bool]` — `q = total / qty`(Decimal 기본 정밀도), `r = q.quantize(Decimal("0.001"), ROUND_HALF_UP)`, 돌려주는 값 `(r, r != q)`. 둘째 값이 True 인 칸에만 메모를 붙인다. 이 반올림은 이 함수에만 있다.
- Produces: `match_tp(tp: TpDoc, ledger: list[LedgerRow], today: date) -> TpMatch` — `TpMatch(po_no: str | None, reason: str)`. 후보 = TP 칸이 빈 PO. 한 PO 의 (spec_key(사양), 수량) 묶음이 TP 줄 묶음과 **똑같고**(남는 줄 · 모자라는 줄 없음) TP 요청일 ≥ PO 발주일 · 유효기간 ≥ today 인 PO 가 **딱 하나**일 때만 po_no. 사양 코드가 빈 줄이 있는 PO 는 후보가 아니고 reason 에 「공장 사양 코드가 없는 품목」을 적는다.
- Produces: `tp_fill(tp: TpDoc, ledger_rows_of_po: list[LedgerRow]) -> TpFill` (단가 · 금액 · 반올림 표시; label 「Q000123 · 요청 2026-04-15 · 유효 2026-05-15」 모양 — 시험은 가짜 번호)
- Produces: `fill_tp(path: Path, fill: TpFill, backup_dir: Path, now: datetime) -> None` (L · M · N 칸과 TP 행)
- CLI `tp-pending`: `Approved TP` 의 PDF 가운데 TP기록에 「넣음」이 아닌 것 + 읽을파일 · 추출파일(지금 `pending` 과 같은 JSON 모양, 읽기용 사본은 `records.prepare_reading`).
- CLI `tp-apply <TP추출JSON>`: load → 잠김 확인(PO누적 · 키인 파일) → match_tp → 하나면 fill_tp + PO누적 TP 칸 + TP기록 「넣음」, 아니면 TP기록 「아직 쓰지 않음」(맞는 PO 없음) 또는 「확인필요」(둘 이상 · 일부만 · 유효기간 지남) + 이유. 출력: 「결과: 넣음|아직 쓰지 않음|확인필요」, 「키인 파일: …」, 「TP 가 아직 없는 PO: …」.
- process: 키인 파일을 쓰기 전에 TP기록의 「아직 쓰지 않음」 TP 추출 JSON 들을 이 PO 하나만 후보로 match_tp 해 맞으면 TpFill 을 넘기고 TP기록 「넣음」.

- [ ] **Step 1: 시험 먼저**
```python
def test_unit_price_rounds_half_up_3():
    assert unit_price(Decimal("29533"), Decimal("12")) == (Decimal("2461.083"), True)
    assert unit_price(Decimal("96192"), Decimal("12")) == (Decimal("8016"), False)
    assert unit_price(Decimal("1.2345"), Decimal("1")) == (Decimal("1.235"), True)      # 넷째 자리 5 → 올림
    assert unit_price(Decimal("1.2344"), Decimal("1")) == (Decimal("1.234"), True)      # 넷째 자리 4 → 버림
def test_match_tp_single_po(...)
def test_match_tp_two_pos_no_update(...)              # Review Focus 3
def test_match_tp_partial_lines_no_update(...)        # Review Focus 3
def test_match_tp_expired(...)
def test_tp_apply_updates_keyin_ledger_record(...)    # L8 단가 · M8 금액 · N8 메모 「합계 ÷ 수량, 소수 3자리 반올림」
def test_tp_waits_then_used_when_po_arrives(...)      # TP 먼저 → 「아직 쓰지 않음」 → PO 정리 때 키인 파일에 들어감
def test_tp_pending_skips_used(...)
```
- [ ] **Step 2-4:** FAIL → 구현 → PASS
- [ ] **Step 5:** 커밋 `44 Approved TP 읽어 키인 파일 · PO누적에 넣기(tp-apply)`

---

### Task 11 — 작업 11 (커밋 45): 공장 CI · DN · PL 읽기 · 「공장 CI 왔어」 · 고객 CI · DN 합치기

**Files:**
- Create: `workroom/factory_docs.py`, `.claude/skills/factory-cidn/SKILL.md` (트리거 「공장 CI 왔어」 · 「공장 서류 왔어」), `.claude/skills/factory-cidn/references/factory-rules.md`
- Modify: `workroom/__main__.py` (명령 `factory-pending` · `factory-apply`), `.claude/skills/cidn-make/SKILL.md` (공장 서류를 못 읽을 때의 손 방법이라고)
- `make_cidn(repo, po_no, quantities, now)` 는 고치지 않고 부른다. `quantities` 열쇠는 지금 `cidn --qty 품목코드=수량` 이 넘기는 것과 같은 모양(고객 품목코드 글자).
- Test: `tests/test_factory_docs.py`

**Interfaces:**
- Produces: `FACTORY_RECORD = "공장서류기록.csv"` (열 처리일시 · 원본파일 · 원본지문 · 종류 · 번호 · 상태 · PO번호 · 사유; 상태 「만듦」 · 「확인필요」)
- Produces: `FACTORY_SCHEMA_EXAMPLE`: `{"원본파일", "원본지문", "읽기상태", "읽지못한이유", "종류": "CI|DN|PL", "번호"(Delivery number / Loading reference), "날짜", "공장주문번호", "숫자표기": "1.234,56", "품목": [{"공장품목코드", "수량", "출하수량", "남은수량"}], "짐": [{"짐번호", "길이", "너비", "높이", "부피", "순중량", "총중량"}], "합계": {"짐수", "부피", "순중량", "총중량"}, "메모"}` — CI 는 품목(수량), DN 은 품목(출하수량 · 남은수량), PL 은 짐 · 합계. 가격 칸은 없다.
- Produces: `@dataclass Shipment: number: str; factory_order: str; lines: dict[str, Decimal]  # 공장 품목코드 → 출하 수량; packages: list[Package]; totals: Totals | None`
- Produces: `group_docs(docs: list[FactoryDoc]) -> list[Shipment]` — 같은 번호끼리. CI 수량 합과 DN 출하 수량 합이 공장 품목코드마다 같아야 한다(DN 이 없으면 CI 만). 다르면 `FactoryDocError("공장 CI 와 DN 의 수량이 다릅니다: …")`.
- Produces: `plan_customer_docs(shipments: list[Shipment], factory: dict[str, FactoryCode], ledger: list[LedgerRow]) -> list[CustomerShipment]` — 공장 코드 → 고객 품목코드(공장코드.xlsx 를 거꾸로), 공장 주문번호가 PO누적에 있으면 그 PO, 없으면 남은 수량이 있는 줄에서 그 고객 품목코드를 가진 PO 가 딱 하나. 같은 PO 끼리 합침. `CustomerShipment(po_no, quantities: dict[고객 품목코드, Decimal], shipments: list[Shipment])`. 공장코드 없음 · PO 없음 · PO 둘 이상 · 남은 수량 초과면 `FactoryDocError`(이유).
- CLI `factory-pending`: `Factory CIDN` 의 PDF 가운데 기록에 「만듦」이 아닌 것 + 읽을파일 · 추출파일.
- CLI `factory-apply <추출JSON> ...` (이번에 들어온 것 모두): group → plan → PO 마다 `make_cidn(repo, po_no, quantities, now)` → (작업 12) PL → PO누적 update(출하 · 남은 · 마지막 출하 = 공장 DN 날짜, 없으면 CI 날짜 · 상태 · 공장 주문번호) → 기록. 잠김은 시작 전에 모두 확인. 한 PO 가 실패하면 그 PO 만 확인필요, 다른 PO 는 진행.

- [ ] **Step 1: 시험 먼저** (가짜 공장 코드 `ACMEMODEL1-00000001`, 고객 코드 `VTS-CDU-300`; `make_cidn` 은 monkeypatch 로 호출 인자만 받아 두는 가짜)
```python
def test_group_ci_dn_same_number_ok(): ...
def test_group_ci_dn_qty_mismatch_raises():          # Review Focus 4
    with pytest.raises(FactoryDocError, match="수량이 다릅니다"): group_docs([ci(4), dn(shipped=3)])
def test_plan_merges_two_cis_of_same_po(): ...        # CI 2장(제품 둘) → PO 하나, 고객 코드 두 개
    assert plans == [CustomerShipment("PO-1001", {"VTS-CDU-300": Decimal("12"), "VTS-MFD-12": Decimal("4")}, ...)]
def test_plan_uses_factory_order_number_first(): ...
def test_plan_over_remaining_raises(): ...            # Review Focus 4
def test_plan_missing_factory_code_raises(): ...
def test_factory_apply_calls_make_cidn_and_updates_ledger(work, monkeypatch): ...
    assert called == [("PO-1001", {"VTS-CDU-300": Decimal("10")})]
    assert [r.status for r in read_ledger(data) if r.part == "VTS-CDU-300"] == ["출하 완료"]
def test_factory_pending_skips_done(...)
def test_european_number_style_in_pl():               # "1950,000" → Decimal("1950.000")
```
- [ ] **Step 2-4:** FAIL → 구현 → PASS
- [ ] **Step 5:** 커밋 `45 공장 CI · DN · PL 로 고객 CI · DN 만들기(factory-apply)`

---

### Task 12 — 작업 12 (커밋 46): 고객 PL

**Files:**
- Create: `workroom/customer_pl.py`
- Modify: `workroom/factory_docs.py` (`factory-apply` 가 PL 이 있는 PO 에 만들기), `workroom/cidn.py` (ps1 을 부르는 부분을 `run_excel_job(job: dict) -> tuple[bool, str]` 로 빼서 함께 씀)
- Test: `tests/test_customer_pl.py`

**Interfaces:**
- Produces: `PL_NAME = "PL_{PO번호}.xlsx"` (회차 2부터 `_2`, CI · DN 과 같은 규칙), 시트 `PL`.
- Produces: `write_pl(path: Path, po_no: str, address: str | None, rows: list[PlRow], totals: Totals) -> None` — 머리: 「PACKING LIST」 · `Customer PO` · Bill to · Ship to(고객표 주소, 고객 CI 와 같은 글). 표: 짐 번호 · 고객 품목코드 · 품명 · 길이 · 너비 · 높이(mm) · 부피(m³) · 순중량 · 총중량(kg). 합계 줄: 공장 PL 합계를 옮기고, 프로그램이 더한 값과 다르면 `PlError`. 공장 주문번호 · 공장 주소 · 은행 정보는 넣지 않는다.
- Produces (cidn.py, `make_cidn` 앞부분을 빼냄): `load_po_extraction(data: Path, po_no: str) -> Extraction` — 지금 `make_cidn` 이 처리기록 → 추출 JSON 을 찾는 코드 그대로. `make_cidn` 도 이것을 부른다.
- Produces: `make_pl(repo: Path, customer_shipment: CustomerShipment, factory: dict[str, FactoryCode], round_no: int) -> tuple[Path, Path]` — `load_po_extraction` 으로 PO 를 읽어 품명 · 주소(`resolve_address`)를 얻고, xlsx 를 openpyxl 로 쓴 뒤 `run_excel_job({"xlsx", "pdf", "pdf_sheets": ["PL"], "ops": []})` 로 PDF. 결과는 `CIDN출력`.
- 짐 → 고객 품목코드: 같은 번호의 CI 품목이 하나면 그 품목, 둘 이상이면 품목 칸은 「여러 품목」(짐마다 품목을 지어내지 않음).

- [ ] **Step 1: 시험 먼저**
```python
def test_write_pl_layout_and_totals(tmp_path):
    write_pl(path, "PO-1001", "ACME COOLING CO., LTD\n1, Sample-ro,\nSeoul\nSouth Korea", rows, Totals(12, Decimal("61.344"), Decimal("5268"), Decimal("7428")))
    ws = openpyxl.load_workbook(path)["PL"]
    assert "PO-1001" in str(ws["B3"].value) and ws["A10"].value == "FG0000001"
def test_write_pl_total_mismatch_raises(tmp_path): ...
def test_pl_has_no_factory_order_or_bank(tmp_path): ...   # 시트 어디에도 공장주문번호 · "IBAN" 이 없음
def test_make_pl_with_real_excel(tmp_path): ...          # 엑셀 없으면 skip (test_make_cidn_with_real_excel 과 같은 방식)
```
- [ ] **Step 2-4:** FAIL → 구현 → PASS
- [ ] **Step 5:** 커밋 `46 공장 PL 로 고객 PL(엑셀 · PDF) 만들기`

---

### Task 13 — 작업 13 (커밋 47): 문서 · 스킬 마무리

**Files:**
- Modify: `README.md` (폴더 그림 · 일의 순서 표 — 설계 23.3 그대로), `CLAUDE.md` (스킬 표에 `customer-import` · `tp-update` · `factory-cidn`, 「출력」 → 새 폴더 이름, 하지 않는 것에 「PO누적 · 공장코드 · 키인 파일을 엑셀로 직접 고치지 않는다」), `docs/인수인계.md` (3 · 4 · 5 · 6 · 7 · 10절: 오늘 결정 · 새 명령 · 확인하지 못한 것), `.claude/skills/po-process/SKILL.md` · `references/extraction-rules.md` (결과 보고에 키인 파일 · PO누적 · 공장코드 없음), `.claude/skills/po-reprocess/SKILL.md` (키인 파일 · PO누적도 정리됨), `.claude/skills/work-order/SKILL.md` (폴더 이름), `workroom/about.py` (새 폴더 · 표 이름)
- Test: `tests/test_docs.py`

- [ ] **Step 1: 시험 먼저**
```python
def test_docs_name_new_folders_and_skills():
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    for word in ("PO입력", "Approved TP", "Factory CIDN", "T&C출력", "키인파일출력", "CIDN출력", "PO누적", "공장코드.xlsx"):
        assert word in readme
    claude = (ROOT / "CLAUDE.md").read_text(encoding="utf-8")
    for name in ("customer-import", "tp-update", "factory-cidn"):
        assert name in claude
def test_new_skills_schema_examples_match():      # tp-rules.md · factory-rules.md 의 json 블록 = 스키마 예시
def test_no_real_names_in_repo_text(): ...        # 이 계획이 더한 파일들에 「공장 item code」 옛 이름이 없음
```
- [ ] **Step 2-4:** FAIL → 고침 → `uv run pytest -q` 전체 PASS
- [ ] **Step 5:** 실제 자료 검사(마크업표 · 고객표 · 공장코드의 품목코드 · 고객 이름이 저장소 글에 없는지 — 지난 커밋들과 같은 방법)
- [ ] **Step 6:** 커밋 `47 새 폴더 · 키인 파일 · 공장 서류 흐름을 문서와 스킬에 반영`

---

### Task 14 — 작업 14 (커밋 48): 새 품목을 넣을 때 FS Category 도 함께

설계 23.12. 대표 결정 2026-11-16: 빈 분류 · 이미 있는 값 · 이미 만든 T&C 는 손대지 않고, 새로 넣는 품목만.

**Files:**
- Modify: `workroom/markup.py` (`AddReport` 에 `no_category: list[str]` · `new_category: list[str]`), `workroom/__main__.py` (`markup-add` 출력), `.claude/skills/screen-update/SKILL.md` (캡처에서 FS Category 도 읽어 표에 넣고, 없으면 묻고, `코드=율:분류` 로 넣기)
- Test: `tests/test_markup_add.py`, `tests/test_docs.py`

**Interfaces:**
- Produces: `AddReport.no_category` — 새로 넣었는데 분류가 없는 품목. `AddReport.new_category` — 새로 넣은 분류 가운데 마크업표의 기존 분류(넣기 전 표의 FS Category 값들)에 없는 것, 「품목 (분류)」 글.
- `markup-add` 출력에 줄 추가: 「알림: FS Category 없이 넣었습니다: …」, 「알림: 처음 보는 분류(오타?): …」. 넣기는 그대로 한다.

- [ ] **Step 1: 시험 먼저**
```python
def test_add_without_category_is_reported(tmp_path):
    report = add_parts(path, [("ACME-NEW1", Decimal("3"), None)], "캡처", NOW, backup)
    assert report.added == ["ACME-NEW1"] and report.no_category == ["ACME-NEW1"]
def test_add_with_unknown_category_is_warned(tmp_path):     # 표에 LARGE UPS 만 있을 때
    report = add_parts(path, [("ACME-NEW2", Decimal("3"), "LARGE UPSS")], "캡처", NOW, backup)
    assert report.new_category == ["ACME-NEW2 (LARGE UPSS)"] and load_categories(path)[part_key("ACME-NEW2")] == "LARGE UPSS"
def test_add_with_known_category_no_warning(tmp_path): ...
def test_cli_markup_add_prints_category_notes(tmp_path): ...
def test_screen_update_skill_reads_category():                # 스킬에 「FS Category」 와 「코드=율:분류」 안내
```
- [ ] **Step 2-4:** FAIL → 구현 → `uv run pytest -q` PASS
- [ ] **Step 5:** 커밋 `48 새 품목을 넣을 때 FS Category 도 함께(없으면 · 처음 보면 알림)`

---

## 끝난 뒤 (계획 밖, 대표와 함께)

- 대표가 친구의 CIDN 엑셀을 주면 `customers-import` 미리 보기 → 약칭 확인 → `--write`.
- 실제 PO 하나로 「PO 정리」 → 키인 파일 · PO누적 확인, 실제 TP · 공장 CI 로 `tp-apply` · `factory-apply` 를 연습 폴더(`C:\PO작업실_연습`)에서 먼저 돌려 본다.
- 친구 답(질문 14 · 21 · 24 · 24-1 · 25 · 28~31)이 오면 키인 원화 칸 · 고객 PL 양식 · Ship to 를 고친다.
