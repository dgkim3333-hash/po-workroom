"""공장코드.xlsx: 품목코드 → 공장코드 · 사양 코드.

회사가 사람이 관리하는 표다. 프로그램은 읽기만 한다(줄을 더하는 일은 확인을 받은 뒤 다른 명령이 한다).
첫 시트 1행 머리글에 'Item Code' 와 'Factory Code'(옛 이름 '고객 품목코드' · '공장 품목코드' 도 읽음) 가 꼭 있어야 하고 나머지 열은 없어도 된다.
찾는 열쇠는 마크업표와 같은 같은 품목 규칙(markup.item_code): '모델-코드' 로 적어도 코드만 적어도 같은 품목.
"""
import io
import os
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Font
from openpyxl.utils import column_index_from_string, get_column_letter

from workroom.backup import backup_copy
from workroom.markup import AddReport, item_code
from workroom.names import FACTORY_CODE, FACTORY_ITEM, ITEM, ITEM_CODE, SPEC_CODE, canon, factory_item

FACTORY_FILE = "공장코드.xlsx"
ITEM_COLUMN = ITEM                      # 품목(고객 PO 에 「품목-품목코드」로 적혔을 때의 앞부분). 모르면 빈 칸
CUSTOMER_COLUMN = ITEM_CODE             # 품목코드
FACTORY_ITEM_COLUMN = FACTORY_ITEM      # 공장 품목(공장코드의 - 앞부분). 프로그램이 채운다
FACTORY_COLUMN = FACTORY_CODE           # 공장코드
SPEC_COLUMN = SPEC_CODE                 # 사양 코드
DESC_COLUMN = "품명"
SOURCE_COLUMN = "출처"
DATE_COLUMN = "넣은 날"
NOTE_COLUMN = "확인"
MEMO_COLUMN = "메모"

# 가짜 예시. 친구가 자기 품목으로 바꾼다
EXAMPLE_ROWS = [[None, "01234567", "ACMEMODEL1", "ACMEMODEL1-00000001", "ACMEMODEL1/A/B/C", "가짜 예시 품목", None, None,
                 "가짜 예시입니다. 지우고 실제 코드를 적으세요", None]]
_ALL_COLUMNS = [ITEM_COLUMN, CUSTOMER_COLUMN, FACTORY_ITEM_COLUMN, FACTORY_COLUMN, SPEC_COLUMN, DESC_COLUMN, SOURCE_COLUMN,
                DATE_COLUMN, NOTE_COLUMN, MEMO_COLUMN]
_WIDTHS = {ITEM_COLUMN: 16, CUSTOMER_COLUMN: 18, FACTORY_ITEM_COLUMN: 16, FACTORY_COLUMN: 26, SPEC_COLUMN: 26, DESC_COLUMN: 20,
           SOURCE_COLUMN: 12, DATE_COLUMN: 12, NOTE_COLUMN: 34, MEMO_COLUMN: 20}
_CODE_COLUMNS = (ITEM_COLUMN, CUSTOMER_COLUMN, FACTORY_ITEM_COLUMN, FACTORY_COLUMN, SPEC_COLUMN)


class FactoryError(Exception):
    """공장코드표를 쓸 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass(frozen=True)
class FactoryCode:
    customer: str   # 품목코드(표에 적힌 그대로)
    factory: str    # 공장코드
    spec: str       # 사양 코드(없으면 빈 글자)


def _text(value) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def _squash(text: str) -> str:
    return re.sub(r"\s+", "", text).casefold()


def spec_key(text: str) -> str:
    """사양 코드 비교용: 앞의 역슬래시 · 공백 · 끝의 '/' 를 떼고 대문자. 끝에 이어진 추가 사양 번호 묶음은 차례를 맞춘다.

    사양 코드는 「모델/글자/글자/…」이고 자리마다 뜻이 달라 순서를 지킨다. 다만 끝에 이어 붙는 추가 사양 번호
    (숫자 6자리, 예 …/X/000300/000100)는 서류마다 적는 순서가 다르다(TP 와 공장 CI) — 같은 묶음이면 같은 사양이다.
    6자리가 아닌 숫자는 자리 글자일 수 있어 순서를 지킨다(다른 사양을 같다고 보면 틀린 PO 에 TP 가 들어간다)."""
    parts = re.sub(r"\s+", "", str(text or "")).lstrip("\\").upper().rstrip("/").split("/")
    start = len(parts)
    while start > 1 and re.fullmatch(r"\d{6}", parts[start - 1]):
        start -= 1
    return "/".join(parts[:start] + sorted(parts[start:]))


def load_factory(path: Path) -> dict[str, FactoryCode]:
    """공장코드표를 읽는다. 열쇠는 item_code(품목코드). 파일이 없으면 빈 표."""
    path = Path(path)
    try:
        data = path.read_bytes()
    except FileNotFoundError:
        return {}
    except OSError as e:
        raise FactoryError(f"{FACTORY_FILE} 를 읽지 못했습니다(엑셀에 열려 있으면 닫으세요): {e}") from None
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    except Exception as e:
        raise FactoryError(f"{FACTORY_FILE} 를 열지 못했습니다(엑셀 통합 문서 .xlsx 인지 확인): {e}") from None
    try:
        rows = list(wb.worksheets[0].iter_rows(values_only=True))
    finally:
        wb.close()
    header = [canon(_text(v)) for v in (rows[0] if rows else [])]      # 옛 칸 이름의 표도 읽는다
    if CUSTOMER_COLUMN not in header or FACTORY_COLUMN not in header:
        raise FactoryError(f"{FACTORY_FILE} 첫 줄(머리글)에 '{CUSTOMER_COLUMN}' 와 '{FACTORY_COLUMN}' 열이 있어야 합니다.")
    twice = [name for name in (CUSTOMER_COLUMN, FACTORY_COLUMN, SPEC_COLUMN) if header.count(name) > 1]
    if twice:        # 옛 이름과 새 이름의 칸이 함께 있으면 어느 칸이 맞는지 알 수 없다
        raise FactoryError(f"{FACTORY_FILE} 첫 줄(머리글)에 같은 뜻의 칸이 둘 있습니다({', '.join(twice)} — 옛 이름의 칸과 새 이름의 칸이 "
                           "함께 있는지 보세요). 한 칸만 남기고 다시 하세요")
    cust_at, fact_at = header.index(CUSTOMER_COLUMN), header.index(FACTORY_COLUMN)
    spec_at = header.index(SPEC_COLUMN) if SPEC_COLUMN in header else None

    def cell(row, at):
        return _text(row[at]) if at is not None and at < len(row) else ""

    table: dict[str, FactoryCode] = {}
    conflicts: list[str] = []
    for row in rows[1:]:
        customer, factory = cell(row, cust_at), cell(row, fact_at)
        if not customer or not factory:
            continue
        key = item_code(customer)
        entry = FactoryCode(customer, factory, cell(row, spec_at))
        old = table.get(key)
        if old is None:
            table[key] = entry
        elif _squash(old.factory) != _squash(factory):
            conflicts.append(f"{old.customer} → {old.factory} / {customer} → {factory}")
        elif entry.spec and not old.spec:
            table[key] = FactoryCode(old.customer, old.factory, entry.spec)
        elif entry.spec and spec_key(old.spec) != spec_key(entry.spec):
            conflicts.append(f"{old.customer} / {customer} 는 공장 코드가 같지만 사양 코드가 다릅니다 "
                             f"('{old.spec}' / '{entry.spec}')")
    if conflicts:
        shown = "; ".join(conflicts[:5]) + (f" 외 {len(conflicts) - 5}건" if len(conflicts) > 5 else "")
        raise FactoryError(f"{FACTORY_FILE} 에 같은 품목이 다른 공장 코드로 여러 줄 있습니다(또는 사양 코드가 다릅니다): {shown}")
    return table


UNCONFIRMED = "확인 필요"


def unconfirmed_rows(path: Path) -> list[tuple[str, str, str, str]]:
    """「확인」 칸에 「확인 필요」가 남은 줄: (품목코드, 공장코드, 출처, 넣은 날). 자동으로 넣고 사람이 아직 확인하지 않은 줄이다.

    시험 때 넣은 가짜 값이 실제 표에 남아 있지 않은지 볼 때 쓴다. 파일이 없거나 읽을 수 없으면 빈 목록(읽기 오류는 load_factory 가 알린다)."""
    try:
        wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), data_only=True)
    except Exception:
        return []
    try:
        rows = list(wb.worksheets[0].iter_rows(values_only=True))
    finally:
        wb.close()
    header = [canon(_text(v)) for v in (rows[0] if rows else [])]      # 옛 칸 이름의 표도 읽는다
    if CUSTOMER_COLUMN not in header or FACTORY_COLUMN not in header or NOTE_COLUMN not in header:
        return []
    at = {name: header.index(name) for name in (CUSTOMER_COLUMN, FACTORY_COLUMN, SOURCE_COLUMN, DATE_COLUMN, NOTE_COLUMN)
          if name in header}

    def cell(row, name):
        i = at.get(name)
        if i is None or i >= len(row):
            return ""
        value = row[i]
        return value.strftime("%Y-%m-%d") if hasattr(value, "strftime") else _text(value)

    return [(cell(row, CUSTOMER_COLUMN), cell(row, FACTORY_COLUMN), cell(row, SOURCE_COLUMN), cell(row, DATE_COLUMN))
            for row in rows[1:]
            if cell(row, CUSTOMER_COLUMN) and cell(row, FACTORY_COLUMN) and UNCONFIRMED in cell(row, NOTE_COLUMN)]


def factory_for(table: dict[str, FactoryCode], part: str) -> FactoryCode | None:
    return table.get(item_code(part))


def customers_for(table: dict[str, FactoryCode], factory_code: str) -> list[FactoryCode]:
    """공장코드(대소문자 · 공백 무시)가 같은 줄들."""
    want = _squash(str(factory_code or ""))
    return [entry for entry in table.values() if _squash(entry.factory) == want]


def write_example_factory(path: Path) -> None:
    """가짜 예시 공장코드표."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "공장코드"
    ws.append(_ALL_COLUMNS)
    for row in EXAMPLE_ROWS:
        ws.append(row)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for n, column in enumerate(_ALL_COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(n)].width = _WIDTHS[column]
    ws.freeze_panes = "A2"
    for row in ws.iter_rows(min_row=2, max_col=len(_CODE_COLUMNS)):
        for c in row:
            c.number_format = "@"
    wb.save(path)


def parse_factory_entry(text: str) -> tuple[str, str, str]:
    """「고객코드=공장코드」 또는 「고객코드=공장코드:사양코드」를 (품목코드, 공장코드, 사양 코드)로."""
    code, sep, rest = str(text).partition("=")
    factory, _, spec = rest.partition(":")
    code, factory, spec = code.strip(), factory.strip(), spec.strip()
    if not sep or not code or not factory:
        raise FactoryError(f"'{text}' 는 고객코드=공장코드 모양이 아닙니다(예: 01234567=ACMEMODEL1-00000001:ACMEMODEL1/A)")
    # 공장코드 · 사양 코드는 영문 · 숫자 · 기호뿐이다. 한글 · 전각 글자는 캡처를 잘못 읽은 것(옆 캡처 글이 붙음 등)
    odd = [ch for ch in factory + spec if not 32 <= ord(ch) < 127]
    if odd:
        raise FactoryError(f"'{text}' 의 공장코드 · 사양 코드에 영문 · 숫자 · 기호가 아닌 글자('{''.join(odd)}')가 있습니다. "
                           "캡처를 다시 보고 글자 확인 뒤 넣으세요(아무것도 넣지 않았습니다)")
    return code, factory, spec


def _locked(path: Path) -> bool:
    from workroom import excel_out
    return excel_out.is_locked(path)


def _special(ws) -> list[str]:
    """칸을 끼워 넣으면 어긋나는 엑셀 기능이 이 통합 문서에 있는지. 있으면 그 이름들(없으면 빈 목록).

    openpyxl 의 칸 끼워 넣기는 값만 옮긴다. 표 서식의 범위 · 병합 · 필터 · 데이터 유효성 · 조건부 서식 · 수식은 옛 자리에 남아
    엑셀에서 열리지 않거나(표 서식) 다른 칸에 걸린다(검토 2026-12-02). 그런 표는 모양을 바꾸지 않는다.
    """
    found: list[str] = []
    if ws.tables:
        found.append("표 서식")
    if ws.merged_cells.ranges:
        found.append("병합한 칸")
    if ws.auto_filter.ref:
        found.append("필터")
    if ws.data_validations is not None and ws.data_validations.dataValidation:
        found.append("데이터 유효성")
    if len(ws.conditional_formatting):
        found.append("조건부 서식")
    book = ws.parent
    if any(cell.data_type == "f" for sheet in book.worksheets for row in sheet.iter_rows() for cell in row):
        found.append("수식")
    if len(book.defined_names) or any(sheet.print_area for sheet in book.worksheets):
        found.append("이름 정의 · 인쇄 영역")
    return found


def _is_new_shape(ws) -> bool:
    raw = [str(c.value).strip() for c in ws[1] if c.value is not None]
    return ITEM_COLUMN in raw and FACTORY_ITEM_COLUMN in raw and all(canon(name) == name for name in raw)


def keeps_old_shape(path: Path) -> list[str]:
    """이 표가 옛 모양인데 엑셀 기능 때문에 새 모양으로 바꾸지 않는 표면 그 까닭들(아니면 빈 목록). 읽기만 한다."""
    try:
        wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()))
    except Exception:
        return []
    try:
        ws = wb.worksheets[0]
        return [] if _is_new_shape(ws) else _special(ws)
    finally:
        wb.close()


def _insert_column(ws, at: int, name: str) -> None:
    """at 자리에 빈 칸을 끼워 넣고 머리글을 적는다. 칸 너비 · 숨김 · 틀 고정이 제 칸을 따라가게 한다."""
    dims: dict[int, tuple] = {}
    last = max(ws.max_column, at) + 1
    for key, dim in list(ws.column_dimensions.items()):
        low = dim.min or column_index_from_string(key)
        for n in range(low, min(dim.max or low, last) + 1):      # 엑셀이 저장한 표는 같은 너비의 칸이 한 묶음(min~max)이다
            dims[n] = (dim.width, bool(dim.hidden))
    ws.insert_cols(at)
    for key in list(ws.column_dimensions.keys()):
        del ws.column_dimensions[key]
    for n, (width, hidden) in dims.items():
        dim = ws.column_dimensions[get_column_letter(n + 1 if n >= at else n)]
        if width is not None:
            dim.width = width
        dim.hidden = hidden
    ws.column_dimensions[get_column_letter(at)].width = _WIDTHS[name]
    ws.cell(1, at, name).font = Font(bold=True)
    pane = ws.freeze_panes
    if pane:
        letters = "".join(ch for ch in pane if ch.isalpha())
        frozen = column_index_from_string(letters)
        if at < frozen:                                 # 고정한 칸들 사이에 끼워 넣었으면 고정 자리를 한 칸 민다
            ws.freeze_panes = f"{get_column_letter(frozen + 1)}{pane[len(letters):]}"


def _upgrade(ws) -> dict[str, int]:
    """시트를 지금 모양으로 맞추고 칸 이름 → 칸 번호를 돌려준다(쓰기 전에 부른다 · 설계 「코드 이름」).

    옛 칸 이름을 새 이름으로 바꾸고, 없으면 Item 칸(Item Code 바로 앞) · Factory Item 칸(Factory Code 바로 앞)을 끼워 넣고,
    Spec Code · 출처 · 넣은 날 · 확인 칸을 끝에 더한다. Factory Item 은 Factory Code 로 다시 채운다(계산되는 칸).

    표 서식 · 병합 · 필터 · 수식 같은 엑셀 기능이 있는 표(_special)는 머리글도 칸 자리도 바꾸지 않는다 — 옛 이름 그대로 읽고 쓴다.
    그때 돌려주는 것에는 Item · Factory Item 칸이 없을 수 있다(쓰는 쪽이 있을 때만 쓴다).
    """
    def header() -> list[str]:
        return [canon(c.value) for c in ws[1]]

    if not _special(ws):
        for cell in ws[1]:
            if cell.value is not None and canon(cell.value) != str(cell.value):
                cell.value = canon(cell.value)
        for new, before in ((ITEM_COLUMN, CUSTOMER_COLUMN), (FACTORY_ITEM_COLUMN, FACTORY_COLUMN)):
            if new not in header():
                _insert_column(ws, header().index(before) + 1, new)
    names_now = header()
    for column in (SPEC_COLUMN, DESC_COLUMN, SOURCE_COLUMN, DATE_COLUMN, NOTE_COLUMN):      # 보관 서류 읽기와 같은 칸들
        if column not in names_now:
            names_now.append(column)
            ws.cell(1, len(names_now), column).font = Font(bold=True)
    at = {column: names_now.index(column) + 1 for column in names_now if column}
    if FACTORY_ITEM_COLUMN in at:
        for r in range(2, ws.max_row + 1):
            code = _text(ws.cell(r, at[FACTORY_COLUMN]).value)
            cell = ws.cell(r, at[FACTORY_ITEM_COLUMN])
            if code or cell.value not in (None, ""):
                cell.value = factory_item(code) or None       # `-` 가 없는 공장코드면 비운다
                cell.number_format = "@"
    return at


def _open_for_write(path: Path):
    """쓰려고 표를 연다. (통합 문서, 첫 시트, 칸 이름 → 칸 번호). 엑셀에 열려 있거나 열 수 없으면 FactoryError."""
    if _locked(path):
        raise FactoryError(f"{FACTORY_FILE} 가 엑셀에 열려 있습니다. 닫고 다시 하세요")
    try:
        wb = openpyxl.load_workbook(path)
    except Exception as e:
        raise FactoryError(f"{FACTORY_FILE} 를 열지 못했습니다(엑셀 통합 문서 .xlsx 인지 확인): {e}") from None
    ws = wb.worksheets[0]
    return wb, ws, _upgrade(ws)


def _save_table(wb, path: Path) -> None:
    temp = path.with_name(path.name + ".tmp")
    try:
        wb.save(temp)
        os.replace(temp, path)
    except OSError as e:
        temp.unlink(missing_ok=True)
        raise FactoryError(f"{FACTORY_FILE} 에 쓰지 못했습니다: {e}") from None


def note_items(path: Path, pairs: "list[tuple[str, str]]", now: datetime, backup_dir: Path,
               filled: "list[str] | None" = None) -> list[str]:
    """고객 PO 에 「품목-품목코드」로 적혀 온 품목(Item)을 표의 그 품목코드 줄 Item 칸에 적는다(빈 칸일 때만).

    pairs: (품목, 품목코드 글). 표에 없는 품목코드는 건너뛴다. 이미 다른 품목이 적혀 있으면 바꾸지 않고 그 사실을 글로 돌려준다.
    적을 것이 없으면 파일을 건드리지 않는다. 표가 없으면 빈 목록. 엑셀에 열려 있으면 적지 않고 그 사실을 돌려준다.
    filled: 준 목록이 있으면 새로 적은 「품목(품목코드)」를 담는다.
    """
    path = Path(path)
    wanted: dict[str, str] = {}
    clash: dict[str, list[str]] = {}                # 같은 품목코드에 PO 마다 다른 품목이 적혀 있다: 어느 것이 맞는지 모르니 적지 않는다
    for item, code in pairs:
        item = str(item or "").strip()
        if not item:
            continue
        key = item_code(code)
        if key in wanted and _squash(wanted[key]) != _squash(item):
            clash.setdefault(key, [wanted[key]])
            if all(_squash(item) != _squash(seen) for seen in clash[key]):
                clash[key].append(item)
        wanted.setdefault(key, item)
    if not wanted or not path.exists():
        return []
    try:
        wb = openpyxl.load_workbook(path)
    except Exception:
        return []
    try:
        ws = wb.worksheets[0]
        header = [canon(c.value) for c in ws[1]]
        if CUSTOMER_COLUMN not in header:
            return []
        code_at = header.index(CUSTOMER_COLUMN) + 1
        item_at = header.index(ITEM_COLUMN) + 1 if ITEM_COLUMN in header else None
        todo: list[tuple[str, str]] = []            # (품목코드 글, 품목)
        told: list[str] = []
        for r in range(2, ws.max_row + 1):
            code = _text(ws.cell(r, code_at).value)
            item = wanted.get(item_code(code)) if code else None
            if item is None:
                continue
            have = _text(ws.cell(r, item_at).value) if item_at else ""
            if not have and item_code(code) in clash:
                told.append(f"품목코드 {code} 의 품목(Item)이 PO 마다 다르게 적혀 있습니다({' · '.join(clash[item_code(code)])}). "
                            f"{FACTORY_FILE} 의 Item 칸에 적지 않았습니다 — 맞는 것을 엑셀에서 직접 적으세요")
            elif not have:
                todo.append((code, item))
            elif _squash(have) != _squash(item):
                told.append(f"{FACTORY_FILE} 의 품목코드 {code} 줄에는 품목(Item)이 {have} 로 적혀 있는데 정리한 PO 에는 {item} 로 "
                            "적혀 있습니다. 표는 바꾸지 않았습니다")
        if not todo:
            return told
    finally:
        wb.close()
    try:
        wb, ws, at = _open_for_write(path)
    except FactoryError as e:
        return told + [f"{e}({FACTORY_FILE} 의 Item 칸에 품목을 적지 못했습니다. 다음에 같은 품목이 든 PO 를 정리할 때 적습니다)"]
    try:
        if ITEM_COLUMN not in at:                   # 표 서식 · 병합 · 수식이 있어 모양을 바꾸지 않는 표: Item 칸이 없다
            return told
        keys = {item_code(code): item for code, item in todo}
        for r in range(2, ws.max_row + 1):
            item = keys.get(item_code(_text(ws.cell(r, at[CUSTOMER_COLUMN]).value)))
            if item is not None and not _text(ws.cell(r, at[ITEM_COLUMN]).value):
                ws.cell(r, at[ITEM_COLUMN], item).number_format = "@"
        backup_copy(path, backup_dir, now)
        try:
            _save_table(wb, path)
        except FactoryError as e:
            return told + [str(e)]
    finally:
        wb.close()
    if filled is not None:
        filled.extend(f"{item}({code})" for code, item in todo)
    return told


def droppable_rows(path: Path) -> list[tuple[str, str, str, str]]:
    """지울 수 있는 줄: 출처가 「캡처」이고 「확인」 칸에 「확인 필요」가 남은 줄(시험 때 넣은 가짜 값일 수 있다)."""
    return [row for row in unconfirmed_rows(path) if row[2].strip() == "캡처"]


def drop_codes(path: Path, codes: list[str], now: datetime, backup_dir: Path) -> list[tuple[str, str]]:
    """사용자가 고른 품목코드의 「지울 수 있는 줄」을 표에서 지운다(백업 뒤). 지운 (품목코드, 공장코드)들.

    지울 수 있는 줄 = 출처가 「캡처」이고 「확인」 칸에 「확인 필요」가 남은 줄(droppable_rows 와 같은 조건). 사람이 확인한 줄 · 서류로
    넣은 줄은 이 명령으로 지우지 않는다(품목코드를 한 글자 잘못 말해 진짜 줄이 사라지지 않게 — 검토 2026-12-02).
    표에 없거나 지울 수 있는 줄이 없는 품목코드가 하나라도 있으면 아무것도 지우지 않고 FactoryError. 엑셀에 열려 있어도 FactoryError.
    """
    path = Path(path)
    table = load_factory(path)
    keys = list(dict.fromkeys(item_code(code) for code in codes))
    missing = [code for code in codes if item_code(code) not in table]
    if missing:
        raise FactoryError(f"{FACTORY_FILE} 에 없는 품목코드입니다: {', '.join(missing)}. 아무것도 지우지 않았습니다")
    wb, ws, at = _open_for_write(path)
    try:
        hits: dict[str, list[int]] = {key: [] for key in keys}
        for r in range(2, ws.max_row + 1):
            code = _text(ws.cell(r, at[CUSTOMER_COLUMN]).value)
            key = item_code(code) if code else None
            if key in hits and _text(ws.cell(r, at[SOURCE_COLUMN]).value) == "캡처" and UNCONFIRMED in _text(ws.cell(r, at[NOTE_COLUMN]).value):
                hits[key].append(r)
        kept = [code for code in dict.fromkeys(codes) if not hits[item_code(code)]]
        if kept:
            raise FactoryError(f"지울 수 있는 줄이 아닙니다: {', '.join(kept)} (출처가 「캡처」이고 「확인」 칸에 「확인 필요」가 남은 줄만 "
                               f"지웁니다). 아무것도 지우지 않았습니다. 그 줄을 정말 지우려면 엑셀에서 {FACTORY_FILE} 를 열어 직접 지우세요")
        gone: list[tuple[str, str]] = []
        special = bool(_special(ws))
        for r in sorted((r for rows in hits.values() for r in rows), reverse=True):
            gone.append((_text(ws.cell(r, at[CUSTOMER_COLUMN]).value), _text(ws.cell(r, at[FACTORY_COLUMN]).value)))
            if special:                                 # 줄을 빼면 표 서식의 범위 · 병합 · 유효성이 어긋난다: 그 줄의 칸만 비운다
                for c in set(at.values()):               # 표의 칸만 — 표 옆에 사용자가 적어 둔 수식 · 글은 그대로 둔다
                    cell = ws.cell(r, c)
                    if not isinstance(cell, MergedCell):
                        cell.value = None
            else:
                ws.delete_rows(r)
        backup_copy(path, backup_dir, now)
        _save_table(wb, path)
    finally:
        wb.close()
    return list(reversed(gone))


def add_codes(path: Path, entries: list[tuple[str, str, str]], source: str, now: datetime,
              backup_dir: Path, note: "str | None" = None) -> AddReport:
    """공장코드표에 없는 품목만 새 줄로 넣는다. 이미 있는 값은 바꾸지 않는다(다르면 different 로 알림). 넣기 전에 백업한다.

    note: 「확인」 칸에 적을 글. 없으면 「자동 입력(출처) 날짜, 확인 필요」. 사용자가 확인한 짝(공장 서류로 맞춤)은 그 글을 준다.

    공장 코드가 같고 표의 사양 코드 칸만 비어 있으면 그 빈 칸을 채운다(filled — 사양 코드가 비면 TP 를 맞춰 볼 수 없다).

    표가 엑셀에 열려 있거나 고쳐야 할 곳이 있으면 아무것도 쓰지 않고 FactoryError.
    """
    path = Path(path)
    seen: dict[str, str] = {}
    for customer, _, _ in entries:
        key = item_code(customer)
        if key in seen:
            raise FactoryError(f"품목 '{customer}' 가 두 번 적혀 있습니다('{seen[key]}'). 한 번만 적으세요")
        seen[key] = customer
    table = load_factory(path)                # 고쳐야 할 표에는 넣지 않는다
    report = AddReport()
    fresh: list[tuple[str, str, str]] = []
    fills: dict[str, tuple[str, str]] = {}     # item_code → (품목코드, 사양 코드): 공장 코드가 같고 표의 사양 칸만 빈 줄
    for customer, factory, spec in entries:
        old = table.get(item_code(customer))
        if old is None:
            fresh.append((customer, factory, spec))
        elif _squash(old.factory) == _squash(factory) and (not spec or spec_key(old.spec) == spec_key(spec)):
            report.same.append(customer)
        elif _squash(old.factory) == _squash(factory) and not spec_key(old.spec):
            fills[item_code(customer)] = (customer, spec)        # 빈 칸 채우기는 있는 값을 바꾸는 것이 아니다
        else:
            now_text = old.factory + (f" / {old.spec}" if old.spec else "")
            new_text = factory + (f" / {spec}" if spec else "")
            report.different.append(f"{customer} (표 {now_text}, 입력 {new_text})")
    if not fresh and not fills:
        return report
    if _locked(path):
        raise FactoryError(f"{FACTORY_FILE} 가 엑셀에 열려 있습니다. 닫고 다시 하세요")
    existed = path.exists()
    if existed:
        try:
            wb = openpyxl.load_workbook(path)
        except Exception as e:
            raise FactoryError(f"{FACTORY_FILE} 를 열지 못했습니다(엑셀 통합 문서 .xlsx 인지 확인): {e}") from None
        ws = wb.worksheets[0]
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "공장코드"
        for c, head in enumerate(_ALL_COLUMNS, start=1):
            ws.cell(1, c, head).font = Font(bold=True)
            ws.column_dimensions[get_column_letter(c)].width = _WIDTHS[head]
        ws.freeze_panes = "A2"
    try:
        at = _upgrade(ws)                              # 옛 칸 이름 · 옛 순서의 표는 여기서 새 모양이 된다
        last = max((r for r in range(1, ws.max_row + 1)      # 메모만 있는 줄도 표의 줄이다: 새 줄은 그 아래에 적는다
                    if any(ws.cell(r, c).value not in (None, "") for c in range(1, ws.max_column + 1))), default=1)
        waiting: dict[str, int] = {}                    # 품목코드만 적어 두고 공장코드는 빈 줄: 그 줄을 채운다(줄을 또 만들지 않는다)
        for r in range(2, last + 1):
            code = _text(ws.cell(r, at[CUSTOMER_COLUMN]).value)
            if code and not _text(ws.cell(r, at[FACTORY_COLUMN]).value):
                waiting.setdefault(item_code(code), r)
        offset = 0
        for customer, factory, spec in fresh:
            row_no = waiting.pop(item_code(customer), None)
            fill_only = row_no is not None
            if row_no is None:
                offset += 1
                row_no = last + offset
            for column, value in ((CUSTOMER_COLUMN, customer), (FACTORY_ITEM_COLUMN, factory_item(factory) or None),
                                  (FACTORY_COLUMN, factory), (SPEC_COLUMN, spec or None),
                                  (SOURCE_COLUMN, source), (DATE_COLUMN, f"{now:%Y-%m-%d}"),
                                  (NOTE_COLUMN, note if note is not None else f"자동 입력({source}) {now:%Y-%m-%d}, 확인 필요")):
                if column not in at:                # 모양을 바꾸지 않는 표에는 Factory Item 칸이 없다
                    continue
                if fill_only and (column == CUSTOMER_COLUMN or _text(ws.cell(row_no, at[column]).value)):
                    have = _text(ws.cell(row_no, at[column]).value)
                    if column == NOTE_COLUMN and UNCONFIRMED in str(value) and UNCONFIRMED not in have:
                        ws.cell(row_no, at[column]).value = f"{have} / {value}"      # 사람이 적어 둔 글 뒤에 붙인다(점검에 다시 보이게)
                    continue                        # 기다리던 줄: 있는 글은 그대로 둔다
                cell = ws.cell(row_no, at[column], value)
                if column in _CODE_COLUMNS:
                    cell.number_format = "@"          # 글자 칸: 앞자리 0 이 지켜진다
            report.added.append(customer)
        for r in range(2, last + 1):
            got = fills.get(item_code(_text(ws.cell(r, at[CUSTOMER_COLUMN]).value)))
            if (got is not None and not spec_key(_text(ws.cell(r, at[SPEC_COLUMN]).value))
                    and _text(ws.cell(r, at[FACTORY_COLUMN]).value)):
                cell = ws.cell(r, at[SPEC_COLUMN], got[1])
                cell.number_format = "@"
                if got[0] not in report.filled:
                    report.filled.append(got[0])
        if existed:
            report.backup = backup_copy(path, backup_dir, now)
        temp = path.with_name(path.name + ".tmp")
        try:
            wb.save(temp)
            os.replace(temp, path)
        except OSError as e:
            temp.unlink(missing_ok=True)
            raise FactoryError(f"{FACTORY_FILE} 에 쓰지 못했습니다: {e}") from None
    finally:
        wb.close()
    return report
