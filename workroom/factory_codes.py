"""공장코드.xlsx: 고객 품목코드 → 공장 품목코드 · 공장 사양 코드.

회사가 사람이 관리하는 표다. 프로그램은 읽기만 한다(줄을 더하는 일은 확인을 받은 뒤 다른 명령이 한다).
첫 시트 1행 머리글에 '고객 품목코드' 와 '공장 품목코드' 가 꼭 있어야 하고 나머지 열은 없어도 된다.
찾는 열쇠는 마크업표와 같은 같은 품목 규칙(markup.item_code): '모델-코드' 로 적어도 코드만 적어도 같은 품목.
"""
import io
import os
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Font

from workroom.backup import backup_copy
from workroom.markup import AddReport, item_code

FACTORY_FILE = "공장코드.xlsx"
CUSTOMER_COLUMN = "고객 품목코드"
FACTORY_COLUMN = "공장 품목코드"
SPEC_COLUMN = "공장 사양 코드"
DESC_COLUMN = "품명"
SOURCE_COLUMN = "출처"
DATE_COLUMN = "넣은 날"
NOTE_COLUMN = "확인"
MEMO_COLUMN = "메모"

# 가짜 예시. 친구가 자기 품목으로 바꾼다
EXAMPLE_ROWS = [["01234567", "ACMEMODEL1-00000001", "ACMEMODEL1/A/B/C", "가짜 예시 품목", None, None,
                 "가짜 예시입니다. 지우고 실제 코드를 적으세요", None]]
_ALL_COLUMNS = [CUSTOMER_COLUMN, FACTORY_COLUMN, SPEC_COLUMN, DESC_COLUMN, SOURCE_COLUMN, DATE_COLUMN,
                NOTE_COLUMN, MEMO_COLUMN]


class FactoryError(Exception):
    """공장코드표를 쓸 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass(frozen=True)
class FactoryCode:
    customer: str   # 고객 품목코드(표에 적힌 그대로)
    factory: str    # 공장 품목코드
    spec: str       # 공장 사양 코드(없으면 빈 글자)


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
    """공장코드표를 읽는다. 열쇠는 item_code(고객 품목코드). 파일이 없으면 빈 표."""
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
    header = [_text(v) for v in (rows[0] if rows else [])]
    if CUSTOMER_COLUMN not in header or FACTORY_COLUMN not in header:
        raise FactoryError(f"{FACTORY_FILE} 첫 줄(머리글)에 '{CUSTOMER_COLUMN}' 와 '{FACTORY_COLUMN}' 열이 있어야 합니다.")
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
    """「확인」 칸에 「확인 필요」가 남은 줄: (고객 품목코드, 공장 품목코드, 출처, 넣은 날). 자동으로 넣고 사람이 아직 확인하지 않은 줄이다.

    시험 때 넣은 가짜 값이 실제 표에 남아 있지 않은지 볼 때 쓴다. 파일이 없거나 읽을 수 없으면 빈 목록(읽기 오류는 load_factory 가 알린다)."""
    try:
        wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), data_only=True)
    except Exception:
        return []
    try:
        rows = list(wb.worksheets[0].iter_rows(values_only=True))
    finally:
        wb.close()
    header = [_text(v) for v in (rows[0] if rows else [])]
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
    """공장 품목코드(대소문자 · 공백 무시)가 같은 줄들."""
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
    for letter, width in zip("ABCDEFGH", (18, 26, 26, 20, 12, 12, 34, 20)):
        ws.column_dimensions[letter].width = width
    ws.freeze_panes = "A2"
    for row in ws.iter_rows(min_row=2, max_col=2):
        for c in row:
            c.number_format = "@"
    wb.save(path)


def parse_factory_entry(text: str) -> tuple[str, str, str]:
    """「고객코드=공장코드」 또는 「고객코드=공장코드:사양코드」를 (고객 품목코드, 공장 품목코드, 사양 코드)로."""
    code, sep, rest = str(text).partition("=")
    factory, _, spec = rest.partition(":")
    code, factory, spec = code.strip(), factory.strip(), spec.strip()
    if not sep or not code or not factory:
        raise FactoryError(f"'{text}' 는 고객코드=공장코드 모양이 아닙니다(예: 01234567=ACMEMODEL1-00000001:ACMEMODEL1/A)")
    # 공장 품목코드 · 사양 코드는 영문 · 숫자 · 기호뿐이다. 한글 · 전각 글자는 캡처를 잘못 읽은 것(옆 캡처 글이 붙음 등)
    odd = [ch for ch in factory + spec if not 32 <= ord(ch) < 127]
    if odd:
        raise FactoryError(f"'{text}' 의 공장 품목코드 · 사양 코드에 영문 · 숫자 · 기호가 아닌 글자('{''.join(odd)}')가 있습니다. "
                           "캡처를 다시 보고 글자 확인 뒤 넣으세요(아무것도 넣지 않았습니다)")
    return code, factory, spec


def _locked(path: Path) -> bool:
    from workroom import excel_out
    return excel_out.is_locked(path)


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
    fills: dict[str, tuple[str, str]] = {}     # item_code → (고객 품목코드, 사양 코드): 공장 코드가 같고 표의 사양 칸만 빈 줄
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
        for c, head in enumerate((CUSTOMER_COLUMN, FACTORY_COLUMN), start=1):
            ws.cell(1, c, head).font = Font(bold=True)
    try:
        header = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
        for column in (SPEC_COLUMN, SOURCE_COLUMN, DATE_COLUMN, NOTE_COLUMN):
            if column not in header:
                header.append(column)
                ws.cell(1, len(header), column).font = Font(bold=True)
        at = {column: header.index(column) + 1 for column in header if column}
        last = max((r for r in range(1, ws.max_row + 1)
                    if any(ws.cell(r, at[c]).value not in (None, "") for c in (CUSTOMER_COLUMN, FACTORY_COLUMN))), default=1)
        for offset, (customer, factory, spec) in enumerate(fresh, start=1):
            row_no = last + offset
            for column, value in ((CUSTOMER_COLUMN, customer), (FACTORY_COLUMN, factory), (SPEC_COLUMN, spec or None),
                                  (SOURCE_COLUMN, source), (DATE_COLUMN, f"{now:%Y-%m-%d}"),
                                  (NOTE_COLUMN, note if note is not None else f"자동 입력({source}) {now:%Y-%m-%d}, 확인 필요")):
                cell = ws.cell(row_no, at[column], value)
                if column in (CUSTOMER_COLUMN, FACTORY_COLUMN, SPEC_COLUMN):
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
