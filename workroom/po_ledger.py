"""PO누적: PO 를 품목 한 줄씩 쌓는 표 `PO누적 폴더의 PO누적.xlsx`(23.8).

쓰기는 update_ledger 하나로만 한다: 잠김 확인 → 백업 → 읽기 → 바꾸기 → .tmp 저장 → 교체.
수량은 Decimal 정확한 값(반올림하지 않음), 코드 칸은 글자 칸(@)이라 앞의 0 이 남는다.
"""
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Callable

import openpyxl
from openpyxl.styles import Font

from workroom.backup import backup_copy
from workroom.compute import Result
from workroom.config import ACCUM_DIR
from workroom.excel_out import _fit, _plain, _save, is_locked
from workroom.factory_codes import FactoryCode, factory_for
from workroom.names import FACTORY_CODE, FACTORY_PO, ITEM_CODE, SPEC_CODE, canon
from workroom.numbers import DATE_FORMAT, display_format, exact

ACCUM_FILE = "PO누적.xlsx"
ACCUM_SHEET = "PO누적"
ACCUM_COLUMNS = ["PO번호", "고객", "발주일", "줄", ITEM_CODE, FACTORY_CODE, SPEC_CODE, "주문 수량", "출하 수량",
                 "남은 수량", "TP", FACTORY_PO, "키인 파일", "마지막 출하", "상태"]      # 코드 칸은 영어 이름(설계 「코드 이름」)
OPEN = "진행 중"
DONE = "출하 완료"
TEXT_COLUMNS = {1, 2, 5, 6, 7, 11, 12, 13, 14, 15}   # 1부터 센 열 번호. 글자 칸(앞의 0 을 지키는 칸 포함)
QTY_COLUMNS = {8, 9, 10}


class LedgerError(Exception):
    """PO누적을 쓸 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass
class LedgerRow:
    po_no: str
    customer: str
    po_date: "date | str | None"
    line: int
    part: str
    factory: str
    spec: str
    ordered: Decimal
    shipped: Decimal
    left: Decimal
    tp: str
    factory_order: str
    keyin: str
    last_ship: str
    status: str


def ledger_path(data: Path) -> Path:
    return Path(data) / ACCUM_DIR / ACCUM_FILE


def _text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value)


def _qty(value) -> Decimal:
    return Decimal(str(value)) if value is not None else Decimal(0)


def _date(value):
    if isinstance(value, datetime):
        return value.date()
    return value if value not in (None, "") else None


def _open(path: Path):
    try:
        wb = openpyxl.load_workbook(path)
    except Exception as e:
        raise LedgerError(f"{ACCUM_FILE} 를 열 수 없습니다(망가졌거나 엑셀 파일이 아님: {e}). 대표에게 알려 주세요") from None
    if ACCUM_SHEET not in wb.sheetnames:
        raise LedgerError(f"{ACCUM_FILE} 에 시트 '{ACCUM_SHEET}' 가 없습니다. 이름을 바꿨다면 되돌려 주세요")
    header = [c.value for c in wb[ACCUM_SHEET][1]]
    while header and header[-1] is None:
        header.pop()
    if [canon(h) for h in header] != ACCUM_COLUMNS:       # 옛 칸 이름(품목코드 …)의 파일도 읽는다. 쓸 때 새 이름이 된다
        raise LedgerError(f"{ACCUM_FILE} 의 머리글이 달라졌습니다. 머리글은 고치지 말고 되돌려 주세요")
    return wb


def _read(path: Path) -> list[LedgerRow]:
    wb = _open(path)
    try:
        rows: list[LedgerRow] = []
        for no, r in enumerate(wb[ACCUM_SHEET].iter_rows(min_row=2, values_only=True), start=2):
            if all(v is None for v in r):
                continue
            v = list(r) + [None] * (len(ACCUM_COLUMNS) - len(r))
            try:
                rows.append(LedgerRow(_text(v[0]), _text(v[1]), _date(v[2]), int(v[3]), _text(v[4]), _text(v[5]), _text(v[6]),
                                      _qty(v[7]), _qty(v[8]), _qty(v[9]), _text(v[10]), _text(v[11]), _text(v[12]), _text(v[13]),
                                      _text(v[14])))
            except (TypeError, ValueError, ArithmeticError):     # 사람이 칸에 메모 · 글자를 적음(11-24 안 지나간 길 검사)
                raise LedgerError(f"{ACCUM_FILE} 의 {no}번째 줄에 프로그램이 읽을 수 없는 값이 있습니다(줄 번호 · 수량 칸에 글자나 빈칸, "
                                  "또는 메모만 적힌 줄). PO누적은 프로그램이 고치는 표라 직접 적지 않습니다. 엑셀에서 그 줄에 적은 것을 "
                                  "지우고(또는 되돌리고) 저장한 뒤 다시 말씀해 주세요. 모르겠으면 대표에게 알려 주세요") from None
        return rows
    finally:
        wb.close()


def read_ledger(data: Path) -> list[LedgerRow]:
    """PO누적의 줄들. 파일이 아직 없으면 빈 목록."""
    path = ledger_path(data)
    return _read(path) if path.exists() else []


def _write(path: Path, rows: list[LedgerRow]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = ACCUM_SHEET
    for c, head in enumerate(ACCUM_COLUMNS, start=1):
        ws.cell(1, c).value = head
        ws.cell(1, c).font = Font(bold=True)
    for i, row in enumerate(rows, start=2):
        values = [row.po_no, row.customer, row.po_date, row.line, row.part, row.factory, row.spec, row.ordered, row.shipped,
                  row.left, row.tp, row.factory_order, row.keyin, row.last_ship, row.status]
        for c, value in enumerate(values, start=1):
            cell = ws.cell(i, c)
            if isinstance(value, Decimal):
                cell.value = _plain(value)
                fmt = display_format(value, money=False)
                if fmt:
                    cell.number_format = fmt
            elif isinstance(value, (date, datetime)):
                cell.value = value
                cell.number_format = DATE_FORMAT
            else:
                cell.value = value if value != "" else None
                if c in TEXT_COLUMNS and value != "":
                    cell.number_format = "@"
    ws.freeze_panes = "A2"
    _fit(ws)
    _save(wb, path)


def update_ledger(data: Path, now: datetime, change: Callable[[list[LedgerRow]], list[LedgerRow]]) -> None:
    """PO누적을 고치는 단 하나의 길. 엑셀에 열려 있으면 아무것도 쓰지 않는다. 파일이 없으면 새로 만든다(백업 없음)."""
    path = ledger_path(data)
    if is_locked(path):
        raise LedgerError(f"{ACCUM_FILE} 가 엑셀에 열려 있습니다. 닫고 다시 하세요")
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.exists():
        rows = _read(path)    # 읽을 수 없으면 백업 · 쓰기 전에 멈춘다
        backup_copy(path, Path(data) / "백업", now)
    else:
        rows = []
    _write(path, change(rows))


def set_factory_order(data: Path, now: datetime, po_no: str, order: str) -> str:
    """주문을 넣은 직후 알게 된 공장 PO 번호(공장 서류의 Customer PO Number)를 그 PO 의 모든 줄에 적는다(설계 25.10).

    돌려주는 것: 사용자에게 보일 한 줄. 적을 수 없으면 LedgerError(아무것도 쓰지 않는다).
    - 그 PO 가 PO누적에 없다 · 번호 모양이 이상하다 · 그 번호가 다른 PO 에 적혀 있다 · 그 PO 에 다른 번호가 적혀 있다(덮어쓰지 않는다).
    """
    import re
    order = str(order or "").strip()
    po_no = str(po_no or "").strip()
    if not re.fullmatch(r"[0-9A-Za-z][0-9A-Za-z\-_/.]{2,39}", order):
        raise LedgerError(f"공장 PO 번호 '{order}' 의 모양이 이상합니다(영문 · 숫자 3~40자). 화면의 번호를 글자 그대로 적어 주세요")
    key = lambda text: re.sub(r"\s+", "", str(text or "")).casefold()      # noqa: E731
    path = ledger_path(data)
    rows = _read(path) if path.exists() else []
    mine = [row for row in rows if row.po_no == po_no]
    if not mine:
        near = sorted({row.po_no for row in rows if key(row.po_no).replace("-", "") == key(po_no).replace("-", "")})
        hint = f" 비슷한 PO번호: {', '.join(near)}. 그 번호가 맞으면 그 번호 그대로 다시 말씀해 주세요" if near else ""
        raise LedgerError(f"PO {po_no} 가 {ACCUM_FILE} 에 없습니다. 먼저 「PO 정리해 줘」로 그 PO 를 정리하세요.{hint}")
    others = sorted({row.po_no for row in rows if row.po_no != po_no and key(row.factory_order) == key(order)})
    if others:
        raise LedgerError(f"공장 PO 번호 {order} 는 이미 PO {', '.join(others)} 에 적혀 있습니다. PO {po_no} 에 적지 않았습니다. "
                          "번호나 PO 를 다시 확인하세요")
    have = sorted({row.factory_order.strip() for row in mine if row.factory_order.strip()})
    if have and any(key(old) != key(order) for old in have):
        raise LedgerError(f"PO {po_no} 에는 이미 다른 공장 PO 번호({', '.join(have)})가 적혀 있습니다. 바꾸지 않았습니다. "
                          "주문을 다시 넣은 것이면 대표에게 알려 주세요")
    if have and all(row.factory_order.strip() for row in mine):
        return f"PO {po_no} 에는 이미 공장 PO 번호 {have[0]} 가 적혀 있습니다. 바꾼 것이 없습니다"

    def change(all_rows: list[LedgerRow]) -> list[LedgerRow]:
        for row in all_rows:
            if row.po_no == po_no and not row.factory_order.strip():
                row.factory_order = order
        return all_rows

    update_ledger(data, now, change)
    return f"{ACCUM_FILE} 에 넣었습니다: PO {po_no} 의 공장 PO 번호 = {order} ({len(mine)}줄)"


def resync_po(data: Path, now: datetime, po_no: str, refresh: "set[str] | frozenset[str]" = frozenset(),
              touch: "Callable[[LedgerRow], None] | None" = None, ship_rows: "list[dict] | None" = None) -> list[LedgerRow]:
    """그 PO 의 출하 수량 · 남은 수량 · 상태를 출하기록(정본)대로 다시 계산한다. 몇 번 해도 같다.

    보관 서류 읽기가 넣은 PO 는 그 프로그램이 남긴 예전 출하분(출하기록에 없는 출하, 설계 26.3)을 더한다.

    마지막 출하: 출하 0 이면 비우고, 비어 있거나 refresh(파트넘버 열쇠)에 든 품목이면 출하기록의 마지막 날짜로.
    touch 는 다시 계산한 뒤 그 PO 의 줄마다 부른다(공장 DN 날짜 · 공장 PO 번호를 넣을 때).
    PO누적이 없거나 그 PO 의 줄이 없으면 아무것도 쓰지 않고 빈 목록. 엑셀에 열려 있으면 LedgerError.
    ship_rows: 출하기록 대신 쓸 줄들(cidn-cancel 이 출하기록을 고치기 전에 뺀 회차 없이 맞출 때).
    """
    from workroom.cidn import _ship_rows, ship_mismatch, ship_mismatch_text   # cidn 이 이 모듈을 부르므로 여기서 읽는다
    from workroom.earlier import EarlierError, earlier
    from workroom.markup import part_key
    path = ledger_path(data)
    have = [row for row in _read(path) if row.po_no == po_no] if path.exists() else []
    if not have:
        return []
    before = earlier(data, po_no)
    try:
        before.check(po_no, [row.part for row in have])
    except EarlierError as e:
        raise LedgerError(str(e)) from None
    records = _ship_rows(data) if ship_rows is None else ship_rows
    bad = ship_mismatch(records, po_no, {part_key(row.part) for row in have})
    if bad:
        raise LedgerError(ship_mismatch_text(bad))
    shipped: dict[str, Decimal] = {}
    last: dict[str, str] = {}
    for rec in records:
        if rec.get("PO번호") != po_no:
            continue
        key = part_key(rec.get("파트넘버", ""))
        shipped[key] = exact(lambda: shipped.get(key, Decimal(0)) + Decimal(rec.get("수량", "0") or "0"))
        day = (rec.get("일시") or "")[:10]
        if day > last.get(key, ""):
            last[key] = day
    mine: list[LedgerRow] = []

    def change(rows: list[LedgerRow]) -> list[LedgerRow]:
        mine.clear()
        for row in rows:
            if row.po_no != po_no:
                continue
            key = part_key(row.part)
            done = exact(lambda: shipped.get(key, Decimal(0)) + before.qty(row.part))
            row.shipped = done
            row.left = exact(lambda: row.ordered - done)
            row.status = DONE if row.left <= 0 else OPEN
            if done == 0:
                row.last_ship = ""
            elif not row.last_ship or key in refresh:
                row.last_ship = last.get(key) or before.last_of(row.part)   # 출하기록에 없으면 예전 출하의 날짜(모르면 비움)
            if touch is not None:
                touch(row)
            mine.append(row)
        return rows
    update_ledger(data, now, change)
    return list(mine)


def carry_earlier(new_rows: list[LedgerRow], old_rows: list[LedgerRow], before) -> list[str]:
    """PO 를 정리해 새로 만든 줄(new_rows)에, 보관 서류 읽기가 넣었던 그 PO 의 예전 출하분을 옮겨 적는다(설계 26.3).

    old_rows: PO누적에 있던 그 PO 의 줄(보관 서류 읽기가 넣은 것). 없으면 기록(before)에 남은 값만 쓴다.
    출하 · 남은 수량 · 상태는 기록대로, 공장 코드 · 마지막 출하 · 공장 PO 번호는 있던 줄 것을 지킨다(서류로 확인된 값).
    돌려주는 것: 옮겨 적은 「품목 수량」 글들.
    """
    from workroom.markup import item_code
    old = {item_code(row.part): row for row in old_rows}
    order = next((row.factory_order.strip() for row in old_rows if row.factory_order.strip()), "") or before.order
    moved = []
    for row in new_rows:
        done = before.qty(row.part)
        row.shipped = done
        row.left = exact(lambda: row.ordered - done)
        row.status = DONE if row.left <= 0 else OPEN
        was = old.get(item_code(row.part))
        if was is not None and was.factory.strip():
            same = "".join(was.factory.split()).casefold() == "".join(row.factory.split()).casefold()
            row.factory, row.spec = was.factory, (was.spec or (row.spec if same else ""))
        elif not row.factory.strip() and before.factory_of(row.part):
            row.factory = before.factory_of(row.part)
        row.last_ship = ((was.last_ship if was is not None else "") or before.last_of(row.part)) if done > 0 else ""
        if not row.factory_order.strip():
            row.factory_order = order
        if done > 0:
            moved.append(f"{row.part} {format(done.normalize(), 'f') if done == done.to_integral() else format(done, 'f')}")
    return moved


def rows_for_po(result: Result, factory: dict[str, FactoryCode], keyin_name: str, customer: str = "") -> list[LedgerRow]:
    """PO 한 건의 품목 줄마다 PO누적 줄 하나(출하 0 · 남은 수량 = 주문 수량 · 진행 중). customer 를 비우면 PO 의 고객명."""
    ex = result.ex
    rows: list[LedgerRow] = []
    for d in result.deducted:
        line = d.line
        found = factory_for(factory, line.part)
        rows.append(LedgerRow(ex.po_no, customer or ex.customer, ex.date or ex.date_text, line.no, line.part,
                              found.factory if found else "", found.spec if found else "", line.qty, Decimal(0), line.qty,
                              "", "", keyin_name, "", OPEN))
    return rows
