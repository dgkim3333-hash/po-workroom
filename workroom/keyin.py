"""키인 파일 `키인_{PO번호}.xlsx`: 품목마다 품목코드 바로 옆에 공장코드 · 사양 코드를 적는다(23.4 · 24.4).

읽고 고칠 때는 칸 위치가 아니라 7행 머리글 이름으로 칸을 찾는다(옛 순서로 만든 파일도 그대로 읽고 고친다).
1행 제목 · 2~5행 A 이름 / B 값(PO번호 · 고객 · 발주일 · TP) · 7행 머리글 · 8행부터 품목 ·
그 아래 Installation fee 줄 · Total 줄. 금액은 프로그램이 계산한 정확한 값을 소수 자리 그대로 쓴다(반올림하지 않음).
공장코드표에 없는 품목은 공장 칸에 「공장코드 없음」을 적는다. 금액과 상관이 없으므로 파일은 그대로 만든다.
"""
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from workroom.backup import backup_copy
from workroom.compute import Result
from workroom.excel_out import FEE_DESC, _save
from workroom.factory_codes import FactoryCode, FactoryError, factory_for
from workroom.names import FACTORY_CODE, ITEM_CODE, SPEC_CODE, canon
from workroom.markup import item_code
from workroom.numbers import DATE_FORMAT, decimal_places, exact

KEYIN_NAME = "키인_{PO번호}.xlsx"
KEYIN_SHEET = "키인"
MISSING = "공장코드 없음"
TITLE = "키인 파일"
HEADER_ROW = 7
FIRST_ROW = 8
NO, PART, FACTORY, SPEC, DESC = "줄", ITEM_CODE, FACTORY_CODE, SPEC_CODE, "품명"       # 코드 칸은 영어 이름(설계 「코드 이름」)
QTY, PRICE, AMOUNT, RATE = "수량", "고객 단가", "고객 금액", "마크업%"
NET_PRICE, NET_AMOUNT, TP_UNIT, TP_AMOUNT, MEMO = "마크업 뺀 단가", "마크업 뺀 금액", "TP 단가(EUR)", "TP 금액(EUR)", "메모"
COLUMNS = [NO, PART, FACTORY, SPEC, DESC, QTY, PRICE, AMOUNT, RATE, NET_PRICE, NET_AMOUNT, TP_UNIT, TP_AMOUNT, MEMO]
WIDTHS = [14, 22, 24, 22, 40, 8, 14, 16, 9, 16, 16, 14, 14, 30]
_WRITE = {name: i for i, name in enumerate(COLUMNS, start=1)}
TOTAL_LABEL = "Total"
ROUNDED_MEMO = "합계 ÷ 수량, 소수 3자리 반올림"


class KeyinError(Exception):
    """키인 파일을 고칠 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass
class TpFill:
    label: str   # B5 에 적는 글(Q 번호 · 요청일 · 유효기간)
    lines: dict[str, tuple[Decimal, Decimal, bool]]   # item_code(품목코드) → (TP 단가, TP 금액, 반올림했나)
    total: "Decimal | None" = None   # TP 서류의 합계 글자 그대로(있으면 Total 줄에 이 값을 쓴다. 줄을 더하지 않음)


@dataclass
class KeyinRow:
    part: str
    qty: Decimal
    factory: str   # 공장코드 없음이면 빈 글자
    spec: str


@dataclass
class KeyinFile:
    po_no: str
    rows: list[KeyinRow]
    has_tp: bool


def _load(path: Path, error: type, data_only: bool = False):
    """키인 파일을 연다. 망가졌거나 엑셀 파일이 아니면 error(사용자에게 보일 글)로 바꾼다(검증2 M13)."""
    try:
        wb = openpyxl.load_workbook(path, data_only=data_only)
    except Exception as e:
        raise error(f"{Path(path).name} 를 열지 못했습니다(망가졌거나 엑셀 통합 문서 .xlsx 가 아님: {e}). 대표에게 알려 주세요") from None
    if KEYIN_SHEET not in wb.sheetnames:
        wb.close()
        raise error(f"{Path(path).name} 에 '{KEYIN_SHEET}' 시트가 없습니다. 시트 이름을 바꿨다면 되돌려 주세요")
    return wb


def _q_part(label) -> str:
    """TP 칸(B5) 글의 맨 앞 Q 번호 부분(「Q000001 · 요청 … · 유효 …」 → Q000001)."""
    return str(label or "").split(" · ")[0].strip()


def _same_tp(ws, at: dict[str, int], rows: dict[str, list[int]], fill: TpFill) -> bool:
    """키인에 든 TP(B5 의 Q · 요청일 · 유효기간, 줄마다 TP 단가 · 금액)가 이번에 채울 값과 같은가."""
    def head(label) -> list[str]:
        return [part.strip() for part in str(label or "").split(" · ")[:3]]
    if head(ws["B5"].value) != head(fill.label):
        return False
    for key, (unit, amount, _) in fill.lines.items():
        for i in rows.get(key, []):
            have = (ws.cell(i, at[TP_UNIT]).value, ws.cell(i, at[TP_AMOUNT]).value)
            if any(v is None or Decimal(str(v)) != want for v, want in zip(have, (unit, amount))):
                return False
    return True


def _columns(ws, path: Path) -> dict[str, int]:
    """7행 머리글 이름 → 칸 번호. 옛 순서 파일도 이름으로 찾는다. 꼭 있어야 할 칸이 없으면 KeyinError."""
    found = {}
    for c in ws[HEADER_ROW]:
        if c.value is None:
            continue
        name = canon(c.value)
        if name != str(c.value):            # 옛 칸 이름의 키인 파일: 이 파일을 고쳐 쓸 때 새 이름이 되게 머리글을 바꿔 둔다
            try:
                c.value = name
            except (AttributeError, TypeError):
                pass
        found[name] = c.column
    absent = [name for name in (NO, PART, FACTORY, SPEC, QTY, AMOUNT, NET_AMOUNT, TP_UNIT, TP_AMOUNT, MEMO) if name not in found]
    if absent:
        raise KeyinError(f"{Path(path).name} 의 7행 머리글에 {', '.join(absent)} 칸이 없습니다. 키인 파일 모양이 바뀌었는지 확인하세요")
    return found


def _plain(value: Decimal) -> Decimal:
    return Decimal(format(value, "f"))


def _fmt(value: Decimal) -> str:
    places = decimal_places(value)
    return "#,##0" if places == 0 else "#,##0." + "0" * places


def _num(ws, row: int, col: int, value: Decimal) -> None:
    cell = ws.cell(row, col)
    cell.value = _plain(value)
    cell.number_format = _fmt(value)


def write_keyin(path: Path, result: Result, factory: dict[str, FactoryCode], tp: "TpFill | None",
                now: datetime, customer: "str | None" = None) -> list[str]:
    """키인 파일을 쓰고, 공장코드가 없는 품목코드(PO 에 적힌 대로, 중복 없이)를 돌려준다.

    customer: 맨 위 「고객」 칸에 적을 이름 — T&C 묶음 · PO누적과 같은 약칭(24.13). 없으면 PO 에 적힌 대로."""
    ex = result.ex
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = KEYIN_SHEET
    ws["A1"], ws["A1"].font = TITLE, Font(bold=True, size=14)
    for r, (name, value) in enumerate((("PO번호", ex.po_no), ("고객", customer or ex.customer), ("발주일", ex.date),
                                       ("TP", tp.label if tp else None)), start=2):
        ws.cell(r, 1).value = name
        ws.cell(r, 1).font = Font(bold=True)
        ws.cell(r, 2).value = value
    ws["B4"].number_format = DATE_FORMAT
    ws["B4"].alignment = Alignment(horizontal="left")
    for c, head in enumerate(COLUMNS, start=1):
        ws.cell(HEADER_ROW, c).value = head
        ws.cell(HEADER_ROW, c).font = Font(bold=True)
    missing: list[str] = []
    seen: set[str] = set()
    tp_total = Decimal(0)
    has_tp = False
    at = _WRITE
    for i, d in enumerate(result.deducted):
        r = FIRST_ROW + i
        line = d.line
        ws.cell(r, at[NO]).value = line.no
        ws.cell(r, at[PART]).value, ws.cell(r, at[PART]).number_format = line.part, "@"
        ws.cell(r, at[DESC]).value = line.desc
        _num(ws, r, at[QTY], line.qty)
        _num(ws, r, at[PRICE], line.price)
        _num(ws, r, at[AMOUNT], line.amount)
        _num(ws, r, at[RATE], d.rate)
        _num(ws, r, at[NET_PRICE], d.price)
        _num(ws, r, at[NET_AMOUNT], d.amount)
        found = factory_for(factory, line.part)
        if found is None:
            ws.cell(r, at[FACTORY]).value = MISSING
            key = item_code(line.part)
            if key not in seen:
                seen.add(key)
                missing.append(line.part)
        else:
            ws.cell(r, at[FACTORY]).value = found.factory
            ws.cell(r, at[SPEC]).value = found.spec or None
            ws.cell(r, at[SPEC]).number_format = "@"
        ws.cell(r, at[FACTORY]).number_format = "@"
        got = tp.lines.get(item_code(line.part)) if tp else None
        if got is not None:
            unit, amount, rounded = got
            _num(ws, r, at[TP_UNIT], unit)
            _num(ws, r, at[TP_AMOUNT], amount)
            tp_total = exact(lambda: tp_total + amount)
            has_tp = True
            if rounded:
                ws.cell(r, at[MEMO]).value = ROUNDED_MEMO
    fee_row = FIRST_ROW + len(result.deducted)
    ws.cell(fee_row, 1).value = FEE_DESC
    _num(ws, fee_row, at[NET_AMOUNT], result.fee)
    total_row = fee_row + 1
    ws.cell(total_row, 1).value = TOTAL_LABEL
    _num(ws, total_row, at[AMOUNT], ex.total)
    _num(ws, total_row, at[NET_AMOUNT], ex.total)
    if has_tp:
        _num(ws, total_row, at[TP_AMOUNT], tp.total if tp.total is not None else tp_total)
    for r in (fee_row, total_row):
        for c in range(1, len(COLUMNS) + 1):
            ws.cell(r, c).font = Font(bold=True)
    for i, width in enumerate(WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
    _save(wb, path)
    return missing


def read_keyin(path: Path) -> KeyinFile:
    """키인 파일에서 PO번호와 품목 줄(품목코드 · 수량 · 공장 코드 · 사양)을 읽는다."""
    wb = _load(path, KeyinError, data_only=True)
    try:
        ws = wb[KEYIN_SHEET]
        at = _columns(ws, path)
        rows: list[KeyinRow] = []
        has_tp = False
        r = FIRST_ROW
        while ws.cell(r, 1).value not in (FEE_DESC, TOTAL_LABEL, None):
            factory = str(ws.cell(r, at[FACTORY]).value or "")
            rows.append(KeyinRow(str(ws.cell(r, at[PART]).value or ""), Decimal(str(ws.cell(r, at[QTY]).value)),
                                 "" if factory == MISSING else factory, str(ws.cell(r, at[SPEC]).value or "")))
            has_tp = has_tp or ws.cell(r, at[TP_UNIT]).value is not None
            r += 1
        return KeyinFile(str(ws["B2"].value or ""), rows, has_tp)
    finally:
        wb.close()


def fill_factory(path: Path, table: dict[str, FactoryCode], backup_dir: Path, now: datetime) -> list[str]:
    """키인 파일에서 공장 칸이 「공장코드 없음」인 줄 가운데 표에 이제 생긴 품목의 공장코드 · 사양 코드 칸을 채운다.
    공장 코드가 표와 같은데 사양 칸만 빈 줄도 표의 사양 코드로 채운다.

    고친 품목코드(PO 에 적힌 대로, 중복 없이)를 돌려준다. 고칠 것이 없으면 파일을 건드리지 않는다.
    고치기 전에 백업하고, 엑셀에 열려 있으면 아무것도 쓰지 않고 FactoryError.
    """
    from workroom import excel_out
    path = Path(path)
    wb = _load(path, FactoryError)
    try:
        ws = wb[KEYIN_SHEET]
        at = _columns(ws, path)
        filled: list[str] = []
        r = FIRST_ROW
        while ws.cell(r, 1).value not in (FEE_DESC, TOTAL_LABEL, None):
            part = str(ws.cell(r, at[PART]).value or "")
            found = factory_for(table, part)
            have = str(ws.cell(r, at[FACTORY]).value or "")
            same_factory = "".join(have.split()).upper() == "".join(found.factory.split()).upper() if found else False
            if found is not None and found.spec and have != MISSING and same_factory and not str(ws.cell(r, at[SPEC]).value or "").strip():
                ws.cell(r, at[SPEC]).value = found.spec           # 공장 코드는 있고 사양 칸만 빈 줄
                ws.cell(r, at[SPEC]).number_format = "@"
                if part not in filled:
                    filled.append(part)
            elif ws.cell(r, at[FACTORY]).value == MISSING:
                if found is not None:
                    ws.cell(r, at[FACTORY]).value = found.factory
                    ws.cell(r, at[FACTORY]).number_format = "@"
                    ws.cell(r, at[SPEC]).value = found.spec or None
                    ws.cell(r, at[SPEC]).number_format = "@"
                    if part not in filled:
                        filled.append(part)
            r += 1
        if not filled:
            return []
        if excel_out.is_locked(path):
            raise FactoryError(f"{path.name} 가 엑셀에 열려 있습니다. 닫고 다시 하세요")
        backup_copy(path, backup_dir, now)
        _save(wb, path)
        return filled
    finally:
        wb.close()


def fill_tp(path: Path, fill: TpFill, backup_dir: Path, now: datetime, same_ok: bool = False) -> bool:
    """키인 파일의 TP 칸(TP 단가 · TP 금액 · 메모, 머리글 이름으로 찾음)과 TP 행(B5)을 채우고 유로 합계를 쓴다. 고치기 전에 백업한다.

    이미 TP 가 들어 있거나 파일에 없는 품목이 있거나 엑셀에 열려 있으면 아무것도 쓰지 않고 KeyinError.
    same_ok: 이번에 채울 TP 가 이미 그대로 들어 있으면(넣다 중간에 꺼진 뒤 다시 할 때) 쓰지 않고 False. 썼으면 True.
    같은 Q 번호인데 TP 단가 · 금액이나 B5 글(Q · 요청일 · 유효기간)이 다르면 KeyinError(고친 TP 일 수 있다 — 덮지 않는다).
    """
    from workroom import excel_out
    path = Path(path)
    wb = _load(path, KeyinError)
    try:
        ws = wb[KEYIN_SHEET]
        at = _columns(ws, path)
        rows: dict[str, list[int]] = {}
        r = FIRST_ROW
        while ws.cell(r, 1).value not in (FEE_DESC, TOTAL_LABEL, None):
            rows.setdefault(item_code(str(ws.cell(r, at[PART]).value or "")), []).append(r)
            r += 1
        total_row = next((i for i in range(r, r + 3) if ws.cell(i, 1).value == TOTAL_LABEL), None)
        has_tp = any(ws.cell(i, at[TP_UNIT]).value is not None for ones in rows.values() for i in ones)
        if same_ok and has_tp and _q_part(ws["B5"].value) == _q_part(fill.label):
            if _same_tp(ws, at, rows, fill):
                return False
            raise KeyinError(f"{path.name} 에 같은 Q번호({_q_part(fill.label)})의 TP 가 이미 있는데 값이 다릅니다(B5 「{ws['B5'].value}」). "
                             "고친 TP 면 대표에게 알려 주세요(키인 파일은 그대로 두었습니다)")
        if ws["B5"].value is not None or has_tp:
            raise KeyinError(f"{path.name} 에는 이미 TP 가 들어 있습니다")
        absent = [key for key in fill.lines if key not in rows]
        if absent or total_row is None:
            raise KeyinError(f"{path.name} 에 없는 품목이 있습니다: {', '.join(absent) or 'Total 줄'}")
        if excel_out.is_locked(path):
            raise KeyinError(f"{path.name} 가 엑셀에 열려 있습니다. 닫고 다시 하세요")
        total = Decimal(0)
        for key, (unit, amount, rounded) in fill.lines.items():
            for i in rows[key]:
                _num(ws, i, at[TP_UNIT], unit)
                _num(ws, i, at[TP_AMOUNT], amount)
                if rounded:
                    ws.cell(i, at[MEMO]).value = ROUNDED_MEMO
                total = exact(lambda: total + amount)
        ws["B5"].value = fill.label
        _num(ws, total_row, at[TP_AMOUNT], fill.total if fill.total is not None else total)
        ws.cell(total_row, at[TP_AMOUNT]).font = Font(bold=True)
        backup_copy(path, backup_dir, now)
        _save(wb, path)
        return True
    finally:
        wb.close()
