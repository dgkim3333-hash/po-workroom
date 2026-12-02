"""고객 CI · DN 누적 파일(설계 「두 폴더」 2026-12-02 대표 결정).

만든 고객 CI · DN 의 품목마다 한 줄을 쌓는다. 폴더마다 하나:
- Factory CIDN출력\\Factory CIDN누적.xlsx — 공식 서류(공장 서류로 · 손으로). 회차 칸이 있다.
- 고객PO기반 CIDN출력\\고객PO기반 CIDN누적.xlsx — 고객 PO 만으로 만든, 회사 안에서 쓰는 서류. 늘 PO 전체라 회차 칸이 없다.

프로그램만 고친다. 엑셀에 열려 있으면 쓰지 않는다(부르는 쪽은 서류를 만들기 전에 check_writable 로 먼저 본다).
수량 · 단가 · 금액은 Decimal 정확한 값(반올림하지 않음), 코드 칸은 글자 칸(@)이라 앞의 0 이 남는다.
"""
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import openpyxl
from openpyxl.styles import Font

from workroom.backup import backup_copy
from workroom.config import CIDN_OUT, PO_CIDN_OUT
from workroom.excel_out import _fit, _plain, _save, is_locked
from workroom.names import ITEM_CODE, canon
from workroom.numbers import DATE_FORMAT, decimal_places, display_format

SHEET = "CIDN누적"
ROUND = "회차"
_COLUMNS = ["날짜", "고객", "PO번호", ROUND, ITEM_CODE, "품명", "수량", "단가", "금액", "파일 이름"]
TEXT = {"고객", "PO번호", ITEM_CODE, "품명", "파일 이름"}
MONEY = {"단가", "금액"}


class AccumError(Exception):
    """누적 파일을 쓸 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass(frozen=True)
class Kind:
    folder: str
    file: str
    rounds: bool

    @property
    def columns(self) -> list[str]:
        return [c for c in _COLUMNS if self.rounds or c != ROUND]


FACTORY = Kind(CIDN_OUT, "Factory CIDN누적.xlsx", True)
PO_BASED = Kind(PO_CIDN_OUT, "고객PO기반 CIDN누적.xlsx", False)


@dataclass
class AccumRow:
    day: "date | None"
    customer: str
    po_no: str
    round_no: "int | None"
    part: str
    name: str
    qty: Decimal
    price: Decimal
    amount: Decimal
    file: str


def accum_path(data: Path, kind: Kind) -> Path:
    return Path(data) / kind.folder / kind.file


def _text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value)


def _read(path: Path, kind: Kind) -> list[AccumRow]:
    try:
        wb = openpyxl.load_workbook(path)
    except Exception as e:
        raise AccumError(f"{kind.file} 를 열 수 없습니다(망가졌거나 엑셀 파일이 아님: {e}). 대표에게 알려 주세요") from None
    try:
        if SHEET not in wb.sheetnames:
            raise AccumError(f"{kind.file} 에 시트 '{SHEET}' 가 없습니다. 이름을 바꿨다면 되돌려 주세요")
        ws = wb[SHEET]
        header = [c.value for c in ws[1]]
        while header and header[-1] is None:
            header.pop()
        if [canon(h) for h in header] != kind.columns:      # 옛 칸 이름(품목코드)의 파일도 읽는다
            raise AccumError(f"{kind.file} 의 머리글이 달라졌습니다. 이 파일은 프로그램만 고칩니다. 머리글을 되돌려 주세요")
        rows: list[AccumRow] = []
        for no, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if all(v is None for v in r):
                continue
            v = dict(zip(kind.columns, list(r) + [None] * len(kind.columns)))
            try:
                day = v["날짜"].date() if isinstance(v["날짜"], datetime) else v["날짜"]
                rows.append(AccumRow(day, _text(v["고객"]), _text(v["PO번호"]), int(v[ROUND]) if kind.rounds else None, _text(v[ITEM_CODE]),
                                     _text(v["품명"]), Decimal(str(v["수량"])), Decimal(str(v["단가"])), Decimal(str(v["금액"])),
                                     _text(v["파일 이름"])))
            except (TypeError, ValueError, ArithmeticError):
                raise AccumError(f"{kind.file} 의 {no}번째 줄에 프로그램이 읽을 수 없는 값이 있습니다. 이 파일은 프로그램만 고칩니다. "
                                 "그 줄에 적은 것을 지우고(또는 되돌리고) 저장한 뒤 다시 말씀해 주세요") from None
        return rows
    finally:
        wb.close()


def read_accum(data: Path, kind: Kind) -> list[AccumRow]:
    """누적 파일의 줄들. 파일이 아직 없으면 빈 목록."""
    path = accum_path(data, kind)
    return _read(path, kind) if path.exists() else []


def _money_format(value: Decimal) -> str:
    places = decimal_places(value)
    return "#,##0" if places == 0 else "#,##0." + "0" * places       # 원 단위 쉼표 · 소수는 있는 자리 그대로


def _write(path: Path, kind: Kind, rows: list[AccumRow]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET
    for c, head in enumerate(kind.columns, start=1):
        ws.cell(1, c).value = head
        ws.cell(1, c).font = Font(bold=True)
    for i, row in enumerate(rows, start=2):
        values = {"날짜": row.day, "고객": row.customer, "PO번호": row.po_no, ROUND: row.round_no, ITEM_CODE: row.part, "품명": row.name,
                  "수량": row.qty, "단가": row.price, "금액": row.amount, "파일 이름": row.file}
        for c, head in enumerate(kind.columns, start=1):
            cell, value = ws.cell(i, c), values[head]
            if isinstance(value, Decimal):
                cell.value = _plain(value)
                fmt = _money_format(value) if head in MONEY else display_format(value, money=False)
                if fmt:
                    cell.number_format = fmt
            elif isinstance(value, (date, datetime)):
                cell.value = value
                cell.number_format = DATE_FORMAT
            else:
                cell.value = value if value != "" else None
                if head in TEXT and value not in ("", None):
                    cell.number_format = "@"
    ws.freeze_panes = "A2"
    _fit(ws)
    _save(wb, path)


def check_writable(data: Path, kind: Kind) -> None:
    """누적 파일에 쓸 수 있는가(열려 있지 않고, 있으면 읽을 수 있는가). 서류를 만들기 전에 부른다. 아니면 AccumError."""
    path = accum_path(data, kind)
    if is_locked(path):
        raise AccumError(f"{kind.file} 가 엑셀에 열려 있습니다. 닫고 다시 말씀해 주세요")
    if path.exists():
        _read(path, kind)


def _same(row: AccumRow, kind: Kind, po_no: str, round_no: "int | None") -> bool:
    return row.po_no == po_no and (not kind.rounds or row.round_no == round_no)


def _update(data: Path, kind: Kind, now: datetime, change) -> None:
    path = accum_path(data, kind)
    if is_locked(path):
        raise AccumError(f"{kind.file} 가 엑셀에 열려 있습니다. 닫고 다시 말씀해 주세요")
    path.parent.mkdir(parents=True, exist_ok=True)
    rows = _read(path, kind) if path.exists() else []
    new = change(rows)
    if new is None:
        return
    if path.exists():
        backup_copy(path, Path(data) / "백업", now)
    _write(path, kind, new)


def add_rows(data: Path, kind: Kind, now: datetime, rows: list[AccumRow]) -> None:
    """서류 하나의 품목 줄들을 맨 아래에 더한다. 같은 서류(PO번호 · 회차)의 줄이 이미 있으면 바꾼다(멈췄다 다시 만든 서류)."""
    if not rows:
        return
    keys = {(r.po_no, r.round_no if kind.rounds else None) for r in rows}
    _update(data, kind, now, lambda old: [r for r in old if not any(_same(r, kind, po, rnd) for po, rnd in keys)] + list(rows))


def stray_rows(data: Path, kind: Kind, po_no: str, above: int) -> list[AccumRow]:
    """그 PO 의 줄 가운데 회차가 above 보다 큰 것(출하기록에 없는 회차 = 누적까지 쓰고 멈춘 회차의 줄)."""
    return [r for r in read_accum(data, kind) if kind.rounds and r.po_no == po_no and (r.round_no or 0) > above]


def remove_above(data: Path, kind: Kind, now: datetime, po_no: str, above: int) -> int:
    """그 PO 의 줄 가운데 회차가 above 보다 큰 것을 뺀다. 뺀 줄 수(없으면 파일을 쓰지 않는다)."""
    if not accum_path(data, kind).exists():
        return 0
    gone = 0

    def change(old):
        nonlocal gone
        kept = [r for r in old if not (r.po_no == po_no and (r.round_no or 0) > above)]
        gone = len(old) - len(kept)
        return kept if gone else None
    _update(data, kind, now, change)
    return gone


def remove_rows(data: Path, kind: Kind, now: datetime, po_no: str, round_no: "int | None" = None) -> int:
    """그 서류(PO번호 · 회차)의 줄을 뺀다. 뺀 줄 수(없으면 0 — 파일을 쓰지 않는다). 열려 있으면 AccumError."""
    gone = 0

    def change(old):
        nonlocal gone
        kept = [r for r in old if not _same(r, kind, po_no, round_no)]
        gone = len(old) - len(kept)
        return kept if gone else None
    if not accum_path(data, kind).exists():
        if is_locked(accum_path(data, kind)):
            raise AccumError(f"{kind.file} 가 엑셀에 열려 있습니다. 닫고 다시 말씀해 주세요")
        return 0
    _update(data, kind, now, change)
    return gone
