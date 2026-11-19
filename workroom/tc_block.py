"""T&C 묶음: T&C 이력 엑셀 끝에 그대로 붙여 넣을 한 묶음(머리글 줄 + 품목 줄 + TOTAL 줄).

열은 T&C 이력과 같다(A 환율 · B 날짜 · C 고객 약칭 · D PO번호 · E 분류 · F 줄번호 · G 품목코드 · H 품명 ·
I Revenue Base · J T&C · K reclass · L INPUT · M 수량 · N PER UNIT · O 달러 환산 · P eOPF · Q OSC · R SALES).
K · L · N · TOTAL 은 T&C 이력처럼 수식으로 쓴다. 다만 3% 를 숫자로 박지 않고 J 칸을 따라가게 한다(=I*J).
표시 서식은 프로그램이 계산한 정확한 값의 소수 자리를 전부 보이게 정한다(반올림해 보이지 않게).
eOPF · OSC · SALES 는 PO 에 없으므로 비워 둔다.
"""
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import openpyxl
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from workroom.backup import backup_copy
from workroom.compute import Result
from workroom.excel_out import _save, is_locked
from workroom.extraction import SITE_KEY
from workroom.markup import part_key
from workroom.numbers import DATE_FORMAT, decimal_places, exact

# B 열부터 R 열까지의 머리글. {통화} 는 PO 의 통화로 바뀐다
TC_HEADER = ["YYYYMMDD", "Customer Name", "Customer PO Num", "FS Category", "Line Num", "ITEM CODE",
             "Item Description", "Revenue Base Amt({통화})", "T&C", "T&C reclass", "INPUT", "q'ty", "PER UNIT",
             "PJT/USD", "eOPF", "OSC(If applicable)", "SALES"]
WIDTHS = [12, 13, 14, 26, 22, 9, 22, 38, 21, 8, 18, 19, 9, 16, 16, 22, 18, 10]
TOTAL_FILL = PatternFill("solid", fgColor="FCE4D6")


# 주문을 시스템에 등록한 뒤에야 나오는 값을 적는 칸(품목 첫 줄). 이름 → 열 번호
REF_COLUMNS = {"eOPF": 16, "OSC": 17, "SALES": 18}
FIRST_ITEM_ROW = 2


class TcFillError(Exception):
    """T&C 묶음의 칸을 채울 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass
class FillReport:
    written: dict[str, str] = field(default_factory=dict)   # 이번에 적은 칸
    kept: dict[str, str] = field(default_factory=dict)      # 이미 다른 값이 있어 바꾸지 않은 칸(지금 값)
    replaced: dict[str, str] = field(default_factory=dict)  # --replace 로 바꾼 칸(바꾸기 전 값)
    backup: Path | None = None                              # 바꾸기 전 사본


def fill_refs(path: Path, sheet: str, eopf: str | None = None, osc: str | None = None, sales: str | None = None,
              replace: bool = False, backup_dir: Path | None = None, now: datetime | None = None) -> FillReport:
    """T&C 묶음 파일의 eOPF · OSC · SALES 칸을 채운다. 이미 다른 값이 있으면 replace 일 때만 바꾼다.

    이미 있던 값을 바꿀 때는 backup_dir 에 바꾸기 전 사본을 남긴다(report.backup).
    """
    path = Path(path)
    given = {name: str(value).strip() for name, value in (("eOPF", eopf), ("OSC", osc), ("SALES", sales))
             if value is not None and str(value).strip()}
    if not given:
        raise TcFillError("적을 값이 없습니다. eOPF · OSC · SALES 가운데 하나는 주세요")
    if not path.is_file():
        raise TcFillError(f"T&C 묶음 파일이 없습니다: {path.name}. 먼저 PO 정리를 하세요")
    if is_locked(path):
        raise TcFillError(f"{path.name} 가 엑셀에 열려 있습니다. 닫고 다시 하세요")
    try:
        wb = openpyxl.load_workbook(path)
    except (zipfile.BadZipFile, InvalidFileException, KeyError, OSError, ValueError):
        raise TcFillError(f"{path.name} 를 열지 못했습니다(파일이 잘렸거나 망가졌습니다). 백업 폴더의 사본으로 바꾸거나 "
                          "PO 를 다시 처리하세요. 아무것도 바꾸지 않았습니다") from None
    try:
        if sheet not in wb.sheetnames:
            raise TcFillError(f"{path.name} 에 '{sheet}' 시트가 없습니다")
        ws = wb[sheet]
        report = FillReport()
        for name, value in given.items():
            cell = ws.cell(FIRST_ITEM_ROW, REF_COLUMNS[name])
            now_value = "" if cell.value is None else str(cell.value).strip()
            if now_value == value:
                continue
            if now_value and not replace:
                report.kept[name] = now_value
                continue
            if now_value:
                report.replaced[name] = now_value
            cell.value = value
            cell.number_format = "@"            # 번호처럼 보여도 글자로 둔다(앞자리 0 보존)
            report.written[name] = value
        if report.written:
            if report.replaced and backup_dir is not None:   # 있던 값을 덮어쓰기 전 사본(검증2 V1)
                report.backup = backup_copy(path, backup_dir, now or datetime.now().replace(microsecond=0))
            _save(wb, path)
        return report
    finally:
        wb.close()


def _plain(value: Decimal) -> Decimal:
    return Decimal(format(value, "f"))


def _fmt(value: Decimal) -> str:
    """원화처럼 소수가 없으면 #,##0, 있으면 그 자리까지 모두."""
    places = decimal_places(value)
    return "#,##0" if places == 0 else "#,##0." + "0" * places


def _rate_fmt(fraction: Decimal) -> str:
    places = max(0, decimal_places(fraction) - 2)
    return "0%" if places == 0 else "0." + "0" * places + "%"


def _category(categories: dict[str, str], d) -> str | None:
    """같은 품목으로 찾은 줄 가운데 글자가 똑같은 줄의 분류, 비었으면 분류가 있는 첫 줄의 것."""
    for key in d.keys or (part_key(d.line.part),):
        if categories.get(key):
            return categories[key]
    return None


def tc_rows(result: Result, now: datetime, customer_short: str, categories: dict[str, str], rate: Decimal) -> list[list]:
    """A~R 18칸짜리 줄들: 머리글 1 + 품목 n + TOTAL 1. 수식은 묶음이 1행에서 시작한다고 보고 쓴다."""
    ex = result.ex
    rows = [[rate] + [h.replace("{통화}", ex.currency) for h in TC_HEADER]]
    first, last = 2, 1 + len(result.deducted)
    for i, d in enumerate(result.deducted):
        r = first + i
        head = [now.date(), customer_short, ex.po_no] if i == 0 else [None, None, None]
        rows.append([None] + head + [
            _category(categories, d), d.line.no, d.line.part, None,   # 품명(H)은 비움(친구 이력과 같게)
            d.line.amount, exact(lambda: d.rate / 100), f"=I{r}*J{r}", f"=I{r}-K{r}", d.line.qty, f"=L{r}/M{r}",
            (ex.extra.get(SITE_KEY) or None) if i == 0 else None, None, None, None,   # O: 첫 줄에만 현장 이름
        ])
    t = last + 1
    total = [None] * 18
    total[3] = f"TOTAL({ex.currency})"
    total[8], total[10], total[11] = f"=SUM(I{first}:I{last})", f"=SUM(K{first}:K{last})", f"=SUM(L{first}:L{last})"
    total[14] = f"=I{t}*$A$1"
    rows.append(total)
    return rows


def write_tc_block(path: Path, sheet: str, result: Result, now: datetime, customer_short: str,
                   categories: dict[str, str], rate: Decimal) -> None:
    rows = tc_rows(result, now, customer_short, categories, rate)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for r, row in enumerate(rows, start=1):
        for c, value in enumerate(row, start=1):
            cell = ws.cell(r, c)
            cell.value = _plain(value) if isinstance(value, Decimal) else value
    n = len(result.deducted)
    for c in range(2, 19):
        ws.cell(1, c).font = Font(bold=True)
    for i, d in enumerate(result.deducted):
        r = 2 + i
        ws.cell(r, 2).number_format = DATE_FORMAT
        ws.cell(r, 7).number_format = "@"                      # 품목코드는 글자(앞자리 0 보존)
        ws.cell(r, 7).alignment = Alignment(horizontal="left")
        ws.cell(r, 9).number_format = _fmt(d.line.amount)
        ws.cell(r, 10).number_format = _rate_fmt(exact(lambda: d.rate / 100))
        ws.cell(r, 10).alignment = Alignment(horizontal="center")
        ws.cell(r, 11).number_format = _fmt(exact(lambda: d.line.amount - d.amount))
        ws.cell(r, 12).number_format = _fmt(d.amount)
        ws.cell(r, 12).font = Font(bold=True)
        ws.cell(r, 13).alignment = Alignment(horizontal="center")
        if decimal_places(d.line.qty):
            ws.cell(r, 13).number_format = "0." + "0" * decimal_places(d.line.qty)
        ws.cell(r, 14).number_format = _fmt(d.price)
        ws.cell(r, 14).font = Font(color="FF0000FF")
    t = n + 2
    ex = result.ex
    deducted_sum = exact(lambda: sum((d.amount for d in result.deducted), Decimal(0)))
    for c in range(3, 17):
        ws.cell(t, c).fill = TOTAL_FILL
    ws.cell(t, 9).number_format = _fmt(ex.total)
    ws.cell(t, 9).font = Font(bold=True)
    ws.cell(t, 11).number_format = _fmt(result.fee)
    ws.cell(t, 11).font = Font(bold=True, color="FFFF0000")
    ws.cell(t, 12).number_format = _fmt(deducted_sum)
    ws.cell(t, 12).font = Font(bold=True)
    ws.cell(t, 15).number_format = _fmt(exact(lambda: ex.total * rate))
    for i, width in enumerate(WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
    _save(wb, path)
