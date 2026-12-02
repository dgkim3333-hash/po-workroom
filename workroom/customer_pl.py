"""고객 PL(Packing List): 공장 PL 과 같은 모양으로, 고객용으로 바꿀 칸만 바꿔 엑셀과 PDF 로 만든다(23.7 · 24.11).

공장 PL 한 장(번호 하나)마다 고객 PL 한 장. 그대로 두는 것: 제목 · LOADING REFERENCE NUMBER(공장 번호) · SHIP FROM ·
짐 줄(짐번호 · 설명 · 치수 · 부피 · 무게 · 적재) · 합계. 바꾸는 것: Print Date(만든 날) · Customer PO Number(고객 PO번호) ·
Order acknowledgment ref.(빈칸) · SHIP TO · BILL TO(고객표 주소) · Incoterms(회사 CI · DN 양식의 Terms of Delivery) ·
Remarks(빈칸) · REGISTERED OFFICE(회사 양식의 회사 정보). 회사 → 공장 PO 번호 · 공장 본사 · 은행 정보는 넣지 않는다.
숫자는 공장 PL 값 그대로(반올림 없음)이고 표시만 쉼표를 넣는다. 합계는 공장 PL 의 합계 값을 옮기고, 짐을 더한 값과 다르면
만들지 않는다. 로고 · 회사 정보는 회사 양식(CIDN양식.xlsx)에서 가져온다(코드에 회사 정보를 적지 않는다).
"""
import re
import tempfile
import zipfile
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal
from pathlib import Path, PurePosixPath
from typing import TYPE_CHECKING

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.properties import PageSetupProperties

from workroom.cidn import CI_SHEET, NO_ADDRESS, CidnError, excel_available, load_po_extraction, resolve_address, run_excel_job
from workroom.config import CIDN_OUT, data_folder, load_settings
from workroom.factory_codes import FactoryCode
from workroom.numbers import EXCEL_DIGITS, exact, significant_digits
from workroom.records import safe_name

if TYPE_CHECKING:      # factory_docs 가 이 모듈의 make_pl 을 부르므로 실행할 때는 가져오지 않는다(맞물림 방지)
    from workroom.factory_docs import CustomerShipment, Shipment, Totals

PL_NAME = "PL_{PO번호}_{번호}.xlsx"
PL_SHEET = "PL"
FIRST_ROW = 16        # 표의 첫 짐 줄(15행은 머리글)
HEADERS = ["PACKING LIST NUMBER", "DESCRIPTION", "L (mm)", "W (mm)", "H (mm)", "Volume(m3)", "NET WEIGHT (KG)",
           "GROSS WEIGHT (Kg)", "Stackability"]
OFFICE_LABEL = "registered office"
TERMS_LABEL = "terms of delivery"
GREY = PatternFill("solid", fgColor="D9D9D9")


class PlError(Exception):
    """고객 PL 을 만들 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass
class PlRow:
    no: str
    desc: str
    length: "Decimal | None"
    width: "Decimal | None"
    height: "Decimal | None"
    volume: Decimal
    net: Decimal
    gross: Decimal
    stack: str = ""


@dataclass
class CompanyInfo:
    """회사 양식(CIDN양식.xlsx 의 CI 시트)에서 읽는 것. 못 찾으면 빈 글자 · None."""
    office: str = ""          # REGISTERED OFFICE 칸: 회사 이름 · 주소
    office_more: str = ""     # 그 옆 칸(등록번호 · 전화 등)
    incoterms: str = ""       # Terms of Delivery 값
    logo: "bytes | None" = None
    logo_ext: str = ".png"


@dataclass
class PlSheet:
    number: str               # LOADING REFERENCE NUMBER(공장 PL 번호)
    print_date: date
    po_no: str                # 고객 PO번호
    ship_to: str
    bill_to: str
    ship_from: str            # 공장 PL 의 SHIP FROM 글자 그대로
    incoterms: str
    rows: list[PlRow] = field(default_factory=list)
    totals: "Totals | None" = None
    office: str = ""
    office_more: str = ""


def _show(value: Decimal) -> str:
    return format(value, "f")


def check_totals(rows: list[PlRow], totals: "Totals") -> None:
    """공장 PL 합계가 프로그램이 짐을 더한 값과 같은지(다르면 PlError)."""
    from workroom.factory_docs import Totals
    mine = Totals(len(rows), exact(lambda: sum((r.volume for r in rows), Decimal(0))),
                  exact(lambda: sum((r.net for r in rows), Decimal(0))), exact(lambda: sum((r.gross for r in rows), Decimal(0))))
    different = []
    if mine.count != totals.count:
        different.append(f"짐 수 공장 {totals.count} · 짐 더한 값 {mine.count}")
    for name, factory_value, my_value in (("부피", totals.volume, mine.volume), ("순중량", totals.net, mine.net),
                                          ("총중량", totals.gross, mine.gross)):
        if factory_value != my_value:
            different.append(f"{name} 공장 {_show(factory_value)} · 짐 더한 값 {_show(my_value)}")
    if different:
        raise PlError("공장 PL 의 합계가 짐을 더한 값과 다릅니다(" + "; ".join(different) + "). 고객 PL 은 만들지 않았습니다")


def _number_format(value: Decimal) -> str:
    exponent = value.as_tuple().exponent
    places = max(0, -exponent) if isinstance(exponent, int) else 0
    return "#,##0" + ("." + "0" * places if places else "")


def _put_number(ws, row: int, col: int, value: "Decimal | None", bold: bool = False) -> None:
    if value is None:
        return
    if significant_digits(value) > EXCEL_DIGITS:
        raise PlError(f"숫자 {_show(value)} 가 유효 {EXCEL_DIGITS}자리를 넘어 엑셀에 정확히 담을 수 없습니다")
    cell = ws.cell(row, col, value)
    cell.number_format = _number_format(value)
    cell.alignment = Alignment(horizontal="right")
    if bold:
        cell.font = Font(bold=True)


# ---- 회사 양식에서 읽기 ----
def _below_value(ws, label: str) -> tuple[str, str]:
    """label 이 든 칸 바로 아래 칸의 글자와, 그 줄에서 오른쪽으로 처음 나오는 다른 글자."""
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and label in cell.value.casefold():
                below = ws.cell(cell.row + 1, cell.column).value
                more = ""
                for col in range(cell.column + 1, min(ws.max_column, cell.column + 12) + 1):
                    value = ws.cell(cell.row + 1, col).value
                    if isinstance(value, str) and value.strip():
                        more = value.strip()
                        break
                return (str(below).strip() if below is not None else ""), more
    return "", ""


def _ci_logo(template: Path) -> tuple["bytes | None", str]:
    """양식의 CI 시트에 붙은 첫 그림(회사 로고). 없으면 None."""
    try:
        with zipfile.ZipFile(template) as z:
            names = set(z.namelist())
            book = z.read("xl/workbook.xml").decode("utf-8")
            rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
            rid = re.search(r'<sheet\b[^>]*\bname="' + re.escape(CI_SHEET) + r'"[^>]*\br:id="([^"]+)"', book)
            if not rid:
                return None, ".png"
            target = re.search(r'Id="' + re.escape(rid.group(1)) + r'"[^>]*Target="([^"]+)"', rels) or \
                re.search(r'Target="([^"]+)"[^>]*Id="' + re.escape(rid.group(1)) + r'"', rels)
            sheet = str(PurePosixPath("xl") / target.group(1).lstrip("/").replace("xl/", "", 1))
            sheet_rels = str(PurePosixPath(sheet).parent / "_rels" / (PurePosixPath(sheet).name + ".rels"))
            if sheet_rels not in names:
                return None, ".png"
            drawing = re.search(r'Target="([^"]*drawings/drawing\d+\.xml)"', z.read(sheet_rels).decode("utf-8"))
            if not drawing:
                return None, ".png"
            drawing_path = str(PurePosixPath(PurePosixPath(sheet).parent / drawing.group(1)).as_posix())
            drawing_path = re.sub(r"[^/]+/\.\./", "", drawing_path)
            drawing_rels = str(PurePosixPath(drawing_path).parent / "_rels" / (PurePosixPath(drawing_path).name + ".rels"))
            if drawing_rels not in names:
                return None, ".png"
            media = re.search(r'Target="([^"]*media/[^"]+)"', z.read(drawing_rels).decode("utf-8"))
            if not media:
                return None, ".png"
            media_path = re.sub(r"[^/]+/\.\./", "", str(PurePosixPath(drawing_path).parent / media.group(1)))
            if media_path not in names:
                return None, ".png"
            return z.read(media_path), PurePosixPath(media_path).suffix or ".png"
    except (OSError, KeyError, zipfile.BadZipFile, AttributeError):
        return None, ".png"


def company_info(template: Path) -> CompanyInfo:
    """회사 양식의 CI 시트에서 REGISTERED OFFICE · Terms of Delivery 값과 로고를 읽는다(고치지 않음)."""
    info = CompanyInfo()
    template = Path(template)
    if not template.is_file():
        return info
    try:
        wb = openpyxl.load_workbook(template, data_only=True)
    except Exception:
        return info
    try:
        if CI_SHEET in wb.sheetnames:
            ws = wb[CI_SHEET]
            info.office, info.office_more = _below_value(ws, OFFICE_LABEL)
            info.incoterms = _below_value(ws, TERMS_LABEL)[0]
    finally:
        wb.close()
    info.logo, info.logo_ext = _ci_logo(template)
    return info


# ---- 엑셀 쓰기 ----
def _box(ws, first: str, last: str) -> None:
    thin = Side(style="thin")
    cells = ws[f"{first}:{last}"]
    top, bottom = cells[0][0].row, cells[-1][0].row
    left, right = cells[0][0].column, cells[0][-1].column
    for row in cells:
        for cell in row:
            cell.border = Border(left=thin if cell.column == left else None, right=thin if cell.column == right else None,
                                 top=thin if cell.row == top else None, bottom=thin if cell.row == bottom else None)


def _text_cell(ws, addr: str, text: str, bold: bool = False, size: "int | None" = None, wrap: bool = False) -> None:
    cell = ws[addr]
    cell.value = text if text else None
    cell.number_format = "@"
    cell.font = Font(bold=bold, size=size) if size else Font(bold=bold)
    cell.alignment = Alignment(wrap_text=wrap, vertical="top")


def write_pl(path: Path, sheet: PlSheet) -> None:
    """공장 PL 모양의 고객 PL 엑셀(시트 PL)을 쓴다. 공장 합계가 짐을 더한 값과 다르면 PlError(파일을 만들지 않음)."""
    check_totals(sheet.rows, sheet.totals)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = PL_SHEET
    for letter, width in zip("ABCDEFGHI", (19, 13, 11, 11, 11, 12, 13, 17, 12)):
        ws.column_dimensions[letter].width = width
    _text_cell(ws, "A2", "PACKING LIST", bold=True, size=14)
    _text_cell(ws, "A4", "LOADING REFERENCE NUMBER", bold=True)
    _text_cell(ws, "C4", sheet.number, bold=True, size=14)
    for row, label, value in ((6, "Print Date", sheet.print_date.strftime("%d/%m/%Y")), (7, "Customer PO Number", sheet.po_no),
                              (8, "Order acknowledgment ref.", "")):
        _text_cell(ws, f"A{row}", label)
        ws[f"A{row}"].font = Font(size=8)
        _text_cell(ws, f"C{row}", value, bold=True)
    _box(ws, "A6", "D8")
    for row, left, right in ((9, "SHIP TO", "SHIP FROM"), (11, "BILL TO", "")):
        ws.merge_cells(f"A{row}:E{row}")
        ws.merge_cells(f"F{row}:I{row}")
        _text_cell(ws, f"A{row}", left, bold=True)
        _text_cell(ws, f"F{row}", right, bold=True)
        for col in "ABCDEFGHI":
            ws[f"{col}{row}"].fill = GREY
        _box(ws, f"A{row}", f"E{row}")
        _box(ws, f"F{row}", f"I{row}")
    ws.merge_cells("A10:E10")
    ws.merge_cells("F10:I10")
    _text_cell(ws, "A10", sheet.ship_to or NO_ADDRESS, wrap=True)
    _text_cell(ws, "F10", sheet.ship_from, wrap=True)
    ws.merge_cells("A12:E13")
    _text_cell(ws, "A12", sheet.bill_to or NO_ADDRESS, wrap=True)
    _text_cell(ws, "F12", "Incoterms")
    _text_cell(ws, "G12", sheet.incoterms)
    _text_cell(ws, "F13", "Remarks")
    for row in (10, 12, 13):
        ws[f"F{row}"].font = Font(size=8) if row != 10 else Font()
    lines = max((sheet.ship_to or NO_ADDRESS).count("\n"), sheet.ship_from.count("\n"), 1) + 1
    ws.row_dimensions[10].height = 17 * lines + 4            # 주소 마지막 줄(나라)까지 보이게
    bill = (sheet.bill_to or NO_ADDRESS).count("\n") + 1
    ws.row_dimensions[12].height = 8 * bill + 4               # 두 줄(12 · 13행)을 합친 칸
    ws.row_dimensions[13].height = 8 * bill + 4
    _box(ws, "A10", "E10")
    _box(ws, "F10", "I10")
    _box(ws, "A12", "E13")
    _box(ws, "F12", "I13")
    for col, head in enumerate(HEADERS, 1):
        cell = ws.cell(FIRST_ROW - 1, col, head)
        cell.font = Font(size=8)
        cell.fill = GREY
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(sheet.rows):
        r = FIRST_ROW + i
        ws.cell(r, 1, row.no).number_format = "@"
        ws.cell(r, 2, row.desc or None).number_format = "@"
        for col, value in ((3, row.length), (4, row.width), (5, row.height), (6, row.volume), (7, row.net), (8, row.gross)):
            _put_number(ws, r, col, value)
        stack = ws.cell(r, 9, row.stack or None)
        stack.number_format = "@"
        stack.alignment = Alignment(horizontal="center")
    t = FIRST_ROW + len(sheet.rows)
    totals = sheet.totals
    _text_cell(ws, f"A{t}", "Total net weight (Kg)")
    _put_number(ws, t, 2, totals.net, bold=True)
    _text_cell(ws, f"F{t}", "Total volume (m3)")
    _put_number(ws, t, 7, totals.volume, bold=True)
    _text_cell(ws, f"A{t + 1}", "Total gross weight (Kg)")
    _put_number(ws, t + 1, 2, totals.gross, bold=True)
    _text_cell(ws, f"F{t + 1}", "Total Packages")
    ws.cell(t + 1, 7, totals.count).font = Font(bold=True)
    for r in (t, t + 1):
        ws[f"A{r}"].font = Font(size=8)
        ws[f"F{r}"].font = Font(size=8)
        _box(ws, f"A{r}", f"E{r}")
        _box(ws, f"F{r}", f"I{r}")
    o = t + 4
    ws.merge_cells(f"A{o}:I{o}")
    _text_cell(ws, f"A{o}", "REGISTERED OFFICE", bold=True)
    ws[f"A{o}"].alignment = Alignment(horizontal="center")
    for col in "ABCDEFGHI":
        ws[f"{col}{o}"].fill = GREY
    ws.merge_cells(f"A{o + 1}:E{o + 1}")
    ws.merge_cells(f"F{o + 1}:I{o + 1}")
    _text_cell(ws, f"A{o + 1}", sheet.office, bold=True, wrap=True)
    _text_cell(ws, f"F{o + 1}", sheet.office_more, wrap=True)
    ws.row_dimensions[o + 1].height = 13 * (max(sheet.office.count("\n"), sheet.office_more.count("\n"), 2) + 2)
    _box(ws, f"A{o}", f"I{o + 1}")
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.oddHeader.left.text = "Page &P of &N"
    ws.print_area = f"A1:I{o + 1}"
    ws.print_title_rows = f"{FIRST_ROW - 1}:{FIRST_ROW - 1}"
    path = Path(path)
    tmp = path.with_name(path.name + ".tmp")
    try:
        wb.save(tmp)
    finally:
        wb.close()
    tmp.replace(path)


def plan_rows(shipment: "Shipment") -> tuple[list[PlRow], "Totals"]:
    """공장 PL 한 장(번호 하나)의 짐 줄과 합계(옮김). 공장 합계가 없거나 짐을 더한 값과 다르면 PlError."""
    if shipment.totals is None:
        raise PlError(f"번호 {shipment.number} 의 공장 PL 에 합계(TOTAL) 줄이 없어 고객 PL 을 만들지 않았습니다")
    rows = [PlRow(p.no, p.desc, p.length, p.width, p.height, p.volume, p.net, p.gross, p.stack) for p in shipment.packages]
    check_totals(rows, shipment.totals)
    return rows, shipment.totals


def make_pl(repo: Path, customer_shipment: "CustomerShipment", factory: dict[str, FactoryCode], round_no: int,
            today: "date | None" = None) -> list[tuple[Path, Path]]:
    """공장 PL 한 장마다 고객 PL 엑셀과 PDF 를 Factory CIDN출력 에 만든다. 이름은 PL_<PO번호>_<번호>.

    하나라도 못 만들면 PlError(이번에 만든 파일은 모두 지움). round_no · factory 는 부르는 쪽 모양을 지키려고 받는다.
    """
    data = data_folder(repo)
    settings = load_settings(data)
    po_no = customer_shipment.po_no
    try:
        ex = load_po_extraction(data, po_no)
    except CidnError as e:
        raise PlError(str(e)) from e
    plans = [(s, *plan_rows(s)) for s in customer_shipment.shipments]
    targets = []
    for shipment, _, _ in plans:
        stem = Path(PL_NAME.format(PO번호=safe_name(po_no), 번호=safe_name(shipment.number))).stem
        targets.append((data / CIDN_OUT / f"{stem}.xlsx", data / CIDN_OUT / f"{stem}.pdf"))
    existing = [p.name for pair in targets for p in pair if p.exists()]
    if existing:
        raise PlError(f"같은 이름의 PL 파일이 이미 있습니다: {', '.join(existing)}. 지우거나 옮긴 뒤 다시 하세요")
    if not excel_available():
        raise PlError("이 PC 에 엑셀이 없어 고객 PL 을 만들 수 없습니다")
    template = data / settings.cidn.template
    address, _ = resolve_address(data, template, ex)
    info = company_info(template)
    (data / CIDN_OUT).mkdir(exist_ok=True)
    made: list[tuple[Path, Path]] = []
    with tempfile.TemporaryDirectory() as tmp:
        logo = None
        if info.logo:
            logo = Path(tmp) / f"logo{info.logo_ext}"
            logo.write_bytes(info.logo)
        try:
            for (shipment, rows, totals), (xlsx, pdf) in zip(plans, targets):
                sheet = PlSheet(shipment.number, today or date.today(), ex.po_no, address or "", address or "",
                                getattr(shipment, "ship_from", "") or "", info.incoterms, rows, totals, info.office,
                                info.office_more)
                made.append((xlsx, pdf))
                write_pl(xlsx, sheet)
                ops = [{"op": "add_picture", "sheet": PL_SHEET, "path": str(logo), "right_of": "I1", "height": 34}] if logo else []
                ok, output = run_excel_job({"xlsx": str(xlsx), "pdf": str(pdf), "pdf_sheets": [PL_SHEET], "ops": ops})
                if not ok or not pdf.exists():
                    raise PlError("엑셀로 PL 을 PDF 로 만들지 못했습니다: " + (output.strip()[-300:] or "PDF 가 만들어지지 않음"))
        except BaseException:                      # 어떤 실패든 반쯤 만든 파일을 남기지 않는다
            for xlsx, pdf in made:
                for path in (xlsx, pdf, xlsx.with_name(xlsx.name + ".tmp")):
                    try:
                        path.unlink(missing_ok=True)
                    except PermissionError:          # 멈춘 엑셀이 잡고 있으면 남긴다(원래 오류를 가리지 않게)
                        pass
            raise
    return made
