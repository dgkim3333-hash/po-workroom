"""결과 엑셀(파일 1 · 파일 2)과 누적장부 두 개를 쓴다.

숫자는 Decimal 그대로 숫자 칸에 쓰고, 표시 서식은 값의 소수 자리를 전부 보이게 한다.
파일은 같은 폴더의 임시 파일에 먼저 쓰고 os.replace 로 바꿔 넣어, 반쯤 쓴 파일이 남지 않게 한다.
"""
import os
import sys
import time
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from workroom.compute import Result
from workroom.config import FINGERPRINT_HEADER, FIXED_PREFIX, OutputSpec
from workroom.numbers import DATE_FORMAT, DATETIME_FORMAT, display_format

FEE_PART = "INSTALL-FEE"
FEE_DESC = "Installation fee"
TOTAL_DESC = "Total Amount"
MONEY_SOURCES = {"단가", "금액"}
MIN_WIDTH, MAX_WIDTH = 10, 60


class LedgerError(Exception):
    """장부를 쓸 수 없을 때(머리글이 설정과 다름 등). 메시지는 사용자에게 그대로 보인다."""


class ReadOnlyFileError(LedgerError):
    """파일에 「읽기 전용」 속성이 있어 고칠 수 없을 때(엑셀을 닫아도 풀리지 않는다). 메시지는 사용자에게 그대로 보인다."""


def is_read_only(path: Path) -> bool:
    """파일(폴더 아님)에 읽기 전용 속성이 있는가. 없는 파일은 False."""
    path = Path(path)
    try:
        info = path.stat()
    except OSError:
        return False
    if not path.is_file():
        return False
    if sys.platform == "win32":
        import stat
        return bool(getattr(info, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_READONLY)
    return not os.access(path, os.W_OK)


def lock_state(path: Path) -> str:
    """알림만 할 곳에서 쓴다(멈추지 않음): 「읽기 전용」 · 「엑셀에 열려 있음」 · 빈 글자(고칠 수 있음)."""
    if is_read_only(path):
        return "읽기 전용"
    return "엑셀에 열려 있음" if is_locked(path) else ""


def is_locked(path: Path) -> bool:
    """다른 프로그램(엑셀 · PDF 뷰어 등)이 파일을 열고 있으면 True. 없는 파일은 False.

    파일에 「읽기 전용」 속성이 있으면 엑셀을 닫아도 고칠 수 없으므로 「열려 있다」고 하지 않고 ReadOnlyFileError(검증2 M4).
    """
    path = Path(path)
    if not path.exists():
        return False
    if is_read_only(path):
        raise ReadOnlyFileError(f"{path.name} 는 읽기 전용 파일이라 고칠 수 없습니다(아무것도 바꾸지 않았습니다). 파일을 오른쪽 단추로 눌러 "
                                "속성 → 「읽기 전용」 표시를 끈 뒤 다시 하세요")
    for wait in LOCK_WAITS:            # 막 저장한 파일은 백신 · 검색 프로그램이 잠깐 열어 볼 수 있다 — 조금 기다려 다시 본다
        if not _held_by_other(path):
            return False
        time.sleep(wait)
    return _held_by_other(path)


LOCK_WAITS = (0.1, 0.2, 0.3, 0.4)      # 합 1초. 정말 열려 있으면 이만큼만 늦게 알린다


def _held_by_other(path: Path) -> bool:
    """지금 이 순간 다른 프로그램이 파일을 쥐고 있으면 True(혼자 열기가 안 됨)."""
    if sys.platform == "win32":
        import ctypes
        from ctypes import wintypes

        create = ctypes.windll.kernel32.CreateFileW
        create.restype = wintypes.HANDLE
        create.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
                           wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
        read_write, share_none, open_existing = 0xC0000000, 0, 3
        handle = create(str(path), read_write, share_none, None, open_existing, 0, None)
        if handle == wintypes.HANDLE(-1).value:
            return True
        ctypes.windll.kernel32.CloseHandle(handle)
        return False
    try:
        with open(path, "r+b"):
            return False
    except PermissionError:
        return True


def headers(spec: OutputSpec, ledger: bool) -> list[str]:
    names = [c.header for c in spec.columns]
    return names + [FINGERPRINT_HEADER] if ledger else names


def money_headers(spec: OutputSpec) -> set[str]:
    return {c.header for c in spec.columns if c.source in MONEY_SOURCES}


def _base(result: Result, now: datetime) -> dict:
    ex = result.ex
    return {
        "PO번호": ex.po_no, "발주일": ex.date if ex.date else ex.date_text, "고객명": ex.customer,
        "통화": ex.currency, "처리일시": now, "원본파일": ex.source,
        "납기": ex.extra.get("납기") or None, "납품처": ex.extra.get("납품처") or None,
        "담당": ex.extra.get("담당") or None,
    }


def _row(spec: OutputSpec, values: dict) -> list:
    row = []
    for column in spec.columns:
        if column.source.startswith(FIXED_PREFIX):
            row.append(column.source[len(FIXED_PREFIX):])
        else:
            row.append(values.get(column.source))
    return row


def _item_rows(result: Result, spec: OutputSpec, now: datetime, deducted: bool) -> list[list]:
    rows = []
    for d in result.deducted:
        line = d.line
        values = _base(result, now) | {
            "줄번호": line.no, "파트넘버": line.part, "품명": line.desc or None, "수량": line.qty,
            "단가": d.price if deducted else line.price, "금액": d.amount if deducted else line.amount,
            "마크업%": d.rate if deducted else None,
        }
        rows.append(_row(spec, values))
    return rows


def _fee_row(result: Result, spec: OutputSpec, now: datetime) -> list:
    values = _base(result, now) | {
        "줄번호": len(result.deducted) + 1, "파트넘버": FEE_PART, "품명": FEE_DESC, "수량": Decimal(1),
        "단가": result.fee, "금액": result.fee, "마크업%": None,
    }
    return _row(spec, values)


def _total_row(result: Result, spec: OutputSpec) -> list:
    """Total Amount 행: 품명 칸에 글자, 금액 칸에 PO 합계, 나머지는 비움."""
    row = []
    for column in spec.columns:
        if column.source == "품명":
            row.append(TOTAL_DESC)
        elif column.source == "금액":
            row.append(result.ex.total)
        else:
            row.append(None)
    return row


def file1_rows(result: Result, spec: OutputSpec, now: datetime) -> list[list]:
    """파일 1: PO 값 그대로의 품목 + Total Amount 행."""
    return _item_rows(result, spec, now, deducted=False) + [_total_row(result, spec)]


def file2_rows(result: Result, spec: OutputSpec, now: datetime) -> list[list]:
    """파일 2: 마크업을 뺀 품목 + Installation fee 행 + Total Amount 행(= PO 합계)."""
    return (_item_rows(result, spec, now, deducted=True) + [_fee_row(result, spec, now)]
            + [_total_row(result, spec)])


def ledger_po_rows(result: Result, spec: OutputSpec, now: datetime) -> list[list]:
    """PO 값 장부: 품목마다 한 줄 + 끝에 원본지문."""
    return [row + [result.ex.fingerprint] for row in _item_rows(result, spec, now, deducted=False)]


def ledger_markup_rows(result: Result, spec: OutputSpec, now: datetime) -> list[list]:
    """마크업 값 장부: 차감 품목마다 한 줄 + Installation fee 한 줄 + 끝에 원본지문."""
    rows = _item_rows(result, spec, now, deducted=True) + [_fee_row(result, spec, now)]
    return [row + [result.ex.fingerprint] for row in rows]


def _plain(value: Decimal) -> Decimal:
    """지수 표기(9.4E+4)가 칸에 들어가지 않게 고정 소수 표기로. 자리 수는 그대로."""
    return Decimal(format(value, "f"))


def _put(ws, row_no: int, values: list, header: list[str], money: set[str]) -> None:
    for col_no, value in enumerate(values, start=1):
        cell = ws.cell(row_no, col_no)
        if isinstance(value, Decimal):
            cell.value = _plain(value)
            fmt = display_format(value, money=header[col_no - 1] in money)
            if fmt:
                cell.number_format = fmt
        elif isinstance(value, datetime):
            cell.value = value
            cell.number_format = DATETIME_FORMAT
        elif isinstance(value, date):
            cell.value = value
            cell.number_format = DATE_FORMAT
        else:
            cell.value = value


def _fit(ws) -> None:
    for col_no, column in enumerate(ws.iter_cols(), start=1):
        longest = max((len(str(c.value)) for c in column if c.value is not None), default=0)
        ws.column_dimensions[get_column_letter(col_no)].width = max(MIN_WIDTH, min(MAX_WIDTH, longest + 2))


def _save(wb, path: Path) -> None:
    path = Path(path)
    temp = path.with_name(f"~{path.name}.tmp")
    try:
        wb.save(temp)
        os.replace(temp, path)
    finally:
        if temp.exists():
            temp.unlink()


def write_table(path: Path, sheet: str, header: list[str], rows: list[list], money_headers: set[str]) -> None:
    """새 엑셀 파일 하나(시트 하나: 머리글 + 줄들)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    _put(ws, 1, header, header, set())
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for i, row in enumerate(rows, start=2):
        _put(ws, i, row, header, money_headers)
    ws.freeze_panes = "A2"
    _fit(ws)
    _save(wb, path)


def _open_ledger(path: Path, sheet: str, header: list[str]):
    """있는 장부를 열어 시트 · 머리글을 확인한다. 열 수 없거나 다르면 LedgerError."""
    try:
        wb = openpyxl.load_workbook(path)
    except Exception as e:
        raise LedgerError(f"장부 {path.name} 를 열 수 없습니다(망가졌거나 엑셀 파일이 아님: {e}). 대표에게 알려 주세요") from None
    if sheet not in wb.sheetnames:
        raise LedgerError(f"장부 {path.name} 에 시트 '{sheet}' 가 없습니다. 장부 이름 · 시트를 바꿨다면 대표에게 알려 주세요")
    existing = [c.value for c in wb[sheet][1]]
    while existing and existing[-1] is None:
        existing.pop()
    if existing != header:
        raise LedgerError(f"장부 {path.name} 의 머리글이 지금 설정과 다릅니다. 설정을 바꿨다면 옛 장부를 다른 이름으로 옮기고 다시 하세요")
    return wb


def check_ledger(path: Path, sheet: str, header: list[str]) -> None:
    """쓰기 전에 장부를 덧붙일 수 있는지 확인한다(없으면 새로 만들 것이므로 통과)."""
    path = Path(path)
    if path.exists():
        _open_ledger(path, sheet, header).close()


def append_ledger(path: Path, sheet: str, header: list[str], rows: list[list], money_headers: set[str]) -> None:
    """장부 끝에 줄을 덧붙인다. 장부가 없으면 만든다. 머리글이 설정과 다르면 LedgerError."""
    path = Path(path)
    if not path.exists():
        write_table(path, sheet, header, rows, money_headers)
        return
    wb = _open_ledger(path, sheet, header)
    ws = wb[sheet]
    start = ws.max_row + 1
    while start > 2 and all(c.value is None for c in ws[start - 1]):
        start -= 1
    for i, row in enumerate(rows):
        _put(ws, start + i, row, header, money_headers)
    _save(wb, path)


def _removable(path: Path, sheet: str):
    """줄을 지울 장부를 열어 시트 · 원본지문 열을 확인한다. (통합 문서, 원본지문 열 번호). 안 되면 LedgerError."""
    try:
        wb = openpyxl.load_workbook(path)
    except Exception as e:
        raise LedgerError(f"장부 {path.name} 를 열 수 없습니다(망가졌거나 엑셀 파일이 아님: {e}). 대표에게 알려 주세요") from None
    if sheet not in wb.sheetnames:
        wb.close()
        raise LedgerError(f"장부 {path.name} 에 시트 '{sheet}' 가 없습니다. 장부 이름 · 시트를 바꿨다면 대표에게 알려 주세요")
    header = [c.value for c in wb[sheet][1]]
    if FINGERPRINT_HEADER not in header:
        wb.close()
        raise LedgerError(f"장부 {path.name} 에 '{FINGERPRINT_HEADER}' 열이 없습니다")
    return wb, header.index(FINGERPRINT_HEADER) + 1


def check_removable(path: Path, sheet: str) -> None:
    """remove_ledger_rows 가 그 장부에서 줄을 지울 수 있는지 먼저 확인한다(없으면 지울 것도 없으므로 통과). 안 되면 LedgerError."""
    path = Path(path)
    if path.exists():
        _removable(path, sheet)[0].close()


def remove_ledger_rows(path: Path, sheet: str, fingerprint: str) -> int:
    """원본지문이 같은 줄을 지운다. 지운 줄 수."""
    path = Path(path)
    if not path.exists():
        return 0
    wb, at = _removable(path, sheet)
    ws = wb[sheet]
    removed = 0
    for row_no in range(ws.max_row, 1, -1):
        if ws.cell(row_no, at).value == fingerprint:
            ws.delete_rows(row_no)
            removed += 1
    if removed:
        _save(wb, path)
    return removed
