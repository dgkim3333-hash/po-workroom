"""이미 만든 키인 파일의 「고객」 칸(B3)을 같은 PO 의 T&C 묶음 고객 이름(Customer Name)에 맞춘다(설계 24.13).

예전 판은 키인 파일에 PO 에 적힌 고객 이름을 적었다. 지금은 T&C 묶음 · PO누적과 같은 약칭을 적으므로,
이미 만든 파일은 이 명령으로 T&C 묶음을 보고 맞춘다. 고치기 전에 백업하고, 엑셀에 열린 파일은 건드리지 않는다.
"""
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import openpyxl

from workroom.backup import backup_copy
from workroom.config import KEYIN_OUT, load_settings
from workroom.excel_out import _save
from workroom.keyin import KEYIN_SHEET

CUSTOMER_HEAD = "Customer Name"


@dataclass
class SyncRow:
    file: str
    po_no: str
    keyin_name: str
    tc_name: str
    status: str          # 같음 · 바꿀 것 · 바꿈 · T&C 묶음 없음 · T&C 고객 이름 없음 · 엑셀에 열려 있음


def _text(value) -> str:
    return "" if value is None else str(value).strip()


def tc_customer(path: Path, sheet: str) -> str:
    """T&C 묶음의 고객 이름(머리글 「Customer Name」 아래 첫 칸). 없으면 빈 글자."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[sheet] if sheet in wb.sheetnames else wb.worksheets[0]
        rows = ws.iter_rows(values_only=True)
        head = next(rows, ())
        if CUSTOMER_HEAD not in head:
            return ""
        at = list(head).index(CUSTOMER_HEAD)
        for row in rows:
            if at < len(row) and _text(row[at]):
                return _text(row[at])
        return ""
    finally:
        wb.close()


def sync_customers(data: Path, now: datetime, write: bool) -> list[SyncRow]:
    """키인파일출력의 키인 파일마다 B3 와 T&C 묶음 고객 이름을 견주고, write 면 다른 것만 고친다."""
    from workroom import excel_out
    from workroom.process import output_paths
    data = Path(data)
    settings = load_settings(data)
    rows: list[SyncRow] = []
    for path in sorted((data / KEYIN_OUT).glob("*.xlsx")):
        if path.name.startswith("~$"):
            continue
        wb = openpyxl.load_workbook(path)
        try:
            ws = wb[KEYIN_SHEET] if KEYIN_SHEET in wb.sheetnames else wb.active
            po_no, current = _text(ws["B2"].value), _text(ws["B3"].value)
            if not po_no:
                continue
            tc_file = output_paths(data, settings, po_no)[4]
            if not tc_file.exists():
                rows.append(SyncRow(path.name, po_no, current, "", "T&C 묶음 없음"))
                continue
            name = tc_customer(tc_file, settings.tc.sheet)
            if not name:
                rows.append(SyncRow(path.name, po_no, current, "", "T&C 고객 이름 없음"))
                continue
            if name == current:
                rows.append(SyncRow(path.name, po_no, current, name, "같음"))
                continue
            if not write:
                rows.append(SyncRow(path.name, po_no, current, name, "바꿀 것"))
                continue
            state = excel_out.lock_state(path)          # 읽기 전용이어도 멈추지 않고 그 파일만 알린다
            if state:
                rows.append(SyncRow(path.name, po_no, current, name, state))
                continue
            ws["B3"].value = name
            backup_copy(path, data / "백업", now)
            _save(wb, path)
            rows.append(SyncRow(path.name, po_no, current, name, "바꿈"))
        finally:
            wb.close()
    return rows
