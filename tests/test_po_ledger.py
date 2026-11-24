from datetime import date, datetime
from decimal import Decimal

import openpyxl
import pytest

from tests.helpers import ex_four_lines, table_four
from workroom.compute import compute
from workroom.config import ACCUM_DIR
from workroom.factory_codes import FactoryCode
from workroom.markup import part_key
from workroom.po_ledger import (
    ACCUM_COLUMNS, ACCUM_FILE, DONE, OPEN, LedgerError, LedgerRow, read_ledger, rows_for_po, update_ledger,
)

NOW = datetime(2026, 11, 9, 16, 0, 5)


def row(po="PO-1", line=1, **kw):
    base = dict(po_no=po, customer="ACME", po_date=date(2026, 11, 3), line=line, part="P-1", factory="F-1", spec="01234567",
                ordered=Decimal("10.5"), shipped=Decimal("0"), left=Decimal("10.5"), tp="", factory_order="",
                keyin="키인_PO-1.xlsx", last_ship="", status=OPEN)
    base.update(kw)
    return LedgerRow(**base)


def make(data, rows):
    (data / ACCUM_DIR).mkdir(parents=True, exist_ok=True)
    update_ledger(data, NOW, lambda old: old + rows)


def test_constants():
    assert ACCUM_FILE == "PO누적.xlsx" and DONE == "출하 완료"
    assert ACCUM_COLUMNS[0] == "PO번호" and ACCUM_COLUMNS[-1] == "상태" and len(ACCUM_COLUMNS) == 15


def test_update_creates_file_and_roundtrips_exact(tmp_path):
    make(tmp_path, [row(ordered=Decimal("0.1234567"), left=Decimal("0.1234567"))])
    assert not (tmp_path / "백업").exists() or list((tmp_path / "백업").iterdir()) == []
    got = read_ledger(tmp_path)
    assert got == [row(ordered=Decimal("0.1234567"), left=Decimal("0.1234567"))]
    ws = openpyxl.load_workbook(tmp_path / ACCUM_DIR / ACCUM_FILE)["PO누적"]
    assert [c.value for c in ws[1]] == ACCUM_COLUMNS
    assert ws["G2"].value == "01234567" and ws["G2"].number_format == "@"


def test_read_missing_file_is_empty(tmp_path):
    assert read_ledger(tmp_path) == []


def test_update_ledger_keeps_backup(tmp_path):
    make(tmp_path, [row()])
    update_ledger(tmp_path, NOW, lambda old: old + [row(line=2)])
    assert [r.line for r in read_ledger(tmp_path)] == [1, 2]
    backups = list((tmp_path / "백업").iterdir())
    assert [p.name for p in backups] == ["PO누적_20261109_160005.xlsx"]
    old = openpyxl.load_workbook(backups[0])["PO누적"]
    assert old.max_row == 2


def test_update_ledger_locked_writes_nothing(tmp_path, monkeypatch):
    make(tmp_path, [row()])
    import workroom.po_ledger as pl
    monkeypatch.setattr(pl, "is_locked", lambda p: True)
    called = []
    with pytest.raises(LedgerError, match="닫고"):
        update_ledger(tmp_path, NOW, lambda old: called.append(1) or old + [row(line=2)])
    assert called == [] and len(read_ledger(tmp_path)) == 1
    assert not (tmp_path / "백업").exists() or list((tmp_path / "백업").iterdir()) == []


def test_update_ledger_header_mismatch(tmp_path):
    make(tmp_path, [row()])
    path = tmp_path / ACCUM_DIR / ACCUM_FILE
    wb = openpyxl.load_workbook(path)
    wb["PO누적"]["A1"].value = "다른 이름"
    wb.save(path)
    with pytest.raises(LedgerError):
        update_ledger(tmp_path, NOW, lambda old: old)


def test_rows_for_po():
    ex = ex_four_lines()
    result = compute(ex, table_four())
    factory = {part_key(ex.lines[0].part): FactoryCode(ex.lines[0].part, "F-9", "S1")}
    rows = rows_for_po(result, factory, "키인_PO-1001.xlsx")
    assert len(rows) == 4
    first = rows[0]
    assert (first.po_no, first.line, first.part, first.factory, first.spec) == (ex.po_no, 1, ex.lines[0].part, "F-9", "S1")
    assert (first.ordered, first.shipped, first.left, first.status, first.keyin) == (Decimal("10"), Decimal("0"), Decimal("10"), OPEN, "키인_PO-1001.xlsx")
    assert rows[1].factory == "" and rows[1].spec == ""



# ---- 11-24 안 지나간 길 검사: 사람이 PO누적 칸에 무언가 적으면 영어 오류가 아니라 쉬운 안내 ----

@pytest.mark.parametrize("col, value", [(4, None), (4, "1번"), (8, "열 개")])
def test_a_hand_edited_ledger_row_gives_a_plain_message(tmp_path, col, value):
    make(tmp_path, [row(), row(line=2)])
    path = tmp_path / ACCUM_DIR / ACCUM_FILE
    wb = openpyxl.load_workbook(path)
    wb.active.cell(3, col).value = value
    wb.save(path)
    with pytest.raises(LedgerError, match="3번째 줄"):
        read_ledger(tmp_path)


def test_a_memo_only_row_in_the_ledger_gives_a_plain_message(tmp_path):
    make(tmp_path, [row()])
    path = tmp_path / ACCUM_DIR / ACCUM_FILE
    wb = openpyxl.load_workbook(path)
    wb.active.cell(3, 2).value = "다음 주 확인"
    wb.save(path)
    with pytest.raises(LedgerError, match="3번째 줄.*지우"):
        read_ledger(tmp_path)
