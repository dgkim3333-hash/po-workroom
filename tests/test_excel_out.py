from datetime import date, datetime
from decimal import Decimal

import openpyxl
import pytest

from tests.helpers import D, ex_four_lines, ex_good, table_four
from workroom.compute import compute
from workroom.config import DEFAULT_SETTINGS_YAML, FINGERPRINT_HEADER, SETTINGS_FILE, load_settings
from workroom.excel_out import (
    FEE_DESC, FEE_PART, TOTAL_DESC, LedgerError, append_ledger, file1_rows, file2_rows, headers, is_locked,
    ledger_markup_rows, ledger_po_rows, money_headers, remove_ledger_rows, write_table,
)
from workroom.extraction import Line

NOW = datetime(2026, 11, 9, 16, 0, 5)


@pytest.fixture
def settings(tmp_path):
    (tmp_path / SETTINGS_FILE).write_text(DEFAULT_SETTINGS_YAML, encoding="utf-8")
    return load_settings(tmp_path)


def read(path, sheet):
    ws = openpyxl.load_workbook(path)[sheet]
    return [[c for c in row] for row in ws.iter_rows()]


def col(rows, name):
    return [c.value for c in rows[0]].index(name)


def write_file(tmp_path, spec, rows, name="f.xlsx"):
    path = tmp_path / name
    write_table(path, spec.sheet, headers(spec, ledger=False), rows, money_headers(spec))
    return path


def test_file1_has_items_and_total(tmp_path, settings):
    result = compute(ex_four_lines(), table_four())
    rows = read(write_file(tmp_path, settings.file1, file1_rows(result, settings.file1, NOW)), "PO")
    assert len(rows) == 1 + 4 + 1
    last = rows[-1]
    assert last[col(rows, "Description")].value == TOTAL_DESC
    assert Decimal(str(last[col(rows, "Amount")].value)) == D("111590")
    assert last[col(rows, "Part No")].value is None
    assert rows[1][col(rows, "Unit Price")].value == 9700
    assert rows[1][col(rows, "PO No")].value == "PO-1001"
    assert rows[4][col(rows, "Line")].value == 4


def test_file2_fee_and_total(tmp_path, settings):
    result = compute(ex_four_lines(), table_four())
    rows = read(write_file(tmp_path, settings.file2, file2_rows(result, settings.file2, NOW)), "PO")
    assert len(rows) == 1 + 4 + 1 + 1
    amounts = [Decimal(str(r[col(rows, "Amount")].value)) for r in rows[1:5]]
    assert amounts == [D("94090"), D("7252"), D("6052.8"), D("950")]
    fee = rows[5]
    assert fee[col(rows, "Part No")].value == FEE_PART
    assert fee[col(rows, "Description")].value == FEE_DESC
    assert fee[col(rows, "Qty")].value == 1
    assert Decimal(str(fee[col(rows, "Amount")].value)) == D("3245.2")
    assert Decimal(str(fee[col(rows, "Unit Price")].value)) == D("3245.2")
    total = rows[6]
    assert total[col(rows, "Description")].value == TOTAL_DESC
    assert Decimal(str(total[col(rows, "Amount")].value)) == D("111590")
    assert sum(amounts) + D("3245.2") == D("111590")


def test_number_format_shows_all_places(tmp_path, settings):
    ex = ex_good(lines=[Line(1, "VTS-CDU-300", "x", D("2"), D("23332.5"), D("46665.0"))], total=D("46665.0"))
    result = compute(ex, table_four())
    rows = read(write_file(tmp_path, settings.file2, file2_rows(result, settings.file2, NOW)), "PO")
    price = rows[1][col(rows, "Unit Price")]
    assert Decimal(str(price.value)) == D("22632.525")
    assert price.number_format == "#,##0.000"
    assert rows[1][col(rows, "Amount")].number_format == "#,##0.00"
    assert rows[1][col(rows, "Qty")].number_format == "General"


def test_date_cell_is_date(tmp_path, settings):
    result = compute(ex_good(), table_four())
    rows = read(write_file(tmp_path, settings.file1, file1_rows(result, settings.file1, NOW)), "PO")
    cell = rows[1][col(rows, "Order Date")]
    assert cell.value.date() == date(2026, 11, 3)
    assert cell.number_format == "yyyy-mm-dd"


def test_date_text_when_no_iso(tmp_path, settings):
    result = compute(ex_good(date=None), table_four())
    rows = read(write_file(tmp_path, settings.file1, file1_rows(result, settings.file1, NOW)), "PO")
    assert rows[1][col(rows, "Order Date")].value == "Nov 3, 2026"


def test_markup_ledger_has_fee_row_and_rate(tmp_path, settings):
    result = compute(ex_four_lines(), table_four())
    rows = ledger_markup_rows(result, settings.ledger_markup, NOW)
    header = headers(settings.ledger_markup, ledger=True)
    assert header[-1] == FINGERPRINT_HEADER
    assert len(rows) == 5
    assert rows[0][header.index("Markup %")] == D("3")
    assert rows[4][header.index("Part No")] == FEE_PART
    assert rows[4][header.index("Markup %")] is None
    assert rows[0][-1] == result.ex.fingerprint
    assert rows[0][header.index("Processed At")] == NOW
    assert rows[0][header.index("Source File")] == "ACME_PO_1001.pdf"


def test_po_ledger_rows_are_po_values(settings):
    result = compute(ex_four_lines(), table_four())
    rows = ledger_po_rows(result, settings.ledger_po, NOW)
    header = headers(settings.ledger_po, ledger=True)
    assert len(rows) == 4
    assert [r[header.index("Amount")] for r in rows] == [D("97000"), D("7400"), D("6240"), D("950")]


def test_append_ledger_adds_rows_and_keeps_old(tmp_path, settings):
    spec = settings.ledger_po
    path = tmp_path / spec.file_name
    header = headers(spec, ledger=True)
    first = compute(ex_four_lines(), table_four())
    append_ledger(path, spec.sheet, header, ledger_po_rows(first, spec, NOW), money_headers(spec))
    second = compute(ex_good(fingerprint="b" * 64, po_no="PO-1002"), table_four())
    append_ledger(path, spec.sheet, header, ledger_po_rows(second, spec, NOW), money_headers(spec))
    rows = read(path, spec.sheet)
    assert len(rows) == 1 + 4 + 1
    assert rows[-1][col(rows, "PO No")].value == "PO-1002"
    assert rows[1][col(rows, "Amount")].number_format == "#,##0.00"


def test_ledger_header_mismatch_raises(tmp_path, settings):
    spec = settings.ledger_po
    path = tmp_path / spec.file_name
    write_table(path, spec.sheet, ["Other"], [["x"]], set())
    with pytest.raises(LedgerError, match="머리글"):
        append_ledger(path, spec.sheet, headers(spec, ledger=True), [], money_headers(spec))


def test_remove_ledger_rows_by_fingerprint(tmp_path, settings):
    spec = settings.ledger_markup
    path = tmp_path / spec.file_name
    header = headers(spec, ledger=True)
    a = compute(ex_four_lines(), table_four())
    b = compute(ex_good(fingerprint="b" * 64, po_no="PO-1002"), table_four())
    append_ledger(path, spec.sheet, header, ledger_markup_rows(a, spec, NOW), money_headers(spec))
    append_ledger(path, spec.sheet, header, ledger_markup_rows(b, spec, NOW), money_headers(spec))
    assert remove_ledger_rows(path, spec.sheet, "a" * 64) == 5
    rows = read(path, spec.sheet)
    assert len(rows) == 1 + 2
    assert {r[col(rows, "PO No")].value for r in rows[1:]} == {"PO-1002"}


def test_is_locked_detects_open_file(tmp_path):
    path = tmp_path / "x.xlsx"
    assert not is_locked(path)
    path.write_bytes(b"x")
    assert not is_locked(path)
    with open(path, "rb"):
        assert is_locked(path)
    assert not is_locked(path)


def test_write_table_leaves_no_temp(tmp_path, settings):
    result = compute(ex_good(), table_four())
    write_file(tmp_path, settings.file1, file1_rows(result, settings.file1, NOW))
    assert [p.name for p in tmp_path.iterdir() if p.suffix == ".xlsx"] == ["f.xlsx"]


def test_is_locked_waits_out_a_brief_scan(tmp_path, monkeypatch):
    """막 저장한 파일을 백신 · 검색 프로그램이 잠깐 열고 있으면 「엑셀에 열려 있다」로 잘못 막지 않는다(검증2 마지막 전체 시험에서 가끔 실패)."""
    import workroom.excel_out as eo
    path = tmp_path / "x.xlsx"
    path.write_bytes(b"x")
    tries, sleeps = [], []
    monkeypatch.setattr(eo, "_held_by_other", lambda p: (tries.append(p), len(tries) < 3)[1])
    monkeypatch.setattr(eo.time, "sleep", sleeps.append)
    assert not is_locked(path)
    assert len(tries) == 3 and len(sleeps) == 2


def test_is_locked_gives_up_after_a_short_wait(tmp_path, monkeypatch):
    """정말 열려 있으면 1초 안쪽만 기다린 뒤 「열려 있다」."""
    import workroom.excel_out as eo
    path = tmp_path / "x.xlsx"
    path.write_bytes(b"x")
    sleeps = []
    monkeypatch.setattr(eo, "_held_by_other", lambda p: True)
    monkeypatch.setattr(eo.time, "sleep", sleeps.append)
    assert is_locked(path)
    assert 0 < sum(sleeps) <= 1.0
