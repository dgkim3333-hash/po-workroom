"""코드 이름을 하나로(설계 「코드 이름」 2026-12-02): 표의 코드 칸은 영어 이름, 옛 이름의 파일도 그대로 읽고 쓸 때 새 이름으로 바꾼다."""
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

from tests.test_cli import run
from tests.test_ledger_sync import fake_excel_cidn, lrow, processed
from tests.test_process import NOW as PO_NOW, put_po, work  # noqa: F401  (work 는 시험 도구)
from tests.test_tp import CODES, put_codes
from workroom import names
from workroom.cidn_accum import FACTORY, PO_BASED, AccumRow, accum_path, add_rows, read_accum
from workroom.factory_codes import FACTORY_FILE, add_codes, drop_codes, load_factory, note_items, unconfirmed_rows, write_example_factory
from workroom.keyin import KEYIN_SHEET, fill_factory, read_keyin
from workroom.markup import item_prefix
from workroom.po_ledger import ACCUM_COLUMNS, ledger_path, read_ledger, update_ledger
from workroom.process import keyin_path, process_one

NOW = datetime(2026, 12, 2, 10, 0, 0)
D = Decimal
OLD_PO_COLUMNS = ["PO번호", "고객", "발주일", "줄", "고객 품목코드", "공장 품목코드", "공장 사양 코드", "주문 수량", "출하 수량", "남은 수량", "TP",
              "공장 주문번호", "키인 파일", "마지막 출하", "상태"]
OLD_CODES = ["고객 품목코드", "공장 품목코드", "공장 사양 코드", "품명", "출처", "넣은 날", "확인", "메모"]
NEW_CODES = ["Item", "Item Code", "Factory Item", "Factory Code", "Spec Code", "품명", "출처", "넣은 날", "확인", "메모"]


def header(path, row=1, sheet=None):
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    return [c.value for c in ws[row] if c.value is not None]


def rename_header(path, mapping, row=1, sheet=None):
    """파일의 머리글을 옛 이름으로 되돌린다(업데이트 전에 만든 파일 흉내)."""
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    for cell in ws[row]:
        if cell.value in mapping:
            cell.value = mapping[cell.value]
    wb.save(path)


def old_codes_file(path, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "공장코드"
    ws.append(OLD_CODES)
    for row in rows:
        ws.append(list(row) + [None] * (len(OLD_CODES) - len(row)))
    for r in ws.iter_rows(min_row=2, max_col=3):
        for c in r:
            c.number_format = "@"
    wb.save(path)


# ---- 이름 ----
def test_the_six_names_and_their_old_spellings():
    assert (names.ITEM, names.ITEM_CODE, names.FACTORY_ITEM, names.FACTORY_CODE, names.SPEC_CODE, names.FACTORY_PO) == (
        "Item", "Item Code", "Factory Item", "Factory Code", "Spec Code", "Factory PO Number")
    for old, new in (("고객 품목코드", "Item Code"), ("공장 품목코드", "Factory Code"), ("공장 사양 코드", "Spec Code"),
                     ("공장 주문번호", "Factory PO Number"), (" Item Code ", "Item Code"), ("PO번호", "PO번호"), (None, "")):
        assert names.canon(old) == new


def test_item_prefix_is_the_part_before_the_item_code():
    assert item_prefix("ACMEITEM0X-0120A001") == "ACMEITEM0X"
    assert item_prefix(" acmeItem0x--0120a001 ") == "acmeItem0x"
    for no in ("0120A001", "VTS-CDU-300", "0120A001--desc", "SERVICES-ABC", "", None, "12345678-87654321x"):
        assert item_prefix(no) == "", no


def test_factory_item_is_the_part_before_the_dash():
    assert names.factory_item("ACMEA-00000001") == "ACMEA" and names.factory_item(" ACMEB-1 ") == "ACMEB"
    assert names.factory_item("NODASH") == "" and names.factory_item("") == "" and names.factory_item(None) == ""


# ---- PO누적 ----
def test_ledger_writes_the_new_names_and_reads_a_file_with_the_old_ones(tmp_path):
    assert ACCUM_COLUMNS[4:7] == ["Item Code", "Factory Code", "Spec Code"] and ACCUM_COLUMNS[11] == "Factory PO Number"
    assert [c for i, c in enumerate(ACCUM_COLUMNS) if i not in (4, 5, 6, 11)] == [c for i, c in enumerate(OLD_PO_COLUMNS) if i not in (4, 5, 6, 11)]
    update_ledger(tmp_path, NOW, lambda old: old + [lrow("PO-1", 1, "0120A001", "10", "3", "2026-11-01")])
    assert header(ledger_path(tmp_path)) == ACCUM_COLUMNS
    rename_header(ledger_path(tmp_path), dict(zip(ACCUM_COLUMNS, OLD_PO_COLUMNS)))
    assert header(ledger_path(tmp_path)) == OLD_PO_COLUMNS
    rows = read_ledger(tmp_path)                                               # 옛 이름의 파일도 그대로 읽는다
    assert [(r.po_no, r.part, r.shipped) for r in rows] == [("PO-1", "0120A001", D(3))]
    update_ledger(tmp_path, NOW, lambda old: old)                              # 프로그램이 쓰면 새 이름으로
    assert header(ledger_path(tmp_path)) == ACCUM_COLUMNS and len(read_ledger(tmp_path)) == 1


def test_ledger_with_any_other_header_still_stops(tmp_path):
    from workroom.po_ledger import LedgerError
    update_ledger(tmp_path, NOW, lambda old: old + [lrow("PO-1", 1, "0120A001", "10")])
    rename_header(ledger_path(tmp_path), {"Item Code": "품목"})
    with pytest.raises(LedgerError, match="머리글"):
        read_ledger(tmp_path)


# ---- 공장코드표 ----
def test_new_code_table_has_the_five_code_columns(tmp_path):
    path = tmp_path / FACTORY_FILE
    write_example_factory(path)
    assert header(path) == NEW_CODES
    add_codes(path, [("0120A001", "ACMEA-00000001", "ACMEA/X/1")], "시험", NOW, tmp_path / "백업")
    ws = openpyxl.load_workbook(path).worksheets[0]
    last = [ws.cell(ws.max_row, c).value for c in range(1, 6)]
    assert last == [None, "0120A001", "ACMEA", "ACMEA-00000001", "ACMEA/X/1"]
    assert all(ws.cell(ws.max_row, c).number_format == "@" for c in (2, 3, 4, 5))
    made = tmp_path / "새표.xlsx"
    add_codes(made, [("0120A002", "NODASH", "")], "시험", NOW, tmp_path / "백업")          # 없는 파일도 새 모양으로
    assert header(made)[:5] == NEW_CODES[:5]
    assert [openpyxl.load_workbook(made).worksheets[0].cell(2, c).value for c in range(1, 6)] == [None, "0120A002", None, "NODASH", None]


def test_old_code_table_is_read_as_is_and_upgraded_when_written(tmp_path):
    path = tmp_path / FACTORY_FILE
    old_codes_file(path, [("0120A001", "ACMEA-00000001", "ACMEA/X/1", "Coolant", "서류", "2026-11-17", "확인함", "메모1"),
                          ("00123456", "ACMEB-00000002", None, None, "캡처", "2026-11-17", "자동 입력(캡처) 2026-11-17, 확인 필요", None)])
    before = path.read_bytes()
    table = load_factory(path)                                                  # 읽기만 하면 파일은 그대로
    assert table["0120a001"].factory == "ACMEA-00000001" and table["00123456"].spec == "" and path.read_bytes() == before
    assert unconfirmed_rows(path) == [("00123456", "ACMEB-00000002", "캡처", "2026-11-17")]
    add_codes(path, [("0120A003", "ACMEC-00000003", "")], "시험", NOW, tmp_path / "백업")
    assert header(path) == NEW_CODES
    ws = openpyxl.load_workbook(path).worksheets[0]
    rows = [[ws.cell(r, c).value for c in range(1, 11)] for r in range(2, ws.max_row + 1)]
    assert rows[0] == [None, "0120A001", "ACMEA", "ACMEA-00000001", "ACMEA/X/1", "Coolant", "서류", "2026-11-17", "확인함", "메모1"]
    assert rows[1][:5] == [None, "00123456", "ACMEB", "ACMEB-00000002", None] and rows[1][6] == "캡처"       # 앞의 0 · 다른 칸 그대로
    assert rows[2][:5] == [None, "0120A003", "ACMEC", "ACMEC-00000003", None]
    assert ws.cell(3, 2).number_format == "@" and len(list((tmp_path / "백업").glob("공장코드_*.xlsx"))) == 1
    assert load_factory(path)["00123456"].factory == "ACMEB-00000002"


def test_note_items_fills_blank_items_and_reports_a_different_one(tmp_path):
    path = tmp_path / FACTORY_FILE
    old_codes_file(path, [("0120A001", "ACMEA-00000001", "ACMEA/X/1"), ("0120A002", "ACMEB-00000002", None)])
    assert note_items(path, [("ACMEITEM0X", "0120A001"), ("ACMEITEM0X", "0120A009")], NOW, tmp_path / "백업") == []
    ws = openpyxl.load_workbook(path).worksheets[0]
    assert header(path) == NEW_CODES and [ws.cell(r, 1).value for r in (2, 3)] == ["ACMEITEM0X", None]
    stamp = path.stat().st_mtime_ns
    assert note_items(path, [("ACMEITEM0X", "0120A001")], NOW, tmp_path / "백업") == [] and path.stat().st_mtime_ns == stamp   # 같으면 쓰지 않는다
    told = note_items(path, [("OTHERITEM9", "PCT-0120A001")], NOW, tmp_path / "백업")
    assert len(told) == 1 and "0120A001" in told[0] and "ACMEITEM0X" in told[0] and "OTHERITEM9" in told[0]
    assert openpyxl.load_workbook(path).worksheets[0].cell(2, 1).value == "ACMEITEM0X"      # 바꾸지 않는다
    assert note_items(tmp_path / "없음.xlsx", [("A", "0120A001")], NOW, tmp_path / "백업") == []


def test_processing_a_po_writes_its_item_into_the_code_table(work, capsys):
    repo, data = work
    add_codes(data / FACTORY_FILE, [("0120A001", "ACMEA-00000001", "ACMEA/X/1")], "시험", NOW, data / "백업")
    code, out = run(capsys, "--repo", str(repo), "markup-add", "0120A001=3:THERMAL")
    assert code == 0, out
    lines = [{"파트넘버": "ACMEITEM0X-0120A001", "품명": "Coolant unit", "수량": "2", "단가": "1,000", "금액": "2,000"}]
    outcome = process_one(repo, put_po(data, 품목=lines, PO합계="2,000")[1], PO_NOW)
    assert outcome.status == "성공", outcome.reasons
    ws = openpyxl.load_workbook(data / FACTORY_FILE).worksheets[0]
    found = [[ws.cell(r, c).value for c in range(1, 5)] for r in range(2, ws.max_row + 1) if ws.cell(r, 2).value == "0120A001"]
    assert found == [["ACMEITEM0X", "0120A001", "ACMEA", "ACMEA-00000001"]]
    assert any("품목" in note and "ACMEITEM0X" in note for note in outcome.notes), outcome.notes


# ---- 키인 파일 ----
def test_keyin_file_uses_the_new_names_and_an_old_file_is_still_filled(work):
    repo, data = processed(work)
    path = keyin_path(data, "PO-1001")
    assert header(path, 7, KEYIN_SHEET)[1:4] == ["Item Code", "Factory Code", "Spec Code"]
    rename_header(path, {"Item Code": "고객 품목코드", "Factory Code": "공장 품목코드", "Spec Code": "공장 사양 코드"}, 7, KEYIN_SHEET)
    assert [r.factory for r in read_keyin(path).rows] == [c[1] for c in CODES]            # 옛 이름의 파일도 읽는다
    wb = openpyxl.load_workbook(path)
    wb[KEYIN_SHEET].cell(8, 3).value = "공장코드 없음"
    wb.save(path)
    assert fill_factory(path, load_factory(data / FACTORY_FILE), data / "백업", NOW) == ["VTS-CDU-300"]
    assert header(path, 7, KEYIN_SHEET)[1:4] == ["Item Code", "Factory Code", "Spec Code"]  # 고쳐 쓸 때 새 이름으로
    assert read_keyin(path).rows[0].factory == CODES[0][1]


# ---- 누적 파일 ----
def test_accum_files_say_item_code_and_read_the_old_header(tmp_path):
    assert FACTORY.columns[4] == "Item Code" and PO_BASED.columns[3] == "Item Code"
    row = AccumRow(date(2026, 12, 2), "ACME", "PO-1", 1, "0120A001", "Thing", D(1), D(10), D(10), "CIDN_PO-1.xlsx")
    add_rows(tmp_path, FACTORY, NOW, [row])
    rename_header(accum_path(tmp_path, FACTORY), {"Item Code": "품목코드"})
    assert [r.part for r in read_accum(tmp_path, FACTORY)] == ["0120A001"]
    add_rows(tmp_path, FACTORY, NOW, [AccumRow(date(2026, 12, 2), "ACME", "PO-2", 1, "0120A002", "Other", D(1), D(10), D(10), "CIDN_PO-2.xlsx")])
    assert header(accum_path(tmp_path, FACTORY)) == FACTORY.columns and len(read_accum(tmp_path, FACTORY)) == 2


# ---- 확인하지 않은 캡처 줄 지우기 ----
def test_drop_codes_removes_only_the_named_rows_and_keeps_a_backup(tmp_path):
    path = tmp_path / FACTORY_FILE
    old_codes_file(path, [("0120A001", "ACMEA-00000001", "ACMEA/X/1", None, "서류", "2026-11-17", "확인함", None),
                          ("00123456", "ACMEB-99000002", None, None, "캡처", "2026-11-17", "자동 입력(캡처) 2026-11-17, 확인 필요", None),
                          ("0120A003", "ACMEC-99000003", None, None, "캡처", "2026-11-17", "자동 입력(캡처) 2026-11-17, 확인 필요", None)])
    gone = drop_codes(path, ["PCT-00123456", "0120A003"], NOW, tmp_path / "백업")
    assert gone == [("00123456", "ACMEB-99000002"), ("0120A003", "ACMEC-99000003")]
    assert set(load_factory(path)) == {"0120a001"} and header(path) == NEW_CODES
    assert len(list((tmp_path / "백업").glob("공장코드_*.xlsx"))) == 1
    from workroom.factory_codes import FactoryError
    with pytest.raises(FactoryError, match="0120A009"):
        drop_codes(path, ["0120A001", "0120A009"], NOW, tmp_path / "백업")       # 없는 코드가 섞이면 아무것도 지우지 않는다
    assert set(load_factory(path)) == {"0120a001"}


def test_factory_drop_command_tells_where_the_dropped_code_is_still_written(work, capsys):
    repo, data = processed(work)                                                # 표의 네 코드가 키인 파일 · PO누적에 들어가 있다
    wb = openpyxl.load_workbook(data / FACTORY_FILE)                            # 그 줄을 화면 캡처로 넣고 아직 확인하지 않은 줄로 만든다
    ws = wb.worksheets[0]
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 2).value == "VTS-CDU-300":
            ws.cell(r, 7).value, ws.cell(r, 9).value = "캡처", "자동 입력(캡처) 2026-11-17, 확인 필요"
    wb.save(data / FACTORY_FILE)
    code, out = run(capsys, "--repo", str(repo), "check-factory")
    assert "지울 수 있는 줄 1개" in out and "VTS-CDU-300" in out
    code, out = run(capsys, "--repo", str(repo), "factory-drop", "VTS-CDU-300")
    assert code == 0 and out.splitlines()[0] == "결과: 1줄을 지웠습니다", out
    assert "VTS-CDU-300" in out and "PO-1001" in out and "다시 처리" in out
    assert "vts-cdu-300" not in load_factory(data / FACTORY_FILE) and len(load_factory(data / FACTORY_FILE)) == 4      # 가짜 예시 한 줄 + 남은 세 줄
    assert [r.factory for r in read_ledger(data)][0] == CODES[0][1]              # PO누적 · 키인 파일의 칸은 지우지 않는다
    code, out = run(capsys, "--repo", str(repo), "factory-drop", "NOPE-1")
    assert code == 1 and "NOPE-1" in out
