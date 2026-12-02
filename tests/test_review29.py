"""2026-12-02 검증 3가지(망가뜨려 보기 · 다른 눈의 검토 · 친구처럼 따라 하기)에서 나온 것 — 코드 이름(설계 29) 뒤.

공장코드표는 사람이 엑셀에서 관리하는 표다. 프로그램이 칸을 끼워 넣다가 표 서식 · 병합 · 필터 · 수식을 망가뜨리면 안 되고,
「가짜 줄 지우기」가 확인된 진짜 줄을 지우면 안 된다.
"""
from datetime import datetime

import openpyxl
import pytest
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table

from tests.test_cli import run
from tests.test_code_names import NEW_CODES, OLD_CODES, header, old_codes_file
from tests.test_ledger_sync import processed
from tests.test_process import put_po, work  # noqa: F401  (work 는 시험 도구)
from workroom.factory_codes import (FACTORY_FILE, FactoryError, add_codes, drop_codes, keeps_old_shape, load_factory, note_items,
                                    write_example_factory)
from workroom.names import factory_item
from workroom.po_ledger import read_ledger, update_ledger
from workroom.process import process_one, reprocess

NOW = datetime(2026, 12, 2, 15, 0, 0)
CAPTURE = "자동 입력(캡처) 2026-11-17, 확인 필요"
ROWS = [("0120A001", "ACMEA-00000001", "ACMEA/X/1", "Coolant", "서류", "2026-11-17", None, "중요 메모"),
        ("00123456", "ACMEB-99000002", None, None, "캡처", "2026-11-17", CAPTURE, None)]


def cells(path):
    ws = openpyxl.load_workbook(path).worksheets[0]
    return [[c.value for c in r] for r in ws.iter_rows(min_row=2) if any(c.value not in (None, "") for c in r)]


# ---- 가짜 줄 지우기는 「지울 수 있는 줄」만 ----
def test_drop_refuses_a_row_that_a_person_confirmed(tmp_path):
    path = tmp_path / FACTORY_FILE
    old_codes_file(path, ROWS)
    before = path.read_bytes()
    with pytest.raises(FactoryError, match="0120A001") as e:
        drop_codes(path, ["0120A001", "00123456"], NOW, tmp_path / "백업")
    assert "아무것도 지우지 않았습니다" in str(e.value) and "엑셀에서" in str(e.value)
    assert path.read_bytes() == before                                          # 하나라도 지울 수 없으면 아무것도 바꾸지 않는다


def test_drop_refuses_a_capture_row_whose_note_was_cleared(tmp_path):
    path = tmp_path / FACTORY_FILE
    old_codes_file(path, [("0120A003", "ACMEC-00000003", None, None, "캡처", "2026-11-17", None, None)])     # 사람이 「확인」 칸을 지웠다
    with pytest.raises(FactoryError, match="0120A003"):
        drop_codes(path, ["0120A003"], NOW, tmp_path / "백업")


def test_drop_takes_only_the_capture_row_when_the_same_item_has_a_confirmed_row_too(tmp_path):
    path = tmp_path / FACTORY_FILE
    old_codes_file(path, [("0120A001", "ACMEA-00000001", "ACMEA/X/1", None, "서류", "2026-11-17", "회사 시스템에서 확인함", "중요 메모"),
                          ("0120a001", "ACMEA-00000001", None, None, "캡처", "2026-11-17", CAPTURE, None)])
    gone = drop_codes(path, ["0120A001"], NOW, tmp_path / "백업")
    assert gone == [("0120a001", "ACMEA-00000001")]
    left = cells(path)
    assert len(left) == 1 and left[0][1] == "0120A001" and left[0][-1] == "중요 메모" and left[0][-2] == "회사 시스템에서 확인함"


def test_factory_drop_command_says_which_code_it_would_not_remove(work, capsys):
    repo, data = processed(work)                                                # 시험 도구가 넣은 줄의 출처는 「시험」이다(캡처가 아님)
    before = (data / FACTORY_FILE).read_bytes()
    code, out = run(capsys, "--repo", str(repo), "factory-drop", "VTS-CDU-300")
    assert code == 1 and "VTS-CDU-300" in out and "아무것도 지우지 않았습니다" in out and "Traceback" not in out
    assert (data / FACTORY_FILE).read_bytes() == before


# ---- 표 서식 · 병합 · 필터 · 수식이 있는 표는 모양을 바꾸지 않는다 ----
def fancy(path, kind):
    old_codes_file(path, ROWS)
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[0]
    if kind == "표 서식":
        ws.add_table(Table(displayName="Codes", ref="A1:H3"))
    elif kind == "병합":
        ws["A6"] = "※ 이 표는 구매팀이 관리합니다"
        ws.merge_cells("A6:H6")
    elif kind == "필터":
        ws.auto_filter.ref = "A1:H3"
    elif kind == "유효성":
        rule = DataValidation(type="list", formula1='"캡처,서류,시험"')
        rule.add("E2:E50")
        ws.add_data_validation(rule)
    elif kind == "수식":
        ws["J2"] = "=LEN(B2)"
    elif kind == "다른 시트의 수식":
        wb.create_sheet("메모")["A1"] = "=공장코드!B2"
    wb.save(path)


@pytest.mark.parametrize("kind", ["표 서식", "병합", "필터", "유효성", "수식", "다른 시트의 수식"])
def test_a_table_with_excel_features_keeps_its_shape_when_we_write(tmp_path, kind):
    path = tmp_path / FACTORY_FILE
    fancy(path, kind)
    assert keeps_old_shape(path)
    report = add_codes(path, [("0120A003", "ACMEC-00000003", "ACMEC/Z")], "캡처", NOW, tmp_path / "백업")
    assert report.added == ["0120A003"]
    assert header(path)[:8] == OLD_CODES                                        # 머리글도 칸도 그대로
    table = load_factory(path)
    assert table["0120a003"].factory == "ACMEC-00000003" and table["0120a003"].spec == "ACMEC/Z" and table["0120a001"].spec == "ACMEA/X/1"
    ws = openpyxl.load_workbook(path).worksheets[0]
    assert [c.value for c in ws[2]][:8] == list(ROWS[0])                        # 있던 줄은 한 칸도 움직이지 않는다
    if kind == "표 서식":
        assert ws.tables["Codes"].ref == "A1:H3" and [c.name for c in ws.tables["Codes"].tableColumns] == OLD_CODES
    if kind == "병합":
        assert ws["A6"].value == "※ 이 표는 구매팀이 관리합니다" and [str(r) for r in ws.merged_cells.ranges] == ["A6:H6"]
    if kind == "수식":
        assert ws["J2"].value == "=LEN(B2)"
    assert note_items(path, [("ACMEITEM0X", "0120A001")], NOW, tmp_path / "백업") == []      # Item 칸이 없으면 조용히 건너뛴다
    assert header(path)[:8] == OLD_CODES
    gone = drop_codes(path, ["00123456"], NOW, tmp_path / "백업")                # 지우기는 된다(줄만 뺀다)
    assert gone == [("00123456", "ACMEB-99000002")] and header(path)[:8] == OLD_CODES
    assert set(load_factory(path)) == {"0120a001", "0120a003"}


def test_check_factory_says_the_table_keeps_its_old_shape(work, capsys):
    repo, data = work
    fancy(data / FACTORY_FILE, "표 서식")
    code, out = run(capsys, "--repo", str(repo), "check-factory")
    assert code == 0 and "표 서식" in out and "Item" in out and "그대로" in out, out
    write_example_factory(data / FACTORY_FILE)
    code, out = run(capsys, "--repo", str(repo), "check-factory")
    assert "그대로 두었습니다" not in out


# ---- 보통 표: 칸을 끼워 넣을 때 너비 · 숨김 · 틀 고정이 따라간다 ----
def test_widths_and_hidden_columns_follow_their_columns(tmp_path):
    path = tmp_path / FACTORY_FILE
    old_codes_file(path, ROWS)
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[0]
    ws.column_dimensions["A"].width = 18
    dim = ws.column_dimensions["B"]                                             # 엑셀이 저장하면 같은 너비의 칸이 한 묶음(B:C)이 된다
    dim.width, dim.min, dim.max = 26, 2, 3
    ws.column_dimensions["D"].hidden = True                                     # 품명 칸을 숨겼다
    ws.column_dimensions["H"].width = 44
    ws.freeze_panes = "B2"
    wb.save(path)
    assert not keeps_old_shape(path)
    add_codes(path, [("0120A003", "ACMEC-00000003", "")], "시험", NOW, tmp_path / "백업")
    assert header(path) == NEW_CODES
    ws = openpyxl.load_workbook(path).worksheets[0]
    width = {name: None for name in NEW_CODES}
    hidden = {}
    for dim in ws.column_dimensions.values():
        for n in range(dim.min, dim.max + 1):
            if n <= len(NEW_CODES):
                assert width[NEW_CODES[n - 1]] is None, f"{NEW_CODES[n - 1]} 칸의 너비가 두 번 적혔다"
                width[NEW_CODES[n - 1]] = dim.width
                hidden[NEW_CODES[n - 1]] = bool(dim.hidden)
    assert (width["Item Code"], width["Factory Code"], width["Spec Code"], width["메모"]) == (18, 26, 26, 44)
    assert [name for name, h in hidden.items() if h] == ["품명"]
    assert ws.freeze_panes == "C2"                                              # Item Code 까지 고정하던 틀이 그대로 Item Code 까지


def test_factory_item_is_cleared_when_the_code_has_no_dash(tmp_path):
    path = tmp_path / FACTORY_FILE
    write_example_factory(path)
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[0]
    ws.append([None, "0120A001", "STALE", "NODASH", None])
    wb.save(path)
    add_codes(path, [("0120A003", "ACMEC-00000003", "")], "시험", NOW, tmp_path / "백업")
    got = {r[1]: r[2] for r in cells(path)}
    assert got["0120A001"] is None and got["0120A003"] == "ACMEC"


def test_factory_item_stops_at_the_first_dash():
    assert factory_item("ACMEA-0000-0001") == "ACMEA"


def test_two_columns_that_mean_the_same_stop_the_program(tmp_path):
    path = tmp_path / FACTORY_FILE
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["고객 품목코드", "공장 품목코드", "Item Code", "품명"])
    ws.append(["0120A001", "ACMEA-00000001", None, None])
    ws.append([None, "ACMEB-00000002", "0120A002", None])
    wb.save(path)
    with pytest.raises(FactoryError, match="Item Code") as e:
        load_factory(path)
    assert "둘" in str(e.value) or "두" in str(e.value)


# ---- Item 은 공장코드를 나중에 넣어도 채워진다 ----
def test_factory_add_fills_the_item_from_the_orders_already_in_the_ledger(work, capsys):
    repo, data = work
    write_example_factory(data / FACTORY_FILE)
    _, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"

    def joined(rows):                                                           # 고객 PO 에 「품목-품목코드」로 적혀 온 줄
        rows[0].part = "ACMEITEM0X-0120A001"
        return rows
    update_ledger(data, NOW, joined)
    code, out = run(capsys, "--repo", str(repo), "factory-add", "0120A001=ACMEA-00000001:ACMEA/X/1", "--source", "캡처")
    assert code == 0 and "넣음 1개" in out and "ACMEITEM0X(0120A001)" in out, out
    row = next(r for r in cells(data / FACTORY_FILE) if r[1] == "0120A001")
    assert row[:5] == ["ACMEITEM0X", "0120A001", "ACMEA", "ACMEA-00000001", "ACMEA/X/1"]


# ---- 다시 처리하면 공장 PO 번호가 지워진다는 것을 말한다 ----
def test_reprocess_tells_that_the_factory_po_number_is_gone(work):
    repo, data = work
    _, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"

    def order(rows):
        for row in rows:
            row.factory_order = "140000000001"
        return rows
    update_ledger(data, NOW, order)
    said = reprocess(repo, read_ledger(data)[0].po_no, NOW)
    assert "140000000001" in said and "공장 PO 번호" in said and "다시 넣" in said, said


# ---- 일부러 망가뜨려 보기에서 시험이 못 잡은 곳 ----
def test_note_items_never_overwrites_keeps_a_backup_and_survives_a_locked_table(tmp_path, monkeypatch):
    from workroom import factory_codes
    path = tmp_path / FACTORY_FILE
    old_codes_file(path, ROWS)
    filled = []
    assert note_items(path, [("ACMEITEM0X", "0120A001")], NOW, tmp_path / "백업", filled) == [] and filled == ["ACMEITEM0X(0120A001)"]
    assert len(list((tmp_path / "백업").glob("공장코드_*.xlsx"))) == 1          # 표를 고치기 전 사본
    wb = openpyxl.load_workbook(path)                                           # 다른 줄에는 사람이 Item 을 적어 두었다
    wb.worksheets[0].cell(3, 1).value = "HANDITEM01"
    wb.save(path)
    told = note_items(path, [("ACMEITEM0X", "0120A001"), ("OTHERITEM9", "00123456")], NOW, tmp_path / "백업")
    assert len(told) == 1 and "HANDITEM01" in told[0]
    assert [r[0] for r in cells(path)] == ["ACMEITEM0X", "HANDITEM01"]
    wb = openpyxl.load_workbook(path)
    wb.worksheets[0].cell(2, 1).value = None
    wb.save(path)
    before = path.read_bytes()
    monkeypatch.setattr(factory_codes, "_locked", lambda p: True)               # 엑셀에 열려 있다
    told = note_items(path, [("ACMEITEM0X", "0120A001")], NOW, tmp_path / "백업")
    assert len(told) == 1 and "열려" in told[0] and path.read_bytes() == before
    with pytest.raises(FactoryError, match="열려"):
        drop_codes(path, ["00123456"], NOW, tmp_path / "백업")
    assert path.read_bytes() == before


def test_only_capture_rows_are_listed_as_removable(work, capsys):
    from workroom.factory_codes import droppable_rows
    repo, data = work
    path = data / FACTORY_FILE
    old_codes_file(path, [("0120A001", "ACMEA-00000001", None, None, "공장 서류", "2026-11-17", "자동 입력(공장 서류) 2026-11-17, 확인 필요", None),
                          ("00123456", "ACMEB-99000002", None, None, "캡처", "2026-11-17", CAPTURE, None)])
    assert droppable_rows(path) == [("00123456", "ACMEB-99000002", "캡처", "2026-11-17")]
    code, out = run(capsys, "--repo", str(repo), "check-factory")
    assert "확인 필요로 남은 줄 2개" in out and "지울 수 있는 줄 1개" in out and "  00123456 | ACMEB-99000002 | 2026-11-17" in out
    assert "0120A001 |" not in out


# ---- 새 줄은 표의 맨 끝에, 기다리던 빈 줄은 채운다(보관 서류 읽기와 같게) ----
def test_new_rows_go_below_a_memo_only_row_and_a_waiting_row_is_filled(tmp_path):
    path = tmp_path / FACTORY_FILE
    old_codes_file(path, [("0120A001", "ACMEA-00000001", "ACMEA/X/1"),
                          ("0120A009", None, None, None, None, None, None, "공장에 물어볼 것"),      # 품목코드만 적어 둔 줄
                          (None, None, None, None, None, None, None, "여기부터 2027년")])            # 메모만 있는 줄
    report = add_codes(path, [("0120A009", "ACMEZ-00000009", "ACMEZ/Q"), ("0120A003", "ACMEC-00000003", "")], "캡처", NOW, tmp_path / "백업")
    assert report.added == ["0120A009", "0120A003"]
    rows = cells(path)
    assert [r[1] for r in rows] == ["0120A001", "0120A009", None, "0120A003"]
    assert rows[1][:5] == [None, "0120A009", "ACMEZ", "ACMEZ-00000009", "ACMEZ/Q"] and rows[1][-1] == "공장에 물어볼 것"
    assert rows[2] == [None] * 9 + ["여기부터 2027년"]                           # 남의 메모 줄에 겹쳐 적지 않는다
    assert rows[3][:5] == [None, "0120A003", "ACMEC", "ACMEC-00000003", None] and rows[3][-1] is None
    assert len(load_factory(path)) == 3


def test_a_new_shape_table_with_table_formatting_is_not_reported(tmp_path):
    path = tmp_path / FACTORY_FILE
    write_example_factory(path)
    wb = openpyxl.load_workbook(path)
    wb.worksheets[0].add_table(Table(displayName="Codes", ref="A1:J2"))
    wb.save(path)
    assert keeps_old_shape(path) == []                                          # 이미 새 모양이면 알릴 것이 없다


def test_a_waiting_row_keeps_what_a_person_already_wrote_in_it(tmp_path):
    path = tmp_path / FACTORY_FILE
    old_codes_file(path, [("0120A009", None, None, "손으로 적은 품명", "전화로 확인", None, None, "공장에 물어볼 것")])
    add_codes(path, [("PCT-0120A009", "ACMEZ-00000009", "")], "캡처", NOW, tmp_path / "백업")
    row = cells(path)[0]
    assert row[1] == "0120A009" and row[3] == "ACMEZ-00000009"                  # 품목코드는 적혀 있던 글자 그대로
    assert row[5] == "손으로 적은 품명" and row[6] == "전화로 확인" and row[9] == "공장에 물어볼 것"
