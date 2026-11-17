"""마크업표에 품목 넣기(markup-add): 없는 품목만 새 줄로 넣고, 이미 있는 값은 바꾸지 않는다. 넣기 전에 백업한다."""
from datetime import datetime
from decimal import Decimal

import openpyxl
import pytest

from tests.test_process import FOUR_LINES, put_po
from workroom.__main__ import main
from workroom.init_data import init_workroom
from workroom.markup import MARKUP_FILE, MarkupError, add_parts, load_categories, load_markup, parse_entry, part_key
from workroom.process import process_one
from workroom.records import pending

NOW = datetime(2026, 11, 16, 9, 30, 0)
NOTE = "자동 입력(화면 캡처) 2026-11-16, 확인 필요"


@pytest.fixture
def work(tmp_path):
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    return repo, data


def rows_of(path, sheet=0):
    return [list(r) for r in openpyxl.load_workbook(path).worksheets[sheet].iter_rows(values_only=True)]


def with_category_column(path):
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    ws.cell(1, 3, "FS Category")
    ws.cell(2, 3, "COOLING")
    other = wb.create_sheet("메모")
    other["A1"] = "건드리지 않는 시트"
    wb.save(path)


# ---- 「코드=율」 읽기 ----

@pytest.mark.parametrize("text, expected", [
    ("01234567=3", ("01234567", Decimal("3"), None)),
    ("0412B34Q=0", ("0412B34Q", Decimal("0"), None)),
    ("AB-1 = 3%", ("AB-1", Decimal("3"), None)),
    ("X=0.5%", ("X", Decimal("0.5"), None)),
    ("01234567=3:LARGE UPS", ("01234567", Decimal("3"), "LARGE UPS")),
])
def test_parse_entry(text, expected):
    assert parse_entry(text) == expected


@pytest.mark.parametrize("text, word", [
    ("01234567", "코드=율"), ("=3", "코드=율"), ("X=abc", "숫자"), ("X=11", "10"), ("X=-1", "0 이상"),
    ("X=0.5", "%"),
])
def test_parse_entry_rejects(text, word):
    with pytest.raises(MarkupError, match=word):
        parse_entry(text)


# ---- 넣기 ----

def test_new_parts_are_appended_with_a_note_and_a_backup(work):
    _, data = work
    path = data / MARKUP_FILE
    before = path.read_bytes()
    report = add_parts(path, [("01234567", Decimal("3"), None), ("0412B34Q", Decimal("0"), None)], NOTE, NOW, data / "백업")
    assert report.added == ["01234567", "0412B34Q"] and report.same == [] and report.different == []
    assert report.backup == data / "백업" / "마크업표_20261116_093000.xlsx" and report.backup.read_bytes() == before
    table = load_markup(path)
    assert table[part_key("01234567")] == Decimal("3") and table[part_key("0412B34Q")] == Decimal("0")
    rows = rows_of(path)
    assert rows[0] == ["파트넘버", "마크업%", "확인"]
    assert rows[-2] == ["01234567", 3, NOTE] and rows[-1] == ["0412B34Q", 0, NOTE]
    assert len(rows) == 1 + 8 + 2                      # 예시 8줄은 그대로
    cell = openpyxl.load_workbook(path).active.cell(len(rows) - 1, 1)
    assert cell.data_type == "s" and cell.number_format == "@"      # 앞자리 0 이 지켜지는 글자 칸


def test_existing_parts_are_never_changed(work):
    _, data = work
    path = data / MARKUP_FILE
    report = add_parts(path, [("vts-cdu-300", Decimal("3"), None), ("VTS-MFD-12", Decimal("0"), None),
                              ("NEW-1", Decimal("2"), None)], NOTE, NOW, data / "백업")
    assert report.added == ["NEW-1"]
    assert report.same == ["vts-cdu-300"]              # 같은 값으로 이미 있음(대소문자 무시)
    assert len(report.different) == 1 and "VTS-MFD-12" in report.different[0] and "2" in report.different[0]
    assert load_markup(path)[part_key("VTS-MFD-12")] == Decimal("2")    # 표의 값 그대로


def test_nothing_to_add_leaves_the_file_alone(work):
    _, data = work
    path = data / MARKUP_FILE
    before = path.read_bytes()
    report = add_parts(path, [("VTS-CDU-300", Decimal("3"), None)], NOTE, NOW, data / "백업")
    assert report.added == [] and report.backup is None
    assert path.read_bytes() == before and list((data / "백업").iterdir()) == []


def test_category_is_written_and_other_sheets_stay(work):
    _, data = work
    path = data / MARKUP_FILE
    with_category_column(path)
    add_parts(path, [("01234567", Decimal("3"), "LARGE UPS"), ("NEW-2", Decimal("0"), None)], NOTE, NOW, data / "백업")
    rows = rows_of(path)
    assert rows[0] == ["파트넘버", "마크업%", "FS Category", "확인"]
    assert rows[-2] == ["01234567", 3, "LARGE UPS", NOTE] and rows[-1] == ["NEW-2", 0, None, NOTE]
    assert load_categories(path)[part_key("01234567")] == "LARGE UPS"
    assert rows_of(path, 1) == [["건드리지 않는 시트"]]


def test_category_column_is_added_when_needed(work):
    _, data = work
    path = data / MARKUP_FILE
    add_parts(path, [("01234567", Decimal("3"), "LARGE UPS")], NOTE, NOW, data / "백업")
    assert rows_of(path)[0] == ["파트넘버", "마크업%", "FS Category", "확인"]
    assert load_categories(path)[part_key("01234567")] == "LARGE UPS"


def test_rate_below_one_percent_is_kept_exactly(work):
    _, data = work
    path = data / MARKUP_FILE
    add_parts(path, [("HALF-1", Decimal("0.5"), None), ("FRAC-1", Decimal("2.5"), None)], NOTE, NOW, data / "백업")
    table = load_markup(path)
    assert table[part_key("HALF-1")] == Decimal("0.5") and table[part_key("FRAC-1")] == Decimal("2.5")


def test_same_part_twice_in_one_request_is_refused(work):
    _, data = work
    path = data / MARKUP_FILE
    before = path.read_bytes()
    with pytest.raises(MarkupError, match="두 번"):
        add_parts(path, [("NEW-1", Decimal("3"), None), ("new-1", Decimal("0"), None)], NOTE, NOW, data / "백업")
    assert path.read_bytes() == before


def test_open_file_is_reported_and_untouched(work):
    _, data = work
    path = data / MARKUP_FILE
    with open(path, "rb"):
        with pytest.raises(MarkupError, match="열려"):
            add_parts(path, [("NEW-1", Decimal("3"), None)], NOTE, NOW, data / "백업")
    assert part_key("NEW-1") not in load_markup(path)


def test_broken_table_is_not_written_into(work):
    _, data = work
    path = data / MARKUP_FILE
    wb = openpyxl.load_workbook(path)
    wb.active.append(["VTS-CDU-300", 3])               # 같은 파트 두 줄: 고쳐야 하는 표
    wb.save(path)
    before = path.read_bytes()
    with pytest.raises(MarkupError, match="고쳐야"):
        add_parts(path, [("NEW-1", Decimal("3"), None)], NOTE, NOW, data / "백업")
    assert path.read_bytes() == before


# ---- 명령 ----

def test_cli_adds_and_reports(work, capsys):
    repo, data = work
    code = main(["--repo", str(repo), "markup-add", "01234567=3", "VTS-CDU-300=3", "VTS-MFD-12=0", "--source", "화면 캡처"])
    out = capsys.readouterr().out
    assert code == 0
    assert "1개를 넣었습니다" in out and "01234567 (3%)" in out
    assert "이미 있어 그대로" in out and "VTS-CDU-300" in out
    assert "값이 다" in out and "VTS-MFD-12" in out and "바꾸지 않았습니다" in out
    assert "백업" in out
    note = rows_of(data / MARKUP_FILE)[-1][-1]
    assert "화면 캡처" in note and "확인 필요" in note


def test_cli_refuses_a_bad_entry_and_writes_nothing(work, capsys):
    repo, data = work
    before = (data / MARKUP_FILE).read_bytes()
    code = main(["--repo", str(repo), "markup-add", "01234567=3", "BAD=99"])
    assert code == 1 and "10" in capsys.readouterr().out
    assert (data / MARKUP_FILE).read_bytes() == before


def test_po_goes_through_after_the_missing_part_is_added(work, capsys):
    repo, data = work
    lines = [dict(FOUR_LINES[0], 파트넘버="NEW-PART-9")] + FOUR_LINES[1:]
    _, js = put_po(data, 품목=lines)
    assert process_one(repo, js, NOW).status == "확인필요"
    assert main(["--repo", str(repo), "markup-add", "NEW-PART-9=3"]) == 0
    assert len(pending(data, NOW.date())) == 1          # 마크업표가 바뀌어 다시 대기로 돌아온다
    assert process_one(repo, js, NOW).status == "성공"


# ---- FS Category: 새로 넣은 품목만 챙긴다(작업 14 · 설계 23.12) ----

def test_add_without_category_is_reported(work):
    _, data = work
    path = data / MARKUP_FILE
    with_category_column(path)
    report = add_parts(path, [("ACME-NEW1", Decimal("3"), None)], NOTE, NOW, data / "백업")
    assert report.added == ["ACME-NEW1"] and report.no_category == ["ACME-NEW1"]
    assert report.new_category == []


def test_add_with_unknown_category_is_warned(work):
    _, data = work
    path = data / MARKUP_FILE
    with_category_column(path)
    path_cat = openpyxl.load_workbook(path)
    path_cat.active["C2"] = "LARGE UPS"
    path_cat.save(path)
    report = add_parts(path, [("ACME-NEW2", Decimal("3"), "LARGE UPSS")], NOTE, NOW, data / "백업")
    assert report.new_category == ["ACME-NEW2 (LARGE UPSS)"] and report.no_category == []
    assert load_categories(path)[part_key("ACME-NEW2")] == "LARGE UPSS"       # 넣기는 그대로 한다


def test_add_with_known_category_no_warning(work):
    _, data = work
    path = data / MARKUP_FILE
    with_category_column(path)                                               # 표에 COOLING 이 있다
    report = add_parts(path, [("ACME-NEW3", Decimal("3"), "cooling ")], NOTE, NOW, data / "백업")
    assert report.added == ["ACME-NEW3"] and report.new_category == [] and report.no_category == []


def test_existing_or_same_items_are_not_judged(work):
    _, data = work
    path = data / MARKUP_FILE
    with_category_column(path)
    first = rows_of(path)[1][0]
    report = add_parts(path, [(first, Decimal("99") / 20, None), ("ACME-NEW4", Decimal("0"), "COOLING")],
                       NOTE, NOW, data / "백업")
    assert report.different and report.no_category == [] and report.new_category == []


def test_no_existing_categories_means_no_typo_warning(work):
    _, data = work
    path = data / MARKUP_FILE                                                # 분류 열 자체가 없는 표
    report = add_parts(path, [("ACME-NEW5", Decimal("3"), "LARGE UPS")], NOTE, NOW, data / "백업")
    assert report.new_category == [] and report.no_category == []


def test_cli_markup_add_prints_category_notes(work, capsys):
    repo, data = work
    with_category_column(data / MARKUP_FILE)
    code = main(["--repo", str(repo), "markup-add", "ACME-NEW1=3", "ACME-NEW2=3:LARGE UPSS", "ACME-NEW3=3:COOLING"])
    out = capsys.readouterr().out
    assert code == 0
    assert "알림: FS Category 없이 넣었습니다: ACME-NEW1" in out
    assert "알림: 처음 보는 분류(오타?): ACME-NEW2 (LARGE UPSS)" in out
    assert "ACME-NEW3 (COOLING)" not in out.split("알림: 처음")[-1]


def test_cli_markup_add_no_notes_when_clean(work, capsys):
    repo, data = work
    with_category_column(data / MARKUP_FILE)
    main(["--repo", str(repo), "markup-add", "ACME-NEW3=3:COOLING"])
    assert "알림" not in capsys.readouterr().out
