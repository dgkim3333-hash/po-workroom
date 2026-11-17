from datetime import datetime

import openpyxl
import pytest

from tests.test_cli import run, setup
from workroom.customers import (ALL_COLUMNS, CustomerError, EXAMPLE_ROWS, find_address, import_partners, link_name,
                                list_customers, load_customers, read_partners, short_name, write_example_customers)

NOW = datetime(2026, 11, 16, 9, 30, 0)
ACME = ("ACME COOLING CO., LTD", "1, Sample-ro, Sample-gu,", "Seoul")
BETA = ("BETA POWER CO., LTD", "2, Test-ro,", "Busan")


def make_cidn_file(tmp_path, partners=(ACME, BETA), name="cidn.xlsx", sheet_name="Sheet1", header=None):
    wb = openpyxl.Workbook()
    wb.active.title = "CI"
    ws = wb.create_sheet(sheet_name)
    ws.append(header or ["partner name", "address 1", "address 2"])
    for row in partners:
        ws.append(list(row))
    ws.sheet_state = "hidden"
    path = tmp_path / name
    wb.save(path)
    return path


def make_table(tmp_path, extra_rows=()):
    path = tmp_path / "고객표.xlsx"
    write_example_customers(path)
    if extra_rows:
        wb = openpyxl.load_workbook(path)
        for row in extra_rows:
            wb.worksheets[0].append(row)
        wb.save(path)
    return path


def table_rows(path):
    wb = openpyxl.load_workbook(path)
    rows = [tuple(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
    wb.close()
    return rows


def test_read_partners_from_hidden_sheet(tmp_path):
    assert read_partners(make_cidn_file(tmp_path)) == [ACME, BETA]


def test_import_replaces_example_and_keeps_auto_rows(tmp_path):
    table = make_table(tmp_path, [["GAMMA", "GAMMA", "GAMMA CO., LTD", "3, Auto-ro,", "Daegu", "확인 필요"]])
    backup = tmp_path / "백업"
    report = import_partners(table, make_cidn_file(tmp_path), {"ACME COOLING CO., LTD": "ACME"}, NOW, backup, dry_run=False)
    assert report.added == ["ACME COOLING CO., LTD", "BETA POWER CO., LTD"] and report.kept == ["GAMMA"]
    assert find_address(table, "ACME COOLING CO., LTD").short == "ACME"
    beta = find_address(table, "BETA POWER CO., LTD")
    assert beta.short == "BETA POWER" and beta.note == "약칭 확인 필요"
    assert find_address(table, "gamma co., ltd").line1 == "3, Auto-ro,"
    rows = table_rows(table)
    assert list(rows[0]) == ALL_COLUMNS
    assert not any(tuple(r) == tuple(EXAMPLE_ROWS[0]) for r in rows)        # 가짜 예시 줄은 사라짐
    assert ["ACME", "ACME", None, None, None, None] in [list(r) for r in rows]  # 약칭 글자 줄
    assert [p.name for p in backup.iterdir()] == ["고객표_20261116_093000.xlsx"]


def test_import_without_existing_table_creates_it(tmp_path):
    table = tmp_path / "고객표.xlsx"
    report = import_partners(table, make_cidn_file(tmp_path), {}, NOW, tmp_path / "백업", dry_run=False)
    assert report.added == [ACME[0], BETA[0]] and report.kept == [] and report.backup is None
    assert find_address(table, "Acme Cooling Co., Ltd.").short == "ACME COOLING"


def test_import_again_adds_only_new_and_reports_different(tmp_path):
    table = make_table(tmp_path)
    backup = tmp_path / "백업"
    import_partners(table, make_cidn_file(tmp_path), {}, NOW, backup, dry_run=False)
    delta = ("DELTA CO., LTD", "4, New-ro,", "Incheon")
    second = make_cidn_file(tmp_path, [ACME, ("BETA POWER CO., LTD", "9, Other-ro,", "Busan"), delta], name="second.xlsx")
    later = datetime(2026, 11, 16, 10, 0, 0)
    report = import_partners(table, second, {}, later, backup, dry_run=False)
    assert report.added == ["DELTA CO., LTD"]
    assert report.same == ["ACME COOLING CO., LTD"] and report.different == ["BETA POWER CO., LTD"]
    assert find_address(table, "BETA POWER CO., LTD").line1 == "2, Test-ro,"       # 바꾸지 않음
    assert find_address(table, "DELTA CO., LTD").line1 == "4, New-ro,"
    assert len(list(backup.iterdir())) == 2


def test_import_again_nothing_new_writes_nothing(tmp_path):
    table = make_table(tmp_path)
    cidn = make_cidn_file(tmp_path)
    import_partners(table, cidn, {}, NOW, tmp_path / "백업", dry_run=False)
    before = table.read_bytes()
    report = import_partners(table, cidn, {}, datetime(2026, 11, 17), tmp_path / "백업", dry_run=False)
    assert report.added == [] and report.backup is None and table.read_bytes() == before
    assert len(list((tmp_path / "백업").iterdir())) == 1


def test_import_dry_run_writes_nothing(tmp_path):
    table = make_table(tmp_path)
    before = table.read_bytes()
    backup = tmp_path / "백업"
    report = import_partners(table, make_cidn_file(tmp_path), {}, NOW, backup, dry_run=True)
    assert report.added == [ACME[0], BETA[0]] and report.backup is None
    assert table.read_bytes() == before and not backup.exists()
    assert report.rows[0][:3] == ("ACME COOLING", ACME[0], ACME[1])


def test_import_locked_table_raises(tmp_path, monkeypatch):
    table = make_table(tmp_path)
    monkeypatch.setattr("workroom.excel_out.is_locked", lambda path: True)
    with pytest.raises(CustomerError, match="엑셀"):
        import_partners(table, make_cidn_file(tmp_path), {}, NOW, tmp_path / "백업", dry_run=False)


def test_import_unknown_short_key_raises(tmp_path):
    with pytest.raises(CustomerError, match="ACMEE"):
        import_partners(make_table(tmp_path), make_cidn_file(tmp_path), {"ACMEE": "X"}, NOW, tmp_path / "백업", dry_run=True)


def test_cidn_file_without_hidden_sheet_raises(tmp_path):
    with pytest.raises(CustomerError, match="Sheet1"):
        read_partners(make_cidn_file(tmp_path, sheet_name="Other"))
    with pytest.raises(CustomerError, match="partner name"):
        read_partners(make_cidn_file(tmp_path, header=["name", "a", "b"], name="bad.xlsx"))


def test_cli_customers_import_preview_and_write(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    cidn = make_cidn_file(tmp_path)
    before = (data / "고객표.xlsx").read_bytes()
    code, out = run(capsys, "--repo", str(repo), "customers-import", str(cidn))
    assert code == 0 and out.splitlines()[0] == "결과: 미리보기"
    assert "ACME COOLING | ACME COOLING CO., LTD | 1, Sample-ro, Sample-gu, | Seoul | 약칭 확인 필요" in out
    assert (data / "고객표.xlsx").read_bytes() == before
    code, out = run(capsys, "--repo", str(repo), "customers-import", str(cidn), "--short", "ACME COOLING CO., LTD=ACME", "--write")
    assert code == 0 and out.startswith("결과: 고객표를 만들었습니다")
    assert find_address(data / "고객표.xlsx", "ACME COOLING CO., LTD").short == "ACME"
    assert list((data / "백업").iterdir())
    code, out = run(capsys, "--repo", str(repo), "customers-import", str(cidn), "--short", "nope")
    assert code == 1 and "영문 상호=약칭" in out


def test_list_customers_one_row_per_short(tmp_path):
    table = make_table(tmp_path)
    rows = list_customers(table)
    assert [(a.short, a.name, a.line1) for a in rows] == [("ACME", "ACME COOLING CO., LTD", "1, Sample-ro, Sample-gu,")]
    assert list_customers(tmp_path / "없음.xlsx") == []


def test_link_name_makes_short_name_match(tmp_path):
    table, backup = make_table(tmp_path), tmp_path / "백업"
    assert short_name(load_customers(table), "주식회사 새이름 냉각") is None
    link_name(table, "ACME", "새이름 냉각", NOW, backup)
    assert short_name(load_customers(table), "주식회사 새이름 냉각") == "ACME"
    assert find_address(table, "주식회사 새이름 냉각").name == "ACME COOLING CO., LTD"
    assert (backup / "고객표_20261116_093000.xlsx").exists()
    size = len(table_rows(table))
    link_name(table, "ACME", "새이름 냉각", NOW, backup)          # 이미 있으면 그대로
    assert len(table_rows(table)) == size


def test_link_unknown_short_raises(tmp_path):
    table = make_table(tmp_path)
    before = table.read_bytes()
    with pytest.raises(CustomerError, match="NOPE"):
        link_name(table, "NOPE", "에이씨엠이 냉각", NOW, tmp_path / "백업")
    assert table.read_bytes() == before


def test_link_locked_table_raises(tmp_path, monkeypatch):
    table = make_table(tmp_path)
    monkeypatch.setattr("workroom.excel_out.is_locked", lambda path: True)
    with pytest.raises(CustomerError, match="엑셀"):
        link_name(table, "ACME", "에이씨엠이 냉각", NOW, tmp_path / "백업")


def test_cli_customers_list_and_link(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    code, out = run(capsys, "--repo", str(repo), "customers-list")
    assert code == 0 and "ACME | ACME COOLING CO., LTD | 1, Sample-ro, Sample-gu," in out
    code, out = run(capsys, "--repo", str(repo), "customer-link", "ACME", "새이름 냉각")
    assert code == 0 and out.startswith("결과:")
    code, out = run(capsys, "--repo", str(repo), "customer-address", "주식회사 새이름 냉각")
    assert out.startswith("주소 있음")
    code, out = run(capsys, "--repo", str(repo), "customer-link", "NOPE", "새이름 냉각")
    assert code == 1 and "NOPE" in out


# ---- 49-2: 같은 약칭에 다른 영문 상호를 잇지 않는다(다른 고객 주소가 서류에 들어가지 않게) ----
GAMMA_ROW = ["GAMMA", "GAMMA", "GAMMA CO., LTD", "3, Auto-ro,", "Daegu", None]


@pytest.mark.parametrize("dry_run", [True, False])
def test_import_refuses_short_that_belongs_to_another_name(tmp_path, dry_run):
    table = make_table(tmp_path, [GAMMA_ROW])
    before = table.read_bytes()
    other = ("GAMMA INDUSTRIES", "7, Other-ro,", "Ulsan")
    with pytest.raises(CustomerError, match="gamma.*GAMMA CO., LTD"):
        import_partners(table, make_cidn_file(tmp_path, [ACME, other]), {"GAMMA INDUSTRIES": "gamma"}, NOW, tmp_path / "백업",
                        dry_run=dry_run)
    assert table.read_bytes() == before and not (tmp_path / "백업").exists()


def test_import_refuses_two_new_names_with_one_short(tmp_path):
    table = make_table(tmp_path)
    with pytest.raises(CustomerError, match="ACME"):
        import_partners(table, make_cidn_file(tmp_path), {ACME[0]: "ACME", BETA[0]: "acme"}, NOW, tmp_path / "백업", dry_run=False)
    twin = ("ACME COOLING INC", "8, Twin-ro,", "Seoul")                  # 영문 상호에서 만든 약칭이 겹침(ACME COOLING)
    with pytest.raises(CustomerError, match="ACME COOLING"):
        import_partners(table, make_cidn_file(tmp_path, [ACME, twin], name="twin.xlsx"), {}, NOW, tmp_path / "백업", dry_run=True)


def test_import_same_short_for_same_name_is_fine(tmp_path):
    table = make_table(tmp_path, [GAMMA_ROW])
    report = import_partners(table, make_cidn_file(tmp_path, [ACME, ("GAMMA CO., LTD", "3, Auto-ro,", "Daegu")]),
                             {"GAMMA CO., LTD": "GAMMA"}, NOW, tmp_path / "백업", dry_run=True)
    assert report.same == ["GAMMA CO., LTD"]


def test_link_refuses_short_with_two_different_names(tmp_path):
    table = make_table(tmp_path, [["ACME", "ACME TWO", "ACME TWO CO., LTD", "9, Two-ro,", "Seoul", None]])
    before = table.read_bytes()
    with pytest.raises(CustomerError, match="ACME.*영문 상호"):
        link_name(table, "ACME", "새이름 냉각", NOW, tmp_path / "백업")
    assert table.read_bytes() == before


def test_link_refuses_keyword_already_linked_to_another_customer(tmp_path):
    table = make_table(tmp_path, [GAMMA_ROW])
    before = table.read_bytes()
    with pytest.raises(CustomerError, match="GAMMA"):
        link_name(table, "ACME", "gamma", NOW, tmp_path / "백업")
    assert table.read_bytes() == before
