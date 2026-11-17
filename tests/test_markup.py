from decimal import Decimal

import openpyxl
import pytest

from workroom.markup import MarkupError, deduct, load_markup, part_key, write_example_markup


def make_markup(tmp_path, rows, header=("파트넘버", "마크업%"), formats=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(list(header))
    for row in rows:
        ws.append(list(row))
    for (r, c), fmt in (formats or {}).items():
        ws.cell(r, c).number_format = fmt
    path = tmp_path / "마크업표.xlsx"
    wb.save(path)
    return path


def test_part_key_ignores_case_and_spaces():
    assert part_key("  vts-cdu-300 ") == part_key("VTS-CDU-300")


def test_part_key_numeric_cell():
    assert part_key(12345.0) == "12345"
    assert part_key(12345) == "12345"


def test_rates_text_and_percent(tmp_path):
    path = make_markup(tmp_path, [("A", "3"), ("B", "3%"), ("C", 0.03), ("D", 2.5)], formats={(4, 2): "0%"})
    table = load_markup(path)
    assert table[part_key("A")] == Decimal("3")
    assert table[part_key("B")] == Decimal("3")
    assert table[part_key("C")] == Decimal("3")
    assert table[part_key("D")] == Decimal("2.5")


def test_rate_below_one_with_percent_text(tmp_path):
    table = load_markup(make_markup(tmp_path, [("A", "0.5%")]))
    assert table[part_key("A")] == Decimal("0.5")


def test_rate_below_one_without_percent_rejected(tmp_path):
    with pytest.raises(MarkupError, match="0.5%"):
        load_markup(make_markup(tmp_path, [("A", 0.03)]))


def test_rate_over_ten_rejected(tmp_path):
    with pytest.raises(MarkupError, match="10"):
        load_markup(make_markup(tmp_path, [("A", 10.5)]))


def test_rate_blank_rejected(tmp_path):
    with pytest.raises(MarkupError, match="비어"):
        load_markup(make_markup(tmp_path, [("A", None)]))


def test_duplicate_part_rejected(tmp_path):
    with pytest.raises(MarkupError, match="한 파트는 한 줄만"):
        load_markup(make_markup(tmp_path, [("A", 3), (" a", 2)]))


def test_missing_header_rejected(tmp_path):
    with pytest.raises(MarkupError, match="머리글"):
        load_markup(make_markup(tmp_path, [("A", 3)], header=("Part", "마크업%")))


def test_extra_columns_ignored(tmp_path):
    path = make_markup(tmp_path, [("비고1", "A", 3)], header=("비고", "파트넘버", "마크업%"))
    assert load_markup(path) == {part_key("A"): Decimal("3")}


def test_empty_rows_skipped(tmp_path):
    path = make_markup(tmp_path, [("A", 3), (None, None), ("B", 1)])
    assert len(load_markup(path)) == 2


def test_missing_file(tmp_path):
    with pytest.raises(MarkupError, match="없습니다"):
        load_markup(tmp_path / "마크업표.xlsx")


def test_not_excel(tmp_path):
    path = tmp_path / "마크업표.xlsx"
    path.write_text("x")
    with pytest.raises(MarkupError, match="열지 못했습니다"):
        load_markup(path)


def test_deduct_three_percent():
    assert deduct(Decimal("9875.00"), Decimal("3")) == Decimal("9578.75")


def test_deduct_zero_percent():
    assert deduct(Decimal("950"), Decimal("0")) == Decimal("950")


def test_deduct_half_percent_keeps_all_places():
    assert deduct(Decimal("6240"), Decimal("0.5")) == Decimal("6208.8")
    assert str(deduct(Decimal("0.3745"), Decimal("3"))) == "0.363265"


def test_write_example_markup_loads(tmp_path):
    path = tmp_path / "마크업표.xlsx"
    write_example_markup(path)
    table = load_markup(path)
    assert table[part_key("VTS-CDU-300")] == Decimal("3")
    assert len(table) == 8
