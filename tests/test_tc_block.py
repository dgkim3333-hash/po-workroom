from datetime import date, datetime
from decimal import Decimal

import openpyxl
import pytest

from tests.helpers import D, ex_four_lines, ex_good, table_four
from workroom.compute import compute
from workroom.config import DEFAULT_SETTINGS_YAML, SETTINGS_FILE, ConfigError, load_settings
from workroom.customers import CUSTOMER_FILE, CustomerError, load_customers, short_name, write_example_customers
from workroom.extraction import Line
from workroom.markup import load_categories, part_key
from workroom.tc_block import TC_HEADER, tc_rows, write_tc_block

NOW = datetime(2026, 11, 15, 16, 0, 5)
RATE = D("0.0006921")
CATS = {part_key("VTS-CDU-300"): "LARGE UPS", part_key("VTS-SENS-LEAK"): "MANAGEMENT SYSTEMS"}


def test_header_matches_tc_sheet():
    assert TC_HEADER == ["YYYYMMDD", "Customer Name", "Customer PO Num", "FS Category", "Line Num", "ITEM CODE",
                         "Item Description", "Revenue Base Amt({통화})", "T&C", "T&C reclass", "INPUT", "q'ty", "PER UNIT",
                         "PJT/USD", "eOPF", "OSC(If applicable)", "SALES"]


def test_tc_rows_structure():
    result = compute(ex_four_lines(), table_four())
    rows = tc_rows(result, NOW, "ACME", CATS, RATE)
    assert len(rows) == 1 + 4 + 1
    head, first, second, last, total = rows[0], rows[1], rows[2], rows[4], rows[5]
    assert head[0] == RATE and head[8] == "Revenue Base Amt(USD)" and head[1] == "YYYYMMDD"
    assert first[:8] == [None, date(2026, 11, 15), "ACME", "PO-1001", "LARGE UPS", 1, "VTS-CDU-300", None]
    assert all(r[7] is None for r in rows[1:])     # 품명(H)은 친구 이력처럼 비움(대표 결정 2026-11-16)
    assert first[8] == D("97000") and first[9] == D("0.03")
    assert first[10] == "=I2*J2" and first[11] == "=I2-K2" and first[12] == D("10") and first[13] == "=L2/M2"
    assert second[1] is None and second[2] is None and second[3] is None and second[5] == 2
    assert second[4] is None                      # 분류표에 없는 파트는 빈칸(지어내지 않음)
    assert last[4] == "MANAGEMENT SYSTEMS" and last[9] == D("0")
    assert total[3] == "TOTAL(USD)"
    assert total[8] == "=SUM(I2:I5)" and total[10] == "=SUM(K2:K5)" and total[11] == "=SUM(L2:L5)"
    assert total[14] == "=I6*$A$1"
    assert all(len(r) == 18 for r in rows)


def test_write_tc_block_cells(tmp_path):
    ex = ex_good(currency="KRW", lines=[
        Line(1, "01234567", "Sample card", D("6"), D("310000"), D("1860000")),
        Line(2, "VTS-CDU-300", "x", D("3"), D("0.3745"), D("1.1235")),
    ], total=D("1860001.1235"))
    result = compute(ex, table_four())
    path = tmp_path / "tc.xlsx"
    write_tc_block(path, "T&C", result, NOW, "ACME", {}, RATE)
    ws = openpyxl.load_workbook(path)["T&C"]
    assert ws["A1"].value == 0.0006921
    assert ws["I1"].value == "Revenue Base Amt(KRW)"
    assert ws["G2"].value == "01234567" and ws["G2"].number_format == "@" and ws["G2"].data_type == "s"
    assert ws["B2"].value.date() == date(2026, 11, 15) and ws["B2"].number_format == "yyyy-mm-dd"
    assert ws["I2"].value == 1860000 and ws["I2"].number_format == "#,##0"
    assert ws["J2"].value == 0 and ws["J2"].number_format == "0%"
    assert ws["J3"].value == 0.03
    assert ws["K3"].value == "=I3*J3" and ws["N3"].value == "=L3/M3"
    assert ws["I3"].number_format == "#,##0.0000"            # 1.1235 → 소수 4자리 모두 보임
    assert ws["N3"].number_format == "#,##0.000000"          # 0.363265 → 6자리 모두 보임
    assert ws["K3"].number_format == "#,##0.000000"          # 0.033705
    assert ws["D4"].value == "TOTAL(KRW)" and ws["I4"].value == "=SUM(I2:I3)" and ws["O4"].value == "=I4*$A$1"
    assert ws["M2"].value == 6
    assert ws["H1"].value == "Item Description"
    assert ws["H2"].value is None and ws["H3"].value is None   # PO 에 품명이 있어도 H 칸은 비움


def test_fractional_rate_format(tmp_path):
    result = compute(ex_good(), {part_key("VTS-CDU-300"): D("0.5")})
    path = tmp_path / "tc.xlsx"
    write_tc_block(path, "T&C", result, NOW, "ACME", {}, RATE)
    ws = openpyxl.load_workbook(path)["T&C"]
    assert ws["J2"].value == 0.005 and ws["J2"].number_format == "0.0%"


# --- 고객표

def make_customers(tmp_path, rows, header=("약칭", "고객명에 들어가는 글자")):
    wb = openpyxl.Workbook()
    wb.active.append(list(header))
    for row in rows:
        wb.active.append(list(row))
    path = tmp_path / CUSTOMER_FILE
    wb.save(path)
    return path


def test_short_name_by_keyword(tmp_path):
    table = load_customers(make_customers(tmp_path, [("ACME", "에이씨엠이"), ("ACME", "acme cooling"), ("ACMEDC", "ACME Datacenter")]))
    assert short_name(table, "주식회사 에이씨엠이") == "ACME"
    assert short_name(table, "ACME COOLING Co., Ltd") == "ACME"
    assert short_name(table, "ACME Datacenter Services") == "ACMEDC"
    assert short_name(table, "Other Corp") is None


def test_short_name_longest_keyword_wins(tmp_path):
    table = load_customers(make_customers(tmp_path, [("A", "ACME"), ("B", "ACME Labs")]))
    assert short_name(table, "ACME Labs Inc.") == "B"


def test_customers_missing_file_is_empty(tmp_path):
    assert load_customers(tmp_path / CUSTOMER_FILE) == []


def test_customers_bad_header(tmp_path):
    with pytest.raises(CustomerError, match="머리글"):
        load_customers(make_customers(tmp_path, [("A", "B")], header=("이름", "글자")))


def test_example_customers_load(tmp_path):
    path = tmp_path / CUSTOMER_FILE
    write_example_customers(path)
    assert short_name(load_customers(path), "ACME Cooling Co.") == "ACME"


# --- 분류(FS Category)

def test_load_categories_from_markup_file(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.append(["파트넘버", "마크업%", "FS Category"])
    wb.active.append(["A-1", 3, "LARGE UPS"])
    wb.active.append(["a-2", 0, None])
    path = tmp_path / "마크업표.xlsx"
    wb.save(path)
    assert load_categories(path) == {part_key("A-1"): "LARGE UPS"}


def test_load_categories_without_column(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.append(["파트넘버", "마크업%"])
    wb.active.append(["A-1", 3])
    path = tmp_path / "마크업표.xlsx"
    wb.save(path)
    assert load_categories(path) == {}


# --- 설정

def test_default_settings_have_tc_block(tmp_path):
    (tmp_path / SETTINGS_FILE).write_text(DEFAULT_SETTINGS_YAML, encoding="utf-8")
    s = load_settings(tmp_path)
    assert s.tc.file_name == "T&C_{PO번호}.xlsx" and s.tc.sheet == "T&C" and s.tc.rate == D("0.0006921")


def test_old_settings_without_tc_section_use_defaults(tmp_path):
    text = DEFAULT_SETTINGS_YAML[:DEFAULT_SETTINGS_YAML.index("TC묶음:")]
    (tmp_path / SETTINGS_FILE).write_text(text, encoding="utf-8")
    assert load_settings(tmp_path).tc.file_name == "T&C_{PO번호}.xlsx"


def test_bad_tc_rate_rejected(tmp_path):
    (tmp_path / SETTINGS_FILE).write_text(DEFAULT_SETTINGS_YAML.replace('환율: "0.0006921"', '환율: "abc"'), encoding="utf-8")
    with pytest.raises(ConfigError, match="환율"):
        load_settings(tmp_path)


def test_site_goes_to_first_pjt_cell_only():
    result = compute(ex_four_lines(extra={"현장": "ACME 시험센터"}), table_four())
    rows = tc_rows(result, NOW, "ACME", CATS, RATE)
    assert rows[1][14] == "ACME 시험센터"                         # 첫 품목 줄 O(PJT/USD)
    assert all(r[14] is None for r in rows[2:5])                    # 나머지 품목 줄은 비움
    assert rows[5][14] == "=I6*$A$1"                                # TOTAL 줄 달러 계산은 그대로


def test_no_site_leaves_pjt_empty(tmp_path):
    rows = tc_rows(compute(ex_four_lines(), table_four()), NOW, "ACME", CATS, RATE)
    assert rows[1][14] is None
    path = tmp_path / "tc.xlsx"
    write_tc_block(path, "T&C", compute(ex_four_lines(extra={"현장": "ACME 시험센터"}), table_four()), NOW, "ACME", {}, RATE)
    assert openpyxl.load_workbook(path)["T&C"]["O2"].value == "ACME 시험센터"
