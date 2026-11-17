"""「모델-코드」 · 「코드--설명」처럼 이어 쓴 파트넘버와 품목코드만 쓴 것을 같은 품목으로 본다.

띄어쓰기 없이 두 덩어리를 「-」(하나 또는 여럿)로 이었고 한쪽이 8자(영문 · 숫자)이면 그쪽이 품목코드다.
같은 품목으로 묶이는 줄끼리 율이 다르면 짐작하지 않고 확인필요로 멈춘다.
"""
from datetime import datetime

import openpyxl
import pytest

from tests.helpers import D, ex_good
from tests.test_process import FOUR_LINES, put_po
from workroom.compute import compute
from workroom.extraction import Line
from workroom.init_data import init_workroom
from workroom.markup import MARKUP_FILE, add_parts, item_code, part_key
from workroom.process import process_one
from workroom.tc_block import tc_rows

NOW = datetime(2026, 11, 16, 13, 0, 0)


@pytest.mark.parametrize("written, code", [
    ("ACMEMODEL1-01234567", "01234567"),      # 모델-코드
    ("acmemodel1-01234567", "01234567"),      # 대소문자는 같은 것
    ("ACMEMODEL1--01234567", "01234567"),     # 「-」 두 개도 같은 것
    ("01234567--SAMPLE", "01234567"),          # 코드--설명
    ("ACMEMOD-0123A45B", "0123a45b"),         # 영문이 섞인 8자 코드
    ("ABCD1234-0123A45B", "0123a45b"),        # 양쪽 다 8자면 뒤쪽
    (" ACMEMODEL1-01234567 ", "01234567"),    # 앞뒤 공백
    ("01234567", "01234567"),                 # 코드만
])
def test_item_code_of_joined_parts(written, code):
    assert item_code(written) == code


@pytest.mark.parametrize("written", [
    "VTS-CDU-300",              # 「-」 로 셋 이상
    "ACME-KIT",                  # 어느 쪽도 8자가 아님
    "ACME001-1",
    "ACME 1-01234567",          # 띄어쓰기가 있음
    "01234567 - 0123A45B",
    "ACMEMODEL1-",              # 한쪽이 비었음
])
def test_other_parts_stay_as_written(written):
    assert item_code(written) == part_key(written)


def one_line(part):
    return ex_good(currency="KRW", lines=[Line(1, part, "Sample card", D("6"), D("310000"), D("1860000"))],
                   total=D("1860000"))


def test_plain_code_finds_joined_row():
    r = compute(one_line("01234567"), {part_key("ACMEMODEL1-01234567"): D("3")})
    d = r.deducted[0]
    assert d.in_table and d.rate == D("3") and d.amount == D("1804200")
    assert r.zero_parts == [] and r.conflicts == []


def test_joined_part_finds_plain_row():
    r = compute(one_line("ACMEMODEL1-01234567"), {part_key("01234567"): D("2")})
    assert r.deducted[0].in_table and r.deducted[0].rate == D("2")
    assert r.zero_parts == []


def test_typo_double_hyphen_finds_plain_row():
    r = compute(one_line("01234567"), {part_key("01234567--SAMPLE"): D("3")})
    assert r.deducted[0].rate == D("3") and r.zero_parts == []


def test_same_rate_in_several_rows_is_fine():
    table = {part_key("01234567"): D("3"), part_key("ACMEMODEL1-01234567"): D("3")}
    r = compute(one_line("01234567"), table)
    assert r.deducted[0].rate == D("3") and r.conflicts == [] and r.zero_parts == []


def test_different_rates_for_the_same_item_are_a_conflict():
    table = {part_key("01234567"): D("3"), part_key("ACMEMODEL1-01234567"): D("0")}
    r = compute(one_line("01234567"), table)
    assert not r.deducted[0].in_table
    assert r.zero_parts == []                          # 「없는 품목」이 아니다
    assert len(r.conflicts) == 1
    text = r.conflicts[0]
    assert "01234567" in text and "acmemodel1-01234567" in text and "3%" in text and "0%" in text


def test_other_parts_still_need_exact_match():
    r = compute(one_line("01234567"), {part_key("ACMEMODEL1-01234568"): D("3")})
    assert r.zero_parts == ["01234567"]


def test_category_comes_from_the_same_item_row():
    result = compute(one_line("01234567"), {part_key("ACMEMODEL1-01234567"): D("3")})
    rows = tc_rows(result, NOW, "ACME", {part_key("ACMEMODEL1-01234567"): "LARGE UPS"}, D("0.0006921"))
    assert rows[1][4] == "LARGE UPS"


def test_category_prefers_the_exact_row_then_any_filled_one():
    table = {part_key("01234567"): D("3"), part_key("ACMEMODEL1-01234567"): D("3")}
    result = compute(one_line("01234567"), table)
    both = {part_key("01234567"): "LARGE UPS", part_key("ACMEMODEL1-01234567"): "OTHER"}
    assert tc_rows(result, NOW, "ACME", both, D("0.0006921"))[1][4] == "LARGE UPS"
    only_joined = {part_key("ACMEMODEL1-01234567"): "OTHER"}
    assert tc_rows(result, NOW, "ACME", only_joined, D("0.0006921"))[1][4] == "OTHER"


# --- 처리 한 건 ---

@pytest.fixture
def work(tmp_path):
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    return repo, data


def add_rows(data, *rows):
    path = data / MARKUP_FILE
    wb = openpyxl.load_workbook(path)
    for row in rows:
        wb.active.append(list(row))
    wb.save(path)


def lines_with_first(part):
    return [dict(FOUR_LINES[0], 파트넘버=part)] + FOUR_LINES[1:]


def test_process_succeeds_when_table_has_model_code(work):
    repo, data = work
    add_rows(data, ("ACMEMODEL1-01234567", 3))
    _, js = put_po(data, 품목=lines_with_first("01234567"))
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons


def test_process_stops_when_same_item_has_two_rates(work):
    repo, data = work
    add_rows(data, ("01234567", 3), ("ACMEMODEL1-01234567", 0))
    _, js = put_po(data, 품목=lines_with_first("01234567"))
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요"
    text = " ".join(outcome.reasons)
    assert "다른 율" in text and "acmemodel1-01234567" in text
    assert "마크업표에 없는 품목" not in text
    assert list((data / "T&C출력").iterdir()) == []


# --- 마크업표에 넣기(markup-add) ---

def test_markup_add_treats_same_item_as_existing(work, tmp_path):
    _, data = work
    add_rows(data, ("ACMEMODEL1-01234567", 3))
    path = data / MARKUP_FILE
    before = path.read_bytes()
    same = add_parts(path, [("01234567", D("3"), None)], "메모", NOW, tmp_path / "백업")
    assert same.added == [] and same.same == ["01234567"]
    other = add_parts(path, [("01234567", D("5"), None)], "메모", NOW, tmp_path / "백업")
    assert other.added == []
    assert len(other.different) == 1
    assert "acmemodel1-01234567" in other.different[0] and "3%" in other.different[0] and "5%" in other.different[0]
    assert path.read_bytes() == before


def test_markup_add_rejects_the_same_item_twice_in_one_go(work, tmp_path):
    _, data = work
    from workroom.markup import MarkupError
    with pytest.raises(MarkupError, match="두 번"):
        add_parts(data / MARKUP_FILE, [("01234567", D("3"), None), ("ACMEMODEL1-01234567", D("3"), None)],
                  "메모", NOW, tmp_path / "백업")
