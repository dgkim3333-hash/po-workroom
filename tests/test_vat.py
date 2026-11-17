"""부가세가 따로 적힌 PO(설계 24.1). 가짜 ACME 자료만 쓴다."""
import json
from datetime import datetime
from decimal import Decimal

import openpyxl

from tests.helpers import D, ex_four_lines, ex_good
from tests.test_process import FOUR_LINES, put_po, work  # noqa: F401  (pytest fixture)
from workroom.compute import check, settle_vat
from workroom.extraction import Line
from workroom.process import process_one

NOW = datetime(2026, 11, 17, 9, 0, 0)
RATE = D("10")


def _four(**overrides):
    return ex_good(lines=ex_four_lines().lines, **overrides)


def test_vat_with_grand_total_is_settled_to_supply_amount():
    ex = _four(total=D("122749"), others=[("부가세액", D("11159"))])
    done = settle_vat(ex, RATE)
    assert done.problem is None
    assert done.ex.total == D("111590") and done.ex.others == []
    assert "11,159" in done.note and "111,590" in done.note
    assert check(done.ex) == []


def test_vat_with_supply_total_is_settled_too():
    ex = _four(total=D("111590"), others=[("VAT", D("11159"))])
    done = settle_vat(ex, RATE)
    assert done.problem is None and done.ex.total == D("111590") and done.ex.others == []


def test_vat_names_are_recognised():
    for name in ("부가세", "부가세액", "부가가치세", "VAT", "V.A.T", "v.a.t.", "Vat (10%)"):
        ex = _four(total=D("122749"), others=[(name, D("11159"))])
        assert settle_vat(ex, RATE).ex.others == [], name


def test_wrong_vat_amount_stays_blocked_with_clear_reason():
    ex = _four(total=D("122750"), others=[("부가세", D("11160"))])
    done = settle_vat(ex, RATE)
    assert done.ex is ex and done.note is None
    assert "10%" in done.problem and "11,159" in done.problem
    assert check(done.ex)   # 그대로 멈춘다


def test_vat_that_does_not_add_up_to_total_stays_blocked():
    ex = _four(total=D("130000"), others=[("부가세", D("11159"))])
    done = settle_vat(ex, RATE)
    assert done.ex is ex and done.problem is not None
    assert check(done.ex)


def test_vat_cut_or_rounded_to_whole_won_is_accepted():
    lines = [Line(1, "VTS-CDU-300", "Coolant unit", D("1"), D("1234567"), D("1234567"))]
    for vat in ("123456", "123457"):
        ex = ex_good(lines=lines, total=D("1234567") + D(vat), others=[("부가세", D(vat))], currency="KRW")
        assert settle_vat(ex, RATE).problem is None, vat
    ex = ex_good(lines=lines, total=D("1358022"), others=[("부가세", D("123455"))], currency="KRW")
    assert settle_vat(ex, RATE).problem is not None


def test_vat_together_with_other_amount_is_not_settled():
    ex = _four(total=D("122869"), others=[("부가세", D("11159")), ("Freight", D("120"))])
    done = settle_vat(ex, RATE)
    assert done.ex is ex and done.note is None
    assert any("Freight" in r for r in check(done.ex))


def test_no_vat_leaves_po_alone():
    ex = ex_four_lines()
    done = settle_vat(ex, RATE)
    assert done.ex is ex and done.note is None and done.problem is None


def test_process_vat_po_succeeds_on_supply_amount(work):  # noqa: F811
    repo, data = work
    _, js = put_po(data, **{"PO합계": "122,749", "기타금액": [{"이름": "부가세액", "금액": "11,159"}]})
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons
    assert any("부가세" in n and "111,590" in n for n in outcome.notes)
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx").active
    totals = [row for row in ws.iter_rows(values_only=True) if row[0] == "Total"]
    assert totals and Decimal(str([v for v in totals[0] if isinstance(v, (int, float))][0])) == D("111590")


def test_process_wrong_vat_goes_to_check_with_reason(work):  # noqa: F811
    repo, data = work
    _, js = put_po(data, **{"PO합계": "122,750", "기타금액": [{"이름": "부가세", "금액": "11,160"}]})
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요"
    assert any("10%" in r for r in outcome.reasons)
