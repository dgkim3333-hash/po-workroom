from decimal import Decimal

from tests.helpers import D, ex_four_lines, ex_good, table_four
from workroom.compute import check, compute, digit_problems
from workroom.extraction import Line


def test_check_passes_good_po():
    assert check(ex_good()) == []
    assert check(ex_four_lines()) == []


def test_check_line_mismatch():
    ex = ex_good(lines=[Line(1, "VTS-CDU-300", "x", D("18"), D("9875.00"), D("177750.01"))], total=D("177750.01"))
    reasons = check(ex)
    assert len(reasons) == 1 and "1번째 품목" in reasons[0]


def test_check_total_mismatch():
    reasons = check(ex_good(total=D("177750.10")))
    assert len(reasons) == 1 and "PO 합계" in reasons[0]


def test_check_other_amounts():
    reasons = check(ex_good(others=[("Freight", D("120"))]))
    assert any("Freight" in r for r in reasons)


def test_compute_known_values():
    r = compute(ex_four_lines(), table_four())
    assert [d.amount for d in r.deducted] == [D("94090"), D("7252"), D("6052.8"), D("950")]
    assert [d.price for d in r.deducted] == [D("9409"), D("1813"), D("1008.8"), D("950")]
    assert r.fee == D("3245.2")
    assert sum(d.amount for d in r.deducted) + r.fee == r.ex.total
    assert r.zero_parts == []


def test_compute_missing_part_is_zero_and_listed():
    r = compute(ex_good(), {})
    assert r.deducted[0].rate == 0
    assert not r.deducted[0].in_table
    assert r.deducted[0].amount == D("177750.00")
    assert r.fee == 0
    assert r.zero_parts == ["VTS-CDU-300"]


def test_compute_rate_zero_in_table_not_listed():
    r = compute(ex_four_lines(), table_four())
    assert r.deducted[3].in_table and r.deducted[3].rate == 0
    assert "VTS-SENS-LEAK" not in r.zero_parts


def test_compute_keeps_every_place():
    ex = ex_good(lines=[Line(1, "VTS-CDU-300", "x", D("3"), D("0.3745"), D("1.1235"))], total=D("1.1235"))
    r = compute(ex, table_four())
    assert str(r.deducted[0].price) == "0.363265"
    assert r.deducted[0].amount == Decimal("1.089795")
    assert r.fee == Decimal("0.033705")


def test_digit_problems_flags_over_fifteen():
    ex = ex_good(lines=[Line(1, "VTS-CDU-300", "x", D("1"), D("123456789012.345"), D("123456789012.345"))],
                 total=D("123456789012.345"))
    problems = digit_problems(compute(ex, table_four()))
    assert problems and "1번째 품목" in problems[0]
    assert "123456789012" not in " ".join(problems)


def test_digit_problems_none_for_normal():
    assert digit_problems(compute(ex_four_lines(), table_four())) == []


def test_freight_po_whose_items_plus_freight_make_the_total_gives_only_the_freight_reason():
    """품목 합 + 운임 = PO 합계면 「합계가 다릅니다」는 틀린 안내다 — 운임 사유 하나만(11-24 친구 흉내 시험)."""
    good = ex_good()
    reasons = check(ex_good(total=good.total + D("120"), others=[("운임", D("120"))]))
    assert len(reasons) == 1 and "운임" in reasons[0] and "PO 합계" not in reasons[0]
    reasons = check(ex_good(total=good.total + D("125"), others=[("운임", D("120"))]))
    assert any("PO 합계" in r for r in reasons)
