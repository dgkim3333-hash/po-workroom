"""퍼징(속성 시험): 검산 · 마크업 차감 · 부가세. 모든 값이 분수(Fraction)로 계산한 정답과 똑같아야 한다."""
import random
from decimal import Decimal, Inexact
from fractions import Fraction

import pytest
from hypothesis import HealthCheck, given, settings
from hypothesis import strategies as st

from workroom.compute import check, compute, digit_problems, settle_vat
from workroom.extraction import Extraction, Line
from workroom.markup import deduct, part_key
from workroom.numbers import parse_amount, show_money

FUZZ = settings(max_examples=500, deadline=None, derandomize=True, suppress_health_check=[HealthCheck.too_slow])

_qty = st.integers(min_value=1, max_value=10 ** 5).map(Decimal)
_price = st.builds(lambda d, s: Decimal(d).scaleb(-s), st.integers(min_value=0, max_value=10 ** 10),
                   st.integers(min_value=0, max_value=4))
# 마크업표의 율: 0~10, 소수 자리 0~3 (0.5 · 2.75 · 3 …)
_rate = st.builds(lambda n, s: Decimal(n).scaleb(-s), st.integers(min_value=0, max_value=10000),
                  st.integers(min_value=0, max_value=3)).filter(lambda r: 0 <= r <= 10)


def _ex(items, others=()):
    lines = [Line(i, part, "x", q, p, q * p) for i, (part, q, p) in enumerate(items, 1)]
    total = sum((l.amount for l in lines), Decimal(0)) + sum((a for _, a in others), Decimal(0))
    return Extraction("a.pdf", "0" * 64, "PO-1", "2026-11-03", None, "ACME", "USD", lines, total, list(others))


@st.composite
def _po(draw):
    n = draw(st.integers(min_value=1, max_value=8))
    parts = [f"ACME-{i}" for i in range(n)]
    items = [(part, draw(_qty), draw(_price)) for part in parts]
    table = {part_key(p): draw(_rate) for p in parts}
    return items, table


@FUZZ
@given(_po())
def test_compute_matches_fraction_oracle(po):
    items, table = po
    ex = _ex(items)
    assert check(ex) == []
    result = compute(ex, table)
    assert result.zero_parts == [] and result.conflicts == []
    total_deducted = Fraction(0)
    for d in result.deducted:
        rate = Fraction(table[part_key(d.line.part)])
        assert Fraction(d.price) == Fraction(d.line.price) * (100 - rate) / 100
        assert Fraction(d.amount) == Fraction(d.line.amount) * (100 - rate) / 100
        assert isinstance(d.price, Decimal) and isinstance(d.amount, Decimal)
        total_deducted += Fraction(d.amount)
    assert Fraction(result.fee) == Fraction(ex.total) - total_deducted
    # 합계 = 줄 합 그대로
    assert ex.total == sum((l.amount for l in ex.lines), Decimal(0))
    # 보여 주는 글도 값이 그대로
    assert parse_amount(show_money(result.fee)) == result.fee


@FUZZ
@given(_po(), st.randoms(use_true_random=False))
def test_compute_independent_of_line_order(po, rnd):
    items, table = po
    a = compute(_ex(items), table)
    shuffled = list(items)
    rnd.shuffle(shuffled)
    b = compute(_ex(shuffled), table)
    assert a.fee == b.fee
    by_part = {d.line.part: (d.price, d.amount, d.rate) for d in a.deducted}
    assert by_part == {d.line.part: (d.price, d.amount, d.rate) for d in b.deducted}
    assert sorted(a.zero_parts) == sorted(b.zero_parts)


@FUZZ
@given(_po(), st.lists(st.integers(min_value=0, max_value=7), max_size=3))
def test_missing_parts_reported_never_silently_zero(po, drop):
    items, table = po
    table = dict(table)
    for i in drop:
        if i < len(items):
            table.pop(part_key(items[i][0]), None)
    result = compute(_ex(items), table)
    missing = {items[i][0] for i in drop if i < len(items)}
    assert set(result.zero_parts) == missing
    for d in result.deducted:
        assert d.in_table == (d.line.part not in missing)


@FUZZ
@given(_price, _rate)
def test_deduct_exact(value, rate):
    assert Fraction(deduct(value, rate)) == Fraction(value) * (100 - Fraction(rate)) / 100


@FUZZ
@given(_po(), st.sampled_from([Decimal(10), Decimal(0), Decimal("5")]), st.sampled_from(["부가세", "VAT", "V.A.T"]))
def test_vat_settles_only_when_exact(po, vat_rate, name):
    items, _ = po
    base = _ex(items)
    supply = base.total
    vat = supply * vat_rate / 100
    ex = _ex(items, [(name, vat)])
    res = settle_vat(ex, vat_rate)
    assert res.problem is None
    assert res.ex.total == supply and res.ex.others == []
    assert check(res.ex) == []
    # 부가세가 1 넘게 틀리면 공급가액으로 바꾸지 않는다
    wrong = _ex(items, [(name, vat + 2)])
    res2 = settle_vat(wrong, vat_rate)
    assert res2.problem is not None and res2.ex.total == wrong.total and res2.ex.others


@settings(max_examples=200, deadline=None, derandomize=True)
@given(st.integers(min_value=16, max_value=40), st.integers(min_value=1, max_value=8))
def test_too_many_digits_is_refused_loudly(ndigits, nlines):
    """엑셀(유효 15자리)에 못 담는 값은 digit_problems 로 확인필요. 조용히 줄이지 않는다."""
    big = Decimal("9" * ndigits)
    items = [(f"ACME-{i}", Decimal(1), big) for i in range(nlines)]
    ex = _ex(items)
    result = compute(ex, {part_key(p): Decimal(3) for p, _, _ in items})
    assert digit_problems(result)


@pytest.mark.xfail(strict=True, raises=Inexact,
                   reason="BUG: 유효 60자리를 넘는 곱(수량 × 단가)은 check() 가 decimal.Inexact 로 터진다. "
                          "process.process_one 이 잡지 않아 확인필요 대신 오류 화면(추정: 실제 PO 에선 거의 없음)")
@settings(max_examples=50, deadline=None, derandomize=True)
@given(st.integers(min_value=31, max_value=40))
def test_huge_amount_check_returns_reason_instead_of_raising(ndigits):
    big = Decimal("7" * ndigits)
    ex = _ex([("ACME-1", big, big)])
    reasons = check(ex)       # 지금은 Inexact 예외
    assert isinstance(reasons, list)
