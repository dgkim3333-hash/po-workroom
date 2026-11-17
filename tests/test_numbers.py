from decimal import Decimal

import pytest

from workroom.numbers import AmountError, display_format, exact, parse_amount, significant_digits


@pytest.mark.parametrize("text,expected", [
    ("1,234.50", "1234.50"), ("$1,234.50", "1234.50"),
    ("USD 1,234.50", "1234.50"), ("US$ 9,875.00", "9875.00"),
    (" 18 ", "18"), ("0.3745", "0.3745"), ("€ 12.5", "12.5"),
    ("1234567.25", "1234567.25"), ("₩1,000", "1000"),
])
def test_parse_amount_accepts_plain_forms(text, expected):
    value = parse_amount(text)
    assert value == Decimal(expected)
    assert str(value) == expected


@pytest.mark.parametrize("text", [
    "1.234,50", "1 234.50", "(12.00)", "-5", "12.3.4", "", "abc", "1,23.4", "12e3", "1,2345", ".5", "5.",
])
def test_parse_amount_rejects_ambiguous(text):
    with pytest.raises(AmountError):
        parse_amount(text)


def test_parse_amount_rejects_non_text():
    with pytest.raises(AmountError):
        parse_amount(12.5)


def test_parse_amount_keeps_trailing_zeros():
    assert str(parse_amount("9,875.00")) == "9875.00"


def test_significant_digits():
    assert significant_digits(Decimal("9578.7500")) == 6
    assert significant_digits(Decimal("123456789012.3456")) == 16
    assert significant_digits(Decimal("0.0030")) == 1


def test_display_format_shows_every_place():
    assert display_format(Decimal("1234.5"), money=True) == "#,##0.00"
    assert display_format(Decimal("1234"), money=True) == "#,##0.00"
    assert display_format(Decimal("22632.525"), money=True) == "#,##0.000"
    assert display_format(Decimal("0.3745"), money=True) == "#,##0.0000"
    assert display_format(Decimal("18"), money=False) is None
    assert display_format(Decimal("2.5"), money=False) == "0.0"
    assert display_format(Decimal("9578.7500"), money=True) == "#,##0.00"


def test_exact_raises_when_inexact():
    with pytest.raises(Exception):
        exact(lambda: Decimal(1) / Decimal(3))


def test_exact_keeps_value():
    assert exact(lambda: Decimal("9875.00") * 97 / 100) == Decimal("9578.75")


def test_parse_amount_european_style():
    assert str(parse_amount("1.234,50", style="eu")) == "1234.50"
    assert str(parse_amount("€ 3.000", style="eu")) == "3000"
    assert str(parse_amount("0,3745", style="eu")) == "0.3745"


def test_parse_amount_european_rejects_us_form():
    with pytest.raises(AmountError):
        parse_amount("1,234.50", style="eu")
