"""2026-11-25 대표 결정(설계서에 없던 7가지 중 고치기로 한 2가지)을 지키는 시험.

- 질문 4-나: 숫자가 하나도 없는 8글자 낱말(SERVICES · CABINETS)은 품목코드로 보지 않는다.
  그래서 「INSTALL-SERVICES」와 「REPAIR-SERVICES」가 같은 품목으로 묶여 다른 품목의 마크업이 쓰이는 일이 없다.
- 질문 6: 마이너스(할인 등) 금액은 지금처럼 받지 않되, 「읽을 수 없음」이 아니라 마이너스 금액이라 멈췄다고 알린다.
가짜 자료(ACME)만 쓴다.
"""
import pytest

from tests.helpers import D, ex_good
from workroom.compute import compute
from workroom.extraction import Line
from workroom.markup import item_code, part_key
from workroom.numbers import EU, US, AmountError, parse_amount


@pytest.mark.parametrize("written", ["INSTALL-SERVICES", "UPS-CABINETS", "ACME-ABCDEFGH"])
def test_eight_letters_without_digit_is_not_an_item_code(written):
    assert item_code(written) == part_key(written)


def test_code_then_eight_letter_word_keeps_the_code():
    assert item_code("01234567--SERVICES") == "01234567"


def test_other_item_with_same_word_does_not_take_its_markup():
    ex = ex_good(currency="KRW", lines=[Line(1, "REPAIR-SERVICES", "x", D("1"), D("100000"), D("100000"))],
                 total=D("100000"))
    r = compute(ex, {part_key("INSTALL-SERVICES"): D("5")})
    assert r.zero_parts == ["REPAIR-SERVICES"]          # 마크업표에 없는 품목으로 멈춘다(5% 를 쓰지 않음)
    assert not r.deducted[0].in_table


@pytest.mark.parametrize("text, style", [("-1,000", US), ("(1,000)", US), ("−1,000", US), ("1,000-", US),
                                         ("-$1,000.00", US), ("- 1.000,50", EU), ("(€1.000,50)", EU)])
def test_minus_amount_says_it_is_a_minus_amount(text, style):
    with pytest.raises(AmountError) as e:
        parse_amount(text, style)
    msg = str(e.value)
    assert "마이너스" in msg and "할인" in msg and "대표" in msg
    assert "정확히 읽을 수 없습니다" not in msg


@pytest.mark.parametrize("text", ["-", "(abc)", "1-2", "--1,000", "(1,000"])
def test_other_odd_text_still_says_cannot_read(text):
    with pytest.raises(AmountError, match="정확히 읽을 수 없습니다"):
        parse_amount(text, US)
