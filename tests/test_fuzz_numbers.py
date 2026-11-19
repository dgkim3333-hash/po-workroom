"""퍼징(속성 시험): 금액 · 수량 글자 읽기와 쓰기. 반올림 · float · 값 바뀜이 없어야 한다.

numbers.parse_amount · show_money · strip_currency, extraction 의 숫자 검사, tc_history._number 를 무작위 입력으로 두드린다.
"""
import json
import re
import unicodedata
from decimal import Decimal

import pytest
from hypothesis import HealthCheck, example, given, settings
from hypothesis import strategies as st

from workroom.extraction import ExtractionError, load_extraction
from workroom.numbers import EU, US, AmountError, decimal_places, display_format, parse_amount, show_money, \
    significant_digits
from workroom.tc_history import _number

FUZZ = settings(max_examples=600, deadline=None, derandomize=True,
                suppress_health_check=[HealthCheck.too_slow, HealthCheck.function_scoped_fixture])


def _decimal(max_digits=25, max_scale=8, min_exp=None):
    """여러 자리 · 여러 지수 모양의 음 아닌 Decimal (1E+3 · 0.001 · 1.50 …)."""
    digits = st.integers(min_value=0, max_value=10 ** max_digits - 1)
    exp = st.integers(min_value=-max_scale if min_exp is None else min_exp, max_value=6)
    return st.builds(lambda d, e: Decimal(d).scaleb(e), digits, exp)


def _to_eu(us_text: str) -> str:
    return us_text.replace(",", "\0").replace(".", ",").replace("\0", ".")


def _digits_only(text: str) -> str:
    """숫자 글자만(전각 · 다른 문자의 숫자도 그 값의 0~9 로)."""
    return "".join(str(unicodedata.decimal(c)) for c in text if c.isdecimal())


# 1. show → parse 는 같은 값(US · EU 둘 다), 자리 수도 보이는 그대로 ------------------------------------------------

@FUZZ
@given(_decimal())
@example(Decimal("0.001"))
@example(Decimal("1E+3"))
@example(Decimal("1.50"))
@example(Decimal("0"))
@example(Decimal("0E-8"))
@example(Decimal("123456789012345678901234.5"))
def test_show_then_parse_is_identity(x):
    shown = show_money(x)
    back = parse_amount(shown, US)
    assert isinstance(back, Decimal)
    assert back == x                                   # 값은 그대로
    assert decimal_places(back) == decimal_places(x)   # 소수 자리도 그대로(반올림 없음)
    assert show_money(back) == shown                   # 다시 보여도 같은 글
    assert parse_amount(_to_eu(shown), EU) == x


@FUZZ
@given(_decimal(), st.sampled_from(["$", "US$", "USD ", "EUR ", "€", "₩", " KRW", " USD"]))
def test_currency_marks_do_not_change_value(x, mark):
    shown = show_money(x)
    text = mark + shown if not mark.startswith(" ") else shown + mark
    assert parse_amount(text, US) == x


@FUZZ
@given(_decimal(max_digits=12))
def test_negative_is_refused_not_misread(x):
    if x == 0:
        return
    with pytest.raises(AmountError):
        parse_amount(show_money(-x), US)
    with pytest.raises(AmountError):
        parse_amount(f"({show_money(x)})", US)


@FUZZ
@given(_decimal())
def test_display_format_never_hides_digits(x):
    fmt = display_format(x, money=True)
    shown_places = len(fmt.split(".", 1)[1]) if fmt and "." in fmt else 0
    assert shown_places >= decimal_places(x)
    fmt2 = display_format(x, money=False)
    shown2 = len(fmt2.split(".", 1)[1]) if fmt2 and "." in fmt2 else 0
    assert shown2 >= decimal_places(x)


@FUZZ
@given(_decimal(max_digits=30, max_scale=10))
def test_significant_digits_matches_definition(x):
    digits = "".join(map(str, x.as_tuple().digits)).strip("0")
    assert significant_digits(x) == len(digits)


# 2. 아무 글자나: AmountError 말고 다른 예외가 없고, 받은 것은 글자의 숫자를 바꾸지 않는다 ---------------------------

_AMOUNT_CHARS = st.text(alphabet="0123456789.,-+eE $€₩()' \t", max_size=18)


@FUZZ
@given(st.one_of(_AMOUNT_CHARS, st.text(max_size=12)), st.sampled_from([US, EU]))
@example("1 234.56", US)
@example("1,23.4", US)
@example("1e3", US)
@example("1.234,56", US)
@example("1,234.56", EU)
@example("１２３", US)
def test_parse_amount_refuses_or_keeps_digits(text, style):
    try:
        value = parse_amount(text, style)
    except AmountError:
        return
    assert isinstance(value, Decimal) and value.is_finite() and value >= 0
    body = text.strip().upper()
    for mark in ("US$", "USD", "EUR", "KRW"):
        body = body.replace(mark, "")
    for bad in ("-", "(", ")", "E", "+"):
        assert bad not in body, text
    point = "." if style == US else ","
    # 소수 자리 수 = 소수점 뒤 글자 수(자르거나 붙이지 않음)
    after = text.rsplit(point, 1)[1] if point in text else ""
    assert decimal_places(value) == len(_digits_only(after).rstrip("0")), text
    # 숫자 글자는 하나도 빠지거나 바뀌지 않음(앞의 0 은 값에 영향 없음)
    seen = _digits_only(format(value, "f"))
    want = _digits_only(text)
    assert seen.lstrip("0") == want.lstrip("0"), text


@FUZZ
@given(st.one_of(st.none(), st.integers(), st.floats(allow_nan=True), st.booleans(), st.binary(max_size=4)))
def test_parse_amount_non_text_refused(value):
    with pytest.raises(AmountError):
        parse_amount(value, US)


# 3. tc_history._number: float 는 정수일 때만, 글자는 애매하면 까닭 글 -------------------------------------------

@FUZZ
@given(st.one_of(
    st.none(), st.booleans(), st.integers(min_value=-10 ** 18, max_value=10 ** 18),
    st.floats(allow_nan=False, allow_infinity=False, min_value=-1e15, max_value=1e15),
    st.text(alphabet="0123456789.,- ", max_size=14),
    st.text(max_size=8)))
@example("1.234")
@example("0.500")
@example("-1.234")
@example("1.234.567")
@example("1,234.5")
@example(" 12 ")
def test_tc_history_number_never_guesses(value):
    got = _number(value)
    if got is None:
        assert value is None or (isinstance(value, str) and not value.strip())
        return
    if isinstance(got, str):
        return   # 까닭 글: 값을 짐작하지 않음
    assert isinstance(got, Decimal) and got.is_finite()
    if isinstance(value, bool):
        pytest.fail("bool 은 숫자로 받으면 안 됨")
    if isinstance(value, (int, float)):
        assert got == Decimal(value)   # float 는 정수일 때만 받으므로 값 그대로
        if isinstance(value, float):
            assert value.is_integer()
        return
    text = str(value).strip()
    assert got == Decimal(text.replace(",", ""))
    if "," not in text and re.fullmatch(r"-?[1-9]\d{0,2}\.\d{3}", text):
        pytest.fail(f"애매한 {text!r} 를 {got} 로 읽음")


# 4. 추출 JSON: 품목 숫자가 글자 그대로 Decimal 로, 애매하면 거절 ------------------------------------------------

_qty = st.integers(min_value=1, max_value=10 ** 6).map(Decimal)
_price = st.builds(lambda d, s: Decimal(d).scaleb(-s), st.integers(min_value=0, max_value=10 ** 12),
                   st.integers(min_value=0, max_value=4))


def _write(tmp_path, data):
    path = tmp_path / "ex.json"
    path.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    return path


def _base(lines, total, style_text):
    return {
        "원본파일": "ACME_PO_1.pdf", "원본지문": "0" * 64, "읽기상태": "읽음", "PO번호": "PO-1",
        "발주일_원문": "Nov 3, 2026", "고객명": "ACME", "통화": "USD", "숫자표기": style_text,
        "품목": lines, "PO합계": total, "기타금액": [],
    }


@FUZZ
@given(st.lists(st.tuples(_qty, _price), min_size=1, max_size=6), st.booleans(), st.booleans())
def test_extraction_reads_numbers_exactly(tmp_path, items, eu, currency):
    conv = _to_eu if eu else (lambda s: s)
    mark = "$" if currency else ""
    lines, amounts = [], []
    for i, (q, p) in enumerate(items, 1):
        a = q * p
        amounts.append(a)
        lines.append({"파트넘버": f"ACME-{i}", "품명": "x", "수량": conv(show_money(q)),
                      "단가": mark + conv(show_money(p)), "금액": conv(show_money(a))})
    total = sum(amounts, Decimal(0))
    path = _write(tmp_path, _base(lines, conv(show_money(total)), "1.234,56" if eu else "1,234.56"))
    texts = [l[k].lstrip("$") for l in lines for k in ("수량", "단가", "금액")] + [conv(show_money(total))]
    try:
        ex = load_extraction(path)
    except ExtractionError as e:
        # 거절은 「애매함」 때만 정당: 점(EU 면 콤마) 든 숫자가 모두 3자리 소수 모양이고 천 단위 기호가 하나도 없다
        assert "애매" in str(e), str(e)
        point, thousand = (",", ".") if eu else (".", ",")
        marked = [t for t in texts if point in t]
        assert marked and all(re.fullmatch(r"\d{1,3}(" + re.escape(point) + r"\d{3})+", t) for t in marked)
        assert not any(thousand in t for t in texts)
        return
    assert [l.qty for l in ex.lines] == [q for q, _ in items]
    assert [l.price for l in ex.lines] == [p for _, p in items]
    assert [l.amount for l in ex.lines] == amounts
    assert ex.total == total
    for line in ex.lines:
        assert isinstance(line.qty, Decimal) and isinstance(line.price, Decimal) and isinstance(line.amount, Decimal)
        assert decimal_places(line.price) == decimal_places(items[line.no - 1][1])


# 5. 첫 묶음이 0 인 천 단위 모양(0,500 · 00,123)은 소수 콤마일 수 있어 애매하다 -----------------------------------

_LEADING_ZERO_GROUP = st.builds(lambda z, rest: z + "".join("," + g for g in rest),
                                st.sampled_from(["0", "00", "000"]),
                                st.lists(st.from_regex(r"\A[0-9]{3}\Z"), min_size=1, max_size=2))


@pytest.mark.xfail(strict=True, reason="BUG: US 표기에서 '0,500' 을 500 으로 읽는다(EU 소수 콤마 0.5 일 수 있음). "
                                       "numbers.py:19 의 천 단위 정규식이 첫 묶음 0 을 허용")
@FUZZ
@given(_LEADING_ZERO_GROUP)
def test_leading_zero_thousands_group_refused_us(text):
    with pytest.raises(AmountError):
        parse_amount(text, US)


@pytest.mark.xfail(strict=True, reason="BUG: EU 표기에서 '0.500' 을 500 으로 읽는다(numbers.py:20)")
@FUZZ
@given(_LEADING_ZERO_GROUP.map(lambda t: t.replace(",", ".")))
def test_leading_zero_thousands_group_refused_eu(text):
    with pytest.raises(AmountError):
        parse_amount(text, EU)


@pytest.mark.xfail(strict=True, reason="BUG: tc_history._number 가 '0,500' 을 500 으로 읽는다(tc_history.py:34)")
@FUZZ
@given(_LEADING_ZERO_GROUP)
def test_tc_history_leading_zero_group_not_number(text):
    assert not isinstance(_number(text), Decimal)


@pytest.mark.xfail(strict=True, reason="BUG: 숫자표기를 1,234.56 으로 잘못 적은 EU PO(0,500 · 0,250 …)를 "
                                       "_check_ambiguous 가 막지 못해 모든 값이 1000배로 통과")
def test_extraction_misdeclared_style_with_leading_zero_comma(tmp_path):
    lines = [{"파트넘버": "ACME-1", "품명": "x", "수량": "1", "단가": "0,500", "금액": "0,500"}]
    path = _write(tmp_path, _base(lines, "0,500", "1,234.56"))
    with pytest.raises(ExtractionError):
        ex = load_extraction(path)
        assert ex.total == Decimal("500")   # 지금은 이렇게 통과(0.5 가 500)
