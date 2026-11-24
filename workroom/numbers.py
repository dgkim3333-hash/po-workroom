"""금액 글자 읽기와 정확한 계산.

어떤 값도 둥글리지 않는다. 금액은 원본에 적힌 글자를 Decimal 로 그대로 바꾸고,
계산은 정밀도 60 에서 하되 정확하지 않으면(나누어떨어지지 않는 등) 예외로 멈춘다.
"""
import re
from decimal import Decimal, Inexact, localcontext
from typing import Callable

EXCEL_DIGITS = 15  # 엑셀 숫자 칸이 정확히 담는 유효 자리 수
DATE_FORMAT = "yyyy-mm-dd"
DATETIME_FORMAT = "yyyy-mm-dd hh:mm:ss"
MONEY_FORMAT = "#,##0.00"

# 떼어 내도 되는 통화 표시(앞이나 뒤). 긴 것부터 본다
_CURRENCY = ("US$", "USD", "EUR", "KRW", "$", "€", "₩")
US, EU = "us", "eu"  # us = 1,234.56 (콤마 천 단위 · 점 소수), eu = 1.234,56 (점 천 단위 · 콤마 소수)
# 천 단위 묶음이 있으면 첫 묶음은 1~999(0 으로 시작하지 않음). 0,500 · 00.123 같은 모양은 천 단위가 아니라
# 다른 표기의 소수(0.5)일 수 있어 받지 않는다(검증2 D1: 0,500 을 500 으로 읽으면 금액이 1000배가 된다)
_PLAIN = {
    US: re.compile(r"^([1-9]\d{0,2}(,\d{3})+|\d+)(\.\d+)?$"),
    EU: re.compile(r"^([1-9]\d{0,2}(\.\d{3})+|\d+)(,\d+)?$"),
}
_ZERO_GROUP = {US: re.compile(r"^0+(,\d{3})+(\.\d+)?$"), EU: re.compile(r"^0+(\.\d{3})+(,\d+)?$")}


class AmountError(ValueError):
    """금액 글자를 정확히 읽을 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


def strip_currency(text: str) -> str:
    """앞뒤 공백과 통화 표시($, USD, € …)를 뗀 숫자 글자."""
    body = text.strip()
    changed = True
    while changed:
        changed = False
        for mark in _CURRENCY:
            if body.upper().startswith(mark):
                body, changed = body[len(mark):].strip(), True
            elif body.upper().endswith(mark):
                body, changed = body[: -len(mark)].strip(), True
    return body


_MINUS = ("-", "−", "–")   # 하이픈 · 수학 빼기 · 짧은 줄표


def _is_minus(body: str, style: str) -> bool:
    """-1,000 · (1,000) · 1,000- 처럼 마이너스 표시 하나만 뗀 나머지가 보통 금액인가(11-25 대표 결정: 안내만 바꿈, 받지는 않음)."""
    if body.startswith("(") and body.endswith(")"):
        rest = body[1:-1]
    elif body[:1] in _MINUS:
        rest = body[1:]
    elif body[-1:] in _MINUS:
        rest = body[:-1]
    else:
        return False
    return bool(_PLAIN[style].match(strip_currency(rest)))


def parse_amount(text, style: str = US) -> Decimal:
    """'$1,234.50' → Decimal('1234.50'). 천 단위 표시 · 통화 표시만 떼고 자리 수는 그대로 둔다.

    style 은 PO 의 숫자 표기(US = 1,234.56, EU = 1.234,56). 그 표기에 맞지 않는 모양과
    음수 · 괄호 · 지수 · 공백 천 단위처럼 뜻이 애매한 모양은 받지 않는다.
    """
    if not isinstance(text, str):
        raise AmountError(f"금액 '{text}' 가 글자가 아닙니다(원본에 적힌 글자 그대로 적어야 합니다)")
    body = strip_currency(text)
    if _ZERO_GROUP[style].match(body):
        mark = "," if style == US else "."
        raise AmountError(f"금액 '{text}' 는 0 뒤에 '{mark}' 가 있어 천 단위 표시인지 소수점인지 알 수 없습니다. "
                          "원본 PO 의 숫자 표기를 확인하세요(짐작해서 읽지 않습니다)")
    if not _PLAIN[style].match(body):
        if _is_minus(body, style):
            raise AmountError(f"금액 '{text}' 는 마이너스(할인 등) 금액입니다. 프로그램은 마이너스 금액을 계산하지 않아 만들지 않았습니다. "
                              "처리 방법은 대표에게 물어 주세요(손으로 처리할 PO 면 「이 PO 따로 둬 줘」로 따로 둘 수 있습니다)")
        raise AmountError(f"금액 '{text}' 를 정확히 읽을 수 없습니다")
    if style == EU:
        body = body.replace(".", "").replace(",", ".")
    return Decimal(body.replace(",", ""))


def exact(compute: Callable[[], Decimal]) -> Decimal:
    """정확한 Decimal 계산. 자리가 모자라 조용히 반올림될 일이 생기면 예외로 멈춘다."""
    with localcontext() as ctx:
        ctx.prec = 60
        ctx.traps[Inexact] = True
        return compute()


def significant_digits(value: Decimal) -> int:
    """유효 자리 수(앞뒤의 0 은 세지 않는다)."""
    return len("".join(map(str, value.as_tuple().digits)).strip("0"))


def decimal_places(value: Decimal) -> int:
    """뒤의 0 을 뺀 소수 자리 수. 9578.7500 → 2, 1234 → 0."""
    text = format(value, "f")
    if "." not in text:
        return 0
    return len(text.split(".", 1)[1].rstrip("0"))


def display_format(value: Decimal, money: bool) -> str | None:
    """숫자 칸의 표시 서식. 값보다 적은 자리를 보이는 일이 없다. None = 일반 서식.

    돈: 소수 2자리까지는 #,##0.00, 더 많으면 그 자리까지. 돈이 아닌 정수(수량 · 율)는 일반 서식.
    """
    places = decimal_places(value)
    if money:
        return MONEY_FORMAT if places <= 2 else "#,##0." + "0" * places
    return None if places == 0 else "0." + "0" * places


def show_money(value: Decimal) -> str:
    """사람에게 보일 금액 글: 천 단위 콤마, 소수 자리는 있는 그대로(반올림 없음)."""
    sign = "-" if value < 0 else ""
    whole, _, frac = format(abs(value), "f").partition(".")
    return sign + f"{int(whole):,}" + (f".{frac}" if frac else "")
