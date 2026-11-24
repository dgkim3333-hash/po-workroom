"""검산과 마크업 계산. 모든 계산은 정확한 Decimal(반올림 없음)."""
import re
from dataclasses import dataclass, field, replace
from decimal import Decimal

from workroom.extraction import Extraction, Line
from workroom.markup import deduct, same_item_keys, show_rate
from workroom.numbers import EXCEL_DIGITS, exact, show_money, significant_digits


@dataclass
class DeductLine:
    line: Line
    rate: Decimal
    in_table: bool
    price: Decimal
    amount: Decimal
    keys: tuple[str, ...] = ()   # 마크업표에서 같은 품목으로 찾은 줄의 열쇠(글자가 똑같은 줄이 맨 앞)


@dataclass
class Result:
    ex: Extraction
    deducted: list[DeductLine]
    fee: Decimal
    zero_parts: list[str] = field(default_factory=list)
    conflicts: list[str] = field(default_factory=list)   # 같은 품목이 마크업표에 다른 율로 여러 줄(사람에게 보일 글)


TOO_MANY_DIGITS = "숫자 자리가 너무 많아(유효 60자리 넘음) 정확히 계산할 수 없습니다. PO 를 다시 읽거나 원본을 확인하세요"
VAT_NAME = re.compile(r"부가\s*(가치)?\s*세|^\s*v\s*\.?\s*a\s*\.?\s*t(?![a-z])", re.IGNORECASE)


@dataclass
class VatResult:
    ex: Extraction
    note: str | None = None      # 부가세를 떼고 공급가액으로 만들었다는 알림
    problem: str | None = None   # 부가세가 있는데 맞지 않을 때의 확인필요 사유


def _vat_matches(supply: Decimal, vat: Decimal, rate: Decimal) -> bool:
    """부가세 = 공급가액 × 율. 원 미만을 자르거나 올린 정수 부가세(차이 1 미만)도 맞는 것으로 본다."""
    expected = exact(lambda: supply * rate / 100)
    if vat == expected:
        return True
    return vat == vat.to_integral_value() and abs(exact(lambda: vat - expected)) < 1


def settle_vat(ex: Extraction, rate: Decimal) -> VatResult:
    """품목이 아닌 금액이 부가세 하나뿐이고 맞으면 부가세를 떼고 공급가액(품목 합)을 합계로 한 Extraction 을 돌려준다(설계 24.1).

    맞는 조건: ① 품목 합 + 부가세 = PO 합계(또는 PO 합계 = 품목 합) ② 부가세 = 품목 합 × rate%.
    부가세가 없거나 다른 금액이 함께 있으면 손대지 않는다. 부가세가 있는데 맞지 않으면 problem 에 사유를 적는다.
    """
    vats = [(name, amount) for name, amount in ex.others if VAT_NAME.search(name)]
    if not vats or len(vats) != len(ex.others) or len(vats) != 1:
        return VatResult(ex)
    name, vat = vats[0]
    supply = exact(lambda: sum((line.amount for line in ex.lines), Decimal(0)))
    adds_up = ex.total in (supply, exact(lambda: supply + vat))
    if not adds_up:
        return VatResult(ex, problem=f"품목 합 {show_money(supply)} 에 {name} {show_money(vat)} 를 더해도 PO 합계 "
                                     f"{show_money(ex.total)} 와 맞지 않습니다. PO 를 다시 읽거나 원본을 확인하세요")
    if not _vat_matches(supply, vat, rate):
        expected = exact(lambda: supply * rate / 100)
        return VatResult(ex, problem=f"{name} {show_money(vat)} 가 공급가액 {show_money(supply)} 의 {show_money(rate)}%"
                                     f"({show_money(expected)})와 맞지 않습니다. PO 를 다시 읽거나 원본을 확인하세요")
    note = (f"PO 의 {name} {show_money(vat)} 는 빼고 공급가액 {show_money(supply)} 으로 T&C 묶음 · 키인 파일을 만들었습니다"
            f"(T&C 는 부가세 없는 금액)")
    return VatResult(replace(ex, total=supply, others=[]), note=note)


def check(ex: Extraction) -> list[str]:
    """검산 사유 목록. 빈 목록이면 통과. 사유에는 이 PO 를 만들지 않는 까닭을 쉬운 말로 적는다."""
    reasons = []
    for line in ex.lines:
        try:
            product = exact(lambda: line.qty * line.price)
        except ArithmeticError:   # 유효 60자리를 넘어 정확히 계산할 수 없다(검증2 D6). 반올림하지 않고 멈춘다
            reasons.append(f"{line.no}번째 품목({line.part}): {TOO_MANY_DIGITS}")
            continue
        if product != line.amount:
            reasons.append(f"{line.no}번째 품목({line.part}): 수량 × 단가가 금액과 다릅니다. PO 를 다시 읽거나 원본을 확인하세요")
    try:
        item_sum = exact(lambda: sum((line.amount for line in ex.lines), Decimal(0)))
    except ArithmeticError:
        return reasons + [f"품목 금액 합: {TOO_MANY_DIGITS}"]
    with_others = None
    if ex.others:                     # 품목 합 + 운임 같은 다른 금액 = PO 합계면 합계는 맞다(그 금액 사유만 아래에)
        try:
            with_others = exact(lambda: item_sum + sum((amount for _, amount in ex.others), Decimal(0)))
        except ArithmeticError:
            with_others = None
    if item_sum != ex.total and with_others != ex.total:
        reasons.append("품목 금액 합과 PO 합계가 다릅니다. 빠진 품목이 있거나 PO 에 다른 금액이 있을 수 있습니다")
    if ex.others:
        names = ", ".join(name for name, _ in ex.others)
        reasons.append(f"PO 에 품목이 아닌 금액({names})이 있어 만들지 않습니다. 운임이면: 마크업표.xlsx 에 운송 코드(코드에 TRN 이 든 "
                       "품목)가 있어야 운임을 그 코드의 품목 한 줄로 넣을 수 있습니다. 운송 코드를 넣은 뒤 「PO 정리해 줘」로 다시 하세요"
                       "(어느 코드인지 모르면 대표에게 물어 주세요). 그 밖의 금액이거나 이 PO 를 손으로 처리하기로 했으면 "
                       "po-hold 로 따로 두면 다시 읽지 않습니다")
    return reasons


def compute(ex: Extraction, table: dict[str, Decimal]) -> Result:
    """차감 단가 · 금액과 installation fee. 마크업표에 없는 파트는 zero_parts 에, 같은 품목이 다른 율로 여러 줄이면
    conflicts 에 적는다(둘 다 그 PO 는 확인필요가 된다). 「모델-코드」와 코드만 쓴 것은 같은 품목으로 찾는다."""
    deducted, zero_parts, conflicts = [], [], []
    for line in ex.lines:
        keys = tuple(same_item_keys(table, line.part))
        rates = {table[k] for k in keys}
        in_table = len(rates) == 1
        rate = rates.pop() if in_table else Decimal(0)
        if not keys and line.part not in zero_parts:
            zero_parts.append(line.part)
        if keys and not in_table:
            text = f"{line.part}(" + ", ".join(f"{k} {show_rate(table[k])}%" for k in keys) + ")"
            if text not in conflicts:
                conflicts.append(text)
        deducted.append(DeductLine(line, rate, in_table, deduct(line.price, rate), deduct(line.amount, rate), keys))
    fee = exact(lambda: ex.total - sum((d.amount for d in deducted), Decimal(0)))
    return Result(ex, deducted, fee, zero_parts, conflicts)


def digit_problems(result: Result) -> list[str]:
    """엑셀에 정확히 담을 수 없는 칸(유효 15자리 초과)의 사유. 값은 적지 않는다."""
    problems = []

    def look(value: Decimal, where: str):
        digits = significant_digits(value)
        if digits > EXCEL_DIGITS:
            problems.append(f"{where} {digits}자리")

    for d in result.deducted:
        where = f"{d.line.no}번째 품목"
        look(d.line.qty, f"{where} 수량")
        look(d.line.price, f"{where} 단가")
        look(d.line.amount, f"{where} 금액")
        look(d.price, f"{where} 차감 단가")
        look(d.amount, f"{where} 차감 금액")
    look(result.fee, "installation fee")
    look(result.ex.total, "PO 합계")
    if problems:
        return [f"유효 {EXCEL_DIGITS}자리를 넘어 엑셀에 정확히 담을 수 없는 값이 있습니다: " + ", ".join(problems)]
    return []
