"""추출 JSON: Claude 가 PO PDF 를 읽어 쓰는 표. 이 모듈은 모양을 검사해 Extraction 으로 바꾼다.

숫자는 원본에 적힌 글자 그대로의 문자열이다. 계산 · 반올림은 Claude 가 하지 않고 여기서도 하지 않는다.
"""
import json
import re
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal
from pathlib import Path

from workroom.numbers import EU, US, AmountError, parse_amount, strip_currency

STATE_READ = "읽음"
STATE_UNREADABLE = "읽지 못함"
ADDRESS_KEYS = ("고객주소", "고객영문명", "고객영문주소1", "고객영문주소2", "주소출처")   # CI · DN 주소 칸에 쓰는 것
SITE_KEY = "현장"     # PO 파일 이름에서 뽑은 현장 이름 → T&C 묶음 PJT/USD 첫 줄
FREIGHT_KEY = "운임코드"   # PO 아래쪽 금액만 적힌 운임을 넣은 품목 코드(설계 24.2)
SHORT_KEY = "고객영문약칭"   # 고객표에 없는 고객의 T&C · 키인 · PO누적 고객 이름(영어, T&C 이력에서 써 온 이름 · 설계 24.14)
EXTRA_KEYS = ("납기", "납품처", "담당", SITE_KEY, FREIGHT_KEY, SHORT_KEY) + ADDRESS_KEYS
REQUIRED_TEXT = ("PO번호", "발주일_원문", "고객명", "통화")
STYLES = {"1,234.56": US, "1.234,56": EU}  # 숫자표기 칸에 적는 값
LINE_KEYS = ("파트넘버", "품명", "수량", "단가", "금액")
_FINGERPRINT = re.compile(r"^[0-9a-f]{64}$")

# 스킬 문서(references/extraction-rules.md)에 그대로 싣는 예시. 키가 곧 정본 모양이다.
SCHEMA_EXAMPLE = {
    "원본파일": "ACME_PO_1001.pdf",
    "원본지문": "0" * 64,
    "읽기상태": "읽음",
    "읽지못한이유": "",
    "PO번호": "PO-1001",
    "발주일_원문": "Nov 3, 2026",
    "발주일": "2026-11-03",
    "고객명": "ACME Cooling",
    "통화": "USD",
    "숫자표기": "1,234.56",
    "품목": [
        {"파트넘버": "VTS-CDU-300", "품명": "Coolant unit", "수량": "18", "단가": "9,875.00", "금액": "177,750.00"},
    ],
    "PO합계": "177,750.00",
    "기타금액": [],
    "납기": "",
    "납품처": "",
    "담당": "",
    "현장": "",
    "운임코드": "",
    "고객영문약칭": "",
    "고객주소": "",
    "고객영문명": "",
    "고객영문주소1": "",
    "고객영문주소2": "",
    "주소출처": "",
    "메모": "",
}


class ExtractionError(ValueError):
    """추출 JSON 을 쓸 수 없을 때. 메시지는 확인필요 사유로 쓴다."""


@dataclass
class Line:
    no: int
    part: str
    desc: str
    qty: Decimal
    price: Decimal
    amount: Decimal


@dataclass
class Extraction:
    source: str
    fingerprint: str
    po_no: str
    date_text: str
    date: date | None
    customer: str
    currency: str
    lines: list[Line]
    total: Decimal
    others: list[tuple[str, Decimal]] = field(default_factory=list)
    extra: dict[str, str] = field(default_factory=dict)
    memo: str = ""


@dataclass
class Unreadable:
    source: str
    fingerprint: str
    reason: str


def _text(data: dict, key: str, required: bool = True) -> str:
    value = data.get(key, "")
    if value is None:
        value = ""
    if not isinstance(value, str):
        raise ExtractionError(f"추출 파일의 '{key}' 가 글자가 아닙니다")
    value = value.strip()
    if required and not value:
        raise ExtractionError(f"추출 파일에 '{key}' 가 없습니다")
    return value


def _amount(text, where: str, style: str) -> Decimal:
    try:
        return parse_amount(text, style)
    except AmountError as e:
        raise ExtractionError(f"{where}: {e}") from None


def _check_ambiguous(texts: list[str], style: str) -> None:
    """천 단위 표시인지 소수점인지 알 수 없는 PO 를 막는다.

    1,234.56 표기인데 점이 든 숫자가 모두 1.500 · 3.000 처럼 점 뒤 정확히 3자리이고 콤마가 하나도 없으면,
    1.500 이 1,500(점 천 단위)인지 1.5 인지 알 수 없다. 반대 표기도 같다.
    """
    point, thousand = (".", ",") if style == US else (",", ".")
    pattern = re.compile(r"\d{1,3}(" + re.escape(point) + r"\d{3})+")
    marked = [t for t in texts if point in t]
    if marked and all(pattern.fullmatch(t) for t in marked) and not any(thousand in t for t in texts):
        raise ExtractionError(f"숫자 표기가 애매합니다: '{marked[0]}' 가 천 단위인지 소수인지 PO 안에서 알 수 없습니다. "
                              "원본을 보고 손으로 처리하세요")


def _iso_date(text: str) -> date | None:
    if not text:
        return None
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
        raise ExtractionError(f"발주일 '{text}' 는 YYYY-MM-DD 모양이어야 합니다(확실하지 않으면 비워 두세요)")
    try:
        return date.fromisoformat(text)
    except ValueError:
        raise ExtractionError(f"발주일 '{text}' 는 없는 날짜입니다") from None


def load_extraction(path: Path) -> Extraction | Unreadable:
    """추출 JSON 을 읽어 검사한다. 모양이 틀리면 ExtractionError(사유)."""
    try:
        data = json.loads(Path(path).read_text(encoding="utf-8-sig"))
    except (OSError, ValueError) as e:
        raise ExtractionError(f"추출 파일이 JSON 이 아닙니다: {e}") from None
    if not isinstance(data, dict):
        raise ExtractionError("추출 파일이 JSON 객체({ … })가 아닙니다")

    source = _text(data, "원본파일")
    fingerprint = _text(data, "원본지문")
    if not _FINGERPRINT.match(fingerprint):
        raise ExtractionError("원본지문은 대기목록(pending)에 나온 64자 지문을 그대로 적어야 합니다")
    state = _text(data, "읽기상태")
    if state == STATE_UNREADABLE:
        reason = _text(data, "읽지못한이유", required=False) or "이유가 적혀 있지 않습니다"
        return Unreadable(source, fingerprint, reason)
    if state != STATE_READ:
        raise ExtractionError(f"읽기상태는 '{STATE_READ}' 또는 '{STATE_UNREADABLE}' 이어야 합니다: '{state}'")

    texts = {key: _text(data, key) for key in REQUIRED_TEXT}
    style = STYLES.get(_text(data, "숫자표기"))
    if style is None:
        raise ExtractionError("숫자표기는 '1,234.56'(콤마 천 단위 · 점 소수) 또는 '1.234,56'(점 천 단위 · 콤마 소수)이어야 합니다")
    seen: list[str] = []

    def read_amount(text, where: str) -> Decimal:
        if isinstance(text, str):
            seen.append(strip_currency(text))
        return _amount(text, where, style)

    raw_lines = data.get("품목")
    if not isinstance(raw_lines, list) or not raw_lines:
        raise ExtractionError("추출 파일에 품목이 1줄도 없습니다")
    lines = []
    for no, raw in enumerate(raw_lines, start=1):
        where = f"{no}번째 품목"
        if not isinstance(raw, dict):
            raise ExtractionError(f"{where} 모양이 틀렸습니다")
        for key in LINE_KEYS:
            if key not in raw:
                raise ExtractionError(f"{where}에 '{key}' 가 없습니다")
        part = _text(raw, "파트넘버")
        desc = _text(raw, "품명", required=False)
        qty = read_amount(raw["수량"], f"{where} 수량")
        price = read_amount(raw["단가"], f"{where} 단가")
        amount = read_amount(raw["금액"], f"{where} 금액")
        if qty == 0:
            raise ExtractionError(f"{where}: 수량이 0 입니다")
        lines.append(Line(no, part, desc, qty, price, amount))
    if "PO합계" not in data:
        raise ExtractionError("추출 파일에 'PO합계' 가 없습니다")
    total = read_amount(data["PO합계"], "PO합계")

    others = []
    raw_others = data.get("기타금액") or []
    if not isinstance(raw_others, list):
        raise ExtractionError("기타금액은 목록([ … ])이어야 합니다")
    for i, raw in enumerate(raw_others, start=1):
        if not isinstance(raw, dict) or "금액" not in raw:
            raise ExtractionError(f"{i}번째 기타금액 모양이 틀렸습니다")
        name = _text(raw, "이름", required=False) or f"기타금액 {i}"
        others.append((name, read_amount(raw["금액"], f"기타금액 '{name}'")))

    _check_ambiguous(seen, style)
    return Extraction(
        source=source,
        fingerprint=fingerprint,
        po_no=texts["PO번호"],
        date_text=texts["발주일_원문"],
        date=_iso_date(_text(data, "발주일", required=False)),
        customer=texts["고객명"],
        currency=texts["통화"],
        lines=lines,
        total=total,
        others=others,
        extra={key: _text(data, key, required=False) for key in EXTRA_KEYS},
        memo=_text(data, "메모", required=False),
    )
