"""공장 CI · DN · PL: 공장이 보낸 출하 서류를 읽어 고객 CI · DN 을 만들고 PO누적을 고친다(23.7 · 23.8).

Claude 는 공장 서류 PDF 를 공장 서류 추출 JSON 으로 옮겨 적기만 한다(글자 그대로, 계산 없음). 공장 금액은 옮기지 않고, 공장 CI 의 단가만
수량이 같은 줄의 짝을 제안하는 데 쓰려고 옮긴다 — 그 단가는 표 · 기록 · 고객 서류 어디에도 적지 않는다(설계 25절).
번호 이음 · 수량 대조 · PO 찾기 · 고객 서류 만들기 · PO누적 고치기는 모두 여기서 한다.
고객 PL 은 이 모듈의 Shipment(짐 · 합계)로 customer_pl.make_pl 이 만든다(PL 이 같은 번호로 들어왔을 때, 또는 CI · DN 을 만든 번호의 PL 만 따로 들어왔을 때).
"""
import json
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from workroom.backup import backup_copy
from workroom.cidn import (
    HALF, MAX_LINES, SHIP_FILE, UNKNOWN, CidnError, CidnResult, _find_extraction, _round, _ship_rows, half_round_text,
    load_po_extraction, make_cidn,
    round_file_state, shipped_so_far, sync_hint, unreadable_round_text,
)
from workroom.config import CIDN_OUT, FACTORY_IN, data_folder, made_path
from workroom.customer_pl import PL_NAME, PlError, make_pl
from workroom.excel_out import is_locked
from workroom.extraction import STATE_READ, STATE_UNREADABLE, STYLES, ExtractionError, _check_ambiguous
from workroom.factory_codes import FACTORY_FILE, FactoryCode, customers_for, load_factory
from workroom.markup import item_code, part_key
from workroom.numbers import EU, AmountError, exact, parse_amount
from workroom.po_ledger import ACCUM_FILE, LedgerRow, ledger_path, read_ledger, resync_po
from workroom.records import Pending, append_record_csv, drop_reading, fingerprint, read_record_csv, safe_name

FACTORY_RECORD = "공장서류기록.csv"
FACTORY_COLUMNS = ["처리일시", "원본파일", "원본지문", "종류", "번호", "상태", "PO번호", "사유", "회차"]
FACTORY_REQUIRED = ["처리일시", "원본지문", "상태"]     # 옛 공장서류기록에도 있던 칸. 없으면 망가진 파일
DONE_STATE, CHECK = "만듦", "확인필요"
HAND = "손으로 처리함"        # 공장 서류로 못 만들어 cidn 으로 손으로 만든 서류(factory-done). 다시 쓰지 않는다
REOPEN = "다시 처리"          # 이 서류로 만든 회차를 cidn-cancel 로 취소해 다시 넣을 수 있게 된 서류
FINISHED = (DONE_STATE, HAND)
KINDS = ("CI", "DN", "PL")

# 스킬 문서(references/factory-rules.md)에 그대로 싣는 예시. 키가 곧 정본 모양이다(가짜 값). 금액 칸은 없다(단가는 CI 에서만, 짝 제안용).
FACTORY_SCHEMA_EXAMPLE = {
    "원본파일": "ACME_DN_0001.pdf",
    "원본지문": "0" * 64,
    "읽기상태": "읽음",
    "읽지못한이유": "",
    "종류": "DN",
    "번호": "80000001",
    "날짜": "2026-11-13",
    "공장주문번호": "ACME-ORD-1",
    "숫자표기": "1.234,56",
    "공장주문일": "",
    "품목": [
        {"공장품목코드": "ACMEMODEL1-00000001", "사양코드": "ACMEMODEL1/A/B", "수량": "", "단가": "", "출하수량": "6", "남은수량": "2"},
    ],
    "짐": [
        {"짐번호": "1", "설명": "", "길이": "120", "너비": "80", "높이": "60", "부피": "0,576", "순중량": "1950,000",
         "총중량": "2050,500", "적재": ""},
    ],
    "합계": {"짐수": "1", "부피": "0,576", "순중량": "1950,000", "총중량": "2050,500"},
    "출발지": "",
    "메모": "",
}


class FactoryDocError(Exception):
    """공장 서류를 읽거나 맞출 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


class FactoryDocUnreadable(FactoryDocError):
    def __init__(self, source: str, fingerprint_: str, reason: str):
        super().__init__(f"공장 서류를 읽지 못했습니다: {reason}")
        self.source, self.fingerprint, self.reason = source, fingerprint_, reason


@dataclass
class DocLine:
    code: str                    # 공장코드(서류에 적힌 그대로)
    qty: "Decimal | None"        # CI 수량
    shipped: "Decimal | None"    # DN 출하 수량
    left: "Decimal | None"       # DN 남은 수량
    spec: str = ""               # 사양 코드(서류에 적힌 그대로, 없으면 빈 글자) — 짝을 배울 때 공장코드표에 함께 넣는다
    price: "Decimal | None" = None   # 공장 CI 의 단가. 수량이 같은 줄의 짝을 제안할 때만 쓰고 어디에도 적지 않는다(설계 25절)


@dataclass
class Package:
    no: str
    length: "Decimal | None"
    width: "Decimal | None"
    height: "Decimal | None"
    volume: Decimal
    net: Decimal
    gross: Decimal
    desc: str = ""               # 공장 PL 의 DESCRIPTION 글자 그대로(옛 추출 파일에는 없음)
    stack: str = ""              # 공장 PL 의 Stackability 글자 그대로


@dataclass
class Totals:
    count: int
    volume: Decimal
    net: Decimal
    gross: Decimal


@dataclass
class FactoryDoc:
    source: str
    fingerprint: str
    kind: str                    # CI | DN | PL
    number: str                  # Delivery number = Loading reference
    date: str                    # YYYY-MM-DD(PL 은 비어 있을 수 있음)
    factory_order: str
    lines: list[DocLine]
    packages: list[Package]
    totals: "Totals | None"
    ship_from: str = ""          # 공장 PL 의 SHIP FROM 글자 그대로(옛 추출 파일에는 없음)
    missing: tuple = ()          # 옛 모양 PL 추출 파일에 없는 칸(출발지 · 설명 · 적재). 고객 PL 의 그 칸이 빈다
    order_date: str = ""         # 공장 주문일(공장 CI 의 Customer PO Date) YYYY-MM-DD. 옛 추출 파일에는 없음


@dataclass
class Shipment:
    number: str
    factory_order: str
    lines: dict[str, Decimal]    # 공장코드 → 출하 수량
    packages: list[Package]
    totals: "Totals | None"
    date: str = ""               # 마지막 출하일 = 공장 DN 날짜, 없으면 CI 날짜
    ship_from: str = ""          # 공장 PL 의 SHIP FROM(고객 PL 에 그대로)
    old_pl: tuple = ()           # 공장 PL 추출 파일에 없던 칸(옛 모양) — 결과에 알린다
    specs: dict = field(default_factory=dict)     # 공장코드 열쇠 → 사양 코드
    prices: dict = field(default_factory=dict)    # 공장코드 열쇠 → 공장 단가(서류마다 같을 때만)
    order_date: str = ""                          # 공장 주문일(서류마다 같을 때만)


@dataclass
class CustomerShipment:
    po_no: str
    quantities: dict[str, Decimal]       # PO 줄의 품목코드 글자 → 이번 출하 수량
    shipments: list[Shipment]


# ---- 읽기 ----
def _text(data: dict, key: str, required: bool = True) -> str:
    value = data.get(key, "")
    if value is None:
        value = ""
    if not isinstance(value, str):
        raise FactoryDocError(f"공장 서류 추출 파일의 '{key}' 가 글자가 아닙니다")
    value = value.strip()
    if required and not value:
        raise FactoryDocError(f"공장 서류 추출 파일에 '{key}' 가 없습니다")
    return value


def _day(data: dict, key: str, required: bool) -> str:
    text = _text(data, key, required)
    if not text:
        return ""
    if len(text) == 10:
        try:
            date.fromisoformat(text)
            return text
        except ValueError:
            pass
    raise FactoryDocError(f"{key} '{text}' 는 YYYY-MM-DD 모양의 있는 날짜여야 합니다")


def load_factory_doc(path: Path) -> FactoryDoc:
    """공장 서류 추출 JSON 을 읽어 검사한다. 모양이 틀리면 FactoryDocError, 읽지 못한 서류면 FactoryDocUnreadable."""
    try:
        data = json.loads(Path(path).read_text(encoding="utf-8-sig"))
    except (OSError, ValueError) as e:
        raise FactoryDocError(f"공장 서류 추출 파일이 JSON 이 아닙니다: {e}") from None
    if not isinstance(data, dict):
        raise FactoryDocError("공장 서류 추출 파일이 JSON 객체({ … })가 아닙니다")
    source = _text(data, "원본파일")
    print_ = _text(data, "원본지문")
    if len(print_) != 64 or any(c not in "0123456789abcdef" for c in print_):
        raise FactoryDocError("원본지문은 factory-pending 에 나온 64자 지문을 그대로 적어야 합니다")
    state = _text(data, "읽기상태")
    if state == STATE_UNREADABLE:
        raise FactoryDocUnreadable(source, print_, _text(data, "읽지못한이유", required=False) or "이유가 적혀 있지 않습니다")
    if state != STATE_READ:
        raise FactoryDocError(f"읽기상태는 '{STATE_READ}' 또는 '{STATE_UNREADABLE}' 이어야 합니다: '{state}'")
    kind = _text(data, "종류")
    if kind not in KINDS:
        raise FactoryDocError(f"종류는 CI · DN · PL 가운데 하나여야 합니다: '{kind}'")
    style = STYLES.get(_text(data, "숫자표기"))
    if style is None:
        raise FactoryDocError("숫자표기는 '1,234.56'(콤마 천 단위 · 점 소수) 또는 '1.234,56'(점 천 단위 · 콤마 소수)이어야 합니다")
    number = _text(data, "번호")
    day = _day(data, "날짜", required=kind != "PL")
    seen: list[str] = []

    def num(raw: dict, key: str, where: str, required: bool = True) -> "Decimal | None":
        text = raw.get(key, "")
        if text is None:
            text = ""
        if not isinstance(text, str):
            raise FactoryDocError(f"{where}의 '{key}' 가 글자가 아닙니다(서류에 적힌 글자 그대로 적어야 합니다)")
        text = text.strip()
        if not text:
            if required:
                raise FactoryDocError(f"{where}에 '{key}' 가 없습니다")
            return None
        try:
            value = parse_amount(text, style)
        except AmountError as e:
            raise FactoryDocError(f"{where} {key}: {e}") from None
        seen.append(text)
        return value

    lines: list[DocLine] = []
    packages: list[Package] = []
    totals = None
    if kind in ("CI", "DN"):
        raw_lines = data.get("품목")
        if not isinstance(raw_lines, list) or not raw_lines:
            raise FactoryDocError("공장 서류 추출 파일에 품목이 1줄도 없습니다")
        for no, raw in enumerate(raw_lines, start=1):
            where = f"{no}번째 품목"
            if not isinstance(raw, dict):
                raise FactoryDocError(f"{where} 모양이 틀렸습니다")
            code = _text(raw, "공장품목코드")
            spec = _text(raw, "사양코드", required=False)
            if kind == "CI":
                qty = num(raw, "수량", where)
                if qty == 0:
                    raise FactoryDocError(f"{where}: 수량이 0 입니다")
                lines.append(DocLine(code, qty, None, None, spec, _price(raw.get("단가"), style)))
            else:
                lines.append(DocLine(code, None, num(raw, "출하수량", where), num(raw, "남은수량", where), spec))
    else:
        raw_packages = data.get("짐")
        if not isinstance(raw_packages, list) or not raw_packages:
            raise FactoryDocError("공장 PL 추출 파일에 짐이 1개도 없습니다")
        for no, raw in enumerate(raw_packages, start=1):
            where = f"{no}번째 짐"
            if not isinstance(raw, dict):
                raise FactoryDocError(f"{where} 모양이 틀렸습니다")
            packages.append(Package(_text(raw, "짐번호"), num(raw, "길이", where, False), num(raw, "너비", where, False),
                                    num(raw, "높이", where, False), num(raw, "부피", where), num(raw, "순중량", where),
                                    num(raw, "총중량", where), _text(raw, "설명", required=False),
                                    _text(raw, "적재", required=False)))
        raw_totals = data.get("합계")
        if raw_totals:
            if not isinstance(raw_totals, dict):
                raise FactoryDocError("합계 모양이 틀렸습니다")
            count = num(raw_totals, "짐수", "합계")
            if count != count.to_integral_value():
                raise FactoryDocError("합계의 짐수가 정수가 아닙니다")
            totals = Totals(int(count), num(raw_totals, "부피", "합계"), num(raw_totals, "순중량", "합계"),
                            num(raw_totals, "총중량", "합계"))
    try:
        if not (kind == "PL" and _decimal_clue(seen, style)):     # CI · DN 수량은 그대로 엄격히 본다
            _check_ambiguous(seen, style)
    except ExtractionError as e:
        raise FactoryDocError(str(e)) from None
    missing: tuple = ()
    if kind == "PL":
        raws = [r for r in (data.get("짐") or []) if isinstance(r, dict)]
        missing = tuple(["출발지"] if "출발지" not in data else []) +             (("설명", "적재") if raws and not any("설명" in r or "적재" in r for r in raws) else ())
    return FactoryDoc(source, print_, kind, number, day, _text(data, "공장주문번호", required=False), lines, packages, totals,
                      _text(data, "출발지", required=False), missing, _day(data, "공장주문일", required=False))


def _price(text, style: str) -> "Decimal | None":
    """공장 CI 의 단가(짝 제안에만 쓴다). 비었거나 · 읽을 수 없거나 · 표기가 애매하면(「2,461」처럼 구분 글자 하나 뒤에 세 자리) None.

    단가 때문에 서류 읽기가 막히거나 오류 글에 단가가 실리지 않게, 여기서는 아무것도 알리지 않는다.
    """
    if not isinstance(text, str) or not text.strip():
        return None
    text = text.strip()
    if re.fullmatch(r"\d{1,3}[.,]\d{3}", text):
        return None
    try:
        return parse_amount(text, style)
    except AmountError:
        return None


def _decimal_clue(texts: list[str], style: str) -> bool:
    """PL 의 숫자 가운데 「0,576」처럼 0 다음에 소수점이 오는 값이 있으면 그 PL 의 표기는 분명하다(0 으로 시작하는 천 단위 묶음은 없다)."""
    point = "," if style == EU else "."
    return any(re.fullmatch(r"0" + re.escape(point) + r"\d+", t) for t in texts)


# ---- 묶기 ----
def _key(text: str) -> str:
    return re.sub(r"\s+", "", str(text or "")).casefold()


def clean_spec(text: str) -> str:
    """서류의 사양 코드에서 앞의 역슬래시와 끝의 '/' · 공백만 뗀다(표에 넣을 글자). 글자 · 순서는 그대로."""
    return re.sub(r"\s+", "", str(text or "")).lstrip("\\").rstrip("/")


def docs_by_number(docs: list[FactoryDoc]) -> dict[str, list[FactoryDoc]]:
    groups: dict[str, list[FactoryDoc]] = {}
    for doc in docs:
        groups.setdefault(_key(doc.number), []).append(doc)
    return groups


def _sum_lines(docs: list[FactoryDoc], kind: str) -> dict[str, tuple[str, Decimal]]:
    """공장코드 열쇠 → (서류에 적힌 코드, 수량 합). CI 는 수량, DN 은 출하 수량."""
    total: dict[str, tuple[str, Decimal]] = {}
    for doc in docs:
        if doc.kind != kind:
            continue
        for line in doc.lines:
            qty = line.qty if kind == "CI" else line.shipped
            name, old = total.get(_key(line.code), (line.code, Decimal(0)))
            total[_key(line.code)] = (name, exact(lambda: old + qty))
    return total


def _show(value: Decimal) -> str:
    return format(value, "f")


def group_number(docs: list[FactoryDoc]) -> Shipment:
    """번호 하나의 서류들(CI · DN · PL)을 출하 하나로 묶는다. CI 수량 합과 DN 출하 수량 합이 같아야 한다."""
    number = docs[0].number
    cis, dns = _sum_lines(docs, "CI"), _sum_lines(docs, "DN")
    has_ci, has_dn = any(d.kind == "CI" for d in docs), any(d.kind == "DN" for d in docs)
    if not has_ci and not has_dn:
        raise FactoryDocError(f"번호 {number}: 공장 PL 만 있고 CI 나 DN 이 없습니다. CI · DN 을 함께 넣고 다시 하세요")
    if has_ci and has_dn:
        different = []
        for key in {**cis, **dns}:
            ci_qty, dn_qty = cis.get(key, ("", Decimal(0)))[1], dns.get(key, ("", Decimal(0)))[1]
            if ci_qty != dn_qty:
                name = (cis.get(key) or dns.get(key))[0]
                different.append(f"{name} CI {_show(ci_qty)} · DN 출하 {_show(dn_qty)}")
        if different:
            raise FactoryDocError(f"공장 CI 와 DN 의 수량이 다릅니다: 번호 {number} — " + "; ".join(different))
    source = dns if has_dn else cis
    lines = {name: qty for name, qty in source.values() if qty > 0}
    if not lines:
        raise FactoryDocError(f"번호 {number}: 출하 수량이 모두 0 입니다")
    orders: dict[str, str] = {}
    for doc in docs:
        if doc.factory_order.strip():
            orders.setdefault(_key(doc.factory_order), doc.factory_order.strip())
    if len(orders) > 1:
        raise FactoryDocError(f"번호 {number}: 서류마다 공장 PO 번호가 다릅니다: {', '.join(orders.values())}")
    days = [d.date for d in docs if d.kind == "DN" and d.date] or [d.date for d in docs if d.kind == "CI" and d.date]
    packages = [p for d in docs if d.kind == "PL" for p in d.packages]
    pl_totals = [d.totals for d in docs if d.kind == "PL" and d.totals is not None]
    totals = None
    if pl_totals:
        totals = Totals(sum(t.count for t in pl_totals), exact(lambda: sum((t.volume for t in pl_totals), Decimal(0))),
                        exact(lambda: sum((t.net for t in pl_totals), Decimal(0))),
                        exact(lambda: sum((t.gross for t in pl_totals), Decimal(0))))
    ship_from = next((d.ship_from for d in docs if d.kind == "PL" and d.ship_from), "")
    old_pl = tuple(dict.fromkeys(k for d in docs if d.kind == "PL" for k in d.missing))
    specs: dict[str, str] = {}
    seen_prices: dict[str, set] = {}
    for doc in docs:
        for line in doc.lines:
            if line.spec and _key(line.code) not in specs:
                specs[_key(line.code)] = clean_spec(line.spec)
            if line.price is not None:
                seen_prices.setdefault(_key(line.code), set()).add(line.price)
    prices = {key: next(iter(values)) for key, values in seen_prices.items() if len(values) == 1}
    order_days = {d.order_date for d in docs if d.order_date}
    return Shipment(number, next(iter(orders.values()), ""), lines, packages, totals, max(days) if days else "", ship_from, old_pl,
                    specs, prices, next(iter(order_days)) if len(order_days) == 1 else "")


def group_docs(docs: list[FactoryDoc]) -> list[Shipment]:
    """같은 번호끼리 묶는다. 하나라도 CI 와 DN 의 수량이 다르면 FactoryDocError."""
    return [group_number(group) for group in docs_by_number(docs).values()]


# ---- 고객 서류 계획 ----
@dataclass
class _Hit:
    row: LedgerRow
    qty: Decimal


def _row_with_code(ledger: list[LedgerRow], code: str, order: str) -> "LedgerRow | None":
    """공장코드표에는 없지만 PO누적의 줄에 그 공장 코드가 적혀 있는, 남은 수량이 있는 줄(설계 25.11 — 앞 출하 때 그 PO 에만 적은 코드).

    공장 PO 번호가 있으면 같은 번호가 적힌 줄만(없으면 번호가 빈 줄만) 본다. 하나로 정해질 때만 돌려준다.
    """
    rows = [row for row in ledger if row.left > 0 and _key(code) and _key(row.factory) == _key(code)]
    if _key(order):
        rows = [row for row in rows if _key(row.factory_order) == _key(order)] or [row for row in rows if not _key(row.factory_order)]
    return rows[0] if len(rows) == 1 else None


def _resolve(shipment: Shipment, factory: dict[str, FactoryCode], ledger: list[LedgerRow], chosen: str = "",
             direct: "dict[str, tuple[str, int]] | None" = None) -> list[_Hit]:
    """출하 하나의 줄마다 PO누적의 줄 하나를 찾는다(못 찾거나 둘 이상이면 FactoryDocError).

    direct: 공장코드 열쇠 → (PO번호, 줄 번호). 표를 거치지 않고 그 줄로 곧바로 잇는 짝(설계 25.11 — 표와 다른 코드).

    chosen: PO 가 둘 이상인 줄에서 사용자가 고른 PO. 그 줄의 후보 가운데 있을 때만 쓴다(후보가 아닌 PO 로 돌리지 않는다).
    """
    order = _key(shipment.factory_order)
    order_pos = {row.po_no for row in ledger if order and _key(row.factory_order) == order}
    hits: list[_Hit] = []
    for code, qty in shipment.lines.items():
        at = (direct or {}).get(_key(code))
        if at is not None:
            here = [row for row in ledger if (row.po_no, row.line) == at and row.left > 0]
            if len(here) != 1:
                raise FactoryDocError(f"공장코드 {code} 를 맞춘 PO {at[0]} 의 {at[1]}번 줄에 남은 수량이 없습니다. 만들지 않았습니다")
            hits.append(_Hit(here[0], qty))
            continue
        found = customers_for(factory, code)
        if not found:
            raise FactoryDocError(f"공장코드 {code} 가 공장코드표에 없습니다. 캡처로 넣은 뒤(factory-add) 다시 하세요")
        keys = {item_code(entry.customer) for entry in found}
        rows = [row for row in ledger if row.left > 0 and item_code(row.part) in keys]
        mine = [row for row in rows if not _key(row.factory) or _key(row.factory) == _key(code)]
        rows = mine or rows                             # 다른 공장 코드가 적힌 줄(다른 주문의 것, 설계 25.11)보다 이 코드 · 빈 줄이 먼저
        if order_pos:                                   # 공장 PO 번호가 PO누적의 PO 와 맞으면 그 PO 만 쓴다(다른 PO 로 돌리지 않음)
            rows_here = [row for row in rows if row.po_no in order_pos]
            if not rows_here:
                others = ', '.join(dict.fromkeys(r.po_no for r in rows)) or '없음'
                raise FactoryDocError(f"공장 PO 번호 {shipment.factory_order} 는 PO {', '.join(sorted(order_pos))} 의 것인데 그 PO 에는 "
                                      f"공장코드 {code} 의 남은 수량이 없습니다. 다른 PO({others})로 돌리지 않고 만들지 않았습니다")
            rows = rows_here
        pos = list(dict.fromkeys(row.po_no for row in rows))
        if not pos:
            raise FactoryDocError(f"공장코드 {code} 에 맞는 PO 가 없습니다(PO누적에 남은 수량이 있는 줄이 없음)")
        if len(pos) > 1 and chosen:
            from workroom.records import po_key
            picked = [p for p in pos if po_key(p) == po_key(chosen)]
            if not picked:
                raise FactoryDocError(f"고른 PO {chosen} 는 공장코드 {code} 의 후보({', '.join(pos)})가 아닙니다. "
                                      "다른 PO 로 돌리지 않고 만들지 않았습니다")
            rows = [row for row in rows if row.po_no == picked[0]]
            pos = picked
        if len(pos) > 1:
            raise FactoryDocError(f"공장코드 {code} 에 맞는 PO 가 둘 이상입니다: {', '.join(pos)}. "
                                  "어느 PO 인지 알 수 없어 만들지 않았습니다(사용자가 PO 를 정하면 같은 서류로 --po <PO번호> 를 붙여 다시)")
        if len(rows) > 1:
            raise FactoryDocError(f"PO {pos[0]} 에 공장코드 {code} 에 맞는 줄이 둘 이상입니다. 대표에게 알려 주세요")
        hits.append(_Hit(rows[0], qty))
    return hits


def _combine(items: list[tuple[Shipment, list[_Hit]]]) -> tuple[list[CustomerShipment], dict[str, str]]:
    """같은 PO 끼리 합친다. 둘째 값은 PO 번호 → 만들 수 없는 이유(남은 수량 초과 · 10줄 초과)."""
    by_po: dict[str, CustomerShipment] = {}
    sums: dict[tuple[str, int], Decimal] = {}
    left: dict[tuple[str, int], LedgerRow] = {}
    for shipment, hits in items:
        for hit in hits:
            row = hit.row
            plan = by_po.setdefault(row.po_no, CustomerShipment(row.po_no, {}, []))
            plan.quantities[row.part] = exact(lambda: plan.quantities.get(row.part, Decimal(0)) + hit.qty)
            if shipment not in plan.shipments:
                plan.shipments.append(shipment)
            key = (row.po_no, row.line)
            sums[key] = exact(lambda: sums.get(key, Decimal(0)) + hit.qty)
            left[key] = row
    errors: dict[str, str] = {}
    for key, qty in sums.items():
        row = left[key]
        if qty > row.left:
            errors.setdefault(row.po_no, f"PO {row.po_no} 의 {row.part}: 이번 출하 {_show(qty)} 가 남은 수량 {_show(row.left)} 보다 많습니다")
    for po_no, plan in by_po.items():
        if len(plan.quantities) > MAX_LINES:
            errors.setdefault(po_no, f"PO {po_no} 는 품목이 {len(plan.quantities)}줄인데 CI · DN 양식은 {MAX_LINES}줄까지입니다")
    return list(by_po.values()), errors


def plan_customer_docs(shipments: list[Shipment], factory: dict[str, FactoryCode], ledger: list[LedgerRow],
                       chosen: str = "") -> list[CustomerShipment]:
    """공장코드 → 품목코드(공장코드표를 거꾸로) → PO. 같은 PO 끼리 합친다. 만들 수 없으면 FactoryDocError(이유)."""
    plans, errors = _combine([(s, _resolve(s, factory, ledger, chosen)) for s in shipments])
    if errors:
        raise FactoryDocError(next(iter(errors.values())))
    return plans


# ---- 공장서류기록 ----
def append_record(data: Path, row: dict) -> None:
    """공장서류기록에 한 줄. 옛 머리글(회차 칸 없음)이면 먼저 지금 칸으로 바꿔 다시 쓴다(임시 파일 + 교체). 망가진 파일이면 RecordFileError."""
    append_record_csv(Path(data) / FACTORY_RECORD, FACTORY_COLUMNS, FACTORY_REQUIRED, [row])


def read_records(data: Path) -> list[dict]:
    """공장서류기록의 줄들. 없으면 빈 목록, 망가졌으면(0바이트 · 머리글 없음 · 잘림) RecordFileError."""
    return read_record_csv(Path(data) / FACTORY_RECORD, FACTORY_REQUIRED)


def latest_records(data: Path) -> dict[str, dict]:
    latest: dict[str, dict] = {}
    for row in read_records(data):
        latest[row.get("원본지문", "")] = row
    return latest


def _rounds(text: str) -> list[tuple[str, int]]:
    """회차 칸 「PO-1:1, PO-2:3」 → [(PO번호, 회차)]."""
    out = []
    for part in (text or "").split(","):
        po_no, sep, round_no = part.strip().rpartition(":")
        if sep and po_no and round_no.isdigit():
            out.append((po_no, int(round_no)))
    return out


def reopen_round(data: Path, now: datetime, po_no: str, round_no: int,
                 remaining: set[tuple[str, int]]) -> tuple[list[str], list[str]]:
    """cidn-cancel 이 지운 회차를 만든 공장 서류를 「다시 처리」로 되돌린다(factory-pending 에 다시 나오고 다시 넣으면 다시 만든다).

    서류가 다른 PO 의 남아 있는 회차도 만들었으면 되돌리지 않는다(다시 넣으면 그 PO 것까지 두 번 만들게 된다).
    돌려주는 것: (되돌린 서류 이름들, 되돌리지 못한 이유 글들).
    """
    reopened, kept = [], []
    for rec in latest_records(data).values():
        entries = _rounds(rec.get("회차", ""))
        if rec.get("상태") != DONE_STATE or (po_no, round_no) not in entries:
            continue
        others = [f"PO {p} {r}회차" for p, r in entries if (p, r) != (po_no, round_no) and (p, r) in remaining]
        name = f"{rec.get('종류', '')} {rec.get('번호', '')} ({rec.get('원본파일', '')})".strip()
        if others:
            kept.append(f"공장 서류 {name} 는 {', '.join(others)} 도 만들어 다시 처리 상태로 되돌리지 않았습니다. "
                        f"PO {po_no} 는 「CI DN 만들어 줘」(cidn)로 손으로 만드세요")
            continue
        append_record(data, {"처리일시": _stamp(now), "원본파일": rec.get("원본파일", ""), "원본지문": rec.get("원본지문", ""),
                             "종류": rec.get("종류", ""), "번호": rec.get("번호", ""), "상태": REOPEN, "PO번호": po_no,
                             "사유": f"PO {po_no} 의 {round_no}회차 CI · DN 을 취소해 다시 처리할 수 있게 되돌렸습니다"})
        reopened.append(name)
    return reopened, kept


def mark_by_hand(repo: Path, paths: list[Path], now: datetime, note: str = "") -> tuple[list[str], list[str]]:
    """factory-done: 고객 CI · DN 을 손으로(cidn) 만든 공장 서류를 「손으로 처리함」으로 기록한다(대기 목록에서 빠지고 다시 쓰지 않음).

    paths 는 공장 서류 추출 JSON 이나 Factory CIDN 의 PDF. 돌려주는 것: (기록한 서류, 건너뛴 서류와 이유).
    """
    data = data_folder(repo)
    if is_locked(data / FACTORY_RECORD):
        raise FactoryDocError(f"{FACTORY_RECORD} 가 엑셀에 열려 있습니다. 닫고 다시 하세요")
    latest = latest_records(data)
    done, skipped = [], []
    for given in paths:
        path = Path(given)
        if not path.is_file() and (data / FACTORY_IN / path.name).is_file():
            path = data / FACTORY_IN / path.name
        if not path.is_file():
            skipped.append(f"{given}: 파일이 없습니다")
            continue
        if path.suffix.lower() == ".pdf":
            source, print_ = path.name, fingerprint(path)
            found = _find_extraction(data, source, print_)
            kind = number = ""
            if found is not None:
                kind, number = _raw_field(found, "종류"), _raw_number(found)
            old = latest.get(print_, {})
            kind, number = kind or old.get("종류", ""), number or old.get("번호", "")
        else:
            source, print_ = _raw_field(path, "원본파일"), _raw_field(path, "원본지문")
            kind, number = _raw_field(path, "종류"), _raw_number(path)
            if len(print_) != 64 or any(c not in "0123456789abcdef" for c in print_):
                skipped.append(f"{path.name}: 원본지문을 알 수 없어 기록하지 않았습니다(PDF 파일을 대신 주세요)")
                continue
        state = latest.get(print_, {}).get("상태", "")
        if state in FINISHED:
            skipped.append(f"{source}: 이미 「{state}」로 기록된 서류입니다")
            continue
        append_record(data, {"처리일시": _stamp(now), "원본파일": source, "원본지문": print_, "종류": kind if kind in KINDS else "",
                             "번호": number, "상태": HAND, "사유": note or "고객 CI · DN 을 손으로 만들었습니다"})
        latest[print_] = {"상태": HAND}
        done.append(f"{kind} {number} ({source})".strip())
        drop_reading(data, print_)
    return done, skipped


def pending_factory(data: Path) -> list[Pending]:
    """Factory CIDN 폴더(하위 폴더 제외)의 PDF 중 공장서류기록에 「만듦」 · 「손으로 처리함」이 아닌 것. 같은 지문은 하나만."""
    folder = Path(data) / FACTORY_IN
    if not folder.is_dir():
        return []
    latest = latest_records(data)
    found, seen = [], set()
    for path in sorted(p for p in folder.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"):
        print_ = fingerprint(path)
        if print_ in seen:
            continue
        seen.add(print_)
        state = latest.get(print_, {}).get("상태", "")
        if state not in FINISHED:
            found.append(Pending(path, print_, state))
    return found


def _stamp(now: datetime) -> str:
    return now.strftime("%Y-%m-%d %H:%M:%S")


# ---- factory-apply ----
@dataclass
class Proposal:
    """공장코드표에 없는 품목이 있는 공장 서류 묶음과, 단서로 찾은 PO 후보들(설계 25절)."""
    numbers: str                 # 공장 번호들
    factory_order: str
    order_date: str
    codes: list[str]             # 표에 없는 공장코드
    candidates: list            # factory_match.Candidate


def _po_prices(data: Path, po_no: str) -> dict[int, Decimal]:
    """그 PO 의 줄 번호 → 고객 단가(추출 JSON). 못 읽으면 빈 표 — 그때는 단가 순서로 짝을 제안하지 않는다."""
    try:
        return {line.no: line.price for line in load_po_extraction(data, po_no).lines}
    except Exception:
        return {}


def _match_unknown(data: Path, grouped: list, factory: dict[str, FactoryCode], ledger: list[LedgerRow], chosen: str,
                   match: bool, picks: dict[str, int], result: "FactoryResult"):
    """공장코드표에 없는 품목이 든 출하를 단서로 PO 에 맞춘다(설계 25절).

    돌려주는 것: (이번 실행에 쓸 표 · PO → 배울 짝들 · 이번에 만들지 않을 출하 id → 이유 · 출하 id → 공장 코드 열쇠 → (PO, 줄) ·
    PO → 표와 다른 짝들). 뒤의 둘은 설계 25.11: 표와 다른 코드는 표에 넣지 않고 그 PO 의 그 줄로 곧바로 잇는다.
    match 가 아니면 후보만 찾아 result.proposals 에 담고 그 출하는 만들지 않는다(확인 없이는 만들지 않는다).
    match 면 사용자가 고른 PO(chosen)의 후보를 그대로 써서, 그 짝을 표에 잠깐 더해 뒤의 흐름이 그대로 돌게 한다.
    """
    from workroom.factory_match import HOW_ANY, HOW_PRICE, HOW_QTY, Unknown, propose
    from workroom.records import po_key
    table = dict(factory)
    learned: dict[str, list] = {}
    held: dict[int, str] = {}
    direct: dict[int, dict[str, tuple[str, int]]] = {}
    fixed: dict[str, list] = {}
    groups: dict[str, list[Shipment]] = {}
    for shipment, _ in grouped:                        # 표에 없어도 PO누적의 줄에 적힌 코드면 그 줄의 것이다(같은 주문의 나머지 출하)
        for code in shipment.lines:
            written = None if customers_for(factory, code) else _row_with_code(ledger, code, shipment.factory_order)
            if written is not None:
                direct.setdefault(id(shipment), {})[_key(code)] = (written.po_no, written.line)
    for shipment, _ in grouped:
        if all(customers_for(factory, code) or _key(code) in direct.get(id(shipment), {}) for code in shipment.lines):
            continue
        groups.setdefault(_key(shipment.factory_order) or "번호:" + _key(shipment.number), []).append(shipment)
    if match and len(groups) > 1:
        # 확인은 묶음(공장 주문) 하나에 대한 것이다. 한 번에 여러 묶음에 같은 PO 를 붙이면 다른 PO 의 출하가 섞인다
        for ships in groups.values():
            for s in ships:
                held[id(s)] = ("공장코드표에 없는 품목이 있는 공장 서류 묶음(공장 주문)이 이번에 둘 이상입니다. --match 는 묶음 하나에만 씁니다 — "
                               "확인받은 묶음의 추출 파일만 넣어 다시 하세요(공장 번호 " + ", ".join(x.number for x in ships) + ")")
        return table, learned, held, direct, fixed
    for ships in groups.values():
        numbers = ", ".join(s.number for s in ships)
        order = next((s.factory_order for s in ships if s.factory_order), "")
        order_days = {s.order_date for s in ships if s.order_date}
        order_date = next(iter(order_days)) if len(order_days) == 1 else ""
        unknowns: dict[str, Unknown] = {}
        only_pos: "set[str] | None" = None
        taken: set[tuple[str, int]] = set()
        for s in ships:
            for code, qty in s.lines.items():
                at = direct.get(id(s), {}).get(_key(code))
                if at is not None:
                    only_pos = {at[0]} if only_pos is None else only_pos & {at[0]}
                    taken.add(at)
                    continue
                found = customers_for(factory, code)
                if found:
                    keys = {item_code(entry.customer) for entry in found}
                    rows = [row for row in ledger if row.left > 0 and item_code(row.part) in keys]
                    pos = {row.po_no for row in rows}
                    only_pos = pos if only_pos is None else only_pos & pos
                    taken |= {(row.po_no, row.line) for row in rows}
                    continue
                key = _key(code)
                price = s.prices.get(key)
                old = unknowns.get(key)
                if old is None:
                    unknowns[key] = Unknown(code, qty, s.specs.get(key, ""), price)
                else:
                    old.qty = exact(lambda: old.qty + qty)
                    old.spec = old.spec or s.specs.get(key, "")
                    if old.price != price:
                        old.price = None
        items = list(unknowns.values())
        codes = [item.code for item in items]
        want = {_key(code): line for code, line in picks.items()}
        stray = [code for code in picks if _key(code) not in unknowns]
        asked = dict(prices=lambda po: _po_prices(data, po), chosen=chosen,
                     picks={item.code: want[_key(item.code)] for item in items if _key(item.code) in want},
                     only_pos=only_pos, taken=taken, same_order=lambda a, b: _key(a) == _key(b),
                     same_po=lambda a, b: po_key(a) == po_key(b))
        candidates = propose(items, ledger, order, order_date, **asked)
        if not candidates:        # 후보가 하나도 없을 때만: 옛 코드가 미리 채워졌지만 아직 출하하지 않은 줄까지 본다(설계 25.11)
            candidates = propose(items, ledger, order, order_date, widen=True, **asked)
        for candidate in candidates:                   # 표의 값과 다른 짝은 보여 줄 때부터 알린다
            for pair in candidate.pairs:
                listed = table.get(item_code(pair.part))
                if listed is not None and _key(listed.factory) != _key(pair.code):
                    pair.old, pair.where = listed.factory, "표"
                elif _key(pair.old) == _key(pair.code):
                    pair.old = ""
        head = f"공장코드표에 없는 품목이 있습니다({', '.join(codes)})"

        def hold(reason: str, ships=ships) -> None:
            for s in ships:
                held[id(s)] = reason

        def accept(candidate, confirmed: bool, ships=ships, numbers=numbers, head=head) -> bool:
            """그 후보의 짝을 이번 실행의 표에 더한다. confirmed 가 아니면(묻지 않고 만들 때) 수량으로 정해진 짝만 배운다."""
            clash = []
            other = [pair for pair in candidate.pairs if pair.old]     # 표 · 그 줄에 다른 코드가 적힌 짝(설계 25.11)
            for pair in candidate.pairs:
                old = table.get(item_code(pair.part))
                if (old is None or pair.old) and len([p for p in candidate.pairs if item_code(p.part) == item_code(pair.part)]) > 1:
                    clash.append(f"PO {candidate.po_no} 에 품목 {pair.part} 가 두 줄 있어 공장 코드 둘과 짝지을 수 없습니다")
            if clash:
                for s in ships:
                    held[id(s)] = f"{head}. " + "; ".join(clash) + ". 표의 값을 덮어쓰지 않고 만들지 않았습니다. 공장코드표를 확인하세요"
                return False
            for pair in candidate.pairs:
                if pair.old:                           # 표는 건드리지 않고 그 PO 의 그 줄로 곧바로 잇는다
                    for s in ships:
                        if any(_key(code) == _key(pair.code) for code in s.lines):
                            direct.setdefault(id(s), {})[_key(pair.code)] = (candidate.po_no, pair.line)
                else:
                    table[item_code(pair.part)] = FactoryCode(pair.part, pair.code, pair.spec)
            keep = candidate.learn if confirmed else [pair for pair in candidate.pairs if pair.how == HOW_QTY]
            learned.setdefault(candidate.po_no, []).extend((pair, numbers) for pair in keep if not pair.old)
            fixed.setdefault(candidate.po_no, []).extend(other)
            return True

        # 그 PO 에 같은 공장 PO 번호가 적혀 있으면 어느 PO 인지는 확실하다(주문을 넣고 적어 둔 번호 · 앞 출하 때 적힌 번호).
        # 줄 짝이 고객 서류를 바꾸지 않을 때만 묻지 않고 만든다: 수량으로 하나로 정해졌거나, 못 가리지만 그 줄들이 전부 다 온 경우(설계 25.10)
        sure = [c for c in candidates if c.by_order and not c.problem and all(
            pair.how == HOW_QTY or (pair.how in (HOW_PRICE, HOW_ANY) and pair.qty == pair.left) for pair in c.pairs)]
        if not match and not stray and len(candidates) == 1 and sure:
            if accept(sure[0], confirmed=False):
                result.notes.append(f"공장 번호 {numbers}: 공장 PO 번호 {order} 가 PO {sure[0].po_no} 에 적혀 있어 확인 없이 그 PO 로 만듭니다")
            continue
        if match and stray:
            hold(f"{head}. --pair 에 적은 공장코드({', '.join(stray)})가 이 서류의 표에 없는 품목이 아닙니다. 코드를 다시 보세요. "
                 "만들지 않았습니다")
            continue
        if not match:
            result.proposals.append(Proposal(numbers, order, order_date, codes, candidates))
            if chosen and not candidates:
                hold(f"{head}. 고른 PO {chosen} 에는 이 공장 서류의 품목이 들어맞지 않습니다(남은 수량보다 많거나, 공장 주문일이 발주일보다 "
                     "앞이거나, 이 공장 주문이 다른 PO 에 적혀 있거나, 짝이 없는 남은 줄이 모자랍니다)")
            elif candidates:
                hold(f"{head}. 단서(품목 수 · 수량 · 날짜)가 맞는 PO: {', '.join(c.po_no for c in candidates)}. "
                     "사용자에게 확인받은 뒤 같은 서류로 --po <PO번호> --match 를 붙여 다시 하세요")
            else:
                hold(f"{head}. 단서(품목 수 · 수량 · 날짜)가 맞는 PO 를 찾지 못했습니다. 어느 PO 인지 알면 같은 서류로 "
                     "--po <PO번호> 만 붙여 다시 해 짝을 먼저 보고(만들지 않습니다), 아니면 cidn 명령으로 손으로 만드세요")
            continue
        if not chosen:
            hold(f"{head}. --match 는 사용자가 확인한 PO 를 --po <PO번호> 로 함께 적어야 합니다")
            continue
        if not candidates:
            hold(f"{head}. 고른 PO {chosen} 에는 이 공장 서류의 품목이 들어맞지 않습니다(남은 수량보다 많거나, 공장 주문일이 발주일보다 "
                 "앞이거나, 이 공장 주문이 다른 PO 에 적혀 있거나, 짝이 없는 남은 줄이 모자랍니다). 만들지 않았습니다")
            continue
        candidate = candidates[0]
        if candidate.problem:
            result.proposals.append(Proposal(numbers, order, order_date, codes, [candidate]))
            hold(f"{head}. {candidate.problem} (같은 서류로 --po \"{candidate.po_no}\" --match --pair 공장품목코드=줄번호 …)")
            continue
        accept(candidate, confirmed=True)
    return table, learned, held, direct, fixed


LEARN_HOW = {"수량": "수량", "수량(남은 수량과 같음)": "수량 · 사용자 확인", "단가 순서": "단가 순서 · 사용자 확인",
             "사용자가 고름": "사용자가 고름"}


def _learn(data: Path, now: datetime, po_no: str, news: list) -> tuple[list[str], dict]:
    """확인받은 짝을 공장코드표에 넣는다(넣기 전 백업 · 있는 값은 바꾸지 않음). 돌려주는 것: (알림 줄들 · 넣은 품목 열쇠 → 짝).

    짝지은 까닭 · 공장 번호가 같은 것끼리 한 번에 넣는다. 한 묶음이 실패해도 앞서 넣은 것은 그대로 돌려준다(PO누적 · 키인 파일에 채운다).
    """
    from workroom.factory_codes import UNCONFIRMED, add_codes
    from workroom.records import success_by_po
    from workroom.tc_history import SOURCE_PREFIX
    # T&C 이력에서 올린 PO(고객 PO 원본이 없다 · 수량으로 추정했을 수 있다)에 맞춘 짝은 「확인 필요」를 남긴다(설계 「T&C 이력으로 추정」 대표 결정 3)
    guessed = any(str(row.get("원본파일", "")).startswith(SOURCE_PREFIX) for row in success_by_po(data, po_no))
    tail = f", {UNCONFIRMED}" if guessed else ""
    notes: list[str] = []
    done: dict[str, object] = {}
    groups: dict[tuple[str, str], list] = {}
    for pair, numbers in news:
        groups.setdefault((LEARN_HOW.get(pair.how, pair.how), numbers), []).append(pair)
    for (how, numbers), pairs in groups.items():
        shown = ", ".join(f"{pair.part} → {pair.code}" for pair in pairs)
        try:
            report = add_codes(data / FACTORY_FILE, [(pair.part, pair.code, pair.spec) for pair in pairs],
                               f"공장 서류 {numbers}", now, data / "백업",
                               note=f"공장 서류로 맞춤(PO {po_no} · {how}) {now:%Y-%m-%d}{tail}")
        except Exception as e:
            notes.append(f"고객 CI · DN 은 만들었지만 공장코드표에 이 짝을 넣지 못했습니다({e}): {shown}. "
                         "표를 닫은 뒤 이 짝을 공장코드로 넣으세요(factory-add)")
            continue
        for pair in pairs:
            if pair.part in report.added or pair.part in report.filled or pair.part in report.same:
                done[part_key(pair.part)] = pair
        if report.added:
            notes.append(f"공장코드표에 {len(report.added)}개를 넣었습니다({how}): "
                         + ", ".join(f"{pair.part} → {pair.code}" for pair in pairs if pair.part in report.added))
        if report.different:
            notes.append("공장코드표에 다른 값이 있어 넣지 않았습니다: " + "; ".join(report.different))
    return notes, done


@dataclass
class MadePo:
    po_no: str
    xlsx: str
    pdf: str
    round_no: int
    left: dict[str, Decimal]          # 이번 출하 뒤 남은 수량(품목코드 → 수량)
    notes: list[str] = field(default_factory=list)
    pl_xlsx: str = ""                 # 고객 PL 파일(만들었을 때만)
    pl_pdf: str = ""
    pl_only: bool = False             # CI · DN 은 앞서 만들었고 이번에는 PL 만 만들었다


@dataclass
class FactoryResult:
    made: list[MadePo] = field(default_factory=list)
    checks: list[tuple[str, str]] = field(default_factory=list)    # (무엇, 이유)
    skipped: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    used: list[str] = field(default_factory=list)                  # 「만듦」으로 기록한 서류의 지문
    proposals: list["Proposal"] = field(default_factory=list)     # 공장코드표에 없는 품목 — 단서로 찾은 PO 후보(확인받아야 만든다)

    @property
    def state(self) -> str:
        if self.made and self.checks:
            return "일부만 만듦"
        if self.made:
            return DONE_STATE
        if self.checks:
            return CHECK
        return "건너뜀"


def _raw_field(path: Path, key: str) -> str:
    """읽기에 실패한 추출 JSON 에서 칸 하나만 느슨하게 꺼낸다(못 꺼내면 빈 글자)."""
    try:
        value = json.loads(Path(path).read_text(encoding="utf-8-sig")).get(key, "")
    except (OSError, ValueError, AttributeError):
        return ""
    return value.strip() if isinstance(value, str) else ""


def _raw_number(path: Path) -> str:
    return _raw_field(path, "번호")


def old_pl_note(number: str, missing) -> str:
    """옛 모양 공장 PL 추출 파일로 고객 PL 을 만들었을 때의 알림."""
    return (f"공장 PL {number} 의 추출 파일에 {' · '.join(missing)} 칸이 없어(옛 모양) 고객 PL 의 그 칸이 비었습니다. "
            "「CI DN 취소해 줘」 뒤 「공장 CI 왔어」로 PDF 를 처음부터 다시 읽혀 만드세요")


def _pl_parts(docs: list[FactoryDoc]) -> tuple[list[Package], "Totals | None"]:
    """PL 서류들의 짐과 합계(합계가 여럿이면 더함)."""
    packages = [p for d in docs if d.kind == "PL" for p in d.packages]
    pl_totals = [d.totals for d in docs if d.kind == "PL" and d.totals is not None]
    if not pl_totals:
        return packages, None
    return packages, Totals(sum(t.count for t in pl_totals), exact(lambda: sum((t.volume for t in pl_totals), Decimal(0))),
                            exact(lambda: sum((t.net for t in pl_totals), Decimal(0))),
                            exact(lambda: sum((t.gross for t in pl_totals), Decimal(0))))


def _differs_from_made(data: Path, latest: dict[str, dict], dn: FactoryDoc) -> list[str]:
    """이미 만든 번호에 늦게 온 DN: 앞서 그 번호로 만든 공장 CI 의 수량(추출 JSON 에서)과 DN 출하 수량이 다른 품목들.

    앞서 만든 CI 를 찾지 못하면(추출 파일이 없거나 DN 으로 만들었으면) 빈 목록 — 견줄 것이 없다.
    """
    olds: list[FactoryDoc] = []
    for rec in latest.values():
        if rec.get("상태") not in FINISHED or rec.get("종류") != "CI" or _key(rec.get("번호", "")) != _key(dn.number):
            continue
        try:
            found = _find_extraction(data, rec.get("원본파일", ""), rec.get("원본지문", ""))
            old = load_factory_doc(found) if found is not None else None
        except (OSError, ValueError, FactoryDocError):
            old = None
        if old is not None and old.kind == "CI" and old.fingerprint not in {o.fingerprint for o in olds}:
            olds.append(old)
    if not olds:
        return []
    cis, dns = _sum_lines(olds, "CI"), _sum_lines([dn], "DN")
    out = []
    for key in {**cis, **dns}:
        ci_qty, dn_qty = cis.get(key, ("", Decimal(0)))[1], dns.get(key, ("", Decimal(0)))[1]
        if ci_qty != dn_qty:
            out.append(f"{(cis.get(key) or dns.get(key))[0]} CI {_show(ci_qty)} · DN 출하 {_show(dn_qty)}")
    return out


ALREADY_MADE = "이미 만든 서류 — 기록을 채움"


def _journal_rows(data: Path, prints: set[str]) -> list[dict]:
    """출하기록에서 「공장서류」 칸에 이 지문들 가운데 하나라도 적힌 줄(앞 실행이 이 공장 서류로 만든 회차)."""
    if not prints:
        return []
    return [r for r in _ship_rows(data) if set((r.get("공장서류") or "").split()) & prints]


def _add_back(ledger: list[LedgerRow], journal: list[dict]) -> None:
    """앞 실행이 만든 출하를 PO누적 줄(메모리)에서 되돌려, 처음과 같은 PO 를 찾게 한다(다 출하해 남은 0 이 된 PO 도 찾음)."""
    back: dict[tuple[str, str], Decimal] = {}
    for r in journal:
        key = (r.get("PO번호", ""), part_key(r.get("파트넘버", "")))
        back[key] = exact(lambda: back.get(key, Decimal(0)) + Decimal(r.get("수량", "0") or "0"))
    for row in ledger:
        qty = back.get((row.po_no, part_key(row.part)))
        if qty:
            row.shipped = exact(lambda: row.shipped - qty)
            row.left = exact(lambda: row.left + qty)


def _pl_paths(data: Path, po_no: str, number: str) -> tuple[Path, Path]:
    stem = Path(PL_NAME.format(PO번호=safe_name(po_no), 번호=safe_name(number))).stem
    return made_path(data, f"{stem}.xlsx"), made_path(data, f"{stem}.pdf")


def _made_before(data: Path, journal: list[dict], plan: CustomerShipment, prints: list[str],
                 core: list[str]) -> "CidnResult | None":
    """이 PO 의 고객 CI · DN 을 앞 실행이 이 공장 서류로 이미 만들었으면(출하기록에 지문이 있음) 그 회차. 아니면 None.

    이미 만든 회차가 이번 출하와 맞지 않거나(수량 · CI · DN 서류가 다름) 파일이 없으면(취소하다 멈춤) CidnError — 다시 만들지 않는다.
    core: 이번 출하의 CI · DN 지문(PL 은 수량과 상관없어 뒤늦게 함께 넣어도 같은 출하로 본다).
    """
    mine = [r for r in journal if r.get("PO번호") == plan.po_no and set((r.get("공장서류") or "").split()) & set(prints)]
    if not mine:
        return None
    rounds = sorted({_round(r) for r in mine})
    where = f"PO {plan.po_no} {', '.join(f'{n}회차' for n in rounds)}"
    if len(rounds) != 1:
        raise CidnError(f"이 공장 서류로 만든 출하가 {where} 로 여럿 있어 어느 것인지 알 수 없습니다. 대표에게 알려 주세요")
    round_no = rounds[0]
    rows = [r for r in _ship_rows(data) if r.get("PO번호") == plan.po_no and _round(r) == round_no]
    tags = {t for r in rows for t in (r.get("공장서류") or "").split()}
    done: dict[str, Decimal] = {}
    for r in rows:
        key = part_key(r.get("파트넘버", ""))
        done[key] = exact(lambda: done.get(key, Decimal(0)) + Decimal(r.get("수량", "0") or "0"))
    want = {part_key(part): qty for part, qty in plan.quantities.items()}
    last = max((_round(r) for r in _ship_rows(data) if r.get("PO번호") == plan.po_no), default=0)
    if set(core) <= tags and done != want and round_no == last and set(done.items()) <= set(want.items()):
        state = round_file_state(data, rows)           # 그 회차 CI 파일과 견줘 기록하다 끊긴 회차인지 가린다(H1-4)
        tail = "이 공장 서류를 다시 넣어 주세요"
        if state == HALF:
            raise CidnError(half_round_text(plan.po_no, round_no, tail=tail))
        if state == UNKNOWN:     # PO누적은 보지 않는 판단이라 ledger-sync 로는 풀리지 않는다 — 취소 뒤 다시 넣기만 안내(J-I1)
            raise CidnError(unreadable_round_text(plan.po_no, round_no, made_path(data, rows[0].get("파일", "") or "?")))
    if not set(core) <= tags or done != want:
        raise CidnError(f"이 공장 서류로 앞서 만들다 멈춘 {where} 가 이번 서류와 맞지 않습니다(서류나 수량이 다름). "
                        "다시 만들지 않았습니다. 대표에게 알려 주세요")
    name = rows[0].get("파일", "")
    xlsx = made_path(data, name)
    pdf = xlsx.with_suffix(".pdf")
    missing = [p.name for p in (xlsx, pdf) if not name or not p.exists()]
    if missing:
        raise CidnError(f"이 공장 서류로 만든 {where} 가 출하기록에는 있는데 파일({', '.join(missing) or name})이 없습니다"
                        f"(취소하다 멈췄을 수 있음). 「PO번호 {plan.po_no} CI DN 취소해 줘」를 다시 한 뒤 이 서류를 다시 넣으세요")
    note = (f"{ALREADY_MADE}: 앞서 중간에 멈춘 {round_no}회차({xlsx.name})를 새로 만들지 않고 공장서류기록 · "
            f"{ACCUM_FILE} 만 마저 고쳤습니다")
    return CidnResult(xlsx, pdf, None, round_no, [note])


def apply_factory(repo: Path, extraction_paths: list[Path], now: datetime, chosen: str = "", match: bool = False,
                  picks: "dict[str, int] | None" = None) -> FactoryResult:
    """이번에 들어온 공장 서류 추출 JSON 모두로 고객 CI · DN 을 만들고 PO누적을 고친다.

    chosen: 품목이 열린 PO 둘 이상에 있어 멈췄을 때 사용자가 고른 PO(그 품목의 후보일 때만 쓴다).
    match: 공장코드표에 없는 품목을, 사용자가 확인한 PO(chosen)에 단서로 맞춰 만든다(설계 25절). picks 는 공장코드 → PO 줄 번호.
    """
    data = data_folder(repo)
    locked = [name for name, path in ((ACCUM_FILE, ledger_path(data)), (SHIP_FILE, data / SHIP_FILE),
                                      (FACTORY_RECORD, data / FACTORY_RECORD))
              + (((FACTORY_FILE, data / FACTORY_FILE),) if match else ()) if is_locked(path)]
    if locked:
        raise FactoryDocError(f"엑셀에 열려 있어 아무것도 바꾸지 않았습니다: {', '.join(locked)}. 닫고 다시 하세요")
    result = FactoryResult()
    latest = latest_records(data)

    def record(doc: FactoryDoc, state: str, po_no: str = "", reason: str = "", rounds: str = "") -> None:
        append_record(data, {"처리일시": _stamp(now), "원본파일": doc.source, "원본지문": doc.fingerprint, "종류": doc.kind,
                             "번호": doc.number, "상태": state, "PO번호": po_no, "사유": reason, "회차": rounds})

    def check(docs: list[FactoryDoc], reason: str) -> None:
        for doc in docs:
            record(doc, CHECK, reason=reason)
        result.checks.append((", ".join(dict.fromkeys(f"{d.kind} {d.number}" for d in docs)), reason))

    docs: list[FactoryDoc] = []
    seen: set[str] = set()
    bad_numbers: set[str] = set()      # 서류 하나라도 읽지 못한 번호
    unknown_bad = False                # 번호도 알 수 없는 읽기 실패가 있음
    pl_failed: set[str] = set()        # 공장 PL 만 읽지 못한 번호(고객 CI · DN 은 막지 않는다)
    pl_note = "고객 PL 은 만들지 않았습니다(같은 번호의 고객 CI · DN 은 따로 만듭니다). 고친 뒤 이 PL 을 다시 넣으면 PL 만 만듭니다"
    for path in extraction_paths:
        number, kind = _raw_number(Path(path)), _raw_field(Path(path), "종류")
        try:
            doc = load_factory_doc(Path(path))
        except FactoryDocUnreadable as e:
            reason = str(e) + (f". {pl_note}" if kind == "PL" else "")
            append_record(data, {"처리일시": _stamp(now), "원본파일": e.source, "원본지문": e.fingerprint,
                                 "종류": kind if kind in KINDS else "", "번호": number, "상태": CHECK, "사유": reason})
            result.checks.append((e.source, reason))
            if kind == "PL":
                pl_failed.add(_key(number))
            elif number:
                bad_numbers.add(_key(number))
            else:
                unknown_bad = True
            continue
        except FactoryDocError as e:
            reason = str(e) + (f". {pl_note}" if kind == "PL" else "")
            result.checks.append((_raw_field(Path(path), "원본파일") or Path(path).name, reason))   # 지문을 믿을 수 없어 기록하지 않는다
            if kind == "PL":
                pl_failed.add(_key(number))
            elif number:
                bad_numbers.add(_key(number))
            else:
                unknown_bad = True
            continue
        if doc.fingerprint in seen:
            continue
        seen.add(doc.fingerprint)
        if latest.get(doc.fingerprint, {}).get("상태") in FINISHED:
            result.skipped.append(f"{doc.kind} {doc.number} ({doc.source})")
            continue
        docs.append(doc)

    # 고객 CI · DN 을 이미 만든 번호: 공장 서류로 만든 것(PO번호가 적힌 「만듦」)과 손으로 만든 것(「손으로 처리함」)
    made_numbers = {_key(row.get("번호", "")) for row in latest.values() if row.get("번호") and
                    ((row.get("상태") == DONE_STATE and row.get("PO번호")) or row.get("상태") == HAND)}
    new_kinds: dict[str, set[str]] = {}
    for doc in docs:
        new_kinds.setdefault(_key(doc.number), set()).add(doc.kind)
    pl_only: dict[str, list[FactoryDoc]] = {}     # CI · DN 을 이미 만든 번호에 PL 만 새로 들어온 것
    kept: list[FactoryDoc] = []
    for doc in docs:
        if unknown_bad:
            check([doc], "번호를 알 수 없는 서류를 읽지 못해 이번에는 아무것도 만들지 않았습니다. 그 서류를 고친 뒤 이번 서류를 모두 함께 다시 하세요")
        elif _key(doc.number) in bad_numbers:
            check([doc], f"번호 {doc.number} 의 다른 서류를 읽지 못해 이 번호는 만들지 않았습니다. 고친 뒤 같은 번호 서류를 모두 함께 다시 하세요")
        elif _key(doc.number) in made_numbers and new_kinds[_key(doc.number)] == {"PL"}:
            pl_only.setdefault(_key(doc.number), []).append(doc)
        elif _key(doc.number) in made_numbers:
            reason = f"번호 {doc.number} 는 이미 고객 CI · DN 을 만들었습니다. 이 서류로는 다시 만들지 않았습니다"
            different = _differs_from_made(data, latest, doc) if doc.kind == "DN" else []
            if different:     # 앞서 만든 CI 와 수량이 다르면 사람이 봐야 한다. 대기 목록에 남긴다
                reason += (". 앞서 만든 공장 CI 의 수량과 이 DN 의 출하 수량이 다릅니다: " + "; ".join(different)
                           + ". 고객 CI · DN 이 맞는지 확인하세요(맞으면 factory-done 으로 이 DN 을 「손으로 처리함」 기록)")
                record(doc, CHECK, reason=reason)
            else:
                record(doc, DONE_STATE, reason=reason)     # 기록해 두어 대기 목록에 계속 나오지 않게 한다
            result.checks.append((f"{doc.kind} {doc.number}", reason))
        else:
            kept.append(doc)
    docs = kept

    # 앞 실행이 이 서류들로 고객 CI · DN 과 출하기록까지 만들고 공장서류기록을 쓰기 전에 꺼졌으면(검증2 F1),
    # 출하기록 「공장서류」 칸에 이 서류들의 지문이 남아 있다. 그 출하는 다시 만들지 않고 기록만 채운다.
    journal = _journal_rows(data, {d.fingerprint for d in docs})
    for po_no in dict.fromkeys(r.get("PO번호", "") for r in journal):
        try:                                           # 앞 실행이 PO누적을 고치기 전에 꺼졌을 수 있다. 출하기록대로 먼저 맞춘다
            resync_po(data, now, po_no)
        except Exception:
            pass                                       # 아래에서 그 PO 를 마무리할 때 다시 맞추고 알린다
    factory = load_factory(data / FACTORY_FILE)
    ledger = read_ledger(data)
    _add_back(ledger, journal)

    def pl_alone(group: list[FactoryDoc]) -> None:
        """CI · DN 은 앞서 만든 번호의 PL 만 들어왔을 때: 고객 PL 만 만든다(CI · DN · PO누적은 그대로)."""
        number, key = group[0].number, _key(group[0].number)
        mine = [r for r in latest.values() if r.get("상태") == DONE_STATE and _key(r.get("번호", "")) == key and r.get("종류") in ("CI", "DN")]
        pos = list(dict.fromkeys(p.strip() for r in mine for p in r.get("PO번호", "").split(",") if p.strip()))
        if len(pos) != 1:
            check(group, f"번호 {number} 의 고객 CI · DN 이 어느 PO 로 만들어졌는지 하나로 정할 수 없어 고객 PL 을 만들지 않았습니다")
            return
        po_no = pos[0]
        # 그 번호의 CI · DN 을 만든 회차(공장서류기록의 회차 칸). 옛 기록이라 회차가 없을 때만 마지막 회차로 본다
        own = {r for rec in mine for p, r in _rounds(rec.get("회차", "")) if p == po_no}
        if len(own) > 1:
            check(group, f"번호 {number} 의 고객 CI · DN 이 PO {po_no} 의 여러 회차({', '.join(map(str, sorted(own)))})에 걸려 "
                         "어느 회차의 PL 인지 정할 수 없어 고객 PL 을 만들지 않았습니다")
            return
        round_no = own.pop() if own else shipped_so_far(data, po_no)[1]
        if round_no < 1:
            check(group, f"PO {po_no} 의 출하기록이 없어 어느 회차의 PL 인지 알 수 없습니다. 고객 PL 을 만들지 않았습니다")
            return
        olds: list[FactoryDoc] = []
        for r in mine:                                   # 앞서 만든 CI · DN 서류에서 품목을 알아낸다(못 찾으면 품목 칸은 빈 글자)
            try:
                found = _find_extraction(data, r.get("원본파일", ""), r.get("원본지문", ""))
                old = load_factory_doc(found) if found is not None else None
            except (OSError, ValueError, FactoryDocError):
                old = None
            if old is not None and old.fingerprint not in {o.fingerprint for o in olds}:
                olds.append(old)
        try:
            base = group_number(olds) if olds else None
        except FactoryDocError:
            base = None
        packages, totals = _pl_parts(group)
        if not packages:
            check(group, f"번호 {number} 의 PL 에 짐 정보가 없어 고객 PL 을 만들지 않았습니다")
            return
        ship_from = next((d.ship_from for d in group if d.ship_from), "")
        shipment = Shipment(number, base.factory_order if base else "", base.lines if base else {}, packages, totals,
                            base.date if base else "", ship_from)
        try:
            pls = make_pl(Path(repo), CustomerShipment(po_no, {}, [shipment]), factory, round_no)
            xlsx, pdf = pls[0]
        except Exception as e:      # PL 은 덤이라 어떤 실패도 CI · DN 기록을 막지 않는다
            check(group, f"고객 PL 을 만들지 못했습니다: {e}")
            return
        for doc in group:
            record(doc, DONE_STATE, po_no, "CI · DN 은 앞서 만들었고 고객 PL 만 만들었습니다", f"{po_no}:{round_no}")
            result.used.append(doc.fingerprint)
        missing = tuple(dict.fromkeys(k for d in group for k in d.missing))
        notes = [old_pl_note(number, missing)] if missing else []
        result.made.append(MadePo(po_no, "", "", round_no, {}, notes, xlsx.name, pdf.name, True))

    for group in pl_only.values():
        pl_alone(group)
    work: list[tuple[Shipment, list[FactoryDoc], list[_Hit]]] = []
    grouped: list[tuple[Shipment, list[FactoryDoc]]] = []
    for group in docs_by_number(docs).values():
        try:
            grouped.append((group_number(group), group))
        except FactoryDocError as e:
            check(group, str(e))
    table, learned, held, direct, fixed = _match_unknown(data, grouped, factory, ledger, chosen, match, picks or {}, result)
    for shipment, group in grouped:
        if id(shipment) in held:
            check(group, held[id(shipment)])
            continue
        try:
            work.append((shipment, group, _resolve(shipment, table, ledger, chosen, direct.get(id(shipment)))))
        except FactoryDocError as e:
            check(group, str(e))
    while work:                                       # 합쳐 보면 남은 수량 · 10줄을 넘는 PO 는 그 PO 에 걸친 출하를 모두 뺀다
        plans, errors = _combine([(s, h) for s, _, h in work])
        if not errors:
            break
        keep = []
        for shipment, group, hits in work:
            bad = [errors[hit.row.po_no] for hit in hits if hit.row.po_no in errors]
            if bad:
                check(group, bad[0])
            else:
                keep.append((shipment, group, hits))
        work = keep
    else:
        plans = []

    has_pl = {id(s): any(d.kind == "PL" for d in g) for s, g, _ in work}
    po_count: dict[int, int] = {}
    for plan in plans:
        for s in plan.shipments:
            po_count[id(s)] = po_count.get(id(s), 0) + 1
    pl_problem: dict[int, str] = {}                  # 공장 PL 이 있는데 고객 PL 을 못 만든 출하 → 이유
    made_by: dict[int, list[str]] = {id(s): [] for s, _, _ in work}
    rounds_by: dict[int, list[str]] = {id(s): [] for s, _, _ in work}     # 이 출하로 만든 「PO번호:회차」
    failed_by: dict[int, list[str]] = {id(s): [] for s, _, _ in work}
    group_of = {id(s): g for s, g, _ in work}
    waiting = dict(po_count)                         # 출하마다 아직 해 보지 않은 PO 수. 0 이 되면 그 출하의 서류를 바로 기록한다
    finished: set[int] = set()

    def finish(shipment: Shipment) -> None:
        """그 출하의 PO 를 모두 해 봤으면 공장 서류를 기록한다(뒤 PO 에서 무슨 일이 나도 만든 CI 의 서류가 대기로 돌아오지 않게)."""
        if id(shipment) in finished:
            return
        finished.add(id(shipment))
        group = group_of[id(shipment)]
        made_pos, failed = made_by[id(shipment)], failed_by[id(shipment)]
        if made_pos:
            reason = ("고객 CI · DN 을 만들었습니다" + (f". 못 만든 것: {'; '.join(failed)} (cidn 명령으로 손으로 만드세요)" if failed else ""))
            for doc in group:
                if doc.kind == "PL" and id(shipment) in pl_problem:      # 고객 PL 을 못 만들었으면 그 PL 은 다시 넣을 수 있게 남긴다
                    record(doc, CHECK, ", ".join(made_pos), pl_problem[id(shipment)])
                    continue
                record(doc, DONE_STATE, ", ".join(made_pos), reason, ", ".join(rounds_by[id(shipment)]))
                result.used.append(doc.fingerprint)
                drop_reading(data, doc.fingerprint)
        else:
            for doc in group:
                record(doc, CHECK, reason="; ".join(failed))

    def tried(plan: CustomerShipment) -> None:
        for shipment in plan.shipments:
            waiting[id(shipment)] -= 1
            if waiting[id(shipment)] <= 0:
                finish(shipment)

    for plan in plans:
        prints = list(dict.fromkeys(d.fingerprint for s in plan.shipments for d in group_of[id(s)]))
        core = [d.fingerprint for s in plan.shipments for d in group_of[id(s)] if d.kind != "PL"]
        recovered = False
        try:
            found = _made_before(data, journal, plan, prints, core)
            if found is not None:
                made, recovered = found, True
            else:
                made = make_cidn(Path(repo), plan.po_no, plan.quantities, now, sync_ledger=False, factory_prints=prints)
        except Exception as e:       # CidnError 밖의 뜻밖의 오류(추출 파일 등)도 그 PO 만 확인필요로 두고 다른 PO 는 이어 간다
            for shipment in plan.shipments:
                failed_by[id(shipment)].append(f"PO {plan.po_no}: {e}")
            result.checks.append((f"PO {plan.po_no} (공장 번호 {', '.join(s.number for s in plan.shipments)})", str(e)))
            tried(plan)
            continue
        for shipment in plan.shipments:
            made_by[id(shipment)].append(plan.po_no)
            rounds_by[id(shipment)].append(f"{plan.po_no}:{made.round_no}")
        days = [s.date for s in plan.shipments if s.date]
        orders = [s.factory_order for s in plan.shipments if s.factory_order]
        learn_notes: list[str] = []
        taught: dict = {}
        if learned.get(plan.po_no):                    # 확인받은 짝을 공장코드표에 배워 둔다(설계 25절). 실패해도 만든 서류는 그대로
            try:
                learn_notes, taught = _learn(data, now, plan.po_no, learned[plan.po_no])
            except Exception as e:
                shown = ", ".join(f"{pair.part} → {pair.code}" for pair, _ in learned[plan.po_no])
                learn_notes = [f"고객 CI · DN 은 만들었지만 공장코드표에 짝을 넣지 못했습니다({e}): {shown}. 이 짝을 공장코드로 넣으세요(factory-add)"]

        other = fixed.get(plan.po_no, [])              # 표와 다른 코드: 표는 그대로 두고 PO누적의 그 줄에만 적는다(설계 25.11)
        for pair in other:
            learn_notes.append(f"{pair.part} 는 {'공장코드표' if pair.where == '표' else pair.where}에 {pair.old} 로 적혀 있는데 이 공장 서류는 "
                               f"{pair.code} 입니다. 표는 그대로 두고 PO누적의 PO {plan.po_no} {pair.line}번 줄에만 {pair.code} 로 적었습니다")

        def touch(row: LedgerRow, quantities=plan.quantities, days=days, orders=orders, taught=taught, other=other) -> None:
            if row.part in quantities:                 # 이번 출하 품목: 마지막 출하 = 공장 DN 날짜, 공장 PO 번호
                if days:
                    row.last_ship = max(days)
                if orders:
                    row.factory_order = orders[-1]
            pair = taught.get(part_key(row.part))
            if pair is not None and not str(row.factory or "").strip():
                row.factory, row.spec = pair.code, pair.spec
            for one in other:                          # 공장 서류가 정본이다 — 미리 채운 옛 코드를 실제로 온 코드로 바꾼다
                if row.line == one.line and row.part == one.part:
                    row.factory, row.spec = one.code, one.spec

        entry = MadePo(plan.po_no, made.xlsx.name, made.pdf.name, made.round_no, {}, list(made.notes) + learn_notes)
        if taught:                                     # 키인 파일의 「공장코드 없음」 칸도 채운다
            try:
                from workroom.keyin import fill_factory
                from workroom.process import keyin_path
                if keyin_path(data, plan.po_no).exists():
                    fill_factory(keyin_path(data, plan.po_no), load_factory(data / FACTORY_FILE), data / "백업", now)
            except Exception as e:
                entry.notes.append(f"키인 파일의 공장코드 칸은 채우지 못했습니다({e})")
        try:      # 출하 · 남은 수량 · 상태는 출하기록(정본)대로 다시 계산한다
            rows = resync_po(data, now, plan.po_no, touch=touch)
            entry.left = {row.part: row.left for row in rows if row.left > 0}
        except Exception as e:
            entry.notes.append(f"고객 CI · DN 은 만들었지만 {ACCUM_FILE} 를 고치지 못했습니다({e}). {sync_hint(plan.po_no)}"
                               " 마지막 출하 · 공장 PO 번호 칸은 비어 있을 수 있습니다")
        with_pl = [s for s in plan.shipments if has_pl.get(id(s))]
        usable = []
        for s in with_pl:
            if po_count[id(s)] > 1:
                pl_problem[id(s)] = f"번호 {s.number} 는 PO 가 둘 이상이라 짐을 PO 별로 나눌 수 없어 고객 PL 을 만들지 않았습니다"
            elif not s.packages:
                pl_problem[id(s)] = f"번호 {s.number} 의 PL 에 짐 정보가 없어 고객 PL 을 만들지 않았습니다"
            else:
                usable.append(s)
        if usable:
            try:
                targets = [_pl_paths(data, plan.po_no, s.number) for s in usable]
                if recovered and all(x.exists() and p.exists() for x, p in targets):
                    pls = targets                         # 앞 실행이 고객 PL 까지 만들었다
                else:
                    if recovered:                         # 앞 실행이 PL 을 만들다 꺼져 남은 반쪽 파일은 백업으로 옮기고 다시 만든다
                        for path in (p for pair in targets for p in pair if p.exists()):
                            backup_copy(path, data / "백업", now)
                            path.unlink()
                    pls = make_pl(Path(repo), CustomerShipment(plan.po_no, plan.quantities, usable), factory, made.round_no)
                entry.pl_xlsx = ", ".join(x.name for x, _ in pls)
                entry.pl_pdf = ", ".join(p.name for _, p in pls)
                for s in usable:
                    if s.old_pl:
                        entry.notes.append(old_pl_note(s.number, s.old_pl))
                skipped_pl = [s.number for s in plan.shipments if not has_pl.get(id(s))]
                if skipped_pl:
                    entry.notes.append(f"번호 {', '.join(skipped_pl)} 는 공장 PL 이 없어 고객 PL 에 넣지 않았습니다")
            except Exception as e:      # PL 은 덤이라 어떤 실패도 CI · DN 기록을 막지 않는다
                for s in usable:
                    pl_problem[id(s)] = f"고객 PL 을 만들지 못했습니다: {e}"
        for s in with_pl:
            if id(s) in pl_problem:
                entry.notes.append(pl_problem[id(s)] + ". 고객 CI · DN 은 만들었습니다. 고친 뒤 같은 PL 을 다시 넣으면 PL 만 만듭니다")
        for s in plan.shipments:
            if _key(s.number) in pl_failed:
                entry.notes.append(f"번호 {s.number} 의 공장 PL 을 읽지 못해 고객 PL 은 만들지 않았습니다. 고객 CI · DN 은 만들었습니다. "
                                   "고친 뒤 같은 PL 을 다시 넣으면 PL 만 만듭니다")
        result.made.append(entry)
        tried(plan)

    for shipment, _, _ in work:                       # 어느 PO 에도 걸리지 않은 출하(남은 것)
        finish(shipment)
    for print_ in result.used:                        # PL 만 만든 서류 등(지우기는 여러 번 해도 같다)
        drop_reading(data, print_)
    return result
