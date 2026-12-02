"""T&C이력 폴더로 예전 PO 찾기 · 등록(설계 24.10).

프로그램을 쓰기 전에 받은 PO 는 PO누적에 없어, 공장 CI 가 와도 고객 CI · DN · PL 을 만들 수 없다.
그때 공장코드 → (공장코드표) → 품목코드로 바꿔 T&C 이력에서 그 PO 를 찾고, 사람이 맞다고 하면
PO누적에 올린다. 등록한 PO 는 다음부터 PO누적에서 바로 찾는다.

T&C 이력 파일은 친구가 회사 공용 폴더에서 `T&C이력` 폴더로 복사해 둔 것이다. 읽기만 하고 고치지 않는다.
"""
import hashlib
import io
import json
import re
import tempfile
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, Inexact
from pathlib import Path

import openpyxl

from workroom.factory_codes import FACTORY_FILE, FactoryError, factory_for, load_factory
from workroom.markup import item_code, part_key
from workroom.extraction import ExtractionError, Unreadable, load_extraction
from workroom.numbers import EXCEL_DIGITS, exact, show_money, significant_digits
from workroom.po_ledger import OPEN, LedgerRow, read_ledger, update_ledger
from workroom.records import SUCCESS, append_record, context_prints, po_key, success_by_po, work_names

HISTORY_DIR = "T&C이력"
SOURCE_PREFIX = "T&C이력 "     # 처리기록 · 추출 JSON 의 원본파일(PDF 가 아님)
NEED = ("Customer Name", "Customer PO Num", "ITEM CODE", "q'ty")
AMOUNT_HEAD = re.compile(r"^Revenue Base Amt\(\s*([A-Za-z]{3})\s*\)$")   # 묶음마다 PO 의 통화(KRW · USD …)가 들어간다
ZERO_NOTE = "품목코드 칸이 숫자라 앞자리 0 이 빠졌을 수 있음"
# 글자 칸의 숫자: 콤마 없이 쓰거나, 콤마를 세 자리마다 쓰고 소수점은 점(1,234.56). 그 밖(1.234,56 · 12,34 · 1e5)은 애매하다
_PLAIN_NUMBER = re.compile(r"-?(\d+|[1-9]\d{0,2}(,\d{3})+)(\.\d+)?")   # 0,500 은 천 단위가 아님(소수 콤마일 수 있다)
_NUMBER_LIKE = re.compile(r"-?[\d.,\s]*\d[\d.,\s]*")
_THOUSANDS_LOOKALIKE = re.compile(r"-?[1-9]\d{0,2}\.\d{3}")   # 1.234 : 천 단위 점(1234)인지 소수(1.234)인지 알 수 없다


class HistoryError(Exception):
    """T&C 이력으로 찾거나 등록할 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass
class HistoryLine:
    part: str        # T&C 의 ITEM CODE(품목코드) 글자 그대로
    desc: str
    qty: Decimal
    amount: Decimal  # Revenue Base Amt(통화) — 고객 금액(부가세 없음)
    numeric: bool = False   # 품목코드 칸이 엑셀 숫자였다(앞자리 0 이 빠졌을 수 있다)


@dataclass
class HistoryPo:
    po_no: str
    customer: str
    date: "date | None"
    site: str
    eopf: str
    sheet: str
    row: int
    lines: list[HistoryLine] = field(default_factory=list)
    problems: list[str] = field(default_factory=list)   # 정확한 수량 · 금액을 알 수 없는 줄(있으면 등록하지 않는다)
    currency: str = "KRW"   # 그 묶음 머리글 Revenue Base Amt(통화) 의 통화


def latest_history_file(data: Path) -> Path | None:
    """T&C이력 폴더의 엑셀 가운데 가장 최근에 바뀐 것(열린 표시 ~$ 파일은 뺀다). 없으면 None."""
    folder = Path(data) / HISTORY_DIR
    if not folder.is_dir():
        return None
    files = [p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm") and not p.name.startswith("~$")]
    return max(files, key=lambda p: p.stat().st_mtime) if files else None


def _text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def _amount_column(row) -> "tuple[int, str] | None":
    """머리글 줄에서 Revenue Base Amt(통화) 칸의 위치와 통화. 없으면 None."""
    for i, value in enumerate(row):
        found = AMOUNT_HEAD.match(_text(value))
        if found:
            return i, found.group(1).upper()
    return None


def _number(value) -> "Decimal | None | str":
    """칸의 수. 비었으면 None, 정확한 값을 알 수 없으면(글자 · 소수 끝이 지저분한 실수 · 애매한 표기) 그 까닭 글.

    글자 칸은 1234.56 · 1,234.56 모양만 받는다. 1.234,56 처럼 기호가 섞이면 조용히 바꾸지 않고 까닭 글을 돌려준다
    (그 PO 는 problems 에 남아 등록하지 않는다).
    """
    if value is None or (isinstance(value, str) and not value.strip()):
        return None
    if isinstance(value, bool):
        return f"'{value}' 가 숫자가 아님"
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        if not value.is_integer():
            return f"'{value}' 가 정수가 아니라 정확한 값을 알 수 없음"
        return Decimal(int(value))
    text = str(value).strip()
    if not _PLAIN_NUMBER.fullmatch(text):
        if _NUMBER_LIKE.fullmatch(text):
            return f"'{value}' 는 숫자 표기가 애매해(천 단위 · 소수점 기호가 섞임) 정확한 값을 알 수 없음"
        return f"'{value}' 가 숫자가 아님"
    if "," not in text and _THOUSANDS_LOOKALIKE.fullmatch(text):
        return f"'{value}' 는 숫자 표기가 애매해(점이 천 단위인지 소수점인지 알 수 없음) 정확한 값을 알 수 없음"
    return Decimal(text.replace(",", ""))


_DAY_TEXT = re.compile(r"(\d{4})[-./]?(\d{2})[-./]?(\d{2})")


def _day(value) -> "date | None":
    """날짜 칸: 엑셀 날짜, 또는 숫자 · 글자로 적힌 YYYYMMDD · YYYY-MM-DD · YYYY.MM.DD. 그 밖은 날짜 없음."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    found = _DAY_TEXT.fullmatch(str(value).strip())
    if not found:
        return None
    try:
        return date(int(found.group(1)), int(found.group(2)), int(found.group(3)))
    except ValueError:
        return None


def read_history(path: Path) -> list[HistoryPo]:
    """T&C 이력의 모든 시트에서 PO 묶음을 읽는다.

    고객 이름과 PO번호가 함께 적힌 줄이 PO 의 첫 줄이고, 고객 이름이 빈 줄은 바로 위 PO 의 다음 줄이다(PO번호 칸에 설명 글이
    적힌 줄도 있다). 중간에 다시 나오는 머리글 줄과 TOTAL 줄에서 PO 가 끝난다. 수량 · 금액이 빈 줄은 품목이 아닌 메모로 보고
    건너뛰고, 정확한 값을 알 수 없는 줄은 그 PO 의 problems 에 적는다(등록하지 않는다). 파일은 고치지 않는다.

    품목 줄을 소리 없이 빠뜨리지 않는다(11-24 실제 이력 대조): 머리글 · TOTAL 뒤에 PO번호 · 고객 이름 없이 먼저 나온 품목 줄은
    다음 PO 의 앞줄로 붙이고, 첫 줄에 고객 이름이 빈 PO 도 남긴다. 둘 다 어느 PO 것인지 · 누구 것인지 확실하지 않으므로
    problems 에 적어 등록하지 않는다(공장코드 목록에는 그 품목이 나온다).
    """
    try:
        wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), data_only=True, read_only=True)
    except Exception as e:
        raise HistoryError(f"T&C 이력 파일 {Path(path).name} 를 열지 못했습니다: {e}") from None
    found: list[HistoryPo] = []
    try:
        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            head_at = next((i for i, r in enumerate(rows[:10])
                            if all(n in [_text(v) for v in r] for n in NEED) and _amount_column(r)), None)
            if head_at is None:
                continue
            head = [_text(v) for v in rows[head_at]]
            at = {name: head.index(name) for name in head if name}
            amount_at, currency = _amount_column(rows[head_at])

            def cell(r, name):
                i = at.get(name)
                return r[i] if i is not None and i < len(r) else None

            current: HistoryPo | None = None
            orphans: list[HistoryLine] = []                         # PO 첫 줄보다 먼저 나온 품목 줄
            orphan_rows: list[int] = []
            for no, r in enumerate(rows[head_at + 1:], start=head_at + 2):
                po = _text(cell(r, "Customer PO Num"))
                customer = _text(cell(r, "Customer Name"))
                part = _text(cell(r, "ITEM CODE"))
                if po == "Customer PO Num" or part == "ITEM CODE" or (po and "TOTAL" in po.upper()):
                    current = None                                  # 다시 나온 머리글 · 합계 줄
                    orphans, orphan_rows = [], []
                    again = _amount_column(r)
                    if again is not None and again[0] == amount_at:  # 붙여 넣은 다음 묶음의 통화(달러 PO 묶음 등)
                        currency = again[1]
                    continue
                if po and (customer or current is None):
                    current = HistoryPo(po, customer, _day(cell(r, "YYYYMMDD")), _text(cell(r, "PJT/USD")),
                                        _text(cell(r, "eOPF")), ws.title, no, currency=currency)
                    found.append(current)
                    if not customer:
                        current.problems.append(f"{ws.title} {no}번째 줄: PO 첫 줄에 고객 이름이 비어 있어 누구의 PO 인지 확실하지 않습니다"
                                                "(T&C 이력의 고객 이름을 채운 뒤 다시 하세요)")
                    if orphans:
                        current.lines[:0] = orphans
                        current.problems.append(f"{ws.title} {', '.join(map(str, orphan_rows))}번째 줄: PO번호 · 고객 이름이 없는 품목 줄이 "
                                                "이 PO 첫 줄보다 먼저 있어 이 PO 것인지 확실하지 않습니다(T&C 이력을 확인해 주세요)")
                        orphans, orphan_rows = [], []
                if not part:
                    continue
                qty = _number(cell(r, "q'ty"))
                amount = _number(r[amount_at] if amount_at < len(r) else None)
                if qty is None or amount is None:
                    continue                                        # 수량이나 금액이 빈 줄: 품목이 아닌 메모
                if (isinstance(qty, str) or isinstance(amount, str)) and current is None:
                    continue                                        # PO 첫 줄 전의 알 수 없는 줄(다음 PO 에 붙일 값이 없다)
                if isinstance(qty, str) or isinstance(amount, str):
                    current.problems.append(f"{ws.title} {no}번째 줄({part}): " + "; ".join(
                        f"{name} {why}" for name, why in (("수량", qty), ("금액", amount)) if isinstance(why, str)))
                    continue
                raw_part = cell(r, "ITEM CODE")
                line = HistoryLine(part, _text(cell(r, "Item Description")), qty, amount,
                                   isinstance(raw_part, (int, float)) and not isinstance(raw_part, bool))
                if current is None:                                 # 아직 PO 첫 줄 전 — 다음 PO 에 붙인다
                    orphans.append(line)
                    orphan_rows.append(no)
                else:
                    current.lines.append(line)
    finally:
        wb.close()
    return [p for p in found if p.lines or p.problems]     # 줄이 모두 애매한 PO 도 남겨 등록 때 까닭을 알린다


@dataclass
class CustomerName:
    name: str
    count: int
    last: "date | None"


def customer_names(pos: list[HistoryPo]) -> list[CustomerName]:
    """T&C 이력의 고객 이름(글자 그대로)마다 PO 수와 마지막 날짜. 마지막 날짜가 최근인 것부터(설계 24.14).

    처음 보는 고객의 영어 이름을 고를 때, 회사가 이미 써 온 이름이 있는지 보려고 쓴다.
    """
    seen: dict[str, CustomerName] = {}
    for po in pos:
        name = " ".join(po.customer.split())
        if not name:
            continue
        item = seen.setdefault(name, CustomerName(name, 0, None))
        item.count += 1
        if po.date is not None and (item.last is None or po.date > item.last):
            item.last = po.date
    return sorted(seen.values(), key=lambda c: (c.last or date.min, c.count), reverse=True)


def _keys(part: str, numeric: bool = False, lengths: "set[int] | frozenset[int]" = frozenset()) -> set[str]:
    """T&C 품목 칸 글자에서 비교 열쇠들(「코드 -- 공장번호」처럼 덧붙인 글이 있어도 코드를 찾는다).

    칸이 엑셀 숫자였으면 앞자리 0 이 빠졌을 수 있어, 찾는 숫자 코드의 길이(lengths)만큼 0 을 채운 열쇠도 더한다.
    """
    keys = {item_code(part)}
    keys.update(part_key(t) for t in re.split(r"[\s\-]+", part) if t)
    if numeric and part.isdigit():
        keys.update(part.zfill(n) for n in lengths if n > len(part))
    return {k for k in keys if k}


def zero_warning(pos: list[HistoryPo]) -> str:
    """품목코드 칸이 숫자인 PO 가 있으면 알림 글(없으면 빈 글자)."""
    names = list(dict.fromkeys(p.po_no for p in pos if any(line.numeric for line in p.lines)))
    if not names:
        return ""
    return (f"주의: {', '.join(names)} 의 {ZERO_NOTE}. 앞자리 0 을 채워 맞춰 봤습니다. "
            "T&C 이력 파일의 그 칸을 원본 품목코드와 대조하세요")


def find_candidates(pos: list[HistoryPo], needs: dict, registered: set[str]) -> list[HistoryPo]:
    """needs(품목코드 → 이번 출하 수량)를 모두 담고 수량이 넉넉한 PO. registered(po_key)는 뺀다. 날짜 순.

    열쇠는 품목코드 하나이거나, 공장코드 하나에 이어진 품목코드가 여럿이면 그 묶음(tuple, 하나만 맞으면 됨).
    """
    want = [(tuple(item_code(c) for c in (code if isinstance(code, tuple) else (code,))), qty) for code, qty in needs.items()]
    lengths = {len(k) for keys, _ in want for k in keys if k.isdigit()}
    hits = []
    for po in pos:
        if po_key(po.po_no) in registered:
            continue
        have: dict[str, Decimal] = {}
        for line in po.lines:
            for key in _keys(line.part, line.numeric, lengths):
                have[key] = exact(lambda: have.get(key, Decimal(0)) + line.qty)
        if all(any(have.get(key, Decimal(0)) >= qty for key in keys) for keys, qty in want):
            hits.append(po)
    hits.sort(key=lambda p: (p.date or date.min, p.po_no))
    return hits     # 품목코드 칸이 숫자인 PO 의 알림은 zero_warning(hits) 로 명령 쪽에서 찍는다


def _seat(free: list, sure: list, lengths) -> bool:
    """표가 아는 품목들(sure: (품목코드 열쇠들, 수량))을 PO 의 서로 다른 줄에 하나씩 앉힐 수 있는지. 차례를 바꿔 가며 본다."""
    if not sure:
        return True
    keys, qty = sure[0]
    for line in free:
        if line.qty == qty and _keys(line.part, line.numeric, lengths) & set(keys):
            if _seat([other for other in free if other is not line], sure[1:], lengths):
                return True
    return False


def guess_candidates(pos: list[HistoryPo], lines: dict, known: dict, order_date: str, registered: set[str]) -> list[HistoryPo]:
    """공장코드표에 없는 공장코드가 섞인 공장 서류에 **수량으로** 들어맞는 PO 들(설계 「T&C 이력으로 추정」). 가장 그럴듯한 것이 맨 앞.

    lines: 공장코드 → 이번 출하 수량(같은 공장코드는 이미 더한 것). known: 공장코드표에 있는 공장코드 → 그 품목코드들(하나만 맞으면 됨).
    후보는 모두 맞아야 한다: ① registered(po_key)에 없다 ② 품목 가짓수 = PO 의 줄 수이고 수량들을 늘어놓으면 꼭 같다(일부 출하는
    추정하지 않는다 — 대표 결정) ③ 표에 있는 공장코드는 그 품목코드 · 수량의 줄이 PO 에 있다 ④ PO 날짜와 공장 주문일을 둘 다 알면
    PO 날짜가 공장 주문일과 같거나 앞이다(order_date — 부르는 쪽이 공장 주문일을 모르면 출하일을 준다: 출하한 뒤에 받은 PO 일 수는 없다).
    차례: 날짜가 있는 PO 를 늦은 날짜부터(공장 주문일에 가장 가까운 앞 날짜가 맨 앞), 날짜 모르는 PO 는 뒤. 같으면 PO번호 순.
    """
    want = sorted(lines.values())
    ordered = _day(str(order_date).strip()[:10]) if order_date else None
    sure = [(tuple(item_code(c) for c in codes), lines[code]) for code, codes in known.items() if code in lines]
    lengths = {len(k) for keys, _ in sure for k in keys if k.isdigit()}
    hits = []
    for po in pos:
        if po_key(po.po_no) in registered or len(po.lines) != len(want) or sorted(line.qty for line in po.lines) != want:
            continue
        if ordered is not None and po.date is not None and po.date > ordered:
            continue
        if _seat(list(po.lines), sure, lengths):       # 표가 아는 품목마다 서로 다른 줄 하나씩
            hits.append(po)
    hits.sort(key=lambda p: (p.date is None, -(p.date.toordinal()) if p.date else 0, p.po_no))
    return hits


def registered_keys(data: Path) -> set[str]:
    """PO누적 · 처리기록(성공)에 이미 있는 PO 의 po_key."""
    keys = {po_key(row.po_no) for row in read_ledger(data)}
    return keys


def register_po(data: Path, po_no: str, now: datetime) -> str:
    """T&C 이력의 그 PO 를 PO누적에 올리고, 고객 CI · DN · PL 이 읽을 추출 JSON 과 처리기록(성공)을 남긴다.

    T&C 묶음 · 키인 파일은 만들지 않는다(이미 T&C 이력에 있고 공장 주문도 끝난 주문). 단가는 금액 ÷ 수량이 나눠떨어질 때만.
    """
    data = Path(data)
    path = latest_history_file(data)
    if path is None:
        raise HistoryError(f"{HISTORY_DIR} 폴더에 T&C 파일이 없습니다. 회사 공용 폴더의 T&C 이력 파일을 복사해 넣으세요")
    matches = [p for p in read_history(path) if po_key(p.po_no) == po_key(po_no)]
    if not matches:
        raise HistoryError(f"T&C 이력 {path.name} 에서 PO번호 {po_no} 를 찾지 못했습니다")
    if len(matches) > 1:
        where = ", ".join(f"{p.sheet} {p.row}번째 줄" for p in matches)
        raise HistoryError(f"T&C 이력에 PO번호 {po_no} 가 여러 번 있습니다({where}). 어느 것인지 알 수 없어 등록하지 않았습니다")
    po = matches[0]
    if po.problems:
        raise HistoryError(f"T&C 이력의 PO {po.po_no} 에 정확한 값을 알 수 없는 줄이 있어 등록하지 않았습니다: {'; '.join(po.problems)}. "
                           "고객 PO PDF 를 PO입력에 넣고 「PO 정리해 줘」로 처리하세요(그때 만들어지는 T&C 묶음은 붙여 넣지 마세요)")
    if po_key(po.po_no) in registered_keys(data) or success_by_po(data, po.po_no):
        raise HistoryError(f"PO번호 {po.po_no} 는 이미 PO누적에 있습니다. 「공장 CI 왔어」를 다시 하면 그 PO 로 만듭니다")
    try:
        factory = load_factory(data / FACTORY_FILE)
    except FactoryError as e:
        raise HistoryError(str(e)) from None
    redo = "고객 PO PDF 를 PO입력에 넣고 「PO 정리해 줘」로 처리하세요(그때 만들어지는 T&C 묶음은 이미 이력에 있으니 붙여 넣지 마세요)"
    parts: list[str] = []
    zero_notes: list[str] = []
    for line in po.lines:          # 숫자 칸 품목코드: 공장코드표에 0 을 채운 코드가 하나만 있으면 그 코드로
        part = line.part
        if line.numeric and part.isdigit() and factory_for(factory, part) is None:
            padded = {part.zfill(n) for n in {len(k) for k in factory if k.isdigit()} if n > len(part)}
            known = [code for code in sorted(padded) if factory_for(factory, code) is not None]
            if len(known) == 1:
                zero_notes.append(f"{part} → {known[0]}")
                part = known[0]
            else:
                zero_notes.append(f"{part}(공장코드표에서 찾지 못해 그대로)")
        parts.append(part)
    zero = [line.part for line in po.lines if line.qty <= 0]
    if zero:
        raise HistoryError(f"T&C 이력의 PO {po.po_no} 에 수량이 0 이하인 줄이 있어 단가를 정할 수 없어 등록하지 않았습니다"
                           f"({', '.join(zero)}). {redo}")
    _check_ci_limits(po, parts, redo)
    items = []
    for line in po.lines:
        try:
            price = exact(lambda: line.amount / line.qty)
        except Inexact:
            raise HistoryError(f"PO {po.po_no} 의 {line.part}: 금액 {show_money(line.amount)} ÷ 수량 {show_money(line.qty)} 가 "
                               "나눠떨어지지 않아 단가를 정할 수 없습니다. 고객 PO PDF 를 PO입력에 넣고 「PO 정리해 줘」로 처리하세요"
                               "(그때 만들어지는 T&C 묶음은 이미 이력에 있으니 붙여 넣지 마세요)") from None
        items.append((line, price))
    file_print = hashlib.sha256(path.read_bytes()).hexdigest()
    print_ = hashlib.sha256(f"T&C이력|{po_key(po.po_no)}|{file_print}".encode("utf-8")).hexdigest()
    source = f"{SOURCE_PREFIX}{po.po_no}"
    total = exact(lambda: sum((line.amount for line, _ in items), Decimal(0)))
    body = {
        "원본파일": source, "원본지문": print_, "읽기상태": "읽음", "읽지못한이유": "",
        "PO번호": po.po_no, "발주일_원문": po.date.isoformat() if po.date else "", "발주일": po.date.isoformat() if po.date else "",
        "고객명": po.customer, "통화": po.currency, "숫자표기": "1,234.56",
        # 천 단위 콤마를 넣어 적는다(콤마가 없으면 125.625 같은 단가가 천 단위인지 소수인지 애매해 다시 읽지 못한다)
        "품목": [{"파트넘버": part, "품명": line.desc,
                 "수량": show_money(line.qty), "단가": show_money(price), "금액": show_money(line.amount)}
                for part, (line, price) in zip(parts, items)],
        "PO합계": show_money(total), "기타금액": [], "현장": po.site,
        "메모": f"T&C 이력({path.name} · {po.sheet} {po.row}번째 줄)에서 등록. eOPF {po.eopf}".rstrip(),
        "출처": "T&C이력",
    }
    if not body["발주일_원문"]:
        body["발주일_원문"] = "(T&C 이력에 날짜 없음)"
    _check_readable(body, items, redo)       # 다시 읽히지 않는 추출 JSON 이면 PO누적에 올리기 전에 멈춘다
    new_rows = []
    for no, (part, (line, _)) in enumerate(zip(parts, items), start=1):
        found = factory_for(factory, part)
        new_rows.append(LedgerRow(po.po_no, po.customer, po.date, no, part, found.factory if found else "",
                                  found.spec if found else "", line.qty, Decimal(0), line.qty, "", "", "", "", OPEN))
    update_ledger(data, now, lambda old: old + new_rows)      # 열려 있으면 여기서 멈춘다(아무것도 쓰지 않음)
    target = work_names(data, print_)[1]
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_bytes(json.dumps(body, ensure_ascii=False, indent=1).encode("utf-8"))
    row = {"처리일시": now.strftime("%Y-%m-%d %H:%M:%S"), "원본파일": source, "원본지문": print_, "상태": SUCCESS,
           "PO번호": po.po_no, "고객명": po.customer, "사유": "T&C 이력에서 등록(T&C 묶음 · 키인 파일 없음)"}
    row.update(context_prints(data, po.customer))
    append_record(data, row)
    missing = [part for part in parts if factory_for(factory, part) is None]
    tail = f" 공장코드표에 없는 품목: {', '.join(missing)}." if missing else ""
    if zero_notes:
        tail += f" {ZERO_NOTE}: {', '.join(zero_notes)}. T&C 이력의 그 칸을 원본 품목코드와 대조하세요."
    return (f"PO번호 {po.po_no}({po.customer}, {po.date or '날짜 없음'}) 를 T&C 이력에서 PO누적에 올렸습니다(품목 {len(items)}줄). "
            f"T&C 묶음 · 키인 파일은 만들지 않았습니다(이미 T&C 이력에 있는 주문). 예전에 출하한 수량은 PO누적에 없습니다.{tail}")


def _check_ci_limits(po: HistoryPo, parts: list[str], redo: str) -> None:
    """고객 CI · DN 을 만들 때 막힐 PO 는 등록 전에 거절한다(같은 품목 두 줄 · 엑셀이 정확히 담지 못하는 자리 수)."""
    seen: dict[str, str] = {}
    for part in parts:
        key = part_key(part)
        if key in seen:
            raise HistoryError(f"T&C 이력의 PO {po.po_no} 에 품목코드 {part} 가 두 줄 있어 고객 CI · DN 에서 나눌 수 없어 "
                               f"등록하지 않았습니다. {redo}")
        seen[key] = part
    total = exact(lambda: sum((line.amount for line in po.lines), Decimal(0)))
    for value, where in [(total, "합계")] + [(v, f"{line.part} {name}") for line in po.lines
                                             for v, name in ((line.qty, "수량"), (line.amount, "금액"))]:
        if significant_digits(value) > EXCEL_DIGITS:
            raise HistoryError(f"T&C 이력의 PO {po.po_no} 의 {where} 가 유효 {EXCEL_DIGITS}자리를 넘어 고객 CI · DN 엑셀에 정확히 "
                               f"담을 수 없어 등록하지 않았습니다. {redo}")


def _check_readable(body: dict, items: list, redo: str) -> None:
    """등록할 추출 JSON 을 CI · DN 이 쓰는 읽기 검사(load_extraction)로 미리 읽어 본다. 못 읽거나 값이 달라지면 HistoryError."""
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "check.json"
        path.write_bytes(json.dumps(body, ensure_ascii=False, indent=1).encode("utf-8"))
        try:
            ex = load_extraction(path)
        except ExtractionError as e:
            raise HistoryError(f"T&C 이력의 PO {body['PO번호']} 를 등록하면 고객 CI · DN 을 만들 때 읽을 수 없어 등록하지 않았습니다"
                               f"({e}). {redo}") from None
    got = [] if isinstance(ex, Unreadable) else [(l.qty, l.price, l.amount) for l in ex.lines]
    if got != [(line.qty, price, line.amount) for line, price in items]:
        raise HistoryError(f"T&C 이력의 PO {body['PO번호']} 를 등록용으로 옮겨 적은 값이 다시 읽은 값과 달라 등록하지 않았습니다. {redo}")
