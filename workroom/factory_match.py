"""공장 서류를 공장코드표 없이 PO 에 맞추기(설계 25절). 여기는 계산만 한다 — 파일을 읽거나 쓰지 않는다.

공장 서류에 적힌 번호 · 코드는 고객 PO · T&C 어디에도 없다(공장 품목코드의 「-」 뒤 숫자 · 사내 주문번호 모두).
그래서 공장코드표에 짝이 없는 품목은 **단서**(품목 수 · 수량 · 날짜 순서)로 PO 를 찾아 제안하고, 사용자가 한 번 확인하면
그 짝을 배워 둔다. 확인 없이는 아무것도 만들지 않는다.
"""
from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from typing import Callable

from workroom.po_ledger import LedgerRow

HOW_QTY = "수량"                              # 들어갈 줄이 하나뿐이다
HOW_WHOLE = "수량(남은 수량과 같음)"            # 다른 줄에도 들어가지만 남은 수량과 꼭 같은 줄이 하나다 — 짐작(사용자가 확인 화면에서 본다)
HOW_PRICE = "단가 순서"                        # 수량으로 못 가리는 줄을 비싼 것끼리 · 싼 것끼리 짝지었다 — 짐작
HOW_PICK = "사용자가 고름"
HOW_ANY = "가릴 수 없음"                       # 어느 것이 어느 것인지 모른다. 전부 다 온 줄이면 고객 서류는 같으므로 만들 수 있지만 배우지 않는다
LEARNABLE = (HOW_QTY, HOW_WHOLE, HOW_PRICE, HOW_PICK)


@dataclass
class Unknown:
    """공장코드표에 없는 공장 품목 하나(같은 주문의 서류들을 더한 것)."""
    code: str
    qty: Decimal
    spec: str = ""
    price: "Decimal | None" = None     # 공장 CI 의 단가. 짝을 제안할 때만 쓰고 어디에도 적지 않는다


@dataclass
class Pair:
    code: str
    qty: Decimal
    spec: str
    line: int
    part: str
    left: Decimal
    how: str
    old: str = ""                      # 그 줄 · 표에 이미 적힌 다른 공장 코드(설계 25.11). 비면 다른 코드가 없다
    where: str = "표"                  # old 가 적힌 곳: 표(공장코드표) 또는 PO누적


@dataclass
class Candidate:
    po_no: str
    po_date: "date | str | None"
    pairs: list[Pair]
    why: list[str]
    problem: str = ""                  # 이대로는 만들 수 없는 까닭(줄을 골라야 함). 비면 확인만 받으면 만든다
    by_order: bool = False             # 그 PO 에 같은 공장 주문번호가 이미 적혀 있다

    @property
    def learn(self) -> list[Pair]:
        """공장코드표에 배울 짝. 이대로는 만들 수 없는 후보(problem)는 하나도 배우지 않는다."""
        if self.problem:
            return []
        return [pair for pair in self.pairs if pair.how in LEARNABLE]


def _assign(items: list[Unknown], rows: list[LedgerRow], fits: Callable[[Unknown, LedgerRow], bool],
            forced: "dict[str, int] | None" = None) -> "dict[str, LedgerRow] | None":
    """품목마다 서로 다른 줄 하나를 고르는 방법 하나(없으면 None). forced 는 품목코드 → 꼭 써야 하는 줄 번호.

    방법을 다 늘어놓지 않고 짝 맞추기(늘려 가는 길 찾기)로 구한다 — 수량이 같은 품목이 많아도 빠짐없이 정확하다.
    """
    forced = forced or {}
    by_line = {row.line: row for row in rows}
    owner: dict[int, int] = {}                       # 줄 번호 → 그 줄을 쓰는 품목 번호

    def options(at: int) -> list[int]:
        item = items[at]
        if item.code in forced:
            line = forced[item.code]
            return [line] if line in by_line and fits(item, by_line[line]) else []
        return [row.line for row in rows if fits(item, row)]

    def place(at: int, seen: set[int]) -> bool:
        for line in options(at):
            if line in seen:
                continue
            seen.add(line)
            if line not in owner or place(owner[line], seen):
                owner[line] = at
                return True
        return False

    for at in range(len(items)):
        if not place(at, set()):
            return None
    return {items[at].code: by_line[line] for line, at in owner.items()}


def _by_price(items: list[Unknown], rows: list[LedgerRow], price_of: dict[int, Decimal]) -> "dict[str, LedgerRow] | None":
    """수량으로 못 가린 품목과 줄을 단가 순서로 짝짓는다. 단가를 모르거나 같은 단가가 있으면 None."""
    if len(items) != len(rows):
        return None
    mine = [item.price for item in items]
    theirs = [price_of.get(row.line) for row in rows]
    if any(p is None for p in mine) or any(p is None for p in theirs):
        return None
    if len(set(mine)) != len(mine) or len(set(theirs)) != len(theirs):
        return None
    a = sorted(items, key=lambda item: item.price, reverse=True)
    b = sorted(rows, key=lambda row: price_of[row.line], reverse=True)
    return {item.code: row for item, row in zip(a, b)}


def _as_date(value) -> "date | None":
    if isinstance(value, date):
        return value if type(value) is date else value.date()
    try:
        return date.fromisoformat(str(value)[:10])
    except ValueError:
        return None


def propose(unknowns: list[Unknown], ledger: list[LedgerRow], factory_order: str = "", order_date: str = "",
            prices: "Callable[[str], dict[int, Decimal]] | None" = None, chosen: str = "",
            picks: "dict[str, int] | None" = None, only_pos: "set[str] | None" = None,
            taken: "set[tuple[str, int]] | None" = None, same_order: "Callable[[str, str], bool] | None" = None,
            same_po: "Callable[[str, str], bool] | None" = None, widen: bool = False) -> list[Candidate]:
    """표에 없는 공장 품목들이 들어맞는 PO 후보들. 가장 그럴듯한 것이 맨 앞.

    단서(모두 맞아야 후보): ① 품목 가짓수 = 그 PO 의 아직 짝이 없는 남은 줄 수(사용자가 PO 를 고른 chosen 이면 보지 않는다)
    ② 품목마다 서로 다른 줄에 들어감(출하 수량 ≤ 남은 수량) ③ 공장 주문일이 발주일과 같거나 뒤(둘 다 알 때).
    같은 공장 주문번호가 적힌 PO 가 PO누적에 있으면 그 PO 만 본다(사용자가 다른 PO 를 골라도). 다른 번호가 적힌 PO 는 후보가 아니다.
    only_pos: 같은 서류의 표에 있는 품목이 가리키는 PO 들(있으면 그 안에서만). taken: 그 품목들이 차지한 (PO, 줄).
    picks: 사용자가 정한 품목코드 → 줄 번호. 들어갈 수 없는 줄이면 그 후보는 problem 으로 알린다(조용히 다른 줄로 돌리지 않는다).
    widen: 공장 품목코드가 채워져 있어도 아직 한 번도 출하하지 않은 줄까지 후보 줄로 본다(설계 25.11 — 부르는 쪽이 후보가
    하나도 없을 때만 켠다). 그런 줄에 짝지어지면 Pair.old 에 그 줄의 옛 코드가 담긴다. 이미 출하한 줄은 넓히지 않고,
    품목 하나라도 그런 줄(남은 수량이 있는)에 들어갈 수 있으면 그 PO 는 후보로 내지 않는다(다른 줄로 돌려 틀린 서류가 나가지 않게).
    """
    same_order = same_order or (lambda a, b: a.strip().casefold() == b.strip().casefold())
    same_po = same_po or (lambda a, b: a == b)
    picks, taken = picks or {}, taken or set()
    by_po: dict[str, list[LedgerRow]] = {}
    for row in ledger:
        by_po.setdefault(row.po_no, []).append(row)
    ordered_at = _as_date(order_date) if order_date else None
    order_pos = {po_no for po_no, rows in by_po.items()
                 if factory_order and any(row.factory_order.strip() and same_order(row.factory_order, factory_order) for row in rows)}
    found: list[Candidate] = []
    for po_no, rows in by_po.items():
        if order_pos and po_no not in order_pos:
            continue                                   # 이 공장 주문은 이미 다른 PO 의 것으로 적혀 있다
        if chosen and not same_po(po_no, chosen):
            continue
        if only_pos is not None and po_no not in only_pos:
            continue
        by_order = po_no in order_pos
        if not by_order and any(row.factory_order.strip() for row in rows):
            continue                                   # 다른 공장 주문의 PO
        free = [row for row in rows if row.left > 0 and (po_no, row.line) not in taken
                and (not str(row.factory or "").strip() or (widen and row.shipped == 0))]
        if not free or len(unknowns) > len(free):
            continue
        if widen and any(row.left >= item.qty for item in unknowns for row in rows
                         if row.left > 0 and str(row.factory or "").strip() and row.shipped != 0 and (po_no, row.line) not in taken):
            continue                                   # 이미 출하한 줄(코드가 확인된 줄)에도 들어갈 수 있으면 어느 줄인지 짐작하지 않는다
        if not chosen and not by_order and len(unknowns) != len(free):
            continue
        po_date = rows[0].po_date
        placed = _as_date(po_date)
        if ordered_at and placed and ordered_at < placed:
            continue

        def fits(item: Unknown, row: LedgerRow) -> bool:
            return row.left >= item.qty

        def whole(item: Unknown, row: LedgerRow) -> bool:
            return row.left == item.qty

        if _assign(unknowns, free, fits) is None:
            continue
        lines = {row.line for row in free}
        mine = {item.code: picks[item.code] for item in unknowns if item.code in picks}
        why = [f"품목 {len(unknowns)}가지", "수량이 남은 수량에 들어맞음"]
        if by_order:
            why.insert(0, "같은 공장 주문번호가 이 PO 에 적혀 있음")
        if ordered_at and placed:
            why.append(f"공장 주문일({ordered_at})이 발주일({placed}) 뒤")
        bad = [f"{code}={line}" for code, line in mine.items() if line not in lines]
        if bad or (mine and _assign(unknowns, free, fits, mine) is None):
            way = _assign(unknowns, free, fits)
            pairs = [Pair(item.code, item.qty, item.spec, way[item.code].line, way[item.code].part, way[item.code].left, HOW_ANY,
                          str(way[item.code].factory or "").strip(), "PO누적") for item in unknowns]
            found.append(Candidate(po_no, po_date, pairs, why,
                                   "정해 준 줄(" + ", ".join(bad or [f"{c}={n}" for c, n in mine.items()]) + ")에는 들어갈 수 없습니다. "
                                   "줄 번호 · 남은 수량을 다시 보고 정해 주세요", by_order))
            continue

        def feasible(rule, item: Unknown) -> set[int]:
            """그 품목이 들어갈 수 있는 줄들: 그 줄에 넣고도 나머지 품목이 모두 들어가는 줄(사용자가 정한 줄은 그대로 둔다)."""
            if item.code in mine:
                return {mine[item.code]}
            return {row.line for row in free
                    if rule(item, row) and _assign(unknowns, free, lambda i, r: (i.code in mine and fits(i, r)) or rule(i, r),
                                                   {**mine, item.code: row.line}) is not None}

        # 남은 수량과 꼭 같은 짝으로 모두 맞출 수 있으면 그렇게 본다(12개 남은 줄에 5개가 나눠 온 것보다 5개 남은 줄이 다 온 것이 그럴듯하다).
        # 짐작이므로 「수량(남은 수량과 같음)」으로 따로 적어 사용자가 확인 화면에서 본다
        rest = [item for item in unknowns if item.code not in mine]
        use_whole = bool(rest) and _assign(unknowns, free, lambda i, r: (i.code in mine and fits(i, r)) or whole(i, r), mine) is not None
        rule = whole if use_whole else fits
        row_of = {row.line: row for row in free}
        fixed: dict[str, tuple[LedgerRow, str]] = {code: (row_of[line], HOW_PICK) for code, line in mine.items()}
        for item in rest:
            can = feasible(rule, item)
            if len(can) == 1:
                sure = len(feasible(fits, item)) == 1
                fixed[item.code] = (row_of[next(iter(can))], HOW_QTY if sure else HOW_WHOLE)
        used = {row.line for row, _ in fixed.values()}
        loose = [item for item in unknowns if item.code not in fixed]
        problem = ""
        if loose:
            spare = [row for row in free if row.line not in used and any(rule(item, row) for item in loose)]
            guess = _by_price(loose, spare, prices(po_no) if prices else {})
            if guess and all(rule(item, guess[item.code]) for item in loose):
                for item in loose:
                    fixed[item.code] = (guess[item.code], HOW_PRICE)
            else:
                forced = {code: row.line for code, (row, _) in fixed.items()}
                way = _assign(unknowns, free, lambda i, r: (i.code in mine and fits(i, r)) or rule(i, r), forced)
                if way is None:
                    continue
                for item in loose:
                    fixed[item.code] = (way[item.code], HOW_ANY)
                same_group = len(loose) == len(spare) and all(item.qty == row.left for item in loose for row in spare)
                if not same_group:
                    names = ", ".join(item.code for item in loose)
                    problem = (f"수량만으로는 어느 줄인지 가릴 수 없는 품목이 있습니다({names}). "
                               "품목마다 PO 의 줄 번호를 정해 주세요. 들어갈 수 있는 줄: "
                               + " · ".join(f"{row.line}번 {row.part}(남은 수량 {format(row.left, 'f')})"
                                            for row in sorted(spare, key=lambda row: row.line)))
        pairs = [Pair(item.code, item.qty, item.spec, fixed[item.code][0].line, fixed[item.code][0].part,
                      fixed[item.code][0].left, fixed[item.code][1], str(fixed[item.code][0].factory or "").strip(), "PO누적")
                 for item in unknowns]
        found.append(Candidate(po_no, po_date, pairs, why, problem, by_order))

    def gap(c: Candidate) -> int:
        placed = _as_date(c.po_date)
        return (ordered_at - placed).days if ordered_at and placed else 10 ** 6

    return sorted(found, key=lambda c: (bool(c.problem), gap(c), c.po_no))
