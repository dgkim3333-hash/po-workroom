"""T&C이력 폴더로 예전 PO 찾기 · 등록(설계 24.10).

프로그램을 쓰기 전에 받은 PO 는 PO누적에 없어, 공장 CI 가 와도 고객 CI · DN · PL 을 만들 수 없다.
그때 공장 품목코드 → (공장코드표) → 고객 품목코드로 바꿔 T&C 이력에서 그 PO 를 찾고, 사람이 맞다고 하면
PO누적에 올린다. 등록한 PO 는 다음부터 PO누적에서 바로 찾는다.

T&C 이력 파일은 친구가 회사 공용 폴더에서 `T&C이력` 폴더로 복사해 둔 것이다. 읽기만 하고 고치지 않는다.
"""
import hashlib
import io
import json
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, Inexact
from pathlib import Path

import openpyxl

from workroom.factory_codes import FACTORY_FILE, FactoryError, factory_for, load_factory
from workroom.markup import item_code, part_key
from workroom.numbers import exact, show_money
from workroom.po_ledger import OPEN, LedgerRow, read_ledger, update_ledger
from workroom.records import SUCCESS, append_record, context_prints, po_key, success_by_po, work_names

HISTORY_DIR = "T&C이력"
SOURCE_PREFIX = "T&C이력 "     # 처리기록 · 추출 JSON 의 원본파일(PDF 가 아님)
NEED = ("Customer Name", "Customer PO Num", "ITEM CODE", "Revenue Base Amt(KRW)", "q'ty")


class HistoryError(Exception):
    """T&C 이력으로 찾거나 등록할 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass
class HistoryLine:
    part: str        # T&C 의 ITEM CODE(고객 품목코드) 글자 그대로
    desc: str
    qty: Decimal
    amount: Decimal  # Revenue Base Amt(KRW) — 고객 금액(부가세 없음)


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


def _number(value) -> "Decimal | None | str":
    """칸의 수. 비었으면 None, 정확한 값을 알 수 없으면(글자 · 소수 끝이 지저분한 실수) 그 까닭 글."""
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
    try:
        return Decimal(str(value).replace(",", "").strip())
    except Exception:
        return f"'{value}' 가 숫자가 아님"


def _day(value) -> "date | None":
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return None


def read_history(path: Path) -> list[HistoryPo]:
    """T&C 이력의 모든 시트에서 PO 묶음을 읽는다.

    고객 이름과 PO번호가 함께 적힌 줄이 PO 의 첫 줄이고, 고객 이름이 빈 줄은 바로 위 PO 의 다음 줄이다(PO번호 칸에 설명 글이
    적힌 줄도 있다). 중간에 다시 나오는 머리글 줄과 TOTAL 줄에서 PO 가 끝난다. 수량 · 금액이 빈 줄은 품목이 아닌 메모로 보고
    건너뛰고, 정확한 값을 알 수 없는 줄은 그 PO 의 problems 에 적는다(등록하지 않는다). 파일은 고치지 않는다.
    """
    try:
        wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), data_only=True, read_only=True)
    except Exception as e:
        raise HistoryError(f"T&C 이력 파일 {Path(path).name} 를 열지 못했습니다: {e}") from None
    found: list[HistoryPo] = []
    try:
        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            head_at = next((i for i, r in enumerate(rows[:10]) if all(n in [_text(v) for v in r] for n in NEED)), None)
            if head_at is None:
                continue
            head = [_text(v) for v in rows[head_at]]
            at = {name: head.index(name) for name in head if name}

            def cell(r, name):
                i = at.get(name)
                return r[i] if i is not None and i < len(r) else None

            current: HistoryPo | None = None
            for no, r in enumerate(rows[head_at + 1:], start=head_at + 2):
                po = _text(cell(r, "Customer PO Num"))
                customer = _text(cell(r, "Customer Name"))
                part = _text(cell(r, "ITEM CODE"))
                if po == "Customer PO Num" or part == "ITEM CODE" or (po and "TOTAL" in po.upper()):
                    current = None                                  # 다시 나온 머리글 · 합계 줄
                    continue
                if po and customer:
                    current = HistoryPo(po, customer, _day(cell(r, "YYYYMMDD")), _text(cell(r, "PJT/USD")),
                                        _text(cell(r, "eOPF")), ws.title, no)
                    found.append(current)
                if current is None or not part:
                    continue
                qty, amount = _number(cell(r, "q'ty")), _number(cell(r, "Revenue Base Amt(KRW)"))
                if qty is None or amount is None:
                    continue                                        # 수량이나 금액이 빈 줄: 품목이 아닌 메모
                if isinstance(qty, str) or isinstance(amount, str):
                    current.problems.append(f"{ws.title} {no}번째 줄({part}): " + "; ".join(
                        f"{name} {why}" for name, why in (("수량", qty), ("금액", amount)) if isinstance(why, str)))
                    continue
                current.lines.append(HistoryLine(part, _text(cell(r, "Item Description")), qty, amount))
    finally:
        wb.close()
    return [p for p in found if p.lines]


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


def _keys(part: str) -> set[str]:
    """T&C 품목 칸 글자에서 비교 열쇠들(「코드 -- 공장번호」처럼 덧붙인 글이 있어도 코드를 찾는다)."""
    keys = {item_code(part)}
    keys.update(part_key(t) for t in re.split(r"[\s\-]+", part) if t)
    return {k for k in keys if k}


def find_candidates(pos: list[HistoryPo], needs: dict, registered: set[str]) -> list[HistoryPo]:
    """needs(고객 품목코드 → 이번 출하 수량)를 모두 담고 수량이 넉넉한 PO. registered(po_key)는 뺀다. 날짜 순.

    열쇠는 고객 품목코드 하나이거나, 공장 품목코드 하나에 이어진 고객 품목코드가 여럿이면 그 묶음(tuple, 하나만 맞으면 됨).
    """
    want = [(tuple(item_code(c) for c in (code if isinstance(code, tuple) else (code,))), qty) for code, qty in needs.items()]
    hits = []
    for po in pos:
        if po_key(po.po_no) in registered:
            continue
        have: dict[str, Decimal] = {}
        for line in po.lines:
            for key in _keys(line.part):
                have[key] = exact(lambda: have.get(key, Decimal(0)) + line.qty)
        if all(any(have.get(key, Decimal(0)) >= qty for key in keys) for keys, qty in want):
            hits.append(po)
    return sorted(hits, key=lambda p: (p.date or date.min, p.po_no))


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
    items = []
    for line in po.lines:
        try:
            price = exact(lambda: line.amount / line.qty)
        except Inexact:
            raise HistoryError(f"PO {po.po_no} 의 {line.part}: 금액 {show_money(line.amount)} ÷ 수량 {show_money(line.qty)} 가 "
                               "나눠떨어지지 않아 단가를 정할 수 없습니다. 고객 PO PDF 를 PO입력에 넣고 「PO 정리해 줘」로 처리하세요"
                               "(그때 만들어지는 T&C 묶음은 이미 이력에 있으니 붙여 넣지 마세요)") from None
        items.append((line, price))
    try:
        factory = load_factory(data / FACTORY_FILE)
    except FactoryError as e:
        raise HistoryError(str(e)) from None
    file_print = hashlib.sha256(path.read_bytes()).hexdigest()
    print_ = hashlib.sha256(f"T&C이력|{po_key(po.po_no)}|{file_print}".encode("utf-8")).hexdigest()
    source = f"{SOURCE_PREFIX}{po.po_no}"
    total = exact(lambda: sum((line.amount for line, _ in items), Decimal(0)))
    body = {
        "원본파일": source, "원본지문": print_, "읽기상태": "읽음", "읽지못한이유": "",
        "PO번호": po.po_no, "발주일_원문": po.date.isoformat() if po.date else "", "발주일": po.date.isoformat() if po.date else "",
        "고객명": po.customer, "통화": "KRW", "숫자표기": "1,234.56",
        "품목": [{"파트넘버": line.part, "품명": line.desc,
                 "수량": format(line.qty, "f"), "단가": format(price, "f"), "금액": format(line.amount, "f")} for line, price in items],
        "PO합계": format(total, "f"), "기타금액": [], "현장": po.site,
        "메모": f"T&C 이력({path.name} · {po.sheet} {po.row}번째 줄)에서 등록. eOPF {po.eopf}".rstrip(),
        "출처": "T&C이력",
    }
    if not body["발주일_원문"]:
        body["발주일_원문"] = "(T&C 이력에 날짜 없음)"
    new_rows = []
    for no, (line, _) in enumerate(items, start=1):
        found = factory_for(factory, line.part)
        new_rows.append(LedgerRow(po.po_no, po.customer, po.date, no, line.part, found.factory if found else "",
                                  found.spec if found else "", line.qty, Decimal(0), line.qty, "", "", "", "", OPEN))
    update_ledger(data, now, lambda old: old + new_rows)      # 열려 있으면 여기서 멈춘다(아무것도 쓰지 않음)
    target = work_names(data, print_)[1]
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_bytes(json.dumps(body, ensure_ascii=False, indent=1).encode("utf-8"))
    row = {"처리일시": now.strftime("%Y-%m-%d %H:%M:%S"), "원본파일": source, "원본지문": print_, "상태": SUCCESS,
           "PO번호": po.po_no, "고객명": po.customer, "사유": "T&C 이력에서 등록(T&C 묶음 · 키인 파일 없음)"}
    row.update(context_prints(data, po.customer))
    append_record(data, row)
    missing = [line.part for line, _ in items if factory_for(factory, line.part) is None]
    tail = f" 공장코드표에 없는 품목: {', '.join(missing)}." if missing else ""
    return (f"PO번호 {po.po_no}({po.customer}, {po.date or '날짜 없음'}) 를 T&C 이력에서 PO누적에 올렸습니다(품목 {len(items)}줄). "
            f"T&C 묶음 · 키인 파일은 만들지 않았습니다(이미 T&C 이력에 있는 주문). 예전에 출하한 수량은 PO누적에 없습니다.{tail}")
