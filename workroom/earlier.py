"""예전 출하분: 보관 서류 읽기(po-archive)가 PO누적에 넣은 PO 의, 출하기록에는 없는 출하 수량(설계 26.3).

그 프로그램은 넣은 PO 를 자료 폴더의 `보관서류\\기록.csv` 에 남긴다. 이 모듈은 그 기록을 읽기만 한다.
- 「새 줄」 · 「새 서류대로 고침」 가운데 그 PO 의 마지막 한 묶음(같은 일시)이 예전 출하분이다.
- 「뺌」 뒤에는 없다. 「빈 칸 채움」은 출하분이 아니다(이미 이 프로그램이 가진 PO 의 빈 칸만 채운 기록).
출하기록(이 프로그램이 만든 회차)과 겹치지 않는다: 그 프로그램은 출하기록에 있는 PO 의 수량을 고치지 않는다.
"""
import re
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path

from workroom.markup import item_code, part_key
from workroom.numbers import exact
from workroom.records import broken_record, po_key, read_record_csv

EARLIER_DIR, EARLIER_FILE = "보관서류", "기록.csv"
_SCIENTIFIC = re.compile(r"\d(\.\d+)?[Ee]\+\d+")
REQUIRED = ["일시", "PO번호", "고객 품목코드", "출하 수량", "한 일"]
NEW, CHANGED, REMOVED = "새 줄", "새 서류대로 고침", "뺌"


class EarlierError(Exception):
    """예전 출하분을 이 PO 의 줄에 둘 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass
class Earlier:
    known: bool = False                                     # 보관 서류 읽기가 넣어 지금도 두고 있는 PO 인가
    shipped: dict[str, Decimal] = field(default_factory=dict)   # 품목 열쇠(item_code) → 예전 출하 수량
    parts: dict[str, str] = field(default_factory=dict)         # 품목 열쇠 → 기록에 적힌 품목코드 글자
    factory: dict[str, str] = field(default_factory=dict)       # 품목 열쇠 → 공장 품목코드
    last: dict[str, str] = field(default_factory=dict)          # 품목 열쇠 → 마지막 출하 날짜(옛 기록에는 이 칸이 없다)
    order: str = ""                                         # 공장 주문번호

    def qty(self, part) -> Decimal:
        return self.shipped.get(item_code(part), Decimal(0))

    def factory_of(self, part) -> str:
        return self.factory.get(item_code(part), "")

    def last_of(self, part) -> str:
        return self.last.get(item_code(part), "")

    def check(self, po_no: str, parts: list) -> None:
        """예전 출하분을 그 PO 의 품목 줄들(parts)에 그대로 둘 수 있는지 본다. 없으면 EarlierError.

        - 기록에는 출하한 품목인데 PO 에 없다 → 그 수량을 잃는다.
        - 글자가 다른 두 줄이 같은 품목이다 → 어느 줄의 출하분인지 알 수 없다.
        """
        have: dict[str, set[str]] = {}
        for part in parts:
            have.setdefault(item_code(part), set()).add(part_key(part))
        for key, qty in self.shipped.items():
            if qty <= 0:
                continue
            if key not in have:
                raise EarlierError(f"보관 서류로 넣은 PO {po_no} 의 예전 출하 기록에는 품목 {self.parts.get(key, key)} 가 "
                                   f"{_show(qty)} 개 나간 것으로 적혀 있는데, 이 PO 의 줄에는 그 품목이 없습니다. 이미 나간 수량을 잘못 셀 수 있어 "
                                   "아무것도 만들거나 고치지 않았습니다. 대표에게 알려 주세요")
            if len(have[key]) > 1:
                raise EarlierError(f"PO {po_no} 에 품목 {self.parts.get(key, key)} 와 같은 품목이 두 줄 있어, 보관 서류로 넣은 예전 출하 "
                                   f"{_show(qty)} 개가 어느 줄의 것인지 알 수 없습니다. 아무것도 만들거나 고치지 않았습니다. 대표에게 알려 주세요")


def _show(value: Decimal) -> str:
    text = format(value, "f")
    return text.rstrip("0").rstrip(".") if "." in text else text


def earlier_path(data: Path) -> Path:
    return Path(data) / EARLIER_DIR / EARLIER_FILE


def earlier(data: Path, po_no: str) -> Earlier:
    """그 PO 의 예전 출하분. 기록 파일이 없으면 빈 것, 있는데 망가졌으면 RecordFileError(0 으로 보지 않는다)."""
    path = earlier_path(data)
    key = po_key(po_no)
    found, batch = Earlier(), None
    rows = read_record_csv(path, REQUIRED)
    for row in rows:                    # 엑셀로 열어 저장하면 긴 번호가 4.50012E+11 처럼 바뀐다 — 그 PO 를 못 찾아 0 으로 세지 않게 멈춘다
        for name in ("PO번호", "공장 주문번호"):
            if _SCIENTIFIC.fullmatch((row.get(name) or "").strip()):
                raise broken_record(path, f"{name} 칸이 「{row.get(name)}」로 바뀌었습니다 — 엑셀로 열어 저장한 것 같습니다")
    for row in rows:
        if not key or po_key(row.get("PO번호", "")) != key:
            continue
        what = (row.get("한 일") or "").strip()
        if what == REMOVED:
            found, batch = Earlier(), None
        elif what in (NEW, CHANGED):
            mark = (row.get("일시", ""), what)
            if mark != batch:
                found, batch = Earlier(known=True), mark
            part = row.get("고객 품목코드", "")
            item = item_code(part)
            text = (row.get("출하 수량") or "0").strip() or "0"
            try:
                qty = Decimal(text)
            except InvalidOperation:
                raise broken_record(path, f"출하 수량 칸 「{text}」을 읽을 수 없습니다") from None
            if not qty.is_finite() or qty < 0:
                raise broken_record(path, f"출하 수량 칸 「{text}」이 이상합니다")
            found.shipped[item] = exact(lambda: found.shipped.get(item, Decimal(0)) + qty)
            found.parts.setdefault(item, part)
            code = (row.get("공장 품목코드") or "").strip()
            if code:
                found.factory.setdefault(item, code)
            day = (row.get("마지막 출하") or "").strip()
            if day > found.last.get(item, ""):
                found.last[item] = day
            found.order = found.order or (row.get("공장 주문번호") or "").strip()
    return found
