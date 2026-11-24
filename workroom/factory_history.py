"""T&C 이력의 고객 품목코드 가운데 공장코드표에 없는 것을 10개씩 골라 준다(설계 24.16).

Claude 가 그 코드들을 복사 상자로 보여 주고, 친구가 회사 시스템에서 검색한 화면을 캡처해 주면 `factory-add` 로 넣는다.
어디까지 했는지는 공장코드표가 기억한다(넣은 코드는 다음 묶음에서 빠진다). 회사 시스템에 없는 코드는 친구가 말할 때만
`공장코드못찾음.csv` 에 적어 다음 묶음에서 뺀다. T&C 이력 파일은 읽기만 한다.
"""
import re
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

from workroom.factory_codes import FactoryCode, factory_for
from workroom.markup import CODE_LENGTH, item_code, part_key
from workroom.tc_history import HistoryPo

NOTFOUND_FILE = "공장코드못찾음.csv"
NOTFOUND_FIELDS = ["날짜", "고객품목코드", "이유"]
BATCH = 10
_CLEAN = re.compile(rf"[0-9a-z]{{{CODE_LENGTH}}}")


class NotFoundError(Exception):
    """못 찾음 기록을 할 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass
class HistoryCode:
    code: str              # 보여 줄 글자(대소문자 · 앞자리 0 그대로)
    last: "date | None"    # 그 코드가 나온 가장 최근 PO 날짜
    customer: str          # 그 PO 의 고객 이름
    po_count: int          # 나온 PO 수
    reason: str = ""       # 모양이 애매한 까닭(차례에 넣은 코드는 빈 글자)
    filled: str = ""       # 숫자 칸이라 앞자리 0 이 빠진 코드의 0 을 채운 모양(그 코드로 넣거나 못 찾음으로 기록했는지 볼 때)


def clean_code(part: str, numeric: bool) -> tuple[str, str]:
    """T&C 품목 칸 글자 → (찾을 코드, "") 또는 ("", 애매한 까닭).

    첫 낱말이 8자리 품목코드면 그 글자(「코드--설명」 · 「모델-코드」는 코드 부분)를 원래 대소문자 그대로 돌려준다.
    """
    text = str(part or "").strip()
    first = text.split()[0] if text.split() else ""
    key = item_code(first)
    if _CLEAN.fullmatch(key) and any(ch.isdigit() for ch in key):   # 숫자 없는 8글자 영어 낱말(SERVICES 등)은 코드가 아니다
        at = first.casefold().find(key)
        return (first[at:at + len(key)] if at >= 0 else first), ""
    if numeric and text.isdigit() and len(text) < CODE_LENGTH:
        return "", f"숫자 칸이라 앞자리 0 이 빠졌을 수 있음(0 을 채우면 {text.zfill(CODE_LENGTH)})"
    if len(text.split()) > 1:
        return "", "한 칸에 여러 낱말 · 코드가 있음"
    return "", "8자리 품목코드 모양이 아님"


def history_codes(pos: list[HistoryPo], table: dict[str, FactoryCode], skipped: set[str]
                  ) -> tuple[list[HistoryCode], list[HistoryCode], int, int]:
    """(찾을 코드 · 모양이 애매한 코드 · 공장코드표에 이미 있는 수 · 못 찾음으로 기록된 수).

    찾을 코드는 마지막 PO 날짜가 최근인 것부터, 같으면 많이 나온 것부터. skipped 는 item_code 열쇠.
    """
    found: dict[str, HistoryCode] = {}
    pos_of: dict[str, set[str]] = {}
    for po in pos:
        for line in po.lines:
            code, reason = clean_code(line.part, line.numeric)
            key = ("c:" + item_code(code)) if code else ("o:" + part_key(line.part))
            entry = found.get(key)
            if entry is None:
                raw = str(line.part).strip()
                filled = raw.zfill(CODE_LENGTH) if not code and line.numeric and raw.isdigit() else ""
                entry = found[key] = HistoryCode(code or raw, po.date, po.customer, 0, reason, filled)
            elif po.date is not None and (entry.last is None or po.date >= entry.last):
                entry.last, entry.customer = po.date, po.customer
            pos_of.setdefault(key, set()).add(po.po_no)
    todo: list[HistoryCode] = []
    odd: list[HistoryCode] = []
    known = skipped_count = 0
    for key, entry in found.items():
        entry.po_count = len(pos_of[key])
        if factory_for(table, entry.code) is not None or (entry.filled and factory_for(table, entry.filled) is not None):
            known += 1
        elif item_code(entry.code) in skipped or (entry.filled and item_code(entry.filled) in skipped):
            skipped_count += 1
        else:
            (odd if entry.reason else todo).append(entry)
    order = lambda c: (-(c.last or date.min).toordinal(), -c.po_count, c.code.casefold())  # noqa: E731
    return sorted(todo, key=order), sorted(odd, key=order), known, skipped_count


def read_notfound(data: Path) -> set[str]:
    """못 찾음으로 기록한 고객 품목코드(item_code 열쇠)."""
    from workroom.records import read_record_csv
    path = Path(data) / NOTFOUND_FILE
    if not path.exists() or path.stat().st_size == 0:
        return set()
    return {item_code(row.get("고객품목코드")) for row in read_record_csv(path, ["고객품목코드"])
            if (row.get("고객품목코드") or "").strip()}


def add_notfound(data: Path, codes: list[str], reason: str, now: datetime) -> list[str]:
    """회사 시스템에 없다고 사용자가 말한 코드를 기록한다(이미 있으면 그대로). 사용자에게 보일 줄들을 돌려준다."""
    reason = (reason or "").strip()
    if not reason:
        raise NotFoundError("이유를 적어 주세요(예: --reason \"회사 시스템에 없음\")")
    codes = [str(c).strip() for c in codes if str(c).strip()]
    if not codes:
        raise NotFoundError("기록할 고객 품목코드를 적어 주세요")
    path = Path(data) / NOTFOUND_FILE
    have = read_notfound(data)
    lines: list[str] = []
    new: list[str] = []
    for code in codes:
        key = item_code(code)
        if key in have:
            lines.append(f"{code}: 이미 기록돼 있습니다")
        else:
            have.add(key)
            new.append(code)
    if new:
        from workroom.records import append_record_csv
        try:
            if path.exists() and path.stat().st_size == 0:
                path.unlink()                              # 빈 파일은 처음처럼(머리글부터)
            append_record_csv(path, NOTFOUND_FIELDS, ["고객품목코드"],          # 끝 줄바꿈 없는 파일 · 망가진 파일도 큰 기록과 같게(검증6)
                              [{"날짜": now.strftime("%Y-%m-%d %H:%M"), "고객품목코드": code, "이유": reason} for code in new])
        except PermissionError:
            raise NotFoundError(f"{NOTFOUND_FILE} 이 엑셀에 열려 있습니다. 닫고 다시 말해 주세요") from None
        lines += [f"{code}: 못 찾음으로 기록했습니다(다음 묶음에서 뺍니다)" for code in new]
    return lines
