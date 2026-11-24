"""Approved TP: 공장이 승인한 단가 서류를 읽어 키인 파일의 유로 칸과 PO누적의 TP 칸에 넣는다(23.4 · 23.6).

Claude 는 TP PDF 를 TP 추출 JSON 으로 옮겨 적기만 한다(글자 그대로, 계산 없음). 단가 · 맞추기 · 쓰기는 모두 여기서 한다.
TP 서류에는 줄 합계만 있다. 단가는 합계 ÷ 수량을 소수 3자리로 반올림한 값이다(반올림 금지의 유일한 예외, 이 모듈의 unit_price 에만 있다).
"""
import json
from collections import Counter
from dataclasses import dataclass
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from workroom.config import KEYIN_OUT, TP_IN
from workroom.excel_out import is_locked, lock_state
from workroom.extraction import STATE_READ, STATE_UNREADABLE, STYLES, ExtractionError, _check_ambiguous
from workroom.factory_codes import FACTORY_FILE, FactoryError, factory_for, load_factory, spec_key
from workroom.keyin import KeyinError, TpFill, fill_tp
from workroom.markup import item_code
from workroom.numbers import AmountError, exact, parse_amount, show_money
from workroom.po_ledger import ACCUM_FILE, LedgerRow, ledger_path, read_ledger, update_ledger
from workroom.records import Pending, append_record_csv, fingerprint, read_record_csv, work_names

TP_RECORD = "TP기록.csv"
TP_COLUMNS = ["처리일시", "원본파일", "원본지문", "상태", "PO번호", "사유"]
USED, WAIT, CHECK = "넣음", "아직 쓰지 않음", "확인필요"
EXPIRED = "유효기간 지남"   # 기다리던 TP 가 맞는 PO 를 찾았지만 기간이 지나 넣지 않았음을 한 번 알린 뒤(tp-pending 목록에는 남는다)
APPLYING = "넣는 중"     # 이 PO 에 넣기로 정하고 키인 · PO누적을 고치기 전에 먼저 적는다(중간에 꺼지면 다시 할 때 같은 PO 에 마저 넣음)
TP_REQUIRED = ["처리일시", "원본지문", "상태"]   # 없으면 망가진 TP기록
SKIPPED = "건너뜀"
_STEP = Decimal("0.001")

# 스킬 문서(references/tp-rules.md)에 그대로 싣는 예시. 키가 곧 정본 모양이다(가짜 값).
TP_SCHEMA_EXAMPLE = {
    "원본파일": "ACME_TP_Q000001.pdf",
    "원본지문": "0" * 64,
    "읽기상태": "읽음",
    "읽지못한이유": "",
    "SPR번호": "SPR000001",
    "Q번호": "Q000001",
    "요청일": "2026-11-10",
    "유효기간": "2026-12-10",
    "통화": "EUR",
    "숫자표기": "1,234.56",
    "품목": [
        {"공장사양코드": "ACMEMODEL1/A", "수량": "12", "정가": "12,000.00", "승인계수": "0.80", "승인TP": "96,192"},
    ],
    "승인TP합계": "96,192",
    "메모": "",
}


class TpError(Exception):
    """TP 를 읽거나 쓸 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


class TpUnreadable(TpError):
    def __init__(self, source: str, fingerprint_: str, reason: str):
        super().__init__(f"TP 를 읽지 못했습니다: {reason}")
        self.source, self.fingerprint, self.reason = source, fingerprint_, reason


@dataclass
class TpLine:
    spec: str        # 공장 사양 코드(서류에 적힌 그대로)
    qty: Decimal
    total: Decimal   # 승인 TP 줄 합계


@dataclass
class TpDoc:
    source: str
    fingerprint: str
    spr: str
    q_no: str
    requested: date
    valid_until: date
    lines: list[TpLine]
    subtotal: "Decimal | None" = None   # 서류의 승인 TP 합계(Subtotal Approved TP) 글자 그대로. 옛 추출 파일에는 없다


@dataclass
class TpMatch:
    po_no: "str | None"
    reason: str
    state: str = WAIT    # po_no 가 있으면 넣음, 없으면 아직 쓰지 않음(맞는 PO 없음) 또는 확인필요
    full: "list[str] | None" = None    # 모두 맞는 PO 들(둘 이상일 때 어느 것인지 알리려고)


def unit_price(total: Decimal, qty: Decimal) -> tuple[Decimal, bool]:
    """합계 ÷ 수량을 소수 3자리로 반올림(ROUND_HALF_UP). 둘째 값은 반올림으로 값이 달라졌나."""
    q = total / qty
    r = q.quantize(_STEP, rounding=ROUND_HALF_UP)
    return r, r != q


def _text(data: dict, key: str, required: bool = True) -> str:
    value = data.get(key, "")
    if value is None:
        value = ""
    if not isinstance(value, str):
        raise TpError(f"TP 추출 파일의 '{key}' 가 글자가 아닙니다")
    value = value.strip()
    if required and not value:
        raise TpError(f"TP 추출 파일에 '{key}' 가 없습니다")
    return value


def _day(data: dict, key: str) -> date:
    text = _text(data, key)
    if len(text) == 10:
        try:
            return date.fromisoformat(text)
        except ValueError:
            pass
    raise TpError(f"{key} '{text}' 는 YYYY-MM-DD 모양의 있는 날짜여야 합니다")


def load_tp(path: Path) -> TpDoc:
    """TP 추출 JSON 을 읽어 검사한다. 모양이 틀리면 TpError, 읽지 못한 TP 면 TpUnreadable."""
    try:
        data = json.loads(Path(path).read_text(encoding="utf-8-sig"))
    except (OSError, ValueError) as e:
        raise TpError(f"TP 추출 파일이 JSON 이 아닙니다: {e}") from None
    if not isinstance(data, dict):
        raise TpError("TP 추출 파일이 JSON 객체({ … })가 아닙니다")
    source = _text(data, "원본파일")
    print_ = _text(data, "원본지문")
    if len(print_) != 64 or any(c not in "0123456789abcdef" for c in print_):
        raise TpError("원본지문은 tp-pending 에 나온 64자 지문을 그대로 적어야 합니다")
    state = _text(data, "읽기상태")
    if state == STATE_UNREADABLE:
        raise TpUnreadable(source, print_, _text(data, "읽지못한이유", required=False) or "이유가 적혀 있지 않습니다")
    if state != STATE_READ:
        raise TpError(f"읽기상태는 '{STATE_READ}' 또는 '{STATE_UNREADABLE}' 이어야 합니다: '{state}'")
    style = STYLES.get(_text(data, "숫자표기"))
    if style is None:
        raise TpError("숫자표기는 '1,234.56'(콤마 천 단위 · 점 소수) 또는 '1.234,56'(점 천 단위 · 콤마 소수)이어야 합니다")
    spr, q_no = _text(data, "SPR번호", required=False), _text(data, "Q번호")
    requested, valid_until = _day(data, "요청일"), _day(data, "유효기간")
    raw_lines = data.get("품목")
    if not isinstance(raw_lines, list) or not raw_lines:
        raise TpError("TP 추출 파일에 품목이 1줄도 없습니다")
    lines: list[TpLine] = []
    seen: list[str] = []
    for no, raw in enumerate(raw_lines, start=1):
        where = f"{no}번째 품목"
        if not isinstance(raw, dict):
            raise TpError(f"{where} 모양이 틀렸습니다")
        spec = _text(raw, "공장사양코드")
        numbers = {}
        for key in ("수량", "승인TP"):
            if key not in raw:
                raise TpError(f"{where}에 '{key}' 가 없습니다")
            try:
                numbers[key] = parse_amount(raw[key], style)
            except AmountError as e:
                raise TpError(f"{where} {key}: {e}") from None
            seen.append(raw[key].strip())
        if numbers["수량"] == 0:
            raise TpError(f"{where}: 수량이 0 입니다")
        lines.append(TpLine(spec, numbers["수량"], numbers["승인TP"]))
    subtotal = None
    raw_total = data.get("승인TP합계")
    if raw_total not in (None, ""):
        try:
            subtotal = parse_amount(raw_total, style)
        except AmountError as e:
            raise TpError(f"승인TP합계: {e}") from None
        seen.append(str(raw_total).strip())
    try:
        _check_ambiguous(seen, style)
    except ExtractionError as e:
        raise TpError(str(e)) from None
    return TpDoc(source, print_, spr, q_no, requested, valid_until, lines, subtotal)


def subtotal_notes(tp: TpDoc) -> list[str]:
    """키인 파일 TP 합계에 관한 알림(설계 24.9). TP 금액 · 합계는 서류 글자 그대로 쓰고 프로그램이 만들지 않는다."""
    line_sum = exact(lambda: sum((line.total for line in tp.lines), Decimal(0)))
    if tp.subtotal is None:
        return [f"TP 추출 파일에 서류 합계(승인TP합계)가 없어 키인 파일 TP 합계에 줄 금액을 더한 {show_money(line_sum)} 를 적었습니다. "
                "TP 서류의 합계와 같은지 확인하세요"]
    if line_sum != tp.subtotal:
        return [f"TP 서류의 줄 금액 합 {show_money(line_sum)} 와 서류 합계 {show_money(tp.subtotal)} 가 다릅니다(서류가 줄 금액을 "
                f"반올림해 적은 것으로 보입니다). 키인 파일 TP 합계에는 서류 합계 {show_money(tp.subtotal)} 를 그대로 적었습니다. "
                "시스템에는 서류에 적힌 값을 넣으세요"]
    return []


# ---- 맞추기 ----
def _pairs(spec_qty) -> Counter:
    return Counter((spec_key(spec), qty) for spec, qty in spec_qty)


EXPIRED_OK = "유효기간 지난 TP, 사용자 확인"


def expired_note(tp: TpDoc, today: date) -> str:
    """유효기간이 지난 TP 를 사용자가 확인하고 넣을 때 키인 파일 · TP기록에 남기는 글."""
    return f"{EXPIRED_OK}({today})"


def match_tp(tp: TpDoc, ledger: list[LedgerRow], today: date, allow_expired: bool = False) -> TpMatch:
    """TP 칸이 빈 PO 가운데 (사양 코드 · 수량) 묶음이 TP 줄 묶음과 똑같은 PO 가 딱 하나일 때만 그 PO 를 돌려준다.

    유효기간이 지났으면 확인필요. 사용자가 확인했으면(allow_expired) 유효기간만 넘기고 나머지 맞추기는 그대로 한다(설계 24.7).
    """
    if tp.valid_until < today and not allow_expired:
        return TpMatch(None, f"TP 유효기간({tp.valid_until})이 지났습니다. 새 TP 를 받거나, 사용자가 확인하면 "
                             f"tp-apply <TP추출JSON> --allow-expired 로 넣을 수 있습니다", CHECK)
    want = _pairs((line.spec, line.qty) for line in tp.lines)
    by_po: dict[str, list[LedgerRow]] = {}
    for row in ledger:
        by_po.setdefault(row.po_no, []).append(row)
    full: list[str] = []
    near: list[str] = []
    blank: list[str] = []
    for po_no, rows in by_po.items():
        if any(row.tp for row in rows):
            continue                                    # 이미 TP 가 들어간 PO 는 후보가 아니다
        if any(not spec_key(row.spec) for row in rows):
            blank.append(po_no)                         # 사양 코드를 모르면 맞춰 볼 수 없다
            continue
        have = _pairs((row.spec, row.ordered) for row in rows)
        if have == want:
            po_date = rows[0].po_date
            if isinstance(po_date, date) and tp.requested < po_date:
                near.append(f"{po_no}: TP 요청일({tp.requested})이 발주일({po_date})보다 앞입니다")
            else:
                full.append(po_no)
        elif {s for s, _ in have} & {s for s, _ in want}:
            only_tp, only_po = sum((want - have).values()), sum((have - want).values())
            near.append(f"{po_no}: 일부 품목만 맞습니다(TP 에만 있는 줄 {only_tp}개 · PO 에만 있는 줄 {only_po}개)")
    tail = f" 공장 사양 코드가 없는 품목이 있어 맞춰 볼 수 없는 PO: {', '.join(blank)}." if blank else ""
    if len(full) == 1:
        return TpMatch(full[0], f"공장 사양 코드 · 수량이 모두 같고 요청일이 발주일 이후입니다({tp.q_no})", USED)
    if len(full) > 1:
        return TpMatch(None, f"맞는 PO 가 둘 이상입니다: {', '.join(full)}. 어느 PO 의 TP 인지 알 수 없어 넣지 않았습니다.{tail}", CHECK,
                       full)
    if near:   # 일부만 맞는 PO 는 다른 PO 일 수 있다. 아직 오지 않은 PO 를 기다리도록 「아직 쓰지 않음」으로 두고 이유만 남긴다
        return TpMatch(None, "맞는 PO 가 아직 없습니다. 비슷한 PO: " + "; ".join(near) + "." + tail, WAIT)
    return TpMatch(None, "맞는 PO 가 아직 없습니다." + tail, WAIT)


def tp_fill(tp: TpDoc, rows: list[LedgerRow], note: str = "") -> TpFill:
    """맞은 PO 의 줄마다 (단가 · 금액 · 반올림했나). 열쇠는 고객 품목코드(item_code)."""
    pool = list(tp.lines)
    lines: dict[str, tuple[Decimal, Decimal, bool]] = {}
    for row in rows:
        found = next((line for line in pool if spec_key(line.spec) == spec_key(row.spec) and line.qty == row.ordered), None)
        if found is None:
            raise TpError(f"PO {row.po_no} 의 {row.part} 에 맞는 TP 줄이 없습니다")
        pool.remove(found)
        unit, rounded = unit_price(found.total, found.qty)
        key = item_code(row.part)
        if key in lines:
            raise TpError(f"같은 품목코드({row.part})가 한 PO 에 두 줄이라 줄마다 TP 를 나눠 넣을 수 없습니다. 대표에게 알려 주세요")
        lines[key] = (unit, found.total, rounded)
    label = f"{tp.q_no} · 요청 {tp.requested} · 유효 {tp.valid_until}"
    return TpFill(f"{label} · {note}" if note else label, lines, tp.subtotal)


# ---- TP기록 ----
def append_tp_record(data: Path, row: dict) -> None:
    """TP기록에 한 줄. 망가진 파일이면 RecordFileError."""
    append_record_csv(Path(data) / TP_RECORD, TP_COLUMNS, TP_REQUIRED, [row])


def read_tp_records(data: Path) -> list[dict]:
    """TP기록의 줄들. 없으면 빈 목록, 망가졌으면(0바이트 · 머리글 없음 · 잘림) RecordFileError."""
    return read_record_csv(Path(data) / TP_RECORD, TP_REQUIRED)


def latest_tp(data: Path) -> dict[str, dict]:
    latest: dict[str, dict] = {}
    for row in read_tp_records(data):
        latest[row.get("원본지문", "")] = row
    return latest


def _stamp(now: datetime) -> str:
    return now.strftime("%Y-%m-%d %H:%M:%S")


def record(data: Path, now: datetime, tp_source: str, print_: str, state: str, po_no: str = "", reason: str = "") -> None:
    append_tp_record(data, {"처리일시": _stamp(now), "원본파일": tp_source, "원본지문": print_, "상태": state,
                            "PO번호": po_no, "사유": reason})


def pending_tps(data: Path) -> list[Pending]:
    """Approved TP 폴더(하위 폴더 제외)의 PDF 중 TP기록에 「넣음」이 아닌 것. 같은 지문은 하나만."""
    folder = Path(data) / TP_IN
    if not folder.is_dir():
        return []
    latest = latest_tp(data)
    found, seen = [], set()
    for path in sorted(p for p in folder.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"):
        print_ = fingerprint(path)
        if print_ in seen:
            continue
        seen.add(print_)
        state = latest.get(print_, {}).get("상태", "")
        if state != USED:
            found.append(Pending(path, print_, state))
    return found


# ---- PO 정리 때: 아직 쓰지 않은 TP 가운데 이 PO 에 맞는 것 ----
@dataclass
class TpUse:
    doc: TpDoc
    fill: TpFill


def _used_elsewhere(data: Path, latest: dict[str, dict], new_rows: list[LedgerRow], po_no: str, today: date) -> list[str]:
    """이미 다른 PO 에 「넣음」인 TP 가 이 PO 와도 똑같이 맞으면 알림(검증6).

    TP 를 PO 보다 먼저 받으면 먼저 정리한 PO 에 들어가고, 똑같은 PO 를 나중에 정리할 때는 TP 가 이미 쓰여 맞춰 보지 않는다.
    TP 를 나중에 받았다면 「맞는 PO 가 둘 이상」으로 넣지 않았을 경우이므로, 어느 PO 의 TP 인지 사람이 확인하게 알린다(아무것도 바꾸지 않음).
    """
    if not new_rows:
        return []
    present = _present_prints(data)
    notes: list[str] = []
    for print_, rec in latest.items():
        other = rec.get("PO번호", "")
        if rec.get("상태") != USED or not other or other == po_no or print_ not in present:
            continue
        try:
            doc = load_tp(work_names(data, print_)[1])
        except TpError:
            continue
        if doc.fingerprint == print_ and match_tp(doc, new_rows, today, allow_expired=True).po_no == po_no:
            notes.append(f"TP {doc.q_no} 는 이미 PO {other} 에 넣었는데 이 PO({po_no})와도 똑같이 맞습니다. "
                         f"어느 PO 의 TP 인지 확인해 주세요(이 PO 에는 넣지 않았습니다)")
    return notes


def use_waiting_tp(data: Path, new_rows: list[LedgerRow], today: date) -> tuple["TpUse | None", list[str]]:
    """TP기록에서 「아직 쓰지 않음」인 TP 를 PO누적 전체 + 이 PO(아직 PO누적에 없는 줄들)와 맞춰 본다.

    tp-apply · tp-pending 과 같은 다툼 규칙(waiting_claims · clash_text, 검증2 E4): 모두 맞는 PO 가 딱 하나이고 그것이 이 PO 이며,
    이 PO 에 맞는 다른 TP(아직 쓰지 않음 · 확인필요 · 유효기간 지남)가 없을 때만 돌려준다. 다른 TP 가 「넣는 중」인 PO 는 후보가 아니다.
    유효기간이 지난 TP 가 이 PO 에 맞으면(이미 tp-pending 에서 알렸어도) 한 줄 알린다.
    """
    latest = latest_tp(data)
    po_no = new_rows[0].po_no if new_rows else ""
    used = _used_elsewhere(data, latest, new_rows, po_no, today)
    if not any(row.get("상태") in (WAIT, EXPIRED, CHECK) for row in latest.values()):
        return None, used
    busy = applying_pos(latest)
    try:
        ledger = [row for row in read_ledger(data) if row.po_no != po_no and row.po_no not in busy] + list(new_rows)
    except Exception as e:                              # PO누적을 읽을 수 없으면 TP 는 넣지 않는다(PO 쓰기에서 다시 걸린다)
        return None, [f"{ACCUM_FILE} 를 읽지 못해 아직 쓰지 않은 TP 를 맞춰 보지 않았습니다: {e}"]
    others: dict = {}
    claims, expired = waiting_claims(data, ledger, today, latest, states=(WAIT, CHECK, EXPIRED), others=others)
    notes: list[str] = list(used)
    for doc, held in others.get("held", []):
        if latest.get(doc.fingerprint, {}).get("상태") == WAIT:
            notes.append(f"아직 쓰지 않은 TP {doc.q_no} 는 이미 PO {', '.join(held)} 에 들어 있어 넣지 않았습니다. "
                         "「새 TP 왔어」로 그 TP 를 다시 넣으면 기록을 마무리합니다")
    for doc, full in others.get("full", []):
        if po_no in full:
            notes.append(f"아직 쓰지 않은 TP {doc.q_no} 가 이 PO 와 다른 PO 에 똑같이 맞아 넣지 않았습니다: {', '.join(full)}. "
                         "어느 PO 의 TP 인지 확인해 주세요")
    for doc, late, _ in expired:
        if late == po_no:
            notes.append(f"아직 쓰지 않은 TP {doc.q_no} 가 이 PO 에 맞지만 유효기간({doc.valid_until})이 지나 넣지 않았습니다. "
                         "넣으려면 「새 TP 왔어」라고 한 뒤 확인하세요")
    mine = claims.get(po_no, [])
    if not mine:
        return None, notes
    if len(mine) > 1:
        return None, notes + [clash_text([doc.q_no for doc, _, _ in mine], po_no)]
    doc, _, state = mine[0]
    if state == CHECK:                              # 확인필요 TP 가 이 PO 에 맞는다 — 말없이 넘기지 않는다(J-M5)
        return None, notes + [f"TP {doc.q_no}(확인필요)가 이 PO 에 맞습니다 — 「새 TP 왔어」로 다시 확인해 주세요"]
    if state != WAIT:
        return None, notes                          # 유효기간 지남 TP 는 PO 정리 때 넣지 않는다(위에서 알림)
    if is_locked(Path(data) / TP_RECORD):           # 넣을 TP 가 있을 때만 잠김을 본다(J-M3)
        return None, notes + [f"{TP_RECORD} 가 엑셀에 열려 있어 TP 를 넣지 않았습니다. 닫고 「PO번호 다시 처리해 줘」라고 하세요"]
    try:
        return TpUse(doc, tp_fill(doc, new_rows)), notes + subtotal_notes(doc)
    except TpError as e:
        return None, notes + [f"TP {doc.q_no} 를 넣지 못했습니다: {e}"]


def reset_used_tps(data: Path, now: datetime, po_no: str) -> int:
    """PO 를 다시 처리할 때, 그 PO 에 넣었던 TP 를 「아직 쓰지 않음」으로 되돌린다. 되돌린 개수."""
    count = 0
    for row in list(latest_tp(data).values()):
        if row.get("상태") in (USED, APPLYING) and row.get("PO번호") == po_no:
            record(data, now, row.get("원본파일", ""), row.get("원본지문", ""), WAIT, "", f"PO {po_no} 다시 처리로 되돌림")
            count += 1
    return count


# ---- 기다리던 TP 끼리 같은 PO 를 다투는지(retry_waiting · apply_tp 가 같이 쓴다, 검증2 E3) ----
def _present_prints(data: Path) -> set[str]:
    """Approved TP 폴더(하위 폴더 제외)에 지금 있는 TP PDF 의 지문. 폴더에서 뺀 TP 는 더 이상 다투지 않는다."""
    folder = Path(data) / TP_IN
    if not folder.is_dir():
        return set()
    return {fingerprint(p) for p in folder.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"}


def applying_pos(latest: dict[str, dict], exclude: str = "") -> dict[str, str]:
    """다른 TP 가 「넣는 중」으로 잡은 PO → 그 TP 원본파일. exclude 는 지금 보는 TP 의 지문."""
    return {row.get("PO번호", ""): row.get("원본파일", "") for fp, row in latest.items()
            if fp != exclude and row.get("상태") == APPLYING and row.get("PO번호")}


def waiting_claims(data: Path, ledger: list[LedgerRow], today: date, latest: dict[str, dict], exclude: str = "",
                   states: tuple[str, ...] = (WAIT,), others: "dict | None" = None
                   ) -> tuple[dict[str, list[tuple[TpDoc, Path, str]]], list[tuple[TpDoc, str, str]]]:
    """기다리던 TP(states, Approved TP 폴더에 있는 것)를 ledger(넣는 중 PO 를 뺀 것)와 맞춰 본다.

    (PO → [(TP, 추출 JSON, 상태)], 기간만 지난 TP 의 [(TP, 맞는 PO, 지문)]). 이미 PO누적에 들어간 Q번호 · 지문이 바뀐 추출은 뺀다.
    others 를 주면 알림용으로 「held」(이미 PO누적에 든 TP → 그 PO들) · 「full」(여러 PO 에 똑같이 맞은 TP → 그 PO들)을 모은다.
    """
    present = _present_prints(data)
    claims: dict[str, list[tuple[TpDoc, Path, str]]] = {}
    expired: list[tuple[TpDoc, str, str]] = []
    for print_, rec in latest.items():
        state = rec.get("상태", "")
        if print_ == exclude or state not in states or print_ not in present:
            continue
        path = work_names(data, print_)[1]
        try:
            doc = load_tp(path)
        except TpError:
            continue                                # 추출 JSON 이 없거나 깨졌으면 건너뛴다(새 TP 로 다시 읽으면 된다)
        if doc.fingerprint != print_:
            continue
        held = sorted({row.po_no for row in ledger if row.tp.strip() == doc.q_no})
        if held:                                    # 이미 PO누적에 들어간 TP 는 다른 PO 에 맞추지 않는다(tp-apply 가 마무리)
            if others is not None:
                others.setdefault("held", []).append((doc, held))
            continue
        if doc.valid_until < today:
            late = match_tp(doc, ledger, today, allow_expired=True).po_no
            if late is not None:
                expired.append((doc, late, print_))
            continue
        result = match_tp(doc, ledger, today)
        if result.po_no is not None:
            claims.setdefault(result.po_no, []).append((doc, path, state))
        elif result.full and others is not None:
            others.setdefault("full", []).append((doc, result.full))
    return claims, expired


def clash_text(q_nos: list[str], po_no: str) -> str:
    return (f"TP 둘 이상({', '.join(q_nos)})이 PO {po_no} 에 맞아 넣지 않았습니다 — 맞는 TP 하나만 남기세요"
            f"(틀린 TP PDF 를 {TP_IN} 폴더에서 빼고 「새 TP 왔어」라고 하세요)")


# ---- tp-apply ----
@dataclass
class TpOutcome:
    state: str
    po_no: str = ""
    keyin: str = ""
    reason: str = ""
    q_no: str = ""
    waiting: "list[str] | None" = None    # TP 가 아직 없는 PO(기록까지 마쳤을 때만 채운다)
    fingerprint: str = ""                 # 기록을 남긴 TP 의 지문
    notes: "list[str] | None" = None      # 넣었지만 알려 둘 것(TP 합계 등)


def _without_tp(rows: list[LedgerRow]) -> list[str]:
    status: dict[str, bool] = {}
    for row in rows:
        status[row.po_no] = status.get(row.po_no, True) and not row.tp
    return [po for po, empty in status.items() if empty]


def apply_tp(data: Path, extraction_path: Path, now: datetime, allow_expired: bool = False) -> TpOutcome:
    data = Path(data)
    if is_locked(data / TP_RECORD):
        raise TpError(f"{TP_RECORD} 가 엑셀에 열려 있습니다. 닫고 다시 하세요")
    try:
        tp = load_tp(extraction_path)
    except TpUnreadable as e:
        record(data, now, e.source, e.fingerprint, CHECK, "", str(e))
        return TpOutcome(CHECK, reason=str(e), fingerprint=e.fingerprint)
    except TpError as e:
        return TpOutcome(CHECK, reason=str(e))          # 지문을 믿을 수 없어 기록하지 않는다
    latest = latest_tp(data)
    last = latest.get(tp.fingerprint, {})
    if last.get("상태") == USED:
        return TpOutcome(SKIPPED, reason="이미 넣은 TP 입니다", q_no=tp.q_no)
    rows = read_ledger(data)
    note = expired_note(tp, now.date()) if allow_expired and tp.valid_until < now.date() else ""

    def done(state: str, reason: str, po_no: str = "") -> TpOutcome:
        record(data, now, tp.source, tp.fingerprint, state, po_no, reason)
        return TpOutcome(state, po_no, reason=reason, q_no=tp.q_no, waiting=_without_tp(read_ledger(data)),
                         fingerprint=tp.fingerprint)

    # 앞 실행이 넣다 꺼졌으면(검증2 F3) 다시 맞추지 않고 그때 정한 PO 에 마저 넣는다(다른 PO 로 가지 않게)
    resume = last.get("PO번호", "") if last.get("상태") == APPLYING else ""
    if not resume:
        holders = sorted({row.po_no for row in rows if row.tp.strip() == tp.q_no})    # 옛 판이 넣다 꺼져 PO누적에만 남은 TP
        if len(holders) > 1:
            return done(CHECK, f"TP {tp.q_no} 가 이미 여러 PO({', '.join(holders)})의 {ACCUM_FILE} TP 칸에 있습니다. 대표에게 알려 주세요")
        resume = holders[0] if holders else ""
        others = [r.get("원본파일", "") for r in latest.values() if r.get("원본지문") != tp.fingerprint
                  and r.get("상태") in (USED, APPLYING) and r.get("PO번호") == resume] if resume else []
        if others:       # 그 PO 에는 다른 TP 파일이 이미 「넣음」이다 = 같은 Q번호로 고쳐 온 TP. 이어 넣기가 아니다
            return done(CHECK, f"같은 Q번호의 다른 TP({', '.join(others)})가 이미 PO {resume} 에 들어 있습니다({tp.q_no}) — "
                               "고친 TP 면 키인 파일의 TP 칸을 바꿔야 하니 대표에게 알려 주세요(키인 · PO누적은 그대로 두었습니다)", resume)
    if resume:
        result = TpMatch(resume, f"앞서 PO {resume} 에 넣다 중간에 멈춘 TP 를 마저 넣었습니다({tp.q_no})", USED)
    else:
        busy = applying_pos(latest, tp.fingerprint)          # 다른 TP 가 「넣는 중」으로 잡은 PO 는 후보가 아니다(E3)
        free = [row for row in rows if row.po_no not in busy]
        result = match_tp(tp, free, now.date(), allow_expired)
        if result.po_no is None and busy:
            taken = match_tp(tp, rows, now.date(), allow_expired).po_no
            if taken in busy:
                return done(WAIT, f"맞는 PO {taken} 는 다른 TP({busy[taken]})를 넣는 중입니다. 그 TP 를 「새 TP 왔어」로 마저 넣은 뒤에도 "
                                  "이 TP 가 남으면 어느 TP 가 맞는지 확인해 주세요")
        if result.po_no is not None and busy:     # 넣는 중 PO 를 빼서 남은 PO 에 맞았으면 근거에 적는다(E4)
            dropped = [po for po in sorted(busy) if match_tp(tp, [r for r in rows if r.po_no in (po, result.po_no)], now.date(),
                                                             allow_expired).full]
            for po in dropped:
                result.reason += f" · PO {po} 는 다른 TP({busy[po]})를 넣는 중이라 빼고 맞춰 봤습니다"
        if result.po_no is not None:     # 기다리던 다른 TP 도 같은 PO 에 맞으면 넣지 않는다(retry_waiting 과 같은 판단)
            claims, _ = waiting_claims(data, free, now.date(), latest, tp.fingerprint, (WAIT, CHECK, EXPIRED))
            rivals = [doc.q_no for doc, _, _ in claims.get(result.po_no, [])]
            if rivals:
                return done(CHECK, clash_text([tp.q_no] + rivals, result.po_no))
    if note and result.po_no is not None:
        result.reason = f"{result.reason} · {note}"

    if result.po_no is None:
        return done(result.state, result.reason)
    po_rows = [row for row in rows if row.po_no == result.po_no]
    if not po_rows:
        return done(CHECK, f"앞서 TP 를 넣던 PO {result.po_no} 가 {ACCUM_FILE} 에 없습니다. 대표에게 알려 주세요")
    keyin = data / KEYIN_OUT / po_rows[0].keyin
    if not keyin.is_file():
        return done(CHECK, f"PO {result.po_no} 의 키인 파일 {po_rows[0].keyin} 이 {KEYIN_OUT} 폴더에 없습니다")
    try:
        fill = tp_fill(tp, po_rows, note)
    except TpError as e:
        return done(CHECK, str(e))
    locked = [name for name, path in ((ACCUM_FILE, ledger_path(data)), (keyin.name, keyin)) if is_locked(path)]
    if locked:
        raise TpError(f"엑셀에 열려 있어 아무것도 바꾸지 않았습니다: {', '.join(locked)}. 닫고 다시 하세요")
    if not (last.get("상태") == APPLYING and last.get("PO번호") == result.po_no):
        record(data, now, tp.source, tp.fingerprint, APPLYING, result.po_no,     # 먼저 「이 PO 에 넣는 중」을 남긴다
               "키인 파일 · PO누적에 넣는 중(여기서 멈췄으면 「새 TP 왔어」를 다시 하면 같은 PO 에 마저 넣습니다)")
    original = keyin.read_bytes()
    try:
        fill_tp(keyin, fill, data / "백업", now, same_ok=bool(resume))
    except KeyinError as e:
        return done(CHECK, str(e))

    def mark(all_rows: list[LedgerRow]) -> list[LedgerRow]:
        for row in all_rows:
            if row.po_no == result.po_no:
                row.tp = tp.q_no
        return all_rows
    try:
        update_ledger(data, now, mark)
    except Exception:
        keyin.write_bytes(original)                     # 키인 파일만 바뀐 채 남지 않게 되돌린다
        raise
    record(data, now, tp.source, tp.fingerprint, USED, result.po_no, result.reason)
    return TpOutcome(USED, result.po_no, keyin.name, result.reason, tp.q_no, _without_tp(read_ledger(data)), tp.fingerprint,
                     subtotal_notes(tp))


# ---- 사양 코드가 생기면 기다리던 TP 를 다시 맞춘다(검증2 P4) ----
def _squash(text: str) -> str:
    return "".join(str(text or "").split()).upper()


def _spec_wanted(table: dict):
    def wanted(part: str, factory: str, spec: str):
        found = factory_for(table, part)
        if found is not None and found.spec and factory and not spec_key(spec) and _squash(found.factory) == _squash(factory):
            return found
        return None
    return wanted


def spec_fill_targets(data: Path, table: dict) -> tuple[bool, list[Path]]:
    """공장코드표 table 로 빈 사양 칸을 채울 곳: (PO누적을 고치나, 고칠 키인 파일들). fill_blank_specs 와 factory-add 사전 검사가 같이 쓴다.

    PO누적을 읽지 못하면 예외를 그대로 올린다.
    """
    from workroom.keyin import read_keyin
    data = Path(data)
    wanted = _spec_wanted(table)
    ledger_needs = any(wanted(r.part, r.factory, r.spec) for r in read_ledger(data))
    keyins: list[Path] = []
    keyin_dir = data / KEYIN_OUT
    for path in sorted(keyin_dir.glob("키인_*.xlsx")) if keyin_dir.is_dir() else []:
        try:
            if any(wanted(r.part, r.factory, r.spec) for r in read_keyin(path).rows):
                keyins.append(path)
        except Exception:
            continue                                # 읽을 수 없는 키인 파일은 건드리지 않는다
    return ledger_needs, keyins


def fill_blank_specs(data: Path, now: datetime) -> tuple[list[str], list[str]]:
    """PO누적 · 키인 파일에서 공장 품목코드는 공장코드표와 같은데 사양 코드 칸만 빈 줄을 표의 사양 코드로 채운다.

    공장코드표를 사람이 엑셀에서 고쳤거나 factory-add 로 빈 사양 칸을 채운 뒤에 부른다. 있는 값은 바꾸지 않는다.
    (채운 고객 품목코드, 알림). 엑셀에 열려 있는 파일은 건드리지 않고 알림만.
    """
    from workroom.keyin import fill_factory
    data = Path(data)
    notes: list[str] = []
    try:
        table = load_factory(data / FACTORY_FILE)
    except FactoryError as e:
        return [], [str(e)]
    if not table:
        return [], []
    filled: list[str] = []
    try:
        ledger_needs, keyins = spec_fill_targets(data, table)
    except Exception as e:
        return [], [f"{ACCUM_FILE} 를 읽지 못해 사양 코드를 채우지 못했습니다: {e}"]
    wanted = _spec_wanted(table)
    targets = ([ledger_path(data)] if ledger_needs else []) + keyins
    locked = [f"{path.name}({state})" for path in targets if (state := lock_state(path))]
    if locked:      # 하나라도 열려 있거나 읽기 전용이면 아무것도 고치지 않는다(PO누적과 키인 파일이 어긋나지 않게). 알림만
        return [], [f"고칠 수 없는 파일이 있어 빈 사양 코드를 채우지 못했습니다: {', '.join(locked)}. 닫거나 읽기 전용을 풀고 다시 하세요"]
    if ledger_needs:
        def change(all_rows: list[LedgerRow]) -> list[LedgerRow]:
            for row in all_rows:
                found = wanted(row.part, row.factory, row.spec)
                if found is not None:
                    row.spec = found.spec
                    if row.part not in filled:
                        filled.append(row.part)
            return all_rows
        update_ledger(data, now, change)
    for path in keyins:
        try:
            for part in fill_factory(path, table, data / "백업", now):
                if part not in filled:
                    filled.append(part)
        except FactoryError as e:
            notes.append(str(e))
        except Exception:
            continue                                # 읽을 수 없는 키인 파일은 건드리지 않는다
    return filled, notes


def retry_waiting(data: Path, now: datetime, skip: str = "") -> list[str]:
    """「아직 쓰지 않음」인 TP 가운데 지금 PO누적과 맞는 PO 가 딱 하나인 것을 넣는다(다시 처리 없이 · T&C 는 건드리지 않음).

    먼저 기다리던 TP 를 모두 맞춰 보고(waiting_claims — apply_tp 와 같은 판단), 같은 PO 에 둘 이상 맞으면 그 PO 에는 아무것도
    넣지 않고 알린다. 다투는 쪽에는 확인필요 · 유효기간 지남 TP 도 들어간다(Approved TP 폴더에 있는 것만).
    「넣는 중」(앞 실행이 넣다 꺼짐) TP 의 PO 는 다른 TP 에 주지 않는다(그 TP 는 「새 TP 왔어」로 마저 넣는다).
    유효기간이 지난 TP 가 맞으면 「유효기간 지남」으로 기록하고 한 번만 알린다(tp-pending 목록에는 남는다).
    맞는 PO 가 없으면 TP기록에 아무것도 더하지 않는다. skip: 방금 tp-apply 로 따로 맞춰 본 TP 의 지문.
    """
    data = Path(data)
    latest = latest_tp(data)
    if not any(row.get("상태") == WAIT and fp != skip for fp, row in latest.items()):
        return []
    if is_locked(data / TP_RECORD):
        return [f"{TP_RECORD} 가 엑셀에 열려 있어 기다리던 TP 를 다시 맞춰 보지 않았습니다. 닫고 다시 하세요"]
    busy = applying_pos(latest)
    try:
        ledger = [row for row in read_ledger(data) if row.po_no not in busy]   # 넣는 중인 PO 는 후보에서 뺀다
    except Exception as e:
        return [f"{ACCUM_FILE} 를 읽지 못해 기다리던 TP 를 다시 맞춰 보지 않았습니다: {e}"]
    claims, expired = waiting_claims(data, ledger, now.date(), latest, states=(WAIT, CHECK, EXPIRED))
    lines: list[str] = []
    for doc, po_no, print_ in expired:
        if latest.get(print_, {}).get("상태") != WAIT or print_ == skip:
            continue                                # 이미 한 번 알렸다(유효기간 지남)
        record(data, now, latest[print_].get("원본파일", ""), print_, EXPIRED, "",
               f"PO {po_no} 에 맞지만 유효기간({doc.valid_until})이 지났습니다")
        lines.append(f"기다리던 TP {doc.q_no} 가 PO {po_no} 에 맞지만 유효기간({doc.valid_until})이 지나 넣지 않았습니다. "
                     "넣으려면 「새 TP 왔어」라고 한 뒤 확인하세요")
    for po_no, docs in claims.items():
        mine = [(doc, path) for doc, path, state in docs if state == WAIT and doc.fingerprint != skip]
        if not mine:
            continue                                # 기다리던 TP 가 없는 PO(확인필요 TP 끼리)는 여기서 다루지 않는다
        if len(docs) > 1:
            lines.append(clash_text([doc.q_no for doc, _, _ in docs], po_no))
            continue
        doc, path = mine[0]
        try:
            outcome = apply_tp(data, path, now)
        except Exception as e:
            lines.append(f"기다리던 TP {doc.q_no} 를 다시 맞춰 보다 멈췄습니다: {e}")
            continue
        if outcome.state == USED:
            lines.append(f"다시 맞춰 넣은 TP: {doc.q_no} → PO {outcome.po_no} (키인 파일 {outcome.keyin} · {ACCUM_FILE} TP 칸)")
            lines.extend(f"알림: {note}" for note in outcome.notes or [])
        elif outcome.reason:
            lines.append(f"기다리던 TP {doc.q_no}: {outcome.state} — {outcome.reason}")
    return lines


def refresh_and_retry(data: Path, now: datetime, skip: str = "") -> list[str]:
    """빈 사양 코드를 공장코드표로 채우고, 기다리던 TP 를 다시 맞춘다. 사용자에게 보일 줄들."""
    filled, notes = fill_blank_specs(data, now)
    lines = [f"사양 코드를 공장코드표에서 채웠습니다: {', '.join(filled)}"] if filled else []
    lines += [f"알림: {note}" for note in notes]
    return lines + retry_waiting(data, now, skip)
