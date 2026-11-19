"""모아 보기 엑셀: 저장된 이슈 메모와 PO누적을 모아 「오늘의업무\\업무정리_날짜.xlsx」 한 파일로 만든다.

읽기만 하고 계산하지 않는다(지난 날 수 · 7일 안 판정 · 오래됨 표시만 날짜 차이로 센다).
모든 칸은 글자이고 수식은 쓰지 않는다. 결과 파일은 열지 않는다.
"""
from __future__ import annotations

import json
from datetime import date, datetime, timedelta
from pathlib import Path

import openpyxl
from openpyxl.styles import Font

from workroom.excel_out import _fit, _save, is_locked
from workroom.mail import ISSUES, TODAY, mail_root
from workroom.mail.parse import KST, to_kst
from workroom.po_ledger import LedgerError, read_ledger

SHEETS = ("오늘 할 일", "① 답할 메일", "② PO 진행", "③ 공장 문의", "④ 빠진 첨부", "이슈 목록")
ACTION_HEAD = ["날짜", "지난 날 수", "이슈", "누구에게", "무엇을", "초안", "추정"]
PO_HEAD = ["PO번호", "고객", "PO 받음", "시스템 입력", "공장 승인", "TP", "출하", "납기 회신", "다음 할 일", "근거 메일", "비고"]
SOON_DAYS = 7
OLD_DAYS = 7
ALL_PO = "이슈 전체"


class TodayError(Exception):
    """모아 보기를 만들 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


def now_kst() -> datetime:
    """지금 한국 시각(시험에서 바꿔 끼울 수 있게 따로 둠)."""
    return datetime.now(KST)


def _lst(v) -> list:
    return v if isinstance(v, list) else []


def _s(v) -> str:
    return "" if v is None else str(v)


def _date(v) -> date | None:
    try:
        return date.fromisoformat(_s(v))
    except ValueError:
        return None


def load_notes(data: Path) -> list[dict]:
    """이슈 폴더의 지금 판만(지난판 폴더는 보지 않음). 정리일시 오래된 것부터."""
    folder = mail_root(Path(data)) / ISSUES
    notes = []
    if folder.is_dir():
        for p in sorted(folder.glob("*.json")):
            try:
                n = json.loads(p.read_text(encoding="utf-8-sig"))
            except (OSError, ValueError, RecursionError):
                continue
            if isinstance(n, dict) and n.get("이슈ID") == p.stem and n.get("정리일시"):   # 떠도는 사본은 뺀다
                notes.append(n)
    notes.sort(key=lambda n: _s(n.get("정리일시")))
    return notes


def _iid(n: dict) -> str:
    return _s(n.get("이슈ID"))


def _draft_text(n: dict, no) -> str:
    if no in (None, ""):
        return ""
    for d in _lst(n.get("초안")):
        if isinstance(d, dict) and _s(d.get("번호")) == _s(no):
            return f"{_s(d.get('번호'))} · {_s(d.get('제목'))}"
    return _s(no)


def all_actions(notes: list[dict]) -> list[dict]:
    """모든 메모의 다음 할 일 + follow-up 을 날짜 · 순서 순으로."""
    out = []
    for n in notes:
        for a in _lst(n.get("다음 할 일")):
            if not isinstance(a, dict) or _date(a.get("언제")) is None:
                continue
            order = a.get("순서")
            out.append({"날짜": _date(a["언제"]), "순서": order if isinstance(order, int) else 99, "이슈": _iid(n),
                        "누구에게": _s(a.get("누구에게")), "무엇을": _s(a.get("무엇을")),
                        "초안": _draft_text(n, a.get("초안 번호")), "추정": "추정" if a.get("추정") is True else ""})
        for f in _lst(n.get("follow-up")):
            if not isinstance(f, dict) or _date(f.get("날짜")) is None:
                continue
            out.append({"날짜": _date(f["날짜"]), "순서": 99, "이슈": _iid(n), "누구에게": _s(f.get("대상")),
                        "무엇을": _s(f.get("무엇을")), "초안": "", "추정": ""})
    out.sort(key=lambda a: (a["날짜"], a["순서"], a["이슈"]))
    return out


def due_actions(data: Path, today: date) -> list[dict]:
    """오늘까지 해야 하는(날짜 <= 오늘) 일. 가장 오래 밀린 것이 맨 위."""
    return [a for a in all_actions(load_notes(data)) if a["날짜"] <= today]


def _action_row(a: dict, today: date | None) -> list[str]:
    late = str((today - a["날짜"]).days) if today and a["날짜"] <= today else ""
    return [a["날짜"].isoformat(), late, a["이슈"], a["누구에게"], a["무엇을"], a["초안"], a["추정"]]


def _owes_reply(n: dict) -> bool:
    """우리 차례인 이슈: 우리차례 칸이 참이거나, 고객 · 공장에게 「답/회신/reply」 할 일이 있는 메모."""
    if n.get("우리차례"):
        return True
    for a in _lst(n.get("다음 할 일")):
        if isinstance(a, dict) and _s(a.get("누구에게")) in ("고객", "공장"):
            what = _s(a.get("무엇을")).lower()
            if any(w in what for w in ("답", "회신", "reply")):
                return True
    return False


def _ids(value) -> list[str]:
    if isinstance(value, str):
        return [value] if value else []
    return [str(x) for x in value if x] if isinstance(value, list) else []


def _po_rows(notes: list[dict], ledger) -> list[list[str]]:
    groups: dict[str, list] = {}
    for r in ledger:
        groups.setdefault(r.po_no, []).append(r)
    po_order = list(groups)
    for n in notes:
        status = n.get("상태") if isinstance(n.get("상태"), dict) else {}
        for po in [p for p in _lst(n.get("PO번호들")) if isinstance(p, str)] + [k for k in status if k != ALL_PO]:
            if po not in groups and po not in po_order:
                po_order.append(po)
    rows = []
    for po in po_order:
        lines = groups.get(po, [])
        with_status = [n for n in notes if isinstance(n.get("상태"), dict) and isinstance(n["상태"].get(po), dict)]
        with_po = [n for n in notes if po in (_lst(n.get("PO번호들")))]
        latest = (with_status or with_po or [None])[-1]    # notes 는 정리일시 순이라 마지막이 가장 최근
        stages = latest["상태"].get(po, {}) if latest and with_status else {}
        evid: list[str] = []
        for cell in stages.values():
            if isinstance(cell, dict):
                evid += [m for m in _ids(cell.get("근거메일")) if m not in evid]

        def stage(name):
            cell = stages.get(name)
            return _s(cell.get("값")) if isinstance(cell, dict) else ""

        acts = all_actions([latest]) if latest else []
        tps: list[str] = []
        for r in lines:
            if r.tp and r.tp not in tps:
                tps.append(r.tp)
        customer = lines[0].customer if lines else _s(latest.get("고객")) if latest else ""
        rows.append([po, customer, "✔" if lines else "", stage("시스템 입력"), stage("공장 승인"), " · ".join(tps),
                     " · ".join(f"{r.shipped} / {r.ordered}" for r in lines), stage("납기 회신"),
                     f"{acts[0]['날짜'].isoformat()} {acts[0]['무엇을']}" if acts else "", ", ".join(evid),
                     "" if lines else "PO누적에 없음"])
    return rows


def _is_factory(n: dict, addr: str, linked: bool) -> bool:
    return n.get("상대") == "공장" or linked or "factory" in addr.lower()


def _factory_rows(notes: list[dict]) -> list[list[str]]:
    rows = []
    for n in notes:
        to_factory = {_s(a.get("초안 번호")) for a in _lst(n.get("다음 할 일"))
                      if isinstance(a, dict) and a.get("누구에게") == "공장" and a.get("초안 번호") not in (None, "")}
        for d in _lst(n.get("초안")):
            if not isinstance(d, dict):
                continue
            addr = _s(d.get("받는 사람"))
            if _is_factory(n, addr, _s(d.get("번호")) in to_factory):
                first = (_s(d.get("본문")).splitlines() or [""])[0]
                rows.append([addr, _iid(n), _s(d.get("번호")), _s(d.get("제목")), first])
    rows.sort(key=lambda r: (r[0], r[1], r[2]))   # 받는 사람끼리 모음
    return rows


def _missing_rows(notes: list[dict]) -> list[list[str]]:
    rows = []
    for n in notes:
        for m in _lst(n.get("빠진 첨부")):
            text = " · ".join(f"{k}: {_s(v)}" for k, v in m.items()) if isinstance(m, dict) else _s(m)
            rows.append([_iid(n), text])
    return rows


def _put(ws, head: list[str], rows: list[list[str]]) -> None:
    ws.append(head)
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in rows:
        ws.append([v if v != "" else None for v in r])
    ws.freeze_panes = "A2"


def build_today(data: Path, today: date, now: datetime) -> Path:
    """업무정리 엑셀을 만든다. 파일이 엑셀에 열려 있으면 아무것도 쓰지 않는다."""
    data = Path(data)
    path = mail_root(data) / TODAY / f"업무정리_{today.isoformat()}.xlsx"
    if is_locked(path):
        raise TodayError(f"{path.name} 가 엑셀에 열려 있습니다. 닫고 다시 하세요")
    notes = load_notes(data)
    try:
        ledger = read_ledger(data)
    except LedgerError as e:
        raise TodayError(str(e)) from None
    actions = all_actions(notes)
    due = [a for a in actions if a["날짜"] <= today]
    soon = [a for a in actions if today < a["날짜"] <= today + timedelta(days=SOON_DAYS)]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEETS[0]
    ws.append(ACTION_HEAD)
    for r in due:
        ws.append([v or None for v in _action_row(r, today)])
    ws.append([])
    ws.append([f"곧 할 일 ({SOON_DAYS}일 안)"])
    for r in soon:
        ws.append([v or None for v in _action_row(r, None)])
    for c in ws[1]:
        c.font = Font(bold=True)
    ws.cell(len(due) + 3, 1).font = Font(bold=True)
    ws.freeze_panes = "A2"

    reply = [[_iid(n), _s(n.get("상대")), _s(n.get("핵심")), _s(n.get("기다린날")), ", ".join(_ids(n.get("읽은 메일")))]
             for n in notes if _owes_reply(n)]
    _put(wb.create_sheet(SHEETS[1]), ["이슈", "상대", "핵심", "기다린 날", "근거 메일"], reply)
    _put(wb.create_sheet(SHEETS[2]), PO_HEAD, _po_rows(notes, ledger))
    _put(wb.create_sheet(SHEETS[3]), ["받는 사람", "이슈", "초안 번호", "제목", "본문 첫 줄"], _factory_rows(notes))
    _put(wb.create_sheet(SHEETS[4]), ["이슈", "내용"], _missing_rows(notes))
    old_before = to_kst(now) - timedelta(days=OLD_DAYS)
    listing = []
    for n in notes:
        stamp = _s(n.get("정리일시"))
        try:
            then = datetime.fromisoformat(stamp)
            old = (then if then.tzinfo else then.replace(tzinfo=KST)) < old_before
        except (ValueError, TypeError):
            old = False
        listing.append([_iid(n), _s(n.get("제목")), _s(n.get("상대")), stamp, "✔" if old else ""])
    _put(wb.create_sheet(SHEETS[5]), ["이슈ID", "제목", "상대", "정리일시", "오래됨"], listing)
    for sheet in wb:
        for row in sheet.iter_rows():
            for c in row:
                if c.value is not None:
                    c.value = str(c.value)
                    c.data_type = "s"    # 글자로만 둔다(= 로 시작해도 수식이 되지 않게)
                    c.number_format = "@"
        _fit(sheet)
    path.parent.mkdir(parents=True, exist_ok=True)
    _save(wb, path)
    return path
