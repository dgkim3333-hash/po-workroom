"""모아 보기 엑셀: 저장된 이슈 메모와 PO누적을 모아 「오늘의업무\\업무정리_날짜.xlsx」 한 파일로 만든다.

읽기만 하고 계산하지 않는다(지난 날 수 · 7일 안 판정 · 오래됨 표시 · 기다린 날만 날짜 차이로 센다).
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
from workroom.mail.issue import ID_RE, item_numbers
from workroom.mail.parse import KST, to_kst
from workroom.mail.settings import MailSettings, load_mail_settings
from workroom.mail.show import is_factory_company, waiting
from workroom.mail.store import load_meta
from workroom.po_ledger import LedgerError, read_ledger

SHEETS = ("오늘 할 일", "① 답할 메일", "② PO 진행", "③ 공장 문의", "④ 빠진 첨부", "이슈 목록")
ACTION_HEAD = ["날짜", "지난 날 수", "이슈", "누구에게", "무엇을", "초안", "추정", "번호"]
SOON_DAYS = 7
OLD_DAYS = 7
ALL_PO = "이슈 전체"
CHAT_TOP = 5
FACTORY_WORDS = ("공장", "factory")
CUSTOMER_WORDS = ("고객", "customer")
INSIDE_WORDS = ("사내", "내부")
REPLY_WORDS = ("답", "회신", "reply")     # 「답」 이 답장 · 답변도 잡는다
NOT_REPLY_WORDS = ("기다리", "재촉", "wait", "follow up", "follow-up", "chase")   # 답을 기다리는 일은 답장이 아님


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


def _done(item: dict) -> bool:
    return item.get("끝남") is True


def all_actions(notes: list[dict]) -> list[dict]:
    """모든 메모의 끝나지 않은 다음 할 일 + follow-up 을 날짜 · 순서 순으로(번호는 mail-done 에 쓰는 번호)."""
    out = []
    for n in notes:
        for no, a in item_numbers(n):
            if _done(a):
                continue
            if no.startswith("F"):
                if _date(a.get("날짜")) is None:
                    continue
                out.append({"날짜": _date(a["날짜"]), "순서": 99, "번호": no, "이슈": _iid(n),
                            "누구에게": _s(a.get("대상")), "무엇을": _s(a.get("무엇을")), "초안": "", "추정": ""})
                continue
            if _date(a.get("언제")) is None:
                continue
            order = a.get("순서")
            out.append({"날짜": _date(a["언제"]), "순서": order if isinstance(order, int) else 99, "번호": no,
                        "이슈": _iid(n), "누구에게": _s(a.get("누구에게")), "무엇을": _s(a.get("무엇을")),
                        "초안": _draft_text(n, a.get("초안 번호")), "추정": "추정" if a.get("추정") is True else ""})
    out.sort(key=lambda a: (a["날짜"], a["순서"], a["이슈"]))
    return out


def due_actions(data: Path, today: date) -> list[dict]:
    """오늘까지 해야 하는(날짜 <= 오늘) 일. 가장 오래 밀린 것이 맨 위(엑셀 순서)."""
    return [a for a in all_actions(load_notes(data)) if a["날짜"] <= today]


def chat_lines(due: list[dict], limit: int = CHAT_TOP) -> list[str]:
    """대화창에 보일 줄: 오늘에 가까운 것(날짜가 늦은 것)부터 limit 개. 「이슈 번호번」 으로 mail-done 을 부른다."""
    ordered = sorted(due, key=lambda a: (-a["날짜"].toordinal(), a["순서"], a["이슈"], a["번호"]))
    return [f"- {a['날짜'].isoformat()} · {a['이슈']} {a['번호']}번 · {a['누구에게']} · {a['무엇을']}"
            for a in ordered[:limit]]


def _action_row(a: dict, today: date | None) -> list[str]:
    late = str((today - a["날짜"]).days) if today and a["날짜"] <= today else ""
    return [a["날짜"].isoformat(), late, a["이슈"], a["누구에게"], a["무엇을"], a["초안"], a["추정"], a["번호"]]


def party_of(text: str, settings: MailSettings) -> str:
    """받는 사람 · 누구에게 글로 「공장」 · 「고객」 · 「사내」 를 가른다(모르면 빈 글자)."""
    low = _s(text).lower()
    if any(w in low for w in FACTORY_WORDS):
        return "공장"
    if any(w in low for w in CUSTOMER_WORDS):
        return "고객"
    if any(w in low for w in INSIDE_WORDS):
        return "사내"
    for token in low.replace(",", " ").replace(";", " ").replace("<", " ").replace(">", " ").split():
        if "@" not in token:
            continue
        domain = token.rpartition("@")[2].strip(".")
        if domain in {d.lower() for d in settings.company_domains}:
            return "사내"
        for name, domains in settings.companies.items():
            if domain in {d.lower() for d in domains}:
                return "공장" if is_factory_company(name, settings) else "고객"
    return ""


def _action_party(n: dict, a: dict, settings: MailSettings) -> str:
    """다음 할 일의 상대: 누구에게 글로 먼저, 모르면 이슈 메모의 상대(고객 · 공장일 때)."""
    party = party_of(_s(a.get("누구에게")), settings)
    if party:
        return party
    return _s(n.get("상대")) if n.get("상대") in ("고객", "공장") else ""


def _is_reply(n: dict, a: dict, settings: MailSettings) -> bool:
    what = _s(a.get("무엇을")).lower()
    return (_action_party(n, a, settings) in ("고객", "공장") and any(w in what for w in REPLY_WORDS)
            and not any(w in what for w in NOT_REPLY_WORDS))


def _owes_reply(n: dict, settings: MailSettings, turn) -> bool:
    """우리 차례인 이슈: 끝나지 않은 고객 · 공장 「답 · 회신 · reply」 할 일(기다리기 · 재촉은 아님)이 있거나,
    메모의 우리차례가 true 이거나, 읽은 메일로 다시 센 우리차례가 true(고객 · 공장 할 일이 모두 끝났으면 쓰지 않음)."""
    acts = [a for a in _lst(n.get("다음 할 일")) if isinstance(a, dict)]
    if any(_is_reply(n, a, settings) and not _done(a) for a in acts):
        return True
    if n.get("우리차례") is True:
        return True
    partner = [a for a in acts if _action_party(n, a, settings) in ("고객", "공장")]
    return turn is True and not (partner and all(_done(a) for a in partner))


def _ids(value) -> list[str]:
    if isinstance(value, str):
        return [value] if value else []
    return [str(x) for x in value if x] if isinstance(value, list) else []


def _note_waiting(data: Path, n: dict, settings: MailSettings, today: date) -> dict:
    """메모의 읽은 메일로 기다림을 오늘 날짜로 다시 센다(메모에 적힌 값은 쓰지 않는다)."""
    metas = []
    for mid in _ids(n.get("읽은 메일")):
        if not ID_RE.fullmatch(mid):
            continue
        try:
            metas.append(load_meta(data, mid))
        except (OSError, ValueError):
            continue
    return waiting(metas, settings, today)


def _waited_text(w: dict) -> str:
    days = w.get("기다린날")
    if days is None:
        return "모름" if w.get("마지막바깥메일") else ""
    return f"{days} (추정)" if w.get("기다린날추정") else str(days)


def po_head(stages: list[str]) -> tuple[list[str], list[str]]:
    """② PO 진행 칸: 단계는 메일설정의 단계 이름. TP · 출하(PO누적)는 「공장 승인」 뒤(없으면 단계 끝)에."""
    split = stages.index("공장 승인") + 1 if "공장 승인" in stages else len(stages)
    head = ["PO번호", "고객", "PO 받음", *stages[:split], "TP", "출하", *stages[split:], "다음 할 일", "근거 메일", "비고"]
    return head, list(stages)


def _po_rows(notes: list[dict], ledger, stage_names: list[str], head: list[str]) -> list[list[str]]:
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
        cells = {"PO번호": po, "고객": customer, "PO 받음": "✔" if lines else "", "TP": " · ".join(tps),
                 "출하": " · ".join(f"{r.shipped} / {r.ordered}" for r in lines),
                 "다음 할 일": f"{acts[0]['날짜'].isoformat()} {acts[0]['무엇을']}" if acts else "",
                 "근거 메일": ", ".join(evid), "비고": "" if lines else "PO누적에 없음(확인 필요)"}
        for name in stage_names:
            cells[name] = stage(name)
        rows.append([cells.get(h, "") for h in head])
    return rows


def _factory_rows(notes: list[dict], settings: MailSettings) -> list[list[str]]:
    """공장에게 가는 초안: 받는 사람 글 · 도메인(메일설정의 공장) → 이어진 다음 할 일의 상대 → 메모의 상대 순으로 가른다.
    이어진 할 일이 모두 끝났으면 뺀다."""
    rows = []
    for n in notes:
        linked: dict[str, list[dict]] = {}
        for a in _lst(n.get("다음 할 일")):
            if isinstance(a, dict) and a.get("초안 번호") not in (None, ""):
                linked.setdefault(_s(a.get("초안 번호")), []).append(a)
        for d in _lst(n.get("초안")):
            if not isinstance(d, dict):
                continue
            addr, no = _s(d.get("받는 사람")), _s(d.get("번호"))
            acts = linked.get(no, [])
            if acts and all(_done(a) for a in acts):
                continue
            party = party_of(addr, settings)
            if not party:
                party = next((p for p in (_action_party(n, a, settings) for a in acts) if p), "")
            if not party:
                party = _s(n.get("상대"))
            if party == "공장":
                first = (_s(d.get("본문")).splitlines() or [""])[0]
                rows.append([addr, _iid(n), no, _s(d.get("제목")), first])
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
    settings = load_mail_settings(data)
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

    reply = []
    for n in notes:
        w = _note_waiting(data, n, settings, today)
        if _owes_reply(n, settings, w["우리차례"]):
            reply.append([_iid(n), _s(n.get("상대")), _s(n.get("핵심")), _waited_text(w),
                          ", ".join(_ids(n.get("읽은 메일")))])
    _put(wb.create_sheet(SHEETS[1]), ["이슈", "상대", "핵심", "기다린 날", "근거 메일"], reply)
    head, stage_names = po_head(settings.stages)
    _put(wb.create_sheet(SHEETS[2]), head, _po_rows(notes, ledger, stage_names, head))
    _put(wb.create_sheet(SHEETS[3]), ["받는 사람", "이슈", "초안 번호", "제목", "본문 첫 줄"], _factory_rows(notes, settings))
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
