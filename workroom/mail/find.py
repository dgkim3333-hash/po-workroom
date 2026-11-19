"""보관함에서 조건으로 메일 찾기. 항목끼리는 AND, 한 항목 안의 여러 값은 OR, 대소문자 무시."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from pathlib import Path

from workroom.customers import CUSTOMER_FILE, list_customers
from workroom.mail import STORE, mail_root
from workroom.mail.parse import KST, norm_id, normalize_subject
from workroom.mail.settings import MailSettings, load_mail_settings
from workroom.mail.store import BODY, all_meta


@dataclass
class Criteria:
    po: list[str] = field(default_factory=list)
    words: list[str] = field(default_factory=list)
    sender: list[str] = field(default_factory=list)
    company: list[str] = field(default_factory=list)
    since: date | None = None
    until: date | None = None
    limit: int = 30


def _low(text) -> str:
    return str(text or "").lower()


def _domain(addr: str) -> str:
    return _low(addr).rpartition("@")[2].strip()


def _sent(meta: dict) -> datetime | None:
    """meta 의 보낸시각. 없거나 깨졌으면(null · 숫자 · 엉뚱한 글자) None = 모르는 시각."""
    try:
        dt = datetime.fromisoformat(meta.get("보낸시각", ""))
    except (TypeError, ValueError):
        return None
    return dt if dt.tzinfo else dt.replace(tzinfo=KST)


def newest_first_key(meta: dict) -> tuple:
    """최근순 정렬 열쇠(reverse=True 로 씀). 보낸시각을 모르는 메일은 맨 뒤."""
    sent = _sent(meta)
    return (sent is not None, sent.isoformat() if sent else "", str(meta.get("메일ID", "")))


def _in_range(meta: dict, c: Criteria) -> bool:
    if c.since is None and c.until is None:
        return True
    sent = _sent(meta)
    if sent is None:
        return False
    if c.since is not None and sent < datetime.combine(c.since, time.min, KST):
        return False
    if c.until is not None and sent >= datetime.combine(c.until + timedelta(days=1), time.min, KST):
        return False
    return True


def _searchable(meta: dict, body: str) -> str:
    names = " ".join(a.get("이름", "") for a in meta.get("첨부", []))
    return _low(" ".join([meta.get("제목", ""), body, names]))


def _domain_hit(q: str, domain: str) -> bool:
    """도메인을 . 와 - 로 쪼갠 낱말이 q 와 같거나 q 로 시작하는가."""
    return any(t == q or t.startswith(q) for t in re.split(r"[.\-]", domain) if t)


SENT_LABEL = "Outlook 보낸편지함"


def is_sent(meta: dict) -> bool:
    """내가 보낸 메일인가(Outlook 보낸편지함에서 온 메일)."""
    return meta.get("방향") == "보냄" or meta.get("원본") == SENT_LABEL


def _counterparts(meta: dict) -> list[dict]:
    """회사 · 보낸 사람 조건을 맞춰 볼 상대. 보낸 메일은 받는 사람 · 참조, 받은 메일은 보낸 사람."""
    if not is_sent(meta):
        return [meta.get("보낸사람", {}) or {}]
    detail = meta.get("받는사람상세")
    if isinstance(detail, list) and detail:
        return [d for d in detail if isinstance(d, dict)]
    people = []
    for v in list(meta.get("받는사람", []) or []) + list(meta.get("참조", []) or []):
        v = str(v or "").strip()
        if v:
            people.append({"이름": "" if "@" in v else v, "주소": v if "@" in v else ""})
    return people


def _company_hit(q: str, meta: dict, settings: MailSettings, customer_names: dict[str, str]) -> bool:
    return any(_person_company_hit(q, p, settings, customer_names) for p in _counterparts(meta))


def _person_company_hit(q: str, sender: dict, settings: MailSettings,
                        customer_names: dict[str, str]) -> bool:
    domain, name = _domain(sender.get("주소", "")), _low(sender.get("이름", ""))
    q = _low(q).strip()
    if not q:
        return False
    # ① 설정의 회사 ↔ 도메인
    for comp, domains in settings.companies.items():
        if q in _low(comp):
            if any(domain == _low(d) or domain.endswith("." + _low(d)) for d in domains):
                return True
    # ② 보낸 주소 도메인에 회사 이름 ③ 표시 이름 — 짧은 이름(3글자 미만)은 오탐이 많아 쓰지 않는다
    if len(q) >= 3 and (_domain_hit(q, domain) or q in name):
        return True
    # ④ 고객표 약칭 ↔ 영문 상호. 짧은 이름은 고객표 약칭과 똑같을 때만
    return any(_customer_hit(_low(short).strip(), eng, domain, name)
               for short, eng in customer_names.items()
               if q == _low(short).strip() or (len(q) >= 3 and (q in _low(short) or q in _low(eng))))


# 영문 상호에서 회사를 가리키지 않는 낱말(법인 꼬리 등)
_GENERIC_WORDS = {"co", "ltd", "inc", "corp", "corporation", "company", "limited", "llc", "plc", "pte",
                  "gmbh", "the", "and", "주식회사", "유한회사"}


def english_words(eng: str) -> list[str]:
    """영문 상호의 뜻 있는 낱말(3글자 이상, Co · Ltd · Inc 같은 법인 꼬리 뺌), 소문자."""
    return [w for w in re.findall(r"[0-9a-z가-힣]+", _low(eng)) if len(w) >= 3 and w not in _GENERIC_WORDS]


def _customer_hit(short: str, eng: str, domain: str, name: str) -> bool:
    """고객표 한 줄(약칭 · 영문 상호)이 이 상대(도메인 · 표시 이름)인가.

    약칭(3글자 이상)이 도메인 낱말 · 표시 이름에 있거나, 영문 상호의 뜻 있는 낱말 중 첫 낱말이 도메인 낱말과 같거나,
    그 낱말들을 붙인 글자로 도메인 낱말이 시작하거나(acmecooling.example), 표시 이름에 그 낱말이 모두 있으면 맞다.
    """
    if len(short) >= 3 and (_domain_hit(short, domain) or short in name):
        return True
    words = english_words(eng)
    if not words:
        return False
    tokens = [t for t in re.split(r"[.\-]", domain) if t]
    joined = "".join(words)
    if any(t == words[0] or (len(words) > 1 and t.startswith(joined)) for t in tokens):
        return True
    shown = set(re.findall(r"[0-9a-z가-힣]+", name))
    return all(w in shown for w in words)


def match(meta: dict, body, c: Criteria, settings: MailSettings,
          customer_names: dict[str, str]) -> bool:
    """body 는 글자 또는 글자를 돌려주는 함수.

    날짜 → 보낸 사람 → 회사 → 제목 · 첨부 이름 순으로 보고, 본문은 그래도 답이 안 나올 때만 읽는다.
    보낸 메일(Outlook 보낸편지함)은 보낸 사람 · 회사 조건을 받는 사람 · 참조로 맞춰 본다.
    """
    if not _in_range(meta, c):
        return False
    if c.sender:
        hay = " ".join(_low(p.get("이름", "")) + " " + _low(p.get("주소", ""))
                       for p in _counterparts(meta))
        if not any(_low(q) in hay for q in c.sender if q):
            return False
    if c.company and not any(_company_hit(q, meta, settings, customer_names) for q in c.company):
        return False
    if c.po or c.words:
        head = _searchable(meta, "")
        need_po = bool(c.po) and not any(_low(p) in head for p in c.po if p)
        need_words = bool(c.words) and not any(_low(w) in head for w in c.words if w)
        if need_po or need_words:
            text = _searchable(meta, body() if callable(body) else body)
            if need_po and not any(_low(p) in text for p in c.po if p):
                return False
            if need_words and not any(_low(w) in text for w in c.words if w):
                return False
    return True


def _body(data: Path, mail_id: str) -> str:
    path = mail_root(data) / STORE / mail_id / BODY
    return path.read_text(encoding="utf-8") if path.is_file() else ""


def _customer_names(data: Path) -> dict[str, str]:
    return {a.short: a.name for a in list_customers(Path(data) / CUSTOMER_FILE)}


def find_in_store(data: Path, c: Criteria) -> tuple[list[str], int]:
    """(최근순 메일ID 최대 limit개, 전체 맞은 수)."""
    data = Path(data)
    settings = load_mail_settings(data)
    names = _customer_names(data) if c.company else {}
    hits = [m for m in all_meta(data)
            if match(m, lambda m=m: _body(data, m["메일ID"]), c, settings, names)]
    hits.sort(key=newest_first_key, reverse=True)
    return [m["메일ID"] for m in hits[:max(c.limit, 0)]], len(hits)


def _counterpart_addrs(meta: dict, mine: frozenset[str]) -> set[str]:
    """상대 주소: 받은 메일은 보낸 사람, 보낸 메일은 받는 사람 · 참조. 내 주소는 뺀다."""
    addrs = {str(p.get("주소", "") or "").strip().lower() for p in _counterparts(meta)}
    return {a for a in addrs if "@" in a} - mine


def same_conversation(a: dict, b: dict, mine: frozenset[str] = frozenset()) -> bool:
    """같은 대화인가. ① 대화 열쇠가 같다 ② 한쪽의 대화 뿌리가 다른 쪽의 Message-ID 다
    ③ 앞머리를 뗀 제목이 같고 상대(받은 메일은 보낸 사람, 보낸 메일은 받는 사람 · 참조)가 겹친다.
    ③ 은 메일설정에 내 주소가 있을 때만 쓴다(없으면 내 주소가 모든 메일에 겹쳐 엉뚱하게 묶인다)."""
    ka, kb = a.get("대화") or "", b.get("대화") or ""
    if ka and ka == kb:
        return True
    ida, idb = norm_id(a.get("message_id")), norm_id(b.get("message_id"))
    if (ida and kb == "id:" + ida) or (idb and ka == "id:" + idb):
        return True
    if not mine:
        return False
    sa, sb = normalize_subject(a.get("제목", "")), normalize_subject(b.get("제목", ""))
    return bool(sa) and sa == sb and bool(_counterpart_addrs(a, mine) & _counterpart_addrs(b, mine))


def related(data: Path, mail_ids: list[str], po_numbers: list[str]) -> list[str]:
    """같은 대화이거나 그 PO 번호가 보이는 보관함의 다른 메일(최근순). 준 메일은 뺀다."""
    data = Path(data)
    given = set(mail_ids)
    metas = all_meta(data)
    mine = frozenset(a.strip().lower() for a in load_mail_settings(data).my_addresses if a.strip())
    seeds = [m for m in metas if m["메일ID"] in given]
    pos = [_low(p) for p in po_numbers if p]
    out = []
    for m in metas:
        if m["메일ID"] in given:
            continue
        if any(same_conversation(g, m, mine) for g in seeds) or \
                (pos and any(p in _searchable(m, _body(data, m["메일ID"])) for p in pos)):
            out.append(m)
    out.sort(key=newest_first_key, reverse=True)
    return [m["메일ID"] for m in out]
