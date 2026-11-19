"""보관함에서 조건으로 메일 찾기. 항목끼리는 AND, 한 항목 안의 여러 값은 OR, 대소문자 무시."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from pathlib import Path

from workroom.customers import CUSTOMER_FILE, list_customers
from workroom.mail import STORE, mail_root
from workroom.mail.parse import KST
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
    try:
        dt = datetime.fromisoformat(meta.get("보낸시각", ""))
    except ValueError:
        return None
    return dt if dt.tzinfo else dt.replace(tzinfo=KST)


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


def _company_hit(q: str, meta: dict, settings: MailSettings, customer_names: dict[str, str]) -> bool:
    sender = meta.get("보낸사람", {})
    domain, name = _domain(sender.get("주소", "")), _low(sender.get("이름", ""))
    q = _low(q).strip()
    if not q:
        return False
    # ① 설정의 회사 ↔ 도메인
    for comp, domains in settings.companies.items():
        if q in _low(comp):
            if any(domain == _low(d) or domain.endswith("." + _low(d)) for d in domains):
                return True
    if len(q) < 3:  # 짧은 이름은 오탐이 많아 설정의 회사 짝만 쓴다
        return False
    # ② 보낸 주소 도메인에 회사 이름 ③ 표시 이름
    if _domain_hit(q, domain) or q in name:
        return True
    # ④ 고객표 약칭 ↔ 영문 상호
    for short, eng in customer_names.items():
        s, e = _low(short), _low(eng)
        if not (q in s or (e and q in e)):
            continue
        for key in (s, e):
            if len(key) >= 3 and (_domain_hit(key, domain) or key in name):
                return True
    return False


def match(meta: dict, body, c: Criteria, settings: MailSettings,
          customer_names: dict[str, str]) -> bool:
    """body 는 글자 또는 글자를 돌려주는 함수(본문은 다른 조건이 맞은 뒤에만 읽는다)."""
    if not _in_range(meta, c):
        return False
    if c.sender:
        s = meta.get("보낸사람", {})
        hay = _low(s.get("이름", "")) + " " + _low(s.get("주소", ""))
        if not any(_low(q) in hay for q in c.sender if q):
            return False
    if c.company and not any(_company_hit(q, meta, settings, customer_names) for q in c.company):
        return False
    if c.po or c.words:
        text = _searchable(meta, body() if callable(body) else body)
        if c.po and not any(_low(p) in text for p in c.po if p):
            return False
        if c.words and not any(_low(w) in text for w in c.words if w):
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
    hits.sort(key=lambda m: (m.get("보낸시각", ""), m["메일ID"]), reverse=True)
    return [m["메일ID"] for m in hits[:max(c.limit, 0)]], len(hits)


def related(data: Path, mail_ids: list[str], po_numbers: list[str]) -> list[str]:
    """같은 대화이거나 그 PO 번호가 보이는 보관함의 다른 메일(최근순). 준 메일은 뺀다."""
    data = Path(data)
    given = set(mail_ids)
    metas = all_meta(data)
    convs = {m.get("대화") for m in metas if m["메일ID"] in given and m.get("대화")}
    pos = [_low(p) for p in po_numbers if p]
    out = []
    for m in metas:
        if m["메일ID"] in given:
            continue
        if (m.get("대화") and m["대화"] in convs) or \
                (pos and any(p in _searchable(m, _body(data, m["메일ID"])) for p in pos)):
            out.append(m)
    out.sort(key=lambda m: (m.get("보낸시각", ""), m["메일ID"]), reverse=True)
    return [m["메일ID"] for m in out]
