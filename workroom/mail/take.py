"""메일입력 폴더의 .eml · .msg 를 보관함에 가져오고, 원본은 가져온메일\날짜 로 옮긴다."""
from __future__ import annotations

import shutil
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from workroom.mail import INBOX, TAKEN, mail_root
from workroom.mail.parse import MailReadError, read_mail_file, to_kst
from workroom.mail.store import store_mail

EXTS = (".eml", ".msg")


@dataclass
class TakeResult:
    mail_ids: list[str] = field(default_factory=list)
    new: int = 0
    already: int = 0
    unreadable: list[tuple[str, str]] = field(default_factory=list)
    unmovable: list[str] = field(default_factory=list)


def _free_name(folder: Path, name: str) -> Path:
    """같은 이름이 있으면 확장자 앞에 ' (2)' 를 붙인다."""
    p = Path(name)
    cand, n = folder / name, 1
    while cand.exists():
        n += 1
        cand = folder / f"{p.stem} ({n}){p.suffix}"
    return cand


def take_inbox(data: Path, now: datetime) -> TakeResult:
    inbox = mail_root(data) / INBOX
    result = TakeResult()
    if not inbox.is_dir():
        return result
    files = sorted((p for p in inbox.iterdir()
                    if p.is_file() and p.suffix.lower() in EXTS), key=lambda p: p.name.lower())
    stored: list[Path] = []
    for path in files:  # 먼저 전부 읽어 보관함에 넣는다
        try:
            mail = read_mail_file(path)
        except MailReadError as e:
            result.unreadable.append((path.name, str(e)))
            continue
        mail_id, is_new = store_mail(data, mail, now)
        result.mail_ids.append(mail_id)
        if is_new:
            result.new += 1
        else:
            result.already += 1
        stored.append(path)
    if stored:
        target = inbox / TAKEN / f"{to_kst(now):%Y-%m-%d}"
        target.mkdir(parents=True, exist_ok=True)
        for path in stored:
            try:
                shutil.move(str(path), str(_free_name(target, path.name)))
            except OSError:  # 다른 프로그램이 잡고 있으면 가져온 내용은 두고 알린다
                result.unmovable.append(path.name)
    return result


def related_of(data: Path, mail_ids: list[str]) -> list[str]:
    """가져온 메일과 같은 대화이거나, 그 메일들에 보이는 PO누적 PO번호가 들어 있는 보관함의 다른 메일(최근순)."""
    from workroom.mail import STORE
    from workroom.mail.find import related
    from workroom.mail.show import ledger_po_numbers, po_numbers_seen
    from workroom.mail.store import BODY, load_meta

    if not mail_ids:
        return []
    texts: list[str] = []
    for mid in mail_ids:
        try:
            meta = load_meta(data, mid)
        except (OSError, ValueError):
            continue
        body = mail_root(data) / STORE / mid / BODY
        texts.append(meta.get("제목", ""))
        texts += [a.get("이름", "") for a in meta.get("첨부", [])]
        if body.is_file():
            texts.append(body.read_text(encoding="utf-8"))
    ledger_pos, _ = ledger_po_numbers(data)
    return related(data, mail_ids, po_numbers_seen(texts, ledger_pos))
