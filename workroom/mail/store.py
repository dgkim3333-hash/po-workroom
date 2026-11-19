"""메일 보관함: 읽어 온 메일을 자료 폴더 메일\\메일함\\<메일ID> 에 저장하고 같은 메일은 한 번만 넣는다."""
from __future__ import annotations

import csv
import hashlib
import io
import json
from datetime import datetime
from pathlib import Path

from workroom.mail import RECORD, STORE, mail_root
from workroom.mail.parse import Mail, to_kst
from workroom.records import safe_name

RECORD_COLUMNS = ["가져온시각", "메일ID", "보낸시각", "보낸사람", "받는사람",
                  "제목", "대화", "첨부수", "원본", "지문"]
META = "meta.json"
BODY = "body.txt"
ATTACH = "첨부"


def _sha(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()[:16]


def mail_print(mail: Mail) -> str:
    """같은 메일인지 가르는 지문. Message-ID 가 있으면 그것(꺾쇠 · 빈칸 · 대소문자 무시), 없으면 내용."""
    mid = (mail.message_id or "").strip().strip("<>").strip().lower()
    if mid:
        return _sha("id:" + mid)
    sent = to_kst(mail.sent).isoformat()
    return _sha("\n".join([sent, (mail.sender_addr or "").strip().lower(),
                           mail.subject or "", (mail.body or "")[:200]]))


def _records(data: Path) -> list[dict]:
    path = mail_root(data) / RECORD
    if not path.exists():
        return []
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def _append_record(data: Path, row: dict) -> None:
    """한 줄 덧붙인다. 처음이면 BOM 과 머리글. 줄 끝은 CRLF."""
    path = mail_root(data) / RECORD
    path.parent.mkdir(parents=True, exist_ok=True)
    new = not path.exists() or path.stat().st_size == 0
    buf = io.StringIO()
    w = csv.writer(buf, lineterminator="\r\n")
    if new:
        w.writerow(RECORD_COLUMNS)
    w.writerow([str(row.get(c, "") or "").replace("\r", " ").replace("\n", " ")
                for c in RECORD_COLUMNS])
    with open(path, "ab") as f:
        f.write((b"\xef\xbb\xbf" if new else b"") + buf.getvalue().encode("utf-8"))


def _unique(folder: Path, name: str, used: set[str]) -> str:
    """윈도우에서 쓸 수 있는 이름으로 바꾸고, 겹치면 ' (2)' 를 붙인다."""
    base = safe_name(name)
    stem, dot, ext = base.rpartition(".")
    if not dot or not stem:
        stem, ext = base, ""
    else:
        ext = "." + ext
    cand, n = base, 1
    while cand.lower() in used or (folder / cand).exists():
        n += 1
        cand = f"{stem} ({n}){ext}"
    used.add(cand.lower())
    return cand


def store_mail(data: Path, mail: Mail, now: datetime) -> tuple[str, bool]:
    """(메일ID, 새로 넣었나). 이미 들어 있는 메일이면 기존 ID 와 False."""
    print_ = mail_print(mail)
    for row in _records(data):
        if row.get("지문") == print_:
            return row["메일ID"], False
    sent = to_kst(mail.sent)
    mail_id = f"{sent:%Y%m%d-%H%M}-{print_[:8]}"
    folder = mail_root(data) / STORE / mail_id
    att_dir = folder / ATTACH
    att_dir.mkdir(parents=True, exist_ok=True)
    used: set[str] = set()
    atts = []
    for a in mail.attachments:
        saved = _unique(att_dir, a.name, used)
        (att_dir / saved).write_bytes(a.data)
        atts.append({"이름": a.name, "저장이름": saved, "inline": bool(a.inline),
                     "크기": len(a.data)})
    (folder / BODY).write_text(mail.body or "", encoding="utf-8")
    imported = to_kst(now).isoformat()
    meta = {
        "메일ID": mail_id, "message_id": mail.message_id, "보낸시각": sent.isoformat(),
        "보낸사람": {"이름": mail.sender_name, "주소": mail.sender_addr},
        "받는사람": list(mail.to), "참조": list(mail.cc), "제목": mail.subject,
        "대화": mail.conversation, "첨부": atts, "원본": mail.source,
        "가져온시각": imported, "지문": print_,
    }
    (folder / META).write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    _append_record(data, {
        "가져온시각": imported, "메일ID": mail_id, "보낸시각": sent.isoformat(),
        "보낸사람": mail.sender_addr or mail.sender_name, "받는사람": "; ".join(mail.to),
        "제목": mail.subject, "대화": mail.conversation, "첨부수": len(atts),
        "원본": mail.source, "지문": print_,
    })
    return mail_id, True


def load_meta(data: Path, mail_id: str) -> dict:
    path = mail_root(data) / STORE / mail_id / META
    return json.loads(path.read_text(encoding="utf-8"))


def all_meta(data: Path) -> list[dict]:
    """보관함의 모든 메일 meta (메일ID 순)."""
    root = mail_root(data) / STORE
    if not root.is_dir():
        return []
    return [json.loads((d / META).read_text(encoding="utf-8"))
            for d in sorted(root.iterdir()) if (d / META).is_file()]
