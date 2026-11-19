"""메일 보관함: 읽어 온 메일을 자료 폴더 메일\\메일함\\<메일ID> 에 저장하고 같은 메일은 한 번만 넣는다."""
from __future__ import annotations

import csv
import hashlib
import io
import json
import shutil
from datetime import datetime
from pathlib import Path

from workroom.excel_out import is_locked
from workroom.mail import RECORD, STORE, mail_root
from workroom.mail.parse import Mail, to_kst
from workroom.records import safe_name

_LOCKED_MSG = "메일기록.csv 가 엑셀에 열려 있습니다. 닫고 다시 하세요"
RECORD_COLUMNS = ["가져온시각", "메일ID", "보낸시각", "보낸사람", "받는사람",
                  "제목", "대화", "첨부수", "원본", "지문"]
META = "meta.json"
BODY = "body.txt"
ATTACH = "첨부"


class StoreError(Exception):
    """보관함에 쓸 수 없을 때. 메시지는 그대로 사용자에게 보여 준다."""


def _sha(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()[:16]


def mail_print(mail: Mail) -> str:
    """같은 메일인지 가르는 지문. Message-ID 가 있으면 그것(꺾쇠 · 빈칸 · 대소문자 무시), 없으면 내용."""
    mid = (mail.message_id or "").strip().strip("<>").strip().lower()
    if mid:
        return _sha("id:" + mid)
    # 알려진 한계: Message-ID 가 없고 분 · 보낸이 · 제목 · 본문 앞 200자가 같은 두 통은 한 통으로 본다.
    # 보낸 시각을 파일 수정 시각으로 짐작한 메일은 시각을 지문에서 뺀다(다시 가져와도 같게).
    sent = "" if mail.sent_is_guess else to_kst(mail.sent).isoformat()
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


def _safe_append(data: Path, row: dict) -> None:
    try:
        _append_record(data, row)
    except PermissionError as e:
        raise StoreError(_LOCKED_MSG) from e


def _row_from_meta(meta: dict) -> dict:
    sender = meta.get("보낸사람", {})
    return {
        "가져온시각": meta.get("가져온시각", ""), "메일ID": meta["메일ID"],
        "보낸시각": meta.get("보낸시각", ""),
        "보낸사람": sender.get("주소") or sender.get("이름", ""),
        "받는사람": "; ".join(meta.get("받는사람", [])), "제목": meta.get("제목", ""),
        "대화": meta.get("대화", ""), "첨부수": len(meta.get("첨부", [])),
        "원본": meta.get("원본", ""), "지문": meta.get("지문", ""),
    }


def store_mail(data: Path, mail: Mail, now: datetime) -> tuple[str, bool]:
    """(메일ID, 새로 넣었나). 이미 들어 있는 메일이면 기존 ID 와 False.

    쓰기 전에 메일기록.csv 가 열려 있는지 본다(StoreError). 폴더만 있고 기록 줄이 빠진 메일은
    파일을 다시 쓰지 않고 기록 줄만 채운다.
    """
    print_ = mail_print(mail)
    if is_locked(mail_root(data) / RECORD):
        raise StoreError(_LOCKED_MSG)
    records = _records(data)
    for row in records:
        if row.get("지문") == print_:
            return row["메일ID"], False
    sent = to_kst(mail.sent)
    mail_id = f"{sent:%Y%m%d-%H%M}-{print_[:8]}"
    folder = mail_root(data) / STORE / mail_id
    meta_path = folder / META
    if meta_path.is_file():
        old = json.loads(meta_path.read_text(encoding="utf-8"))
        if old.get("지문") != print_:
            raise StoreError(f"메일ID {mail_id} 가 다른 메일과 겹칩니다. 보관함을 확인하세요")
        if not any(r.get("메일ID") == mail_id for r in records):
            _safe_append(data, _row_from_meta(old))
        return mail_id, False
    if folder.exists():  # meta 를 쓰기 전에 멈춘 찌꺼기: 비우고 다시 쓴다
        shutil.rmtree(folder)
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
    meta = {
        "메일ID": mail_id, "message_id": mail.message_id, "보낸시각": sent.isoformat(),
        "보낸시각추정": bool(mail.sent_is_guess),
        "보낸사람": {"이름": mail.sender_name, "주소": mail.sender_addr},
        "받는사람": list(mail.to), "참조": list(mail.cc), "제목": mail.subject,
        "대화": mail.conversation, "첨부": atts, "원본": mail.source,
        "가져온시각": to_kst(now).isoformat(), "지문": print_,
    }
    meta_path.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    _safe_append(data, _row_from_meta(meta))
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
