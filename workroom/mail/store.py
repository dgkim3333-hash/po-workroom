"""메일 보관함: 읽어 온 메일을 자료 폴더 메일\\메일함\\<메일ID> 에 저장하고 같은 메일은 한 번만 넣는다."""
from __future__ import annotations

import csv
import hashlib
import io
import json
import os
import re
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
NAME_MAX = 100  # 첨부 저장 이름 최대 글자 수(확장자 포함)
# Windows 예약 이름. Windows 10 은 위 첨자 ¹ ² ³ 이 붙은 COM · LPT 도 장치 이름으로 본다
_RESERVED = {"con", "prn", "aux", "nul", "conin$", "conout$",
             *(f"{dev}{n}" for dev in ("com", "lpt") for n in (*map(str, range(10)), "¹", "²", "³"))}
_ID_RE = re.compile(r"\d{8}-\d{4}-[0-9a-f]{8}")


class StoreError(Exception):
    """보관함에 쓸 수 없을 때. 메시지는 그대로 사용자에게 보여 준다."""


class MetaError(StoreError, ValueError):
    """보관함의 메일 정보(meta.json)가 없거나 깨졌을 때. ValueError 로도 잡힌다."""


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


def _windows_name(name: str) -> str:
    """윈도우에서 쓸 수 있는 이름: 못 쓰는 글자는 _, 예약 이름(CON · LPT1 …)은 앞에 _,
    길면 확장자를 남기고 NAME_MAX 글자로 줄인다."""
    base = safe_name(name)
    if base.split(".", 1)[0].strip().lower() in _RESERVED:
        base = "_" + base
    if len(base) > NAME_MAX:
        stem, dot, ext = base.rpartition(".")
        ext = "." + ext if dot and stem and len(ext) <= 10 else ""
        stem = base[: len(base) - len(ext)] if ext else base
        base = stem[: NAME_MAX - len(ext)].rstrip(" .") + ext
    return base or "_"


def _unique(folder: Path, name: str, used: set[str]) -> str:
    """윈도우에서 쓸 수 있는 이름으로 바꾸고, 겹치면 ' (2)' 를 붙인다."""
    base = _windows_name(name)
    stem, dot, ext = base.rpartition(".")
    if not dot or not stem:
        stem, ext = base, ""
    else:
        ext = "." + ext
    cand, n = base, 1
    while cand.lower() in used or (folder / cand).exists():
        n += 1
        tail = f" ({n}){ext}"
        cand = stem[: max(NAME_MAX - len(tail), 1)].rstrip(" .") + tail
    used.add(cand.lower())
    return cand


def _write_file(path: Path, data: bytes) -> None:
    path.write_bytes(data)


def _write_json_atomic(path: Path, value) -> None:
    """임시 파일에 다 쓴 뒤 바꿔 끼운다(중간에 멈춰도 반쯤 쓴 meta.json 이 남지 않게)."""
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp, path)


def _read_meta(path: Path) -> dict | None:
    """meta.json 을 읽는다. 깨졌거나 못 읽으면 None."""
    try:
        meta = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError, RecursionError):
        return None
    return meta if isinstance(meta, dict) and meta.get("메일ID") else None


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
    sent = to_kst(mail.sent)
    mail_id = f"{sent:%Y%m%d-%H%M}-{print_[:8]}"
    recorded = False
    for row in records:
        if row.get("지문") != print_:
            continue
        known = str(row.get("메일ID") or "")
        meta = _read_meta(mail_root(data) / STORE / known / META) if _ID_RE.fullmatch(known) else None
        if meta is not None and meta.get("지문") == print_:
            return known, False
        # 기록 줄은 있는데 meta 가 없거나 깨짐: 들어 있지 않은 것으로 보고 폴더를 다시 쓴다
        recorded = True
        if _ID_RE.fullmatch(known):
            mail_id = known
        break
    folder = mail_root(data) / STORE / mail_id
    meta_path = folder / META
    old = _read_meta(meta_path) if meta_path.is_file() else None
    if old is not None:
        if old.get("지문") != print_:
            raise StoreError(f"메일ID {mail_id} 가 다른 메일과 겹칩니다. 보관함을 확인하세요")
        if not recorded and not any(r.get("메일ID") == mail_id for r in records):
            _safe_append(data, _row_from_meta(old))
        return mail_id, False
    if folder.exists():  # meta 를 쓰기 전에 멈췄거나 meta 가 깨진 찌꺼기: 비우고 다시 쓴다
        shutil.rmtree(folder)
    att_dir = folder / ATTACH
    att_dir.mkdir(parents=True, exist_ok=True)
    used: set[str] = set()
    atts = []
    for a in mail.attachments:
        saved = _unique(att_dir, a.name, used)
        entry = {"이름": a.name, "저장이름": saved, "inline": bool(a.inline),
                 "크기": len(a.data or b"")}
        if getattr(a, "error", ""):  # 메일을 읽을 때 이미 꺼내지 못한 첨부
            entry["저장못함"] = a.error
            atts.append(entry)
            continue
        try:
            _write_file(att_dir / saved, bytes(a.data or b""))
        except Exception as e:  # 한 첨부의 사정: 기록하고 나머지는 계속
            entry["저장못함"] = f"{type(e).__name__}: {e}"
            try:
                (att_dir / saved).unlink(missing_ok=True)
            except OSError:
                pass
        atts.append(entry)
    (folder / BODY).write_text(mail.body or "", encoding="utf-8", newline="")
    meta = {
        "메일ID": mail_id, "message_id": mail.message_id, "보낸시각": sent.isoformat(),
        "보낸시각추정": bool(mail.sent_is_guess),
        "보낸사람": {"이름": mail.sender_name, "주소": mail.sender_addr},
        "받는사람": list(mail.to), "참조": list(mail.cc), "제목": mail.subject,
        "대화": mail.conversation, "첨부": atts, "원본": mail.source,
        "가져온시각": to_kst(now).isoformat(), "지문": print_,
    }
    if getattr(mail, "header_problems", None):   # 해석하지 못해 날 글자로 읽은 머리글
        meta["머리글문제"] = list(mail.header_problems)
    _write_json_atomic(meta_path, meta)
    if not recorded:
        _safe_append(data, _row_from_meta(meta))
    return mail_id, True


def load_meta(data: Path, mail_id: str) -> dict:
    """메일 한 통의 meta. 없거나 깨졌으면 MetaError(StoreError 이자 ValueError)."""
    meta = _read_meta(mail_root(data) / STORE / mail_id / META)
    if meta is None:
        raise MetaError(f"메일ID {mail_id} 의 메일 정보(meta.json)가 없거나 깨졌습니다")
    return meta


def all_meta(data: Path) -> list[dict]:
    """보관함의 모든 메일 meta (메일ID 순). 깨졌거나 읽지 못한 meta 는 건너뛴다."""
    root = mail_root(data) / STORE
    if not root.is_dir():
        return []
    out = []
    for d in sorted(root.iterdir()):
        if (d / META).is_file():
            meta = _read_meta(d / META)
            if meta is not None:  # 깨진 meta 는 건너뛴다
                out.append(meta)
    return out
