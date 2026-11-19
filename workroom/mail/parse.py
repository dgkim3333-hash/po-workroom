"""메일 파일(.eml · .msg) 읽기. 읽기만 하고 저장은 하지 않는다."""
from __future__ import annotations

import email
import re
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from email import policy
from email.utils import getaddresses, parsedate_to_datetime
from pathlib import Path

KST = timezone(timedelta(hours=9))
INLINE_MAX_BYTES = 200_000  # Content-ID 가 있는 이보다 작은 그림은 본문 그림으로 본다


class MailReadError(Exception):
    """메일 파일을 읽지 못했을 때. 메시지에 파일 이름과 이유를 담는다."""


@dataclass
class Attachment:
    name: str
    data: bytes
    inline: bool


@dataclass
class Mail:
    message_id: str
    sent: datetime
    sender_name: str
    sender_addr: str
    to: list[str]
    cc: list[str]
    subject: str
    body: str
    attachments: list[Attachment] = field(default_factory=list)
    conversation: str = ""
    source: str = ""
    sent_is_guess: bool = False  # 날짜가 없어 파일 수정 시각으로 짐작한 값이면 True


def to_kst(dt: datetime) -> datetime:
    """같은 순간의 한국 시각. 시간대 없는 값은 한국 시각으로 본다."""
    if dt.tzinfo is None:
        return dt.replace(tzinfo=KST)
    return dt.astimezone(KST)


_PREFIX = re.compile(r"^\s*(?:re|fw|fwd|회신|전달)\s*:\s*", re.IGNORECASE)


def conversation_key(subject: str, participants: list[str]) -> str:
    """제목 앞머리(RE: FW: Fwd: 회신: 전달:)를 떼고 소문자·빈칸 정리 + 참가자 주소."""
    s = subject or ""
    while True:
        t = _PREFIX.sub("", s, count=1)
        if t == s:
            break
        s = t
    s = " ".join(s.lower().split())
    people = sorted({p.strip().lower() for p in participants if p and p.strip()})
    return s + "|" + ",".join(people)


def _addrs(values) -> list[str]:
    return [a.strip() for _, a in getaddresses([str(v) for v in values]) if a.strip()]


def _decode_bytes(data: bytes, charset: str | None) -> str:
    for cs in ([charset] if charset else []) + ["cp949", "utf-8", "latin-1"]:
        try:
            return data.decode(cs)
        except (LookupError, UnicodeDecodeError):
            continue
    return data.decode("latin-1", errors="replace")


def _part_text(part) -> str:
    """본문 조각을 글자로. 알 수 없는 charset 은 cp949 → utf-8 → latin-1 순."""
    try:
        return part.get_content()
    except (LookupError, UnicodeDecodeError, AssertionError):
        data = part.get_payload(decode=True) or b""
        return _decode_bytes(data, part.get_content_charset())


def _read_eml(path: Path) -> Mail:
    raw = path.read_bytes()
    msg = email.message_from_bytes(raw, policy=policy.default)
    if not (msg["From"] or msg["Subject"] or msg["Date"] or msg["Message-ID"]):
        raise ValueError("메일 머리글을 찾지 못했습니다")

    def hdr(name):
        try:
            return str(msg[name]) if msg[name] is not None else ""
        except Exception:
            return ""

    sender = getaddresses([hdr("From")])
    sender_name, sender_addr = (sender[0] if sender else ("", ""))
    to = _addrs(msg.get_all("To", []))
    cc = _addrs(msg.get_all("Cc", []))
    sent_is_guess = False
    try:
        sent = to_kst(parsedate_to_datetime(hdr("Date")))
    except (TypeError, ValueError):
        sent = to_kst(datetime.fromtimestamp(path.stat().st_mtime))
        sent_is_guess = True

    body = ""
    body_part = msg.get_body(preferencelist=("plain", "html"))
    if body_part is not None:
        body = _part_text(body_part)
        if body_part.get_content_subtype() == "html":
            body = re.sub(r"<[^>]+>", " ", body)
            body = " ".join(body.split())

    atts: list[Attachment] = []
    for part in msg.walk():
        if part.is_multipart():
            continue
        fname = part.get_filename()
        cid = part.get("Content-ID")
        disp = part.get_content_disposition()
        if not fname and disp != "attachment" and not cid:
            continue
        if part is body_part:
            continue
        data = part.get_payload(decode=True) or b""
        small_img = (part.get_content_maintype() == "image" and cid
                     and len(data) <= INLINE_MAX_BYTES)
        inline = bool(small_img or (disp == "inline" and cid))
        name = fname or (str(cid).strip("<>") if cid else "첨부")
        atts.append(Attachment(name=name, data=data, inline=inline))

    subject = hdr("Subject")
    people = ([sender_addr] if sender_addr else []) + to + cc
    return Mail(
        message_id=hdr("Message-ID").strip(),
        sent=sent, sender_name=sender_name, sender_addr=sender_addr,
        to=to, cc=cc, subject=subject, body=body, attachments=atts,
        conversation=conversation_key(subject, people), source=str(path), sent_is_guess=sent_is_guess,
    )


def _open_msg(path: Path):
    """코드 페이지 정보가 없는 옛 .msg 는 한글(cp949)로 다시 연다."""
    import extract_msg

    m = extract_msg.openMsg(str(path))
    try:
        has_cp = m.getPropertyVal("3FFD0003") is not None
    except Exception:
        has_cp = True
    if has_cp:
        return m
    m.close()
    return extract_msg.openMsg(str(path), overrideEncoding="cp949")


def _read_msg(path: Path) -> Mail:
    m = _open_msg(path)
    try:
        subject = m.subject or ""
        sender_name, sender_addr = "", ""
        parsed = getaddresses([str(m.sender or "")])
        if parsed and parsed[0][1]:
            sender_name, sender_addr = parsed[0][0].strip(), parsed[0][1].strip()
        elif m.sender:
            sender_addr = str(m.sender).strip()
        to, cc = [], []
        for r in (m.recipients or []):
            addr = (getattr(r, "email", None) or "").strip()
            if not addr and "@" in str(getattr(r, "name", None) or ""):
                # 저장 안 된 항목은 주소가 이름 칸에 들어 있다("이름 <주소>" 꼴도 있음)
                found = [a for _, a in getaddresses([str(r.name)]) if "@" in a]
                addr = found[0].strip() if found else ""
            if not addr:
                continue
            rtype = getattr(r, "type", None)
            rtype = getattr(rtype, "value", rtype)
            if rtype == 2:
                cc.append(addr)
            elif rtype == 1:
                to.append(addr)
        if not to and not cc:
            to = [a for a in _addrs([m.to or ""]) if "@" in a]
            cc = [a for a in _addrs([m.cc or ""]) if "@" in a]
        d = m.date
        if isinstance(d, str):
            try:
                d = parsedate_to_datetime(d)
            except (TypeError, ValueError):
                d = None
        if not isinstance(d, datetime):
            d = getattr(m, "parsedDate", None)
        sent_is_guess = not isinstance(d, datetime)
        sent = to_kst(d) if not sent_is_guess else to_kst(
            datetime.fromtimestamp(path.stat().st_mtime))
        body = m.body or ""
        if isinstance(body, bytes):
            body = _decode_bytes(body, None)
        atts = []
        for a in m.attachments:
            data = a.data
            if not isinstance(data, (bytes, bytearray)):
                continue  # 첨부 메일 등 파일이 아닌 것은 건너뜀
            name = a.longFilename or a.shortFilename or "첨부"
            inline = bool(getattr(a, "cid", None)) and len(data) <= INLINE_MAX_BYTES                 and str(getattr(a, "mimetype", "") or "").startswith("image/")
            atts.append(Attachment(name=name, data=bytes(data), inline=inline))
        mid = (getattr(m, "messageId", None) or "").strip()
        people = ([sender_addr] if sender_addr else []) + to + cc
        return Mail(
            message_id=mid, sent=sent, sender_name=sender_name,
            sender_addr=sender_addr, to=to, cc=cc, subject=subject, body=body,
            attachments=atts, conversation=conversation_key(subject, people),
            source=str(path), sent_is_guess=sent_is_guess,
        )
    finally:
        m.close()


def read_mail_file(path: Path) -> Mail:
    """확장자로 .eml / .msg 를 가려 읽는다. 못 읽으면 MailReadError."""
    path = Path(path)
    ext = path.suffix.lower()
    try:
        if ext == ".eml":
            return _read_eml(path)
        if ext == ".msg":
            return _read_msg(path)
    except MailReadError:
        raise
    except Exception as e:  # 깨진 파일 · 지원하지 않는 모양
        raise MailReadError(f"{path.name} 을(를) 읽을 수 없습니다: {e}") from e
    raise MailReadError(f"{path.name} 은(는) .eml · .msg 파일이 아닙니다")
