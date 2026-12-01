"""메일 파일(.eml · .msg) 읽기. 읽기만 하고 저장은 하지 않는다."""
from __future__ import annotations

import base64
import email
import html
import quopri
import re
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from email.header import decode_header, make_header
from email.policy import EmailPolicy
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
    error: str = ""  # 꺼내지 못한 첨부면 그 이유(보관함 meta 에 「저장못함」으로 적힌다)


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
    thread: str = ""  # 답장 머리글(References · In-Reply-To · Thread-Index)로 찾은 대화 뿌리
    header_problems: list[str] = field(default_factory=list)  # 해석하지 못해 날 글자로 읽은 머리글(「To: …」)


def to_kst(dt: datetime) -> datetime:
    """같은 순간의 한국 시각. 시간대 없는 값은 한국 시각으로 본다."""
    if dt.tzinfo is None:
        return dt.replace(tzinfo=KST)
    return dt.astimezone(KST)


_PREFIX = re.compile(r"^\s*(?:re|fw|fwd|회신|전달)\s*:\s*", re.IGNORECASE)


def normalize_subject(subject: str) -> str:
    """제목 앞머리(RE: FW: Fwd: 회신: 전달:)를 떼고 소문자 · 빈칸 정리."""
    s = subject or ""
    while True:
        t = _PREFIX.sub("", s, count=1)
        if t == s:
            break
        s = t
    return " ".join(s.lower().split())


def conversation_key(subject: str, participants: list[str]) -> str:
    """제목 앞머리(RE: FW: Fwd: 회신: 전달:)를 떼고 소문자·빈칸 정리 + 참가자 주소."""
    people = sorted({p.strip().lower() for p in participants if p and p.strip()})
    return normalize_subject(subject) + "|" + ",".join(people)


def norm_id(value) -> str:
    """Message-ID 비교용: 꺾쇠 · 빈칸을 떼고 소문자."""
    return str(value or "").strip().strip("<>").strip().lower()


_ID_TOKEN = re.compile(r"<[^<>\s]+>")


def thread_root(references, in_reply_to, thread_index) -> str:
    """답장 머리글로 대화 뿌리 열쇠를 만든다. 없으면 "".

    References 의 첫 ID(대화를 연 메일) → In-Reply-To(바로 앞 메일) → Outlook Thread-Index 앞 22바이트.
    """
    refs = _ID_TOKEN.findall(str(references or ""))
    if refs:
        return "id:" + norm_id(refs[0])
    irt = _ID_TOKEN.findall(str(in_reply_to or ""))
    if irt:
        return "id:" + norm_id(irt[0])
    if norm_id(in_reply_to):
        return "id:" + norm_id(in_reply_to)
    ti = thread_index
    if isinstance(ti, str):
        try:
            ti = base64.b64decode("".join(ti.split())) if ti.strip() else b""
        except (ValueError, TypeError):
            ti = b""
    if isinstance(ti, (bytes, bytearray)) and len(ti) >= 22:
        return "ti:" + bytes(ti[:22]).hex()
    return ""


def mail_conversation(subject: str, participants: list[str], thread: str = "") -> str:
    """대화 열쇠: 답장 머리글의 뿌리가 있으면 그것, 없으면 제목 + 참가자."""
    return thread or conversation_key(subject, participants)


_LINE_TAG = re.compile(
    r"<\s*(?:br|/p|/div|/tr|/li|/h[1-6]|p|div|tr|li)(?:\s[^>]*)?/?\s*>", re.IGNORECASE)


def html_to_text(text: str) -> str:
    """HTML 본문을 읽을 글로: script · style 은 빼고, 줄을 바꾸는 태그는 줄로, 나머지 태그는 지우고 &…; 를 푼다."""
    t = re.sub(r"<!--.*?-->", " ", text or "", flags=re.DOTALL)
    t = re.sub(r"<\s*(script|style)\b.*?<\s*/\s*\1\s*>", " ", t, flags=re.DOTALL | re.IGNORECASE)
    t = _LINE_TAG.sub("\n", t)
    t = re.sub(r"<[^>]+>", " ", t)
    t = html.unescape(t)
    lines = [" ".join(line.split()) for line in t.splitlines()]
    return "\n".join(line for line in lines if line)


def _addrs(values) -> list[str]:
    return [a.strip() for _, a in getaddresses([str(v) for v in values]) if a.strip()]


def _decode_bytes(data: bytes, charset: str | None) -> str:
    for cs in ([charset] if charset else []) + ["cp949", "utf-8", "latin-1"]:
        try:
            return data.decode(cs)
        except (LookupError, UnicodeDecodeError):
            continue
    return data.decode("latin-1", errors="replace")


class _KoreanPolicy(EmailPolicy):
    """머리글에 RFC2047 없이 날 바이트(utf-8 · cp949)로 쓴 한글을 풀어 읽는 정책."""

    def header_fetch_parse(self, name, value):
        if isinstance(value, str) and any("\udc80" <= ch <= "\udcff" for ch in value):
            raw = value.encode("ascii", "surrogateescape")
            for cs in ("utf-8", "cp949"):
                try:
                    value = raw.decode(cs)
                    break
                except UnicodeDecodeError:
                    continue
            else:
                value = raw.decode("latin-1")
        return super().header_fetch_parse(name, value)


_POLICY = _KoreanPolicy()


def _leaf_parts(msg):
    """끝 조각을 차례로. 메일 속 메일(message/rfc822)은 한 조각으로 내고 안으로 들어가지 않는다."""
    if msg.get_content_type() == "message/rfc822":
        yield msg
        return
    if msg.is_multipart():
        for sub in msg.get_payload():
            yield from _leaf_parts(sub)
        return
    yield msg


def _inner_mail(part) -> Attachment:
    """메일 속 메일 조각을 .eml 첨부로. 바이트로 만들지 못하면 이유를 담은 빈 첨부."""
    cte = str(part.get("Content-Transfer-Encoding", "") or "").strip().lower()
    if cte in ("base64", "quoted-printable"):
        # base64 · quoted-printable 로 감싼 전달 메일: 풀린 바이트가 메일로 읽히면 그대로 .eml
        try:
            data = part.get_payload(decode=True)
            if data is None:  # 메일로 한 번 더 풀린 조각: 겉 바이트를 되살려 직접 푼다
                inner0 = part.get_payload()[0]
                rawb = inner0.as_bytes()
                data = (base64.b64decode(rawb) if cte == "base64"
                        else quopri.decodestring(rawb))
            probe = email.message_from_bytes(data)
            if data and (probe["Subject"] is not None or probe["From"] is not None):
                fname = part.get_filename()
                name = fname if fname and fname.lower().endswith(".eml") else                     f"{str(probe['Subject'] or '').strip() or '첨부메일'}.eml"
                return Attachment(name, data, False)
        except Exception:
            pass
    payload = part.get_payload()
    inner = payload[0] if isinstance(payload, list) and payload else None
    if inner is None:
        try:
            data = part.get_payload(decode=True) or b""
        except Exception as e:
            return Attachment(part.get_filename() or "첨부메일.eml", b"", False,
                              error=f"{type(e).__name__}: {e}")
        return Attachment(part.get_filename() or "첨부메일.eml", data, False)
    try:
        subject = str(inner["Subject"] or "").strip()
    except Exception:
        subject = ""
    fname = part.get_filename()
    name = fname if fname and fname.lower().endswith(".eml") else f"{subject or '첨부메일'}.eml"
    error = ""
    for make in (lambda: inner.as_bytes(), lambda: bytes(inner),
                 lambda: str(inner).encode("utf-8", "replace")):
        try:
            return Attachment(name, make(), False)
        except Exception as e:
            error = error or f"{type(e).__name__}: {e}"
    return Attachment(name, b"", False, error=error)


def _part_text(part) -> str:
    """본문 조각을 글자로. 알 수 없는 charset 은 cp949 → utf-8 → latin-1 순."""
    try:
        return part.get_content()
    except (LookupError, UnicodeDecodeError, AssertionError):
        data = part.get_payload(decode=True) or b""
        return _decode_bytes(data, part.get_content_charset())


def _pick_sender(raw: str) -> tuple[str, str]:
    """(이름, 주소). 'Last, First <a@b>' 처럼 쉼표가 있어도 @ 가 있는 짝을 고른다. 없으면 주소는 ""."""
    raw = str(raw or "").strip()
    for name, addr in getaddresses([raw]):
        if "@" in addr:
            if "<" in raw:
                name = raw.split("<", 1)[0].strip().strip('"').strip() or name
            return name.strip(), addr.strip()
    return raw.strip('"').strip(), ""


def _raw_values(msg, name: str) -> list[str]:
    """해석하지 않은 머리글 값들(이름은 대소문자 무시)."""
    return [str(v) for k, v in msg.raw_items() if str(k).lower() == name.lower()]


def _loose_decode(raw: str) -> str:
    """깨진 머리글을 글자로: RFC2047 낱말은 풀 수 있으면 풀고, 줄바꿈은 빈칸으로."""
    try:
        text = str(make_header(decode_header(raw)))
    except Exception:
        text = raw
    return re.sub(r"[\r\n]+\s*", " ", text).strip()


_HEAD_NAMES = ("from", "subject", "date", "message-id")


def _read_eml(path: Path) -> Mail:
    raw = path.read_bytes()
    msg = email.message_from_bytes(raw, policy=_POLICY)
    if not any(str(k).lower() in _HEAD_NAMES and str(v).strip() for k, v in msg.raw_items()):
        raise ValueError("메일 머리글을 찾지 못했습니다")
    problems: list[str] = []

    def hdr(name):
        """머리글 하나. 표준 해석이 실패하면 날 글자로 읽고 머리글문제에 적는다(메일 전체는 계속 읽음)."""
        try:
            return str(msg[name]) if msg[name] is not None else ""
        except Exception as e:
            problems.append(f"{name}: 해석하지 못해 날 글자로 읽음 ({type(e).__name__})")
            values = _raw_values(msg, name)
            return _loose_decode(values[0]) if values else ""

    def addr_list(name):
        try:
            return _addrs(msg.get_all(name, []))
        except Exception as e:
            problems.append(f"{name}: 해석하지 못해 날 글자로 읽음 ({type(e).__name__})")
            return [a for a in _addrs([_loose_decode(v) for v in _raw_values(msg, name)]) if "@" in a]

    sender_name, sender_addr = _pick_sender(hdr("From"))
    to = addr_list("To")
    cc = addr_list("Cc")
    sent_is_guess = False
    try:
        sent = to_kst(parsedate_to_datetime(hdr("Date")))
    except (TypeError, ValueError, OverflowError):   # 날짜 없음 · 깨짐 · 한국 시각으로 바꾸면 범위 밖(9999-12-31)
        sent = to_kst(datetime.fromtimestamp(path.stat().st_mtime))
        sent_is_guess = True

    body = ""
    body_part = msg.get_body(preferencelist=("plain", "html"))
    if body_part is not None:
        body = _part_text(body_part)
        if body_part.get_content_subtype() == "html":
            body = html_to_text(body)

    atts: list[Attachment] = []
    for part in _leaf_parts(msg):
        if part is msg:
            continue
        if part.get_content_type() == "message/rfc822":
            atts.append(_inner_mail(part))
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
    thread = thread_root(hdr("References"), hdr("In-Reply-To"), hdr("Thread-Index"))
    return Mail(
        message_id=hdr("Message-ID").strip(),
        sent=sent, sender_name=sender_name, sender_addr=sender_addr,
        to=to, cc=cc, subject=subject, body=body, attachments=atts,
        conversation=mail_conversation(subject, people, thread), source=str(path),
        sent_is_guess=sent_is_guess, thread=thread, header_problems=problems,
    )


def _open_msg(path: Path):
    """코드 페이지 정보가 없는 옛(유니코드가 아닌) .msg 는 한글(cp949)로 다시 연다.

    유니코드 .msg 는 코드 페이지 표시가 없어도 그대로 쓴다 — cp949 로 다시 열면 글자가 깨져 메일 종류조차 읽지 못한다(12-02).
    """
    import extract_msg

    m = extract_msg.openMsg(str(path))
    try:
        has_cp = m.getPropertyVal("3FFD0003") is not None
    except Exception:
        has_cp = True
    try:
        is_unicode = bool(m.areStringsUnicode)
    except Exception:
        is_unicode = True
    if has_cp or is_unicode:
        return m
    m.close()
    return extract_msg.openMsg(str(path), overrideEncoding="cp949")


# 보낸 사람 SMTP 주소 · 보낸 사람(대리) SMTP 주소 · 보낸 사람 주소(@ 가 있을 때만)
_SMTP_PROPS = ("__substg1.0_5D01", "__substg1.0_5D02", "__substg1.0_0C1F")


def _msg_smtp(m) -> str:
    """MAPI 속성에서 보낸 사람 SMTP 주소를 찾는다(@ 가 있는 첫 값). 없으면 ""."""
    for prop in _SMTP_PROPS:
        try:
            value = str(m.getStringStream(prop) or "").strip()
        except Exception:
            value = ""
        if "@" in value and not value.startswith("/"):
            return value
    return ""


def _msg_thread(m) -> str:
    header = getattr(m, "header", None)

    def h(name):
        try:
            return str(header.get(name) or "") if header is not None else ""
        except Exception:
            return ""

    refs, irt, ti = h("References"), h("In-Reply-To"), h("Thread-Index")
    if not refs:
        try:
            refs = str(m.getStringStream("__substg1.0_1039") or "")  # PR_INTERNET_REFERENCES
        except Exception:
            refs = ""
    if not irt:
        irt = str(getattr(m, "inReplyTo", None) or "")
    if not ti:
        try:
            ti = m.getStream("__substg1.0_00710102") or b""  # PR_CONVERSATION_INDEX
        except Exception:
            ti = b""
    return thread_root(refs, irt, ti)


def _msg_attachment(a) -> Attachment | None:
    """.msg 첨부 하나. 첨부 메일은 .msg 바이트로 내보내고, 파일이 아닌 것은 None."""
    data = getattr(a, "data", None)
    if isinstance(data, (bytes, bytearray)):
        name = a.longFilename or a.shortFilename or "첨부"
        inline = bool(getattr(a, "cid", None)) and len(data) <= INLINE_MAX_BYTES \
            and str(getattr(a, "mimetype", "") or "").startswith("image/")
        return Attachment(name=name, data=bytes(data), inline=inline)
    if data is not None and hasattr(data, "exportBytes"):
        try:
            subject = str(getattr(data, "subject", "") or "").strip()
        except Exception:
            subject = ""
        name = f"{subject or '첨부메일'}.msg"
        error = ""
        for bad_ok in (False, True):  # 깨진 첨부 메일은 allowBadEmbed 로 한 번 더
            try:
                raw = data.exportBytes(allowBadEmbed=True) if bad_ok else data.exportBytes()
                return Attachment(name=name, data=bytes(raw), inline=False)
            except Exception as e:
                error = f"{type(e).__name__}: {e}"
        return Attachment(name=name, data=b"", inline=False, error=error)
    return None


def _read_msg(path: Path) -> Mail:
    m = _open_msg(path)
    try:
        subject = m.subject or ""
        sender_name, sender_addr = _pick_sender(str(m.sender or ""))
        if not sender_addr:
            sender_addr = _msg_smtp(m)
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
        if not str(body).strip():
            try:
                html_body = getattr(m, "htmlBody", None)
            except Exception:
                html_body = None
            if isinstance(html_body, bytes):
                html_body = _decode_bytes(html_body, None)
            if html_body:
                body = html_to_text(str(html_body))
        atts = []
        for a in m.attachments:
            att = _msg_attachment(a)
            if att is not None:
                atts.append(att)
        mid = (getattr(m, "messageId", None) or "").strip()
        people = ([sender_addr] if sender_addr else []) + to + cc
        thread = _msg_thread(m)
        return Mail(
            message_id=mid, sent=sent, sender_name=sender_name,
            sender_addr=sender_addr, to=to, cc=cc, subject=subject, body=body,
            attachments=atts, conversation=mail_conversation(subject, people, thread),
            source=str(path), sent_is_guess=sent_is_guess, thread=thread,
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
