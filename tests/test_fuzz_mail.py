"""퍼징(속성 시험): 메일 읽기(.eml) · 보관함 저장 · 같은 메일 거르기 · 조건 찾기. 가짜 주소(acme.example)만 쓴다.

read_mail_file 은 어떤 바이트든 Mail 을 돌려주거나 MailReadError 만 낸다. 저장한 첨부 이름은 윈도우에서 안전해야 한다.
"""
import base64
import os
import tempfile
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import pytest
from hypothesis import HealthCheck, assume, example, given, settings
from hypothesis import strategies as st

from workroom.mail import STORE, mail_root
from workroom.mail.find import Criteria, find_in_store
from workroom.mail.parse import KST, Attachment, Mail, MailReadError, read_mail_file
from workroom.mail.store import NAME_MAX, _RESERVED, all_meta, load_meta, mail_print, store_mail

FUZZ = settings(max_examples=300, deadline=None, derandomize=True,
                suppress_health_check=[HealthCheck.too_slow, HealthCheck.data_too_large, HealthCheck.filter_too_much])
FUZZ_FS = settings(FUZZ, max_examples=120)   # 파일을 많이 쓰는 시험은 조금 적게
NOW = datetime(2026, 11, 19, 10, 0, tzinfo=KST)

# ---------------------------------------------------------------------------------------------- 무작위 .eml 만들기

_WORDS = st.text(alphabet=st.one_of(st.sampled_from("ACME BETA 견적 납기 PO-1001 é ü ß \t\"'<>@;:,()=?_"),
                                    st.characters(blacklist_categories=("Cs",))), max_size=24)


@st.composite
def _header_value(draw):
    text = draw(_WORDS)
    kind = draw(st.sampled_from(["plain", "b", "q", "raw-utf8", "raw-cp949", "junk"]))
    cs = draw(st.sampled_from(["utf-8", "cp949", "iso-8859-1", "euc-kr", "x-unknown", "UTF-8"]))
    if kind == "plain":
        return text.encode("ascii", "replace")
    if kind == "raw-utf8":
        return text.encode("utf-8")
    if kind == "raw-cp949":
        return text.encode("cp949", "replace")
    if kind == "junk":
        return draw(st.binary(max_size=30)).replace(b"\r", b"").replace(b"\n", b"")
    try:
        raw = text.encode("utf-8" if cs.startswith("x-") else cs)
    except (UnicodeEncodeError, LookupError):
        raw = text.encode("utf-8")
    if kind == "b":
        enc = base64.b64encode(raw).decode()
        if draw(st.booleans()):
            enc = enc[: max(0, len(enc) - draw(st.integers(0, 3)))]   # 깨진 base64
        return f"=?{cs}?B?{enc}?=".encode()
    q = "".join(c if c.isalnum() and c.isascii() else "=%02X" % b for b, c in ((b, chr(b)) for b in raw))
    return f"=?{cs}?Q?{q}?=".encode()


@st.composite
def _date_value(draw):
    if draw(st.integers(0, 4)) == 0:
        return draw(st.sampled_from([b"", b"yesterday", b"Mon, 32 Foo 2026 25:61:61 +9999", b"0", b"Tue, 1 Jan 0001 00:00:00 +1400",
                                     b"Fri, 31 Dec 9999 23:59:59 -1200", b"Fri, 31 Dec 9999 23:59:59 +0000"]))
    dt = draw(st.datetimes(min_value=datetime(1970, 1, 2), max_value=datetime(9999, 12, 30)))
    off = draw(st.integers(-14 * 60, 14 * 60))
    sign = "+" if off >= 0 else "-"
    return (dt.strftime("%a, %d %b %Y %H:%M:%S ") + f"{sign}{abs(off) // 60:02d}{abs(off) % 60:02d}").encode()


_RESERVED_NAMES = ["CON.txt", "con", "NUL.pdf", "PRN", "AUX.doc", "COM1.xlsx", "lpt9", "CONIN$", "COM¹.txt", "LPT².pdf",
                   "con .txt", " nul.txt", "CON.tar.gz"]
_FILENAMES = st.one_of(
    st.sampled_from(_RESERVED_NAMES + ["..\\..\\evil.exe", "../../evil.sh", "a/b/c.pdf", "C:\\Windows\\x.dll", "..", ".",
                                       "견적서.pdf", "a:b?.png", "trail. ", "x" * 300 + ".pdf", "y" * 300,
                                       "z" * 120 + "." + "e" * 12, ".hidden", "", "  ", "\u202egnp.exe"]),
    st.text(max_size=40, alphabet=st.characters(blacklist_categories=("Cs",))))


def _fname_header(name: str, style: int) -> bytes:
    if style == 0:
        return f'attachment; filename="{name}"'.encode("utf-8")
    if style == 1:
        from urllib.parse import quote
        return f"attachment; filename*=UTF-8''{quote(name.encode('utf-8'))}".encode()
    enc = base64.b64encode(name.encode("utf-8")).decode()
    return f'attachment; filename="=?UTF-8?B?{enc}?="'.encode()


@st.composite
def _part(draw, depth=0):
    kind = draw(st.sampled_from(["plain", "html", "att", "att", "rfc822", "empty", "multi"] if depth < 3
                                else ["plain", "html", "att", "empty"]))
    if kind == "multi":
        boundary = f"b{depth}x{draw(st.integers(0, 999))}"
        subs = draw(st.lists(_part(depth + 1), min_size=0, max_size=3))
        sub = draw(st.sampled_from(["mixed", "alternative", "related"]))
        body = b"".join(b"--" + boundary.encode() + b"\r\n" + s + b"\r\n" for s in subs) + b"--" + boundary.encode() + b"--\r\n"
        return f'Content-Type: multipart/{sub}; boundary="{boundary}"\r\n\r\n'.encode() + body
    if kind == "plain":
        cs = draw(st.sampled_from(["utf-8", "cp949", "iso-8859-1", "x-bogus", ""]))
        text = draw(_WORDS)
        raw = text.encode("utf-8", "replace") if cs in ("utf-8", "x-bogus", "") else text.encode(cs, "replace")
        cte = draw(st.sampled_from(["8bit", "base64", "quoted-printable"]))
        payload = base64.b64encode(raw) if cte == "base64" else raw
        ct = f"text/plain; charset={cs}" if cs else "text/plain"
        return f"Content-Type: {ct}\r\nContent-Transfer-Encoding: {cte}\r\n\r\n".encode() + payload
    if kind == "html":
        return b"Content-Type: text/html; charset=utf-8\r\n\r\n<p>" + draw(_WORDS).encode() + b"<br><script>x</script></p>"
    if kind == "empty":
        return b"Content-Type: application/octet-stream\r\n\r\n"
    if kind == "rfc822":
        inner = draw(_eml(depth + 1))
        if draw(st.booleans()):
            return (b"Content-Type: message/rfc822\r\nContent-Transfer-Encoding: base64\r\n"
                    b"Content-Disposition: attachment\r\n\r\n" + base64.encodebytes(inner))
        return b"Content-Type: message/rfc822\r\n\r\n" + inner
    name = draw(_FILENAMES)
    data = draw(st.binary(max_size=64))
    extra = b"Content-ID: <cid" + str(draw(st.integers(0, 9))).encode() + b"@acme.example>\r\n" if draw(st.booleans()) else b""
    ctype = draw(st.sampled_from([b"image/png", b"application/pdf", b"application/octet-stream"]))
    return (b"Content-Type: " + ctype + b"\r\nContent-Transfer-Encoding: base64\r\n" + extra +
            b"Content-Disposition: " + _fname_header(name, draw(st.integers(0, 2))) + b"\r\n\r\n" + base64.encodebytes(data))


@st.composite
def _eml(draw, depth=0):
    headers = []
    for name in ("From", "To", "Cc", "Subject", "Date", "Message-ID", "References", "In-Reply-To", "Thread-Index",
                 "X-Fuzz"):
        if draw(st.booleans()):
            if name == "Date":
                value = draw(_date_value())
            elif name in ("From", "To", "Cc"):
                who = draw(_header_value())
                value = draw(st.sampled_from([who + b" <buyer@acme.example>", b"buyer@acme.example", who,
                                              b'"Kim, A" <a@acme.example>, b@beta.example', b"<>"]))
            elif name == "Message-ID":
                value = draw(st.sampled_from([b"<m%d@acme.example>" % draw(st.integers(0, 50)), b"", b"<>", b"no-brackets",
                                              draw(_header_value())]))
            else:
                value = draw(_header_value())
            headers.append(name.encode() + b": " + value)
    if depth == 0 and not headers:
        headers.append(b"Subject: x")
    body = draw(_part(depth))
    return b"\r\n".join(headers) + b"\r\nMIME-Version: 1.0\r\n" + body


def _write(folder: Path, data: bytes, name="m.eml") -> Path:
    p = folder / name
    p.write_bytes(data)
    return p


def _assert_safe_store(data: Path, mail: Mail):
    mail_id, new = store_mail(data, mail, NOW)
    folder = mail_root(data) / STORE / mail_id
    meta = load_meta(data, mail_id)
    att_dir = (folder / "첨부").resolve()
    seen = set()
    for a in meta["첨부"]:
        saved = a["저장이름"]
        assert saved and len(saved) <= NAME_MAX, saved
        assert not any(ch in saved for ch in '\\/:*?"<>|') and not any(ord(ch) < 32 for ch in saved), saved
        assert saved.split(".", 1)[0].strip().lower() not in _RESERVED, saved
        assert not saved.endswith((" ", ".")), saved
        assert saved.lower() not in seen
        seen.add(saved.lower())
        if "저장못함" not in a:
            p = (folder / "첨부" / saved)
            assert p.resolve().parent == att_dir
            assert p.is_file(), (saved, os.listdir(folder / "첨부"))
    return mail_id, new


# ---------------------------------------------------------------------------------------------- 4. 읽기

@FUZZ
@given(st.one_of(_eml(), st.binary(max_size=200)))
@example(b"")
@example(b"\xff\xfe\x00garbage")
@example(b"Subject: x\r\nDate: Fri, 31 Dec 9999 23:59:59 -1200\r\n\r\nbody")
@example(b"Subject: x\r\nDate: Tue, 1 Jan 0001 00:00:00 +1400\r\n\r\nbody")
def test_read_mail_file_returns_mail_or_mailreaderror(raw):
    with tempfile.TemporaryDirectory() as d:
        path = _write(Path(d), raw)
        try:
            mail = read_mail_file(path)
        except MailReadError:
            return
        assert isinstance(mail, Mail)
        assert mail.sent.tzinfo is not None and mail.sent.utcoffset() == timedelta(hours=9)
        for value in (mail.message_id, mail.sender_name, mail.sender_addr, mail.subject, mail.body, mail.conversation):
            assert isinstance(value, str)
        assert all(isinstance(a, Attachment) and isinstance(a.data, (bytes, bytearray)) and isinstance(a.name, str)
                   for a in mail.attachments)
        data = Path(d) / "data"
        _assert_safe_store(data, mail)


# D4(검증2 고침 G): 한국 시각으로 바꾸면 범위를 넘는 날짜는 모르는 날짜로 보고 파일 시각으로 짐작한다
@pytest.mark.parametrize("date_text", ["Fri, 31 Dec 9999 23:59:59 -1200", "Fri, 31 Dec 9999 20:00:00 +0000"])
def test_out_of_range_date_falls_back_to_file_time(tmp_path, date_text):
    path = _write(tmp_path, f"Subject: ACME\r\nFrom: a@acme.example\r\nDate: {date_text}\r\n\r\nbody".encode())
    mail = read_mail_file(path)
    assert mail.sent_is_guess and mail.subject == "ACME" and mail.body.strip() == "body"


# ---------------------------------------------------------------------------------------------- 4b. 첨부 이름 저장

@FUZZ_FS
@given(st.lists(st.tuples(_FILENAMES, st.binary(max_size=8)), min_size=1, max_size=6))
def test_store_attachment_names_are_windows_safe(atts):
    mail = Mail("<a@acme.example>", datetime(2026, 11, 18, 9, 30, tzinfo=KST), "ACME", "a@acme.example", [], [],
                "s", "b", [Attachment(n, data, False) for n, data in atts], "c", "a.eml")
    with tempfile.TemporaryDirectory() as d:
        _assert_safe_store(Path(d), mail)


# ---------------------------------------------------------------------------------------------- 5. 같은 메일 거르기

def _headers_eml(order, mid=b"<same@acme.example>"):
    hs = {b"From": b"ACME <buyer@acme.example>", b"To": b"me@beta.example", b"Subject": b"=?utf-8?B?" +
          base64.b64encode("견적 PO-1001".encode()) + b"?=", b"Date": b"Wed, 18 Nov 2026 09:30:00 +0900"}
    if mid is not None:
        hs[b"Message-ID"] = mid
    keys = [k for k in order if k in hs] + [k for k in hs if k not in order]
    return b"\r\n".join(k + b": " + hs[k] for k in keys) + b"\r\nContent-Type: text/plain; charset=utf-8\r\n\r\n" + \
        "본문 ACME".encode()


@FUZZ_FS
@given(st.permutations([b"From", b"To", b"Subject", b"Date", b"Message-ID"]),
       st.permutations([b"From", b"To", b"Subject", b"Date", b"Message-ID"]),
       st.sampled_from([b"<same@acme.example>", b" <SAME@Acme.Example> ", None]))
def test_same_mail_twice_and_reordered_is_one_record(order1, order2, mid):
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        m1 = read_mail_file(_write(d, _headers_eml(order1, mid), "1.eml"))
        m2 = read_mail_file(_write(d, _headers_eml(order2, mid if mid is None else mid.upper()), "2.eml"))
        data = d / "data"
        id1, new1 = store_mail(data, m1, NOW)
        id2, new2 = store_mail(data, m2, NOW)
        id3, new3 = store_mail(data, m1, NOW)
        assert new1 and not new2 and not new3 and id1 == id2 == id3
        assert len(all_meta(data)) == 1
        lines = (mail_root(data) / "메일기록.csv").read_text(encoding="utf-8-sig").splitlines()
        assert len(lines) == 2


_mail_fields = st.fixed_dictionaries({
    "message_id": st.one_of(st.just(""), st.integers(0, 10 ** 6).map(lambda n: f"<m{n}@acme.example>")),
    "sent": st.datetimes(min_value=datetime(2020, 1, 1), max_value=datetime(2030, 1, 1), timezones=st.just(KST)),
    "sender_addr": st.sampled_from(["a@acme.example", "b@beta.example", ""]),
    "subject": st.text(max_size=10), "body": st.text(max_size=30),
})


@FUZZ_FS
@given(st.lists(_mail_fields, min_size=2, max_size=6))
def test_different_mails_never_collide(fields):
    mails = [Mail(f["message_id"], f["sent"], "n", f["sender_addr"], [], [], f["subject"], f["body"], [], "c", "x.eml")
             for f in fields]
    prints = [mail_print(m) for m in mails]
    with tempfile.TemporaryDirectory() as d:
        data = Path(d)
        ids = {}
        for m, p in zip(mails, prints):
            mid, _ = store_mail(data, m, NOW)
            if p in ids:
                assert ids[p] == mid
            ids[p] = mid
        assert len(set(ids.values())) == len(set(prints)) == len(all_meta(data))
    # 지문이 같으면 실제로 같은 메일(같은 Message-ID, 또는 Message-ID 없이 같은 시각 · 보낸이 · 제목 · 본문 앞 200자)
    for i, a in enumerate(mails):
        for b in mails[i + 1:]:
            if mail_print(a) == mail_print(b):
                ida, idb = a.message_id.strip("<>").lower(), b.message_id.strip("<>").lower()
                assert (ida and ida == idb) or (not ida and not idb and a.sent == b.sent and a.subject == b.subject
                                                and a.body[:200] == b.body[:200] and a.sender_addr == b.sender_addr)


# ---------------------------------------------------------------------------------------------- 6. 날짜 범위 · limit

@FUZZ_FS
@given(st.lists(st.datetimes(min_value=datetime(2026, 1, 1), max_value=datetime(2026, 12, 31),
                             timezones=st.sampled_from([KST, timezone.utc, timezone(timedelta(hours=-11)),
                                                        timezone(timedelta(hours=14))])), min_size=1, max_size=12),
       st.one_of(st.none(), st.dates(min_value=date(2025, 12, 30), max_value=date(2027, 1, 2))),
       st.one_of(st.none(), st.dates(min_value=date(2025, 12, 30), max_value=date(2027, 1, 2))),
       st.integers(min_value=-2, max_value=15))
def test_find_range_sorted_and_limited(sents, since, until, limit):
    with tempfile.TemporaryDirectory() as d:
        data = Path(d)
        for i, s in enumerate(sents):
            store_mail(data, Mail(f"<r{i}@acme.example>", s, "n", "a@acme.example", [], [], f"s{i}", "b", [], f"c{i}",
                                  "x.eml"), NOW)
        ids, total = find_in_store(data, Criteria(since=since, until=until, limit=limit))
        metas = {m["메일ID"]: m for m in all_meta(data)}
        assert len(ids) <= max(limit, 0) and len(ids) == min(total, max(limit, 0))
        times = [datetime.fromisoformat(metas[i]["보낸시각"]) for i in ids]
        assert times == sorted(times, reverse=True)
        for t in times:
            kst_day = t.astimezone(KST).date()
            assert since is None or kst_day >= since
            assert until is None or kst_day <= until
        expected = sum(1 for s in sents
                       if (since is None or s.astimezone(KST).date() >= since)
                       and (until is None or s.astimezone(KST).date() <= until))
        assert total == expected


# D7(검증2 고침 G): meta.json 의 보낸시각이 null · 없음이면 모르는 시각 — 날짜 조건에는 안 맞고, 날짜 없는 찾기에서는 맨 뒤
@pytest.mark.parametrize("broken", ["null", "missing", "number"])
def test_find_skips_meta_with_null_sent(tmp_path, broken):
    import json
    mid, _ = store_mail(tmp_path, Mail("<n@acme.example>", NOW, "n", "a@acme.example", [], [], "s", "b", [], "c", "x"),
                        NOW)
    other, _ = store_mail(tmp_path, Mail("<o@acme.example>", NOW - timedelta(days=1), "o", "a@acme.example", [], [],
                                         "s", "b", [], "c", "x"), NOW)
    meta_path = mail_root(tmp_path) / STORE / mid / "meta.json"
    meta = json.loads(meta_path.read_text(encoding="utf-8"))
    if broken == "missing":
        del meta["보낸시각"]
    else:
        meta["보낸시각"] = None if broken == "null" else 20261119
    meta_path.write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
    assert find_in_store(tmp_path, Criteria(since=date(2026, 1, 1))) == ([other], 1)
    assert find_in_store(tmp_path, Criteria()) == ([other, mid], 2)


# D3(검증2 고침 G): 받는 사람 · 보낸 사람 머리글 하나가 깨져도(빈 RFC2047 낱말 · 이름 속 줄바꿈) 메일과 첨부는 읽고,
# 깨진 머리글 이름은 Mail.header_problems(보관하면 meta 「머리글문제」)에 남긴다. 주소는 날 머리글에서 건질 수 있으면 건진다
@pytest.mark.parametrize("raw, header, addr", [
    (b"Subject: ACME PO-1001\r\nTo: =?utf-8?Q??=\r\n", "To", None),
    (b"Subject: ACME PO-1001\r\nFrom: =?utf-8?Q?A=0AB?= <buyer@acme.example>\r\n", "From", "buyer@acme.example"),
    (b"Subject: ACME PO-1001\r\nTo: =?utf-8?Q?A=0D=0AB?= <b@beta.example>\r\n", "To", "b@beta.example"),
], ids=["to-empty-encoded-word", "from-name-newline", "to-name-crlf"])
def test_one_broken_address_header_does_not_lose_whole_mail(tmp_path, raw, header, addr):
    att = base64.b64encode(b"%PDF-1.4 PO").decode()
    raw += (b"MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=XX\r\n\r\n--XX\r\n"
            b"Content-Type: text/plain\r\n\r\nbody\r\n--XX\r\nContent-Type: application/pdf\r\n"
            b"Content-Disposition: attachment; filename=PO-1001.pdf\r\nContent-Transfer-Encoding: base64\r\n\r\n"
            + att.encode() + b"\r\n--XX--\r\n")
    mail = read_mail_file(_write(tmp_path, raw))
    assert mail.subject == "ACME PO-1001" and mail.body.strip() == "body"
    assert [a.name for a in mail.attachments] == ["PO-1001.pdf"] and mail.attachments[0].data == b"%PDF-1.4 PO"
    assert any(p.startswith(header) for p in mail.header_problems), mail.header_problems
    if addr:
        assert addr in ([mail.sender_addr] + mail.to)
    mid, _ = store_mail(tmp_path / "data", mail, NOW)
    assert load_meta(tmp_path / "data", mid)["머리글문제"] == mail.header_problems


def test_good_mail_has_no_header_problems(tmp_path):
    mail = read_mail_file(_write(tmp_path, b"Subject: ACME\r\nFrom: A <a@acme.example>\r\nTo: b@beta.example\r\n\r\nbody"))
    assert mail.header_problems == [] and mail.to == ["b@beta.example"]
    mid, _ = store_mail(tmp_path / "data", mail, NOW)
    assert "머리글문제" not in load_meta(tmp_path / "data", mid)


# 검증2 고침 G: Windows 10 은 위 첨자 COM¹~³ · LPT¹~³ 도 예약 이름으로 본다
def test_superscript_device_names_are_reserved(tmp_path):
    assert {"com¹", "com²", "com³", "lpt¹", "lpt²", "lpt³"} <= _RESERVED
    mail = Mail("<r@acme.example>", NOW, "A", "a@acme.example", [], [], "s", "b",
                [Attachment("COM¹.txt", b"x", False), Attachment("lpt³.pdf", b"y", False)], "c", "x")
    mid, _ = store_mail(tmp_path, mail, NOW)
    saved = [a["저장이름"] for a in load_meta(tmp_path, mid)["첨부"]]
    assert all(s.startswith("_") for s in saved), saved
