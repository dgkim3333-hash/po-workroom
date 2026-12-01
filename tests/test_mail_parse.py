"""메일 파일 읽기(.eml · .msg) 시험. 가짜 ACME 자료만 쓴다."""
import base64
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage
from pathlib import Path

import pytest

from workroom.mail.parse import (
    Mail,
    MailReadError,
    conversation_key,
    read_mail_file,
    to_kst,
)

KST = timezone(timedelta(hours=9))
FIXTURE = Path(__file__).parent / "fixtures" / "mail" / "acme_po.msg"


def _write_eml(tmp_path, msg, name="a.eml"):
    p = tmp_path / name
    p.write_bytes(msg.as_bytes())
    return p


def _basic(subject="PO ACME-1001 납기"):
    msg = EmailMessage()
    msg["Message-ID"] = "<m1@acme.example>"
    msg["Date"] = "Mon, 16 Nov 2026 01:30:00 +0000"
    msg["From"] = "Buyer Kim <buyer@acme.example>"
    msg["To"] = "me@beta.example, other@beta.example"
    msg["Cc"] = "cc@beta.example"
    msg["Subject"] = subject
    msg.set_content("납기 확인 부탁드립니다.")
    return msg


def test_eml_basic_fields_and_attachment(tmp_path):
    msg = _basic()
    msg.add_attachment(b"%PDF-1.4 fake", maintype="application",
                       subtype="pdf", filename="PO_1001.pdf")
    mail = read_mail_file(_write_eml(tmp_path, msg))
    assert isinstance(mail, Mail)
    assert mail.message_id == "<m1@acme.example>"
    assert mail.sender_name == "Buyer Kim"
    assert mail.sender_addr == "buyer@acme.example"
    assert mail.to == ["me@beta.example", "other@beta.example"]
    assert mail.cc == ["cc@beta.example"]
    assert mail.subject == "PO ACME-1001 납기"
    assert "납기 확인" in mail.body
    assert len(mail.attachments) == 1
    att = mail.attachments[0]
    assert att.name == "PO_1001.pdf"
    assert att.data == b"%PDF-1.4 fake"
    assert att.inline is False
    assert mail.source.endswith("a.eml")
    assert mail.conversation == conversation_key(
        "PO ACME-1001 납기", ["buyer@acme.example", "me@beta.example",
                              "other@beta.example", "cc@beta.example"])


def test_eml_korean_subject_and_cp949_body(tmp_path):
    subj = base64.b64encode("PO 납기 문의".encode("cp949")).decode()
    body = "안녕하세요 납기를 알려 주세요".encode("cp949")
    fname = base64.b64encode("발주서.pdf".encode("cp949")).decode()
    raw = (
        "Message-ID: <k1@acme.example>\r\n"
        "Date: Mon, 16 Nov 2026 10:00:00 +0900\r\n"
        "From: buyer@acme.example\r\n"
        "To: me@beta.example\r\n"
        f"Subject: =?ks_c_5601-1987?B?{subj}?=\r\n"
        "MIME-Version: 1.0\r\n"
        "Content-Type: multipart/mixed; boundary=XX\r\n\r\n"
        "--XX\r\n"
        "Content-Type: text/plain; charset=ks_c_5601-1987\r\n"
        "Content-Transfer-Encoding: base64\r\n\r\n"
        + base64.b64encode(body).decode() + "\r\n"
        "--XX\r\n"
        "Content-Type: application/pdf\r\n"
        f"Content-Disposition: attachment; filename=\"=?ks_c_5601-1987?B?{fname}?=\"\r\n"
        "Content-Transfer-Encoding: base64\r\n\r\n"
        + base64.b64encode(b"%PDF fake").decode() + "\r\n"
        "--XX--\r\n"
    )
    p = tmp_path / "k.eml"
    p.write_bytes(raw.encode("ascii"))
    mail = read_mail_file(p)
    assert mail.subject == "PO 납기 문의"
    assert "납기를 알려 주세요" in mail.body
    assert mail.attachments[0].name == "발주서.pdf"


def test_dates_converted_to_kst(tmp_path):
    mail = read_mail_file(_write_eml(tmp_path, _basic()))
    assert mail.sent.utcoffset() == timedelta(hours=9)
    assert mail.sent == datetime(2026, 11, 16, 10, 30, tzinfo=KST)
    utc = datetime(2026, 11, 16, 1, 30, tzinfo=timezone.utc)
    assert to_kst(utc) == datetime(2026, 11, 16, 10, 30, tzinfo=KST)
    assert to_kst(utc).utcoffset() == timedelta(hours=9)
    # 시간대 없는 값은 한국 시각으로 본다
    assert to_kst(datetime(2026, 11, 16, 10, 30)).utcoffset() == timedelta(hours=9)


@pytest.mark.skipif(not FIXTURE.exists(), reason="msg 시험 자료 없음")
def test_msg_fixture_reads():
    mail = read_mail_file(FIXTURE)
    assert mail.subject == "RE: PO ACME-1001 납기"
    assert "buyer@acme.example" in (mail.to + [mail.sender_addr])
    assert "TP_rev2.pdf" in mail.body
    assert len(mail.attachments) == 1
    assert mail.sent.utcoffset() == timedelta(hours=9)


def test_conversation_key_strips_prefixes():
    base = conversation_key("PO ACME-1001 납기", ["a@acme.example", "b@beta.example"])
    assert conversation_key("RE: FW: 회신: PO ACME-1001 납기",
                            ["b@beta.example", "a@acme.example"]) == base
    assert conversation_key("Fwd: 전달:  po   acme-1001 납기",
                            ["a@acme.example", "b@beta.example"]) == base
    assert conversation_key("PO ACME-2002", ["a@acme.example"]) != base


def test_inline_small_images_marked_inline(tmp_path):
    msg = EmailMessage()
    msg["From"] = "buyer@acme.example"
    msg["To"] = "me@beta.example"
    msg["Date"] = "Mon, 16 Nov 2026 01:30:00 +0000"
    msg["Subject"] = "그림"
    msg.set_content("텍스트")
    msg.add_alternative('<p>hi<img src="cid:logo1"></p>', subtype="html")
    msg.get_payload()[1].add_related(b"\x89PNG fake", maintype="image",
                                     subtype="png", cid="<logo1>",
                                     filename="logo.png")
    msg.add_attachment(b"%PDF fake", maintype="application",
                       subtype="pdf", filename="real.pdf")
    mail = read_mail_file(_write_eml(tmp_path, msg))
    by_name = {a.name: a for a in mail.attachments}
    assert by_name["logo.png"].inline is True
    assert by_name["real.pdf"].inline is False


def test_unreadable_file_raises_plain_error(tmp_path):
    p = tmp_path / "broken.msg"
    p.write_bytes(b"this is not a msg file")
    with pytest.raises(MailReadError) as e:
        read_mail_file(p)
    assert "broken.msg" in str(e.value)
    q = tmp_path / "x.txt"
    q.write_text("hi")
    with pytest.raises(MailReadError) as e2:
        read_mail_file(q)
    assert "x.txt" in str(e2.value)


def test_sent_is_guess_false_when_eml_has_date(tmp_path):
    mail = read_mail_file(_write_eml(tmp_path, _basic()))
    assert mail.sent_is_guess is False


def test_sent_is_guess_true_when_eml_has_no_date(tmp_path):
    msg = _basic()
    del msg["Date"]
    mail = read_mail_file(_write_eml(tmp_path, msg))
    assert mail.sent_is_guess is True


@pytest.mark.skipif(not FIXTURE.exists(), reason="msg 시험 자료 없음")
def test_msg_fixture_without_date_marks_guess():
    mail = read_mail_file(FIXTURE)
    assert mail.sent_is_guess is True
    assert mail.to == ["buyer@acme.example"]


# ---- 최종 고침 A ----

class _FakeMsg:
    """extract_msg 메시지 흉내(시험용). 필요한 속성만 둔다."""

    def __init__(self, sender="", streams=None, attachments=(), header=None, **kw):
        self.subject = kw.get("subject", "PO ACME-1001")
        self.sender = sender
        self.recipients = []
        self.to = kw.get("to", "me@beta.example")
        self.cc = ""
        self.date = "Mon, 16 Nov 2026 10:00:00 +0900"
        self.body = kw.get("body", "본문")
        self.htmlBody = kw.get("htmlBody")
        self.attachments = list(attachments)
        self.messageId = kw.get("messageId", "<f1@acme.example>")
        self.inReplyTo = kw.get("inReplyTo")
        self.header = header
        self._streams = streams or {}

    def getStringStream(self, name, prefix=True):
        return self._streams.get(name)

    def getStream(self, name, prefix=True):
        return None

    def close(self):
        pass


def _read_fake(monkeypatch, tmp_path, fake):
    from workroom.mail import parse
    monkeypatch.setattr(parse, "_open_msg", lambda path: fake)
    p = tmp_path / "f.msg"
    p.write_bytes(b"x")
    return read_mail_file(p)


def test_msg_sender_picks_pair_with_address(monkeypatch, tmp_path):
    mail = _read_fake(monkeypatch, tmp_path, _FakeMsg(sender="Kim, Buyer <buyer@acme.example>"))
    assert mail.sender_addr == "buyer@acme.example"
    assert mail.sender_name == "Kim, Buyer"


def test_msg_sender_bare_name_uses_mapi_smtp_props(monkeypatch, tmp_path):
    fake = _FakeMsg(sender="홍길동", streams={"__substg1.0_5D02": "rep@acme.example",
                                            "__substg1.0_0C1F": "/O=ACME/CN=X"})
    mail = _read_fake(monkeypatch, tmp_path, fake)
    assert mail.sender_addr == "rep@acme.example" and mail.sender_name == "홍길동"
    fake = _FakeMsg(sender="홍길동", streams={"__substg1.0_0C1F": "ex@acme.example"})
    assert _read_fake(monkeypatch, tmp_path, fake).sender_addr == "ex@acme.example"


def test_msg_sender_bare_name_without_props_stays_empty(monkeypatch, tmp_path):
    fake = _FakeMsg(sender="홍길동", streams={"__substg1.0_0C1F": "/O=ACME/CN=X"})
    mail = _read_fake(monkeypatch, tmp_path, fake)
    assert mail.sender_addr == "" and mail.sender_name == "홍길동"


def test_eml_forwarded_mail_becomes_one_eml_attachment(tmp_path):
    inner = EmailMessage()
    inner["From"] = "factory@factory.example"
    inner["Subject"] = "원래 메일"
    inner["Message-ID"] = "<inner@factory.example>"
    inner.set_content("안쪽 본문")
    inner.add_attachment(b"%PDF inner", maintype="application", subtype="pdf",
                         filename="inner.pdf")
    outer = _basic()
    outer.add_attachment(b"%PDF outer", maintype="application", subtype="pdf",
                         filename="outer.pdf")
    outer.add_attachment(inner)
    mail = read_mail_file(_write_eml(tmp_path, outer))
    names = [a.name for a in mail.attachments]
    assert names == ["outer.pdf", "원래 메일.eml"]
    assert "안쪽 본문" not in mail.body
    import email as _email
    from email import policy as _policy
    back = _email.message_from_bytes(mail.attachments[1].data, policy=_policy.default)
    assert str(back["Subject"]) == "원래 메일"


def test_eml_forwarded_mail_without_subject_named_default(tmp_path):
    inner = EmailMessage()
    inner["From"] = "factory@factory.example"
    inner.set_content("x")
    outer = _basic()
    outer.add_attachment(inner)
    mail = read_mail_file(_write_eml(tmp_path, outer))
    assert [a.name for a in mail.attachments] == ["첨부메일.eml"]


def test_msg_embedded_message_exported_as_msg(monkeypatch, tmp_path):
    class Inner:
        subject = "공장 회신"

        def exportBytes(self, allowBadEmbed=False):
            return b"MSGBYTES"

    class Att:
        longFilename = None
        shortFilename = None
        data = Inner()

    class Plain:
        longFilename = "a.pdf"
        shortFilename = None
        data = b"%PDF"

    class Nothing:
        longFilename = "web"
        shortFilename = None
        data = None

    mail = _read_fake(monkeypatch, tmp_path, _FakeMsg(
        sender="b@acme.example", attachments=[Plain(), Att(), Nothing()]))
    assert [(a.name, a.data) for a in mail.attachments] == [
        ("a.pdf", b"%PDF"), ("공장 회신.msg", b"MSGBYTES")]


def test_eml_raw_8bit_cp949_and_utf8_headers(tmp_path):
    for enc in ("cp949", "utf-8"):
        raw = ("Message-ID: <r1@acme.example>\r\n"
               "Date: Mon, 16 Nov 2026 10:00:00 +0900\r\n"
               "From: 홍길동 <buyer@acme.example>\r\n"
               "To: me@beta.example\r\n"
               "Subject: PO 납기 문의\r\n"
               "MIME-Version: 1.0\r\n"
               "Content-Type: multipart/mixed; boundary=XX\r\n\r\n"
               "--XX\r\n"
               "Content-Type: text/plain; charset=utf-8\r\n\r\n"
               "hi\r\n"
               "--XX\r\n"
               "Content-Type: application/pdf\r\n"
               "Content-Disposition: attachment; filename=\"발주서.pdf\"\r\n\r\n"
               "PDF\r\n"
               "--XX--\r\n").encode(enc)
        p = tmp_path / f"{enc}.eml"
        p.write_bytes(raw)
        mail = read_mail_file(p)
        assert mail.subject == "PO 납기 문의", enc
        assert (mail.sender_name, mail.sender_addr) == ("홍길동", "buyer@acme.example"), enc
        assert [a.name for a in mail.attachments] == ["발주서.pdf"], enc


def test_eml_html_only_body_becomes_readable_text(tmp_path):
    msg = _basic()
    msg.set_content("<html><head><style>p{color:red}</style>"
                    "<script>alert('x')</script></head><body>"
                    "<p>Dear&nbsp;Kim,</p><div>PO &amp; 납기<br>둘째 줄</div>"
                    "<p>&lt;확인&gt;</p></body></html>", subtype="html")
    mail = read_mail_file(_write_eml(tmp_path, msg))
    lines = [l for l in mail.body.splitlines() if l.strip()]
    assert lines == ["Dear\xa0Kim,", "PO & 납기", "둘째 줄", "<확인>"] or \
        lines == ["Dear Kim,", "PO & 납기", "둘째 줄", "<확인>"]
    assert "color" not in mail.body and "alert" not in mail.body


def test_thread_headers_give_root_conversation(tmp_path):
    from workroom.mail.parse import thread_root
    r = _basic("RE: PO ACME-1001 납기")
    r["In-Reply-To"] = "<B@acme.example>"
    r["References"] = "<Root@Acme.example> <B@acme.example>"
    assert read_mail_file(_write_eml(tmp_path, r)).conversation == "id:root@acme.example"
    r2 = _basic("RE: 다른 제목")
    r2["In-Reply-To"] = "<Parent@acme.example>"
    assert read_mail_file(_write_eml(tmp_path, r2, "b.eml")).conversation == "id:parent@acme.example"
    idx = base64.b64encode(bytes(range(22)) + b"\x01\x02\x03\x04\x05").decode()
    r3 = _basic()
    r3["Thread-Index"] = idx
    assert read_mail_file(_write_eml(tmp_path, r3, "c.eml")).conversation == \
        "ti:" + bytes(range(22)).hex()
    assert thread_root("", "", "") == ""


# ---- 최종 고침 A2 ----

def test_msg_embedded_export_retries_then_records_failure(monkeypatch, tmp_path):
    calls = []

    class Flaky:
        subject = "고친 메일"

        def exportBytes(self, allowBadEmbed=False):
            calls.append(allowBadEmbed)
            if not allowBadEmbed:
                raise ValueError("bad embed")
            return b"OK"

    class Broken:
        subject = "깨진 메일"

        def exportBytes(self, allowBadEmbed=False):
            raise RuntimeError("못 내보냄")

    def att(inner):
        class A:
            longFilename = None
            shortFilename = None
            data = inner
        return A()

    mail = _read_fake(monkeypatch, tmp_path, _FakeMsg(
        sender="b@acme.example", attachments=[att(Flaky()), att(Broken())]))
    assert calls == [False, True]
    assert [(a.name, a.data, a.error) for a in mail.attachments][0] == ("고친 메일.msg", b"OK", "")
    bad = mail.attachments[1]
    assert bad.name == "깨진 메일.msg" and bad.data == b"" and "못 내보냄" in bad.error


def test_eml_inner_mail_that_cannot_be_written_is_recorded(tmp_path, monkeypatch):
    from workroom.mail import parse
    inner = EmailMessage()
    inner["Subject"] = "안쪽"
    inner.set_content("x")
    outer = _basic()
    outer.add_attachment(inner)
    p = _write_eml(tmp_path, outer)

    def boom(self, *a, **k):
        raise RuntimeError("못 씀")
    monkeypatch.setattr(parse.email.message.Message, "as_bytes", boom)
    monkeypatch.setattr(parse.email.message.Message, "__bytes__", boom)
    monkeypatch.setattr(parse.email.message.Message, "__str__", boom)
    monkeypatch.setattr(parse.email.message.MIMEPart, "__str__", boom)
    mail = read_mail_file(p)
    assert [a.name for a in mail.attachments] == ["안쪽.eml"]
    assert mail.attachments[0].data == b"" and "못 씀" in mail.attachments[0].error


def test_eml_forwarded_mail_wrapped_in_base64_is_decoded(tmp_path):
    inner = EmailMessage()
    inner["Subject"] = "Inner Q"
    inner["From"] = "a@acme.example"
    inner.set_content("please confirm delivery")
    outer = _basic()
    outer.add_attachment(inner.as_bytes(), maintype="message", subtype="rfc822",
                         filename="q.eml")
    raw = outer.as_bytes()
    assert b"Content-Transfer-Encoding: base64" in raw
    p = tmp_path / "b64.eml"
    p.write_bytes(raw)
    mail = read_mail_file(p)
    assert [a.name for a in mail.attachments] == ["q.eml"]
    assert not mail.attachments[0].error
    import email as _email
    from email import policy as _policy
    back = _email.message_from_bytes(mail.attachments[0].data, policy=_policy.default)
    assert str(back["Subject"]) == "Inner Q"
    assert b"Subject: Inner Q" in mail.attachments[0].data
    assert "please confirm delivery" in back.get_body().get_content()


# ---- 코드 페이지 표시가 없는 .msg: 유니코드 파일은 한글(cp949)로 다시 열지 않는다(12-02 — 끌어다 넣은 메일을 읽지 못함) ----
class _CodepageMsg:
    def __init__(self, unicode_, codepage):
        self.areStringsUnicode, self.codepage, self.closed = unicode_, codepage, False

    def getPropertyVal(self, name):
        assert name == "3FFD0003"
        return self.codepage

    def close(self):
        self.closed = True


def _parse():
    from workroom.mail import parse
    return parse


def _fake_open(monkeypatch, first):
    import extract_msg
    calls = []

    def open_msg(path, **kw):
        calls.append(kw)
        return first if not kw else _CodepageMsg(False, None)
    monkeypatch.setattr(extract_msg, "openMsg", open_msg)
    return calls


def test_unicode_msg_without_codepage_is_not_reopened_as_cp949(tmp_path, monkeypatch):
    first = _CodepageMsg(True, None)
    calls = _fake_open(monkeypatch, first)
    assert _parse()._open_msg(tmp_path / "a.msg") is first
    assert calls == [{}] and not first.closed


def test_old_msg_without_codepage_is_reopened_as_cp949(tmp_path, monkeypatch):
    first = _CodepageMsg(False, None)
    calls = _fake_open(monkeypatch, first)
    assert _parse()._open_msg(tmp_path / "a.msg") is not first
    assert calls == [{}, {"overrideEncoding": "cp949"}] and first.closed


def test_msg_with_codepage_is_opened_once(tmp_path, monkeypatch):
    first = _CodepageMsg(False, 949)
    calls = _fake_open(monkeypatch, first)
    assert _parse()._open_msg(tmp_path / "a.msg") is first and calls == [{}]
