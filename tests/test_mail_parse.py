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
