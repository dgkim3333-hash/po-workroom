"""mail-show: 첨부 글 바꾸기 · 빠진 첨부 후보 · 기다림 계산 시험. 가짜 ACME 자료만 쓴다."""
import json
import zipfile
from datetime import date, datetime

import openpyxl

from workroom import __main__ as cli
from workroom.mail.parse import KST, Attachment, Mail
from workroom.mail.settings import MailSettings
from workroom.mail.show import attachment_text, missing_attachments, po_numbers_seen, waiting
from workroom.mail.store import store_mail

NOW = datetime(2026, 11, 19, 10, 0, tzinfo=KST)


def meta(mid, sent, addr, atts=()):
    return {"메일ID": mid, "보낸시각": sent, "보낸사람": {"이름": "", "주소": addr},
            "첨부": [{"이름": n, "저장이름": n, "inline": False, "크기": 1} for n in atts]}


def test_xlsx_attachment_values_only_and_truncated(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Items"
    ws["A1"] = "품목"
    ws["B1"] = "수량"
    ws["A2"] = "P-1"
    ws["B2"] = "=1+2"  # 수식은 값(없음)만: 계산하지 않는다
    for r in range(3, 30):
        ws.cell(r, 1).value = f"P-{r}"
    p = tmp_path / "a.xlsx"
    wb.save(p)
    text, status = attachment_text(p)
    assert status == "읽음" and "Items" in text and "P-1" in text and "=1+2" not in text
    text2, status2 = attachment_text(p, max_cells=5)
    assert status2 == "잘림" and "P-29" not in text2


def test_docx_attachment_text(tmp_path):
    p = tmp_path / "a.docx"
    xml = ('<w:document xmlns:w="x"><w:body><w:p><w:r><w:t>첫 줄</w:t></w:r></w:p>'
           '<w:p><w:r><w:t>Second</w:t></w:r><w:r><w:t> line</w:t></w:r></w:p></w:body></w:document>')
    with zipfile.ZipFile(p, "w") as z:
        z.writestr("word/document.xml", xml)
    text, status = attachment_text(p)
    assert status == "읽음" and text.splitlines() == ["첫 줄", "Second line"]


def test_pdf_and_image_are_left_for_claude(tmp_path):
    (tmp_path / "a.pdf").write_bytes(b"%PDF")
    (tmp_path / "b.png").write_bytes(b"x")
    assert attachment_text(tmp_path / "a.pdf") == ("", "PDF")
    assert attachment_text(tmp_path / "b.png") == ("", "그림")


def test_zip_or_broken_attachment_is_unreadable_not_silent(tmp_path):
    (tmp_path / "a.zip").write_bytes(b"PK")
    (tmp_path / "b.xlsx").write_bytes(b"not an excel")
    (tmp_path / "c.docx").write_bytes(b"not a zip")
    (tmp_path / "d.bin").write_bytes(b"x")
    for n in ("a.zip", "b.xlsx", "c.docx", "d.bin"):
        text, status = attachment_text(tmp_path / n)
        assert text == "" and status.startswith("읽지 못함: ") and len(status) > 8, n


def test_nested_eml_attachment_reads_headers_and_body(tmp_path):
    p = tmp_path / "n.eml"
    p.write_bytes(b"From: a@acme.example\r\nTo: b@beta.example\r\nSubject: inner\r\n"
                  b"Date: Mon, 10 Nov 2026 09:00:00 +0900\r\n\r\nhello inner\r\n")
    text, status = attachment_text(p)
    assert status == "읽음" and "inner" in text and "hello inner" in text


def test_missing_attachment_candidate_from_quoted_name(tmp_path):
    metas = [meta("m1", "2026-11-10T09:00:00+09:00", "f@factory.example"),
             meta("m2", "2026-11-11T09:00:00+09:00", "f@factory.example", ["Other.pdf"])]
    bodies = {"m1": '> see "TP_rev2.pdf" and attached Spec.xlsx and Other.pdf', "m2": "본문"}
    found = missing_attachments(metas, bodies)
    assert {"언급메일": "m1", "파일": "TP_rev2.pdf"} in found
    assert {"언급메일": "m1", "파일": "Spec.xlsx"} in found
    assert all(f["파일"] != "Other.pdf" for f in found)  # 다른 메일에 있으면 후보 아님
    metas[1]["첨부"].append({"이름": "tp_REV2.pdf", "저장이름": "x", "inline": False, "크기": 1})
    assert all(f["파일"] != "TP_rev2.pdf" for f in missing_attachments(metas, bodies))


def settings():
    return MailSettings(my_addresses=["me@acme.example"], company_domains=["acme.example"],
                        companies={"Alpha 공장": ["factory.example"], "BETA": ["beta.example"]})


def test_waiting_and_default_followup_skip_weekend(tmp_path):
    # 2026-11-20 은 금요일. 공장 메일 + 2영업일 → 화요일 11-24
    metas = [meta("m0", "2026-11-18T09:00:00+09:00", "me@acme.example"),
             meta("m1", "2026-11-20T09:00:00+09:00", "John@Factory.example")]
    w = waiting(metas, settings(), date(2026, 11, 20))
    assert w["우리차례"] is True and w["기다린날"] == 0 and w["마지막바깥메일"] == "m1"
    assert w["기본followup"] == "2026-11-24" and w["내주소설정"] is True
    w = waiting(metas, settings(), date(2026, 11, 23))
    assert w["기다린날"] == 3
    # 고객은 3영업일: 금요일 + 3 = 수요일 11-25
    metas[1] = meta("m1", "2026-11-20T09:00:00+09:00", "b@beta.example")
    assert waiting(metas, settings(), date(2026, 11, 20))["기본followup"] == "2026-11-25"
    # 내가 나중에 답했으면 우리 차례 아님
    metas.append(meta("m2", "2026-11-21T09:00:00+09:00", "me@acme.example"))
    assert waiting(metas, settings(), date(2026, 11, 23))["우리차례"] is False


def test_no_sent_mail_means_reply_unknown(tmp_path):
    metas = [meta("m1", "2026-11-20T09:00:00+09:00", "b@beta.example")]
    w = waiting(metas, settings(), date(2026, 11, 20))
    assert w["우리차례"] == "회신 여부 모름(보낸 메일 없음)"
    w = waiting(metas, MailSettings(), date(2026, 11, 20))
    assert w["내주소설정"] is False and "내 주소 설정 없음" in str(w["우리차례"])


def test_po_numbers_seen_prefers_ledger(tmp_path):
    texts = ["PO 4500001234 확인", "acme-77 와 4500009999 도"]
    assert po_numbers_seen(texts, ["4500001234", "ACME-77", "NOPE-1"]) == ["4500001234", "ACME-77"]
    assert po_numbers_seen(texts, []) == []


def test_cli_mail_show_has_counted_block(tmp_path, capsys, monkeypatch):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    from workroom.mail.settings import ensure_mail_folders
    ensure_mail_folders(tmp_path)
    (tmp_path / "메일" / "메일설정.yaml").write_text(
        "내 주소:\n- me@acme.example\n회사 도메인:\n- acme.example\n", encoding="utf-8")
    m = Mail(message_id="<a@x>", sent=datetime(2026, 11, 18, 9, 0, tzinfo=KST), sender_name="Buyer",
             sender_addr="b@beta.example", to=["me@acme.example"], cc=["c@acme.example"],
             subject="PO 문의", body='첨부 "Spec.pdf" 와 4500001234 보세요',
             attachments=[Attachment("Items.csv", b"a,b\n1,2\n", False)], conversation="c", source="a.eml")
    mid, _ = store_mail(tmp_path, m, NOW)
    code = cli.main(["mail-show", mid])
    out = capsys.readouterr().out
    assert code == 0
    assert "PO 문의" in out and "b@beta.example" in out and "Items.csv" in out and "Spec.pdf" in out
    head, block = out.split("## 프로그램이 센 것\n")
    data = json.loads(block.strip().splitlines()[0])
    assert set(data) == {"오늘", "우리차례", "기다린날", "기본followup", "마지막바깥메일",
                         "내주소설정", "PO누적번호", "빠진첨부후보"}
    assert data["마지막바깥메일"] == mid and data["우리차례"] == "회신 여부 모름(보낸 메일 없음)"
    assert data["빠진첨부후보"] == [{"언급메일": mid, "파일": "Spec.pdf"}]
    assert cli.main(["mail-show", "nope"]) == 1
    assert "없는 메일ID: nope" in capsys.readouterr().out
