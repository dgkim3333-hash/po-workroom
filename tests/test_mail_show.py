"""mail-show: 첨부 글 바꾸기 · 빠진 첨부 후보 · 기다림 계산 시험. 가짜 ACME 자료만 쓴다."""
import json
import zipfile
from datetime import date, datetime

import openpyxl
import pytest

from workroom import __main__ as cli
from workroom.mail.parse import KST, Attachment, Mail
from workroom.mail.settings import MailSettings
from workroom.mail.show import attachment_text, missing_attachments, po_numbers_seen, waiting
from workroom.mail.store import store_mail


@pytest.fixture(autouse=True)
def _looks_like_data_folder(tmp_path):
    """tmp_path 를 설치한 자료 폴더처럼(검증2 G3: 메일 명령은 작업실 자료 폴더에서만 메일 폴더를 만든다)."""
    (tmp_path / "PO입력").mkdir(exist_ok=True)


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
    assert status == "읽음 · 수식 1개는 계산된 값 없음"  # 계산 안 된 수식은 조용히 넘기지 않고 알림
    assert "Items" in text and "P-1" in text and "=1+2" not in text
    text2, status2 = attachment_text(p, max_cells=5)
    assert status2.startswith("잘림") and "P-29" not in text2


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
    head, block = out.rsplit("## 프로그램이 센 것\n", 1)    # 맨 끝 블록(맨 앞에도 같은 블록이 있음)
    data = json.loads(block.strip().splitlines()[0])
    assert data["기다린날추정"] is False
    assert set(data) == {"오늘", "우리차례", "기다린날", "기다린날추정", "기본followup", "마지막바깥메일",
                         "내주소설정", "PO누적번호", "빠진첨부후보"}
    assert data["마지막바깥메일"] == mid and data["우리차례"] == "회신 여부 모름(보낸 메일 없음)"
    assert data["빠진첨부후보"] == [{"언급메일": mid, "파일": "Spec.pdf"}]
    assert cli.main(["mail-show", "nope"]) == 1
    assert "없는 메일ID: nope" in capsys.readouterr().out


def test_xlsx_row_cap_cuts_even_when_cells_empty(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws["A6000"] = "late"
    p = tmp_path / "big.xlsx"
    wb.save(p)
    text, status = attachment_text(p)
    assert status.startswith("잘림") and "late" not in text


def test_xls_integers_and_dates(tmp_path, monkeypatch):
    import xlrd
    from workroom.mail import show

    class C:
        def __init__(self, ctype, value):
            self.ctype, self.value = ctype, value

    class Sheet:
        name, nrows = "S", 1
        def row(self, r):
            return [C(xlrd.XL_CELL_NUMBER, 3.0), C(xlrd.XL_CELL_NUMBER, 2.5), C(xlrd.XL_CELL_DATE, 46000.0)]
    class Book:
        datemode = 0
        def sheets(self):
            return [Sheet()]
    monkeypatch.setattr(xlrd, "open_workbook", lambda p: Book())
    text, status = show._xls_text(tmp_path / "a.xls", 100)
    assert status == "읽음" and text.splitlines()[1] == "3 | 2.5 | 2025-12-09"


def test_text_attachments_capped_at_20000_chars(tmp_path):
    (tmp_path / "a.csv").write_text("a" * 25000, encoding="utf-8")
    text, status = attachment_text(tmp_path / "a.csv")
    assert status == "잘림" and len(text) == 20000


def test_missing_attachment_name_needs_boundary():
    metas = [meta("m1", "2026-11-10T09:00:00+09:00", "f@factory.example")]
    bodies = {"m1": "see www.pdf-tools.com and john.zip@x.com then Spec.xlsx."}
    assert missing_attachments(metas, bodies) == [{"언급메일": "m1", "파일": "Spec.xlsx"}]


def test_guessed_or_broken_time_is_flagged_not_fact():
    a = meta("m1", "2026-11-20T09:00:00+09:00", "b@beta.example")
    a["보낸시각추정"] = True
    w = waiting([a], settings(), date(2026, 11, 21))
    assert w["기다린날추정"] is True and w["기다린날"] == 1
    broken = meta("m2", "", "b@beta.example")
    w = waiting([a, broken], settings(), date(2026, 11, 21))
    assert w["마지막바깥메일"] == "m2" and w["기다린날"] is None and w["기다린날추정"] is True
    del broken["보낸시각"]
    assert waiting([broken], settings(), date(2026, 11, 21))["기다린날추정"] is True


def test_no_outside_mail_is_a_string():
    metas = [meta("m1", "2026-11-20T09:00:00+09:00", "me@acme.example")]
    assert waiting(metas, settings(), date(2026, 11, 21))["우리차례"] == "바깥 메일 없음"


def test_nested_mail_body_capped(tmp_path):
    p = tmp_path / "n.eml"
    p.write_bytes(b"From: a@acme.example\r\nTo: b@beta.example\r\nSubject: inner\r\n"
                  b"Date: Mon, 10 Nov 2026 09:00:00 +0900\r\n\r\n" + b"x" * 25000 + b"\r\n")
    text, status = attachment_text(p)
    assert status == "잘림" and len(text) == 20000


def test_my_mail_with_unknown_time_does_not_decide_turn():
    a = meta("m1", "2026-11-20T09:00:00+09:00", "b@beta.example")
    mine = meta("m2", "", "me@acme.example")
    w = waiting([a, mine], settings(), date(2026, 11, 21))
    assert w["우리차례"] == "판단 불가: 보낸 시각 모름" and w["기다린날"] == 1
    assert w["기다린날추정"] is True
    # 마지막 바깥 메일의 시각을 모르고 내 메일이 있으면 역시 판단 불가
    a2 = meta("m4", "2026-11-20T09:00:00+09:00", "b@beta.example")
    b2 = meta("m5", "", "b@beta.example")
    mine3 = meta("m6", "2026-11-19T09:00:00+09:00", "me@acme.example")
    w2 = waiting([a2, b2, mine3], settings(), date(2026, 11, 21))
    assert w2["우리차례"] == "판단 불가: 보낸 시각 모름" and w2["기다린날추정"] is True
    assert w2["기다린날"] is None
    mine2 = meta("m3", "2026-11-21T09:00:00+09:00", "me@acme.example")
    assert waiting([a, mine, mine2], settings(), date(2026, 11, 22))["우리차례"] is False


# ---- 최종 고침 B: 센 것 먼저 · 인용 접기 · 본문 울타리(I-8 · M-10) · PO누적 실패(M-11) · 확장자(E3) · 공장(M-5) ----
from workroom.mail.show import fold_quoted


def _store_one(tmp_path, body, subject="PO 문의"):
    from workroom.mail.settings import ensure_mail_folders
    ensure_mail_folders(tmp_path)
    m = Mail(message_id="<q@x>", sent=datetime(2026, 11, 18, 9, 0, tzinfo=KST), sender_name="Buyer",
             sender_addr="b@beta.example", to=["me@acme.example"], cc=[], subject=subject, body=body,
             attachments=[], conversation="c", source="a.eml")
    mid, _ = store_mail(tmp_path, m, NOW)
    return mid


OWN = "Hello Kim,\nThe order is confirmed.\nShip date moves to 12/3.\nRegards, Lee\n"   # 자기 글 4줄


def test_fold_quoted_after_original_message_and_reply_headers():
    body = OWN + "\n-----Original Message-----\nFrom: x\nSent: y\n\nold 1\nold 2\n"
    text, n = fold_quoted(body, "MID1")
    assert text.startswith(OWN) and "old 1" not in text
    assert "-----Original Message-----\nFrom: x\nSent: y\n" in text         # 머리글 줄은 남김
    assert n == 3 and "(이전 인용 3줄 접음 — 전체는 메일함\\MID1\\body.txt)" in text
    for marker in ("From: Kim\nSent: Monday\nTo: me\nSubject: x\nold", "보낸 사람: 김\n보낸 날짜: 월\nold",
                   "보낸 사람: 김\n받는 사람: 이\nold", "2026년 11월 18일 (수) 오전 9:00, Kim 님이 작성:\n> old"):
        text, n = fold_quoted(OWN + marker, "M")
        assert text.startswith(OWN) and "old" not in text and n > 0, marker


def test_fold_keeps_first_block_when_reply_points_below_or_is_short():
    see_below = "Please see my answers below.\n\n-----Original Message-----\nFrom: x\nSent: y\n\n1. price? -> 100\n"
    assert fold_quoted(see_below, "M") == (see_below, 0)
    ko = "안녕하세요\n문의하신 내용\n아래에 답을 달았습니다\n감사합니다\n\n-----Original Message-----\nFrom: x\nSent: y\n\n1. 납기? → 12/3\n"
    assert fold_quoted(ko, "M") == (ko, 0)
    fwd = "FYI\n\n---------- Forwarded message ---------\nFrom: a\nDate: b\n\nShip date is 11/30\n"
    assert fold_quoted(fwd, "M") == (fwd, 0)
    older = see_below + "\n-----Original Message-----\nFrom: g\nSent: z\n\nolder text\n"
    text, n = fold_quoted(older, "M")
    assert "1. price? -> 100" in text and "From: g" in text and "older text" not in text and n == 2


def test_fold_needs_real_header_not_bare_korean_sender_line():
    body = "안녕하세요.\n보낸 사람: 구매팀 홍길동\n납기는 12/3 입니다."
    assert fold_quoted(body, "M") == (body, 0)
    body2 = OWN + "2026년 계획서 작성:\n내용은 그대로"          # 「님이 작성」 이 아니면 인용 아님
    assert fold_quoted(body2, "M") == (body2, 0)


def test_fold_keeps_first_20_quote_lines_and_plain_from_line():
    body = "hi\n" + "\n".join(f"> q{i}" for i in range(1, 31)) + "\nbye"
    text, n = fold_quoted(body, "M")
    assert "> q20" in text and "> q21" not in text and n == 10 and "bye" in text
    plain = "From: our team\nThe price is fixed."     # From: 뒤에 Sent: 가 없으면 머리글이 아님
    assert fold_quoted(plain, "M") == (plain, 0)


def test_fold_does_not_hide_forward_only_body():
    body = "-----Original Message-----\nFrom: f\nSent: x\n\nShip date is 11/30.\n"
    text, n = fold_quoted(body, "M")
    assert "Ship date is 11/30." in text and n == 0


def test_cli_show_block_first_folded_and_fenced(tmp_path, capsys, monkeypatch):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    mid = _store_one(tmp_path, "New question\nabout the TP\nfor next week\nthanks\n"
                               "-----Original Message-----\nFrom: a\nSent: b\n\nold secret line\n")
    assert cli.main(["mail-show", mid]) == 0
    out = capsys.readouterr().out
    lines = out.splitlines()
    assert lines[0] == "## 프로그램이 센 것"
    first = json.loads(lines[1])
    assert out.count("## 프로그램이 센 것") == 2
    last = json.loads(out.rsplit("## 프로그램이 센 것\n", 1)[1].strip().splitlines()[0])
    assert first == last
    assert "----- 본문 시작 -----\nNew question\n" in out and "----- 본문 끝 -----" in out
    assert out.index("----- 본문 시작 -----") < out.index("New question") < out.index("----- 본문 끝 -----")
    assert "old secret line" not in out and "이전 인용 2줄 접음" in out and "From: a" in out
    assert cli.main(["mail-show", mid, "--full"]) == 0
    assert "old secret line" in capsys.readouterr().out


def test_cli_show_survives_ledger_failure(tmp_path, capsys, monkeypatch):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    mid = _store_one(tmp_path, "PO 4500001234")
    from workroom.po_ledger import LedgerError

    def boom(data):
        raise LedgerError("PO누적.xlsx 가 엑셀에 열려 있습니다")
    monkeypatch.setattr("workroom.po_ledger.read_ledger", boom)
    assert cli.main(["mail-show", mid]) == 0
    out = capsys.readouterr().out
    block = json.loads(out.splitlines()[1])
    assert block["PO누적번호"] == [] and "열려 있습니다" in block["PO누적읽기"]


def test_cli_show_reports_settings_warning(tmp_path, capsys, monkeypatch):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    mid = _store_one(tmp_path, "x")
    (tmp_path / "메일" / "메일설정.yaml").write_text("내 주소: 홍길동\n", encoding="utf-8")
    assert cli.main(["mail-show", mid]) == 0
    block = json.loads(capsys.readouterr().out.splitlines()[1])
    assert block["내주소설정"] is False and "홍길동" in block["설정경고"][0]


def test_missing_attachment_wider_extensions():
    metas = [meta("m1", "2026-11-10T09:00:00+09:00", "f@factory.example")]
    bodies = {"m1": "see Drawing_A.dwg, part.STEP, model.stp, Price.xlsm, scan.TIFF, photo.jpeg, deck.pptx "
                    "and notes.txt, old.msg, a.7z"}
    names = {f["파일"] for f in missing_attachments(metas, bodies)}
    assert names == {"Drawing_A.dwg", "part.STEP", "model.stp", "Price.xlsm", "scan.TIFF", "photo.jpeg",
                     "deck.pptx", "notes.txt", "old.msg", "a.7z"}


def test_factory_list_in_settings_sets_factory_days():
    s = MailSettings(my_addresses=["me@acme.example"], companies={"Alpha": ["alpha.example"]}, factories=["Alpha"])
    metas = [meta("m1", "2026-11-20T09:00:00+09:00", "x@alpha.example")]
    assert waiting(metas, s, date(2026, 11, 20))["기본followup"] == "2026-11-24"    # 공장 2영업일
    s.factories = []
    assert waiting(metas, s, date(2026, 11, 20))["기본followup"] == "2026-11-25"    # 고객 3영업일


def test_fold_forwarded_mail_keeps_forward_but_folds_older_quote():
    body = ("-----Original Message-----\nFrom: f\nSent: x\n\nShip date is 11/30.\n\n"
            "-----Original Message-----\nFrom: g\nSent: y\n\nolder text\n")
    text, n = fold_quoted(body, "M")
    assert "Ship date is 11/30." in text and "older text" not in text and n == 2 and "From: g" in text


def test_cli_show_attachment_not_saved_is_unreadable_not_crash(tmp_path, capsys, monkeypatch):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    mid = _store_one(tmp_path, "x")
    meta_path = tmp_path / "메일" / "메일함" / mid / "meta.json"
    m = json.loads(meta_path.read_text(encoding="utf-8"))
    m["첨부"] = [{"이름": "TP.pdf", "저장이름": "TP.pdf", "inline": False, "크기": 0, "저장못함": "PermissionError 잠김"}]
    meta_path.write_text(json.dumps(m, ensure_ascii=False), encoding="utf-8")
    assert cli.main(["mail-show", mid]) == 0
    out = capsys.readouterr().out
    assert "- TP.pdf · 읽지 못함: PermissionError 잠김" in out and "FileNotFoundError" not in out


# ---- 검증2 고침 F: 다른 상대에게 보낸 내 메일은 답이 아님 · 내 주소 안내 문구(4-persona M15) ----

def _to(m, *addrs):
    m["받는사람"] = list(addrs)
    return m


def test_my_mail_to_another_party_is_not_a_reply():
    cust = meta("m1", "2026-11-16T09:00:00+09:00", "b@beta.example")
    to_factory = _to(meta("m2", "2026-11-17T09:00:00+09:00", "me@acme.example"), "john@factory.example")
    w = waiting([cust, to_factory], settings(), date(2026, 11, 18))
    assert w["우리차례"] is True
    # 고객에게(참조로라도) 보냈으면 답
    to_both = _to(meta("m3", "2026-11-17T10:00:00+09:00", "me@acme.example"), "john@factory.example")
    to_both["참조"] = ["Lee@Beta.example"]
    assert waiting([cust, to_factory, to_both], settings(), date(2026, 11, 18))["우리차례"] is False
    # 받는 사람을 모르는 내 메일은 예전처럼 답으로 본다
    unknown = meta("m4", "2026-11-17T11:00:00+09:00", "me@acme.example")
    assert waiting([cust, unknown], settings(), date(2026, 11, 18))["우리차례"] is False


def test_no_my_address_message_points_to_saying_it():
    w = waiting([meta("m1", "2026-11-20T09:00:00+09:00", "b@beta.example")], MailSettings(), date(2026, 11, 20))
    assert w["우리차례"] == "내 주소 설정 없음(「내 메일 주소는 ○○ 야」라고 알려 주세요)"


# ---- 검증2 고침 G2: 머리글을 일부만 읽은 메일은 mail-show 머리에 알린다 ----

def test_cli_mail_show_prints_header_problems(tmp_path, capsys, monkeypatch):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    from workroom.mail.settings import ensure_mail_folders
    ensure_mail_folders(tmp_path)
    base = dict(sent=datetime(2026, 11, 18, 9, 0, tzinfo=KST), sender_name="Buyer", sender_addr="b@beta.example",
                to=[], cc=[], subject="PO 문의", body="본문", conversation="c", source="a.eml")
    bad, _ = store_mail(tmp_path, Mail(message_id="<bad@x>", header_problems=["To: 해석하지 못해 날 글자로 읽음 (IndexError)"],
                                       **base), NOW)
    good, _ = store_mail(tmp_path, Mail(message_id="<good@x>", **base), NOW)
    assert cli.main(["mail-show", bad, good]) == 0
    out = capsys.readouterr().out
    bad_part = out.split(f"### {bad}", 1)[1].split("----- 본문 시작 -----", 1)[0]
    good_part = out.split(f"### {good}", 1)[1].split("----- 본문 시작 -----", 1)[0]
    assert "머리글 문제: To: 해석하지 못해 날 글자로 읽음 (IndexError)" in bad_part
    assert "우리 차례" in bad_part.split("머리글 문제:", 1)[1]
    assert "머리글 문제" not in good_part
