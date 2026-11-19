"""보관함 조건 찾기 · 회사 짝 시험. 가짜 ACME · BETA 자료만 쓴다."""
import json
from datetime import date, datetime

import pytest

from workroom import __main__ as cli
from workroom.mail.find import Criteria, find_in_store, related
from workroom.mail.parse import KST, Attachment, Mail
from workroom.mail.settings import add_company, load_mail_settings
from workroom.mail.store import store_mail


@pytest.fixture(autouse=True)
def _looks_like_data_folder(tmp_path):
    """tmp_path 를 설치한 자료 폴더처럼(검증2 G3: 메일 명령은 작업실 자료 폴더에서만 메일 폴더를 만든다)."""
    (tmp_path / "PO입력").mkdir(exist_ok=True)


NOW = datetime(2026, 11, 19, 10, 0, tzinfo=KST)


def put(tmp_path, n, **kw):
    base = dict(
        message_id=f"<m{n}@acme.example>", sent=datetime(2026, 11, 10, 9, 0, tzinfo=KST),
        sender_name="ACME 담당", sender_addr="buyer@acme.example", to=["me@beta.example"],
        cc=[], subject=f"문의 {n}", body="본문", attachments=[], conversation=f"c{n}", source="a.eml")
    base.update(kw)
    return store_mail(tmp_path, Mail(**base), NOW)[0]


def test_find_by_po_in_subject_body_or_attachment_name(tmp_path):
    a = put(tmp_path, 1, subject="PO ACME-1001 확인")
    b = put(tmp_path, 2, body="번호 acme-1001 입니다")
    c = put(tmp_path, 3, attachments=[Attachment("ACME-1001.pdf", b"x", False)])
    put(tmp_path, 4, subject="다른 건")
    ids, total = find_in_store(tmp_path, Criteria(po=["ACME-1001"]))
    assert set(ids) == {a, b, c} and total == 3
    ids, _ = find_in_store(tmp_path, Criteria(po=["NOPE", "ACME-1001"], words=["확인"]))
    assert ids == [a]


def test_find_by_company_via_settings_domain_and_display_name(tmp_path):
    add_company(tmp_path, "ACME", "acme.example")
    a = put(tmp_path, 1, sender_addr="x@Acme.Example", sender_name="홍")
    b = put(tmp_path, 2, sender_addr="y@other.example", sender_name="ACME 영업")
    put(tmp_path, 3, sender_addr="z@beta.example", sender_name="BETA")
    ids, total = find_in_store(tmp_path, Criteria(company=["acme"]))
    assert set(ids) == {a, b} and total == 2
    assert load_mail_settings(tmp_path).companies == {"ACME": ["acme.example"]}


def test_find_by_sender_name_or_address(tmp_path):
    a = put(tmp_path, 1, sender_name="Kim Buyer", sender_addr="k@acme.example")
    b = put(tmp_path, 2, sender_name="Lee", sender_addr="lee@beta.example")
    assert find_in_store(tmp_path, Criteria(sender=["kim"]))[0] == [a]
    assert find_in_store(tmp_path, Criteria(sender=["LEE@beta"]))[0] == [b]


def test_find_date_range_is_kst_inclusive_end_day(tmp_path):
    d9 = put(tmp_path, 1, sent=datetime(2026, 11, 9, 23, 59, tzinfo=KST))
    d10 = put(tmp_path, 2, sent=datetime(2026, 11, 10, 23, 59, tzinfo=KST))
    d11 = put(tmp_path, 3, sent=datetime(2026, 11, 11, 0, 0, tzinfo=KST))
    ids, _ = find_in_store(tmp_path, Criteria(since=date(2026, 11, 10), until=date(2026, 11, 10)))
    assert ids == [d10]
    ids, _ = find_in_store(tmp_path, Criteria(until=date(2026, 11, 10)))
    assert set(ids) == {d9, d10} and d11 not in ids


def test_find_limit_returns_newest_and_total(tmp_path):
    for n in range(35):
        put(tmp_path, n, sent=datetime(2026, 10, 1, 9, 0, tzinfo=KST).replace(day=1 + n % 28, hour=n % 24))
    ids, total = find_in_store(tmp_path, Criteria())
    assert total == 35 and len(ids) == 30
    ids2, _ = find_in_store(tmp_path, Criteria(limit=1))
    assert ids2 == ids[:1]


def test_related_finds_same_conversation_and_po(tmp_path):
    a = put(tmp_path, 1, conversation="same", sent=datetime(2026, 11, 10, tzinfo=KST))
    b = put(tmp_path, 2, conversation="same", sent=datetime(2026, 11, 8, tzinfo=KST))
    c = put(tmp_path, 3, conversation="x", subject="PO ACME-9 건", sent=datetime(2026, 11, 9, tzinfo=KST))
    put(tmp_path, 4, conversation="y")
    assert related(tmp_path, [a], ["ACME-9"]) == [c, b]
    assert related(tmp_path, [a], []) == [b]


def test_cli_mail_company(tmp_path, capsys, monkeypatch):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    assert cli.main(["mail-company", "ACME", "acme.example"]) == 0
    assert "기억했습니다" in capsys.readouterr().out
    assert cli.main(["mail-company", "ACME", "@ACME.example"]) == 0
    assert "이미 있습니다" in capsys.readouterr().out


def test_cli_mail_find_output(tmp_path, capsys, monkeypatch):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    a = put(tmp_path, 1, subject="PO ACME-1001")
    assert cli.main(["mail-find", "--po", "ACME-1001", "--since", "2026-11-01"]) == 0
    lines = capsys.readouterr().out.strip().splitlines()
    assert lines[0] == "결과: 찾음 1통(맞은 것 1통 중 최근 1통)"
    data = json.loads(lines[1])
    assert data["메일"] == [a] and data["조건"]["since"] == "2026-11-01"
    assert cli.main(["mail-find", "--po", "NONE"]) == 0
    assert capsys.readouterr().out.splitlines()[0] == "결과: 찾은 메일이 없습니다"


def test_short_company_query_only_uses_settings_pairing(tmp_path):
    put(tmp_path, 1, sender_addr="x@lab.example", sender_name="Lab")
    put(tmp_path, 2, sender_addr="x@cable.co", sender_name="Cable")
    assert find_in_store(tmp_path, Criteria(company=["AB"])) == ([], 0)
    add_company(tmp_path, "AB", "lab.example")
    ids, total = find_in_store(tmp_path, Criteria(company=["AB"]))
    assert total == 1


def test_company_domain_token_and_display_name(tmp_path):
    a = put(tmp_path, 1, sender_addr="x@mail.acme.example", sender_name="홍")
    b = put(tmp_path, 2, sender_addr="x@other.example", sender_name="ACME Purchasing")
    put(tmp_path, 3, sender_addr="x@notacme.example", sender_name="Z")
    ids, _ = find_in_store(tmp_path, Criteria(company=["acme"]))
    assert set(ids) == {a, b}


def test_body_is_read_only_after_cheap_filters(tmp_path):
    from workroom.mail.find import match
    from workroom.mail.store import load_meta
    mid = put(tmp_path, 1, sender_addr="x@beta.example", sender_name="B")
    called = []
    c = Criteria(po=["1"], company=["acme"])
    ok = match(load_meta(tmp_path, mid), lambda: called.append(1) or "1",
               c, load_mail_settings(tmp_path), {})
    assert ok is False and called == []


def test_cli_mail_find_lists_guessed_ids(tmp_path, capsys, monkeypatch):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    a = put(tmp_path, 1, sent_is_guess=True)
    b = put(tmp_path, 2)
    assert cli.main(["mail-find"]) == 0
    data = json.loads(capsys.readouterr().out.strip().splitlines()[1])
    assert data["추정"] == [a] and b in data["메일"]


# ---- 최종 고침 A ----

def test_sent_mail_matches_company_and_sender_by_recipients(tmp_path):
    from workroom.mail.find import match
    s = load_mail_settings(tmp_path)
    sent = {"제목": "Re: 납기", "보낸시각": "2026-11-10T09:00:00+09:00",
            "보낸사람": {"이름": "나", "주소": "me@beta.example"},
            "받는사람": ["buyer@acme.example"], "참조": ["boss@other.example"],
            "원본": "Outlook 보낸편지함", "첨부": []}
    assert match(sent, "", Criteria(company=["acme"]), s, {})
    assert match(sent, "", Criteria(sender=["buyer@acme"]), s, {})
    assert match(sent, "", Criteria(sender=["boss"]), s, {})
    assert not match(sent, "", Criteria(sender=["me@beta"]), s, {})
    detailed = dict(sent, 원본="", 방향="보냄", 받는사람=["Kim Buyer"], 참조=[],
                    받는사람상세=[{"이름": "Kim Buyer", "주소": "kb@acme.example"}])
    assert match(detailed, "", Criteria(sender=["kim"]), s, {})
    assert match(detailed, "", Criteria(company=["acme"]), s, {})
    received = dict(sent, 원본="a.eml")
    assert not match(received, "", Criteria(company=["acme"]), s, {})
    a = put(tmp_path, 1, sender_addr="me@beta.example", to=["buyer@acme.example"],
            source="Outlook 보낸편지함")
    assert find_in_store(tmp_path, Criteria(company=["acme"]))[0] == [a]


def test_match_reads_body_only_if_subject_or_attachment_did_not_answer(tmp_path):
    from workroom.mail.find import match
    s = load_mail_settings(tmp_path)
    meta = {"제목": "PO 123 확인", "보낸시각": "2026-11-10T09:00:00+09:00",
            "보낸사람": {"이름": "A", "주소": "a@acme.example"},
            "첨부": [{"이름": "spec.pdf"}]}

    def boom():
        raise AssertionError("본문을 읽으면 안 됨")

    assert match(meta, boom, Criteria(po=["123"]), s, {})
    assert match(meta, boom, Criteria(po=["123"], words=["SPEC"]), s, {})
    called = []
    assert match(meta, lambda: called.append(1) or "급함", Criteria(po=["123"], words=["급함"]), s, {})
    assert called == [1]


def test_related_follows_thread_root_and_same_subject_with_common_person(tmp_path):
    _set_me(tmp_path, "me@beta.example")  # 제목 규칙은 내 주소를 알 때만 쓴다
    root = put(tmp_path, 1, message_id="<Root@acme.example>", subject="PO 77 납기",
               conversation="po 77 납기|buyer@acme.example,me@beta.example",
               sent=datetime(2026, 11, 1, tzinfo=KST))
    reply = put(tmp_path, 2, subject="회신 바뀐 제목", conversation="id:root@acme.example",
                sender_addr="me@beta.example", to=["buyer@acme.example"],
                sent=datetime(2026, 11, 2, tzinfo=KST))
    later = put(tmp_path, 3, subject="RE: PO 77 납기", conversation="id:lost@x",
                sender_addr="buyer@acme.example", to=["boss@beta.example"],
                sent=datetime(2026, 11, 3, tzinfo=KST))
    stranger = put(tmp_path, 4, subject="RE: PO 77 납기", conversation="z",
                   sender_addr="x@other.example", to=["y@other.example"],
                   sent=datetime(2026, 11, 4, tzinfo=KST))
    got = related(tmp_path, [root], [])
    assert got == [later, reply] and stranger not in got
    assert related(tmp_path, [reply], []) == [root]


# ---- 최종 고침 A2 ----

def _set_me(tmp_path, *addrs):
    from workroom.mail import mail_root
    from workroom.mail.settings import MailSettings, render_settings
    path = mail_root(tmp_path) / "메일설정.yaml"
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(render_settings(MailSettings(my_addresses=list(addrs))), encoding="utf-8")


def test_same_subject_from_different_customers_not_related(tmp_path):
    a = put(tmp_path, 1, subject="RE: Quotation", sender_addr="a@acme.example",
            to=["me@beta.example"], sent=datetime(2026, 11, 1, tzinfo=KST))
    b = put(tmp_path, 2, subject="Quotation", sender_addr="b@zeta.example",
            to=["me@beta.example"], sent=datetime(2026, 11, 2, tzinfo=KST))
    assert related(tmp_path, [a], []) == []  # 내 주소 설정 없음: 제목 규칙을 쓰지 않음
    _set_me(tmp_path, "me@beta.example")
    assert related(tmp_path, [a], []) == [] and related(tmp_path, [b], []) == []
    c = put(tmp_path, 3, subject="Quotation", sender_addr="other@zeta.example",
            to=["a@acme.example"], cc=["me@beta.example"], sent=datetime(2026, 11, 3, tzinfo=KST))
    assert related(tmp_path, [a], []) == []  # 받은 메일끼리는 보낸 사람만 상대로 본다
    d = put(tmp_path, 4, subject="Quotation", sender_addr="me@beta.example",
            to=["a@acme.example"], source="Outlook 보낸편지함", sent=datetime(2026, 11, 4, tzinfo=KST))
    assert related(tmp_path, [a], []) == [d]  # 내가 a 에게 보낸 같은 제목 메일


# ---- 최종 고침 B: 모르는 회사(E5) · Outlook 폴더 경고(I-7) ----
def test_cli_find_unknown_company_without_hits(tmp_path, capsys, monkeypatch):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    put(tmp_path, 1)
    add_company(tmp_path, "BETA", "beta.example")
    assert cli.main(["mail-find", "--company", "Zeta", "--company", "BETA"]) == 0
    data = json.loads(capsys.readouterr().out.splitlines()[1])
    assert data["메일"] == [] and data["모르는 회사"] == ["Zeta"]
    assert cli.main(["mail-find", "--company", "ACME"]) == 0     # 찾았으면 묻지 않는다
    assert "모르는 회사" not in json.loads(capsys.readouterr().out.splitlines()[1])


def test_cli_outlook_folder_warnings_are_listed(tmp_path, capsys, monkeypatch):
    from workroom.mail import outlook
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    monkeypatch.setattr(outlook, "connect", lambda: object())

    def fake(data, ns, crit, now, errors, skipped):
        skipped += ["TypeError: 메일 아님", outlook.FOLDER_TAG + "Outlook 받은편지함/보관: 폴더를 읽지 못함 (OSError: x)",
                    outlook.FOLDER_TAG + "Outlook 받은편지함: 하위 폴더가 많아 60개까지만 봤습니다"]
        return [], 0
    monkeypatch.setattr(outlook, "find_in_outlook", fake)
    assert cli.main(["mail-find", "--po", "X", "--outlook"]) == 0
    data = json.loads(capsys.readouterr().out.splitlines()[1])
    assert data["건너뜀"] == 1
    assert data["폴더경고"] == ["Outlook 받은편지함/보관: 폴더를 읽지 못함 (OSError: x)",
                             "Outlook 받은편지함: 하위 폴더가 많아 60개까지만 봤습니다"]


def test_cli_folder_warning_classified_by_tag_not_word(tmp_path, capsys, monkeypatch):
    from workroom.mail import outlook
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    monkeypatch.setattr(outlook, "connect", lambda: object())

    def fake(data, ns, crit, now, errors, skipped):
        skipped += ["ValueError: 제목에 폴더 라는 낱말", outlook.FOLDER_TAG + "Outlook 받은편지함/보관: 폴더를 읽지 못함"]
        return [], 0
    monkeypatch.setattr(outlook, "find_in_outlook", fake)
    assert cli.main(["mail-find", "--po", "X", "--outlook"]) == 0
    data = json.loads(capsys.readouterr().out.splitlines()[1])
    assert data["건너뜀"] == 1 and data["폴더경고"] == ["Outlook 받은편지함/보관: 폴더를 읽지 못함"]


# ---- 검증2 고침 F: 고객표 약칭 · 영문 상호로 회사 찾기(설계 M5 ④) ----

def _customers(tmp_path, rows):
    import openpyxl
    from workroom.customers import ALL_COLUMNS, CUSTOMER_FILE
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(ALL_COLUMNS)
    for r in rows:
        ws.append(r)
    wb.save(tmp_path / CUSTOMER_FILE)


def test_company_short_name_finds_mail_by_english_name_words(tmp_path):
    _customers(tmp_path, [["AC", "Acme Cooling", "Acme Cooling Co., Ltd.", "1, Test-ro,", "Seoul", None]])
    a = put(tmp_path, 1, sender_addr="sales@acmecooling.example", sender_name="Acme Cooling Sales")
    b = put(tmp_path, 2, sender_addr="sales@acmecooling.example", sender_name="Sales Team")   # 도메인만
    c = put(tmp_path, 3, sender_addr="kim@mail.example", sender_name="Acme Cooling Kim")      # 표시 이름만
    put(tmp_path, 4, sender_addr="x@coolingworld.example", sender_name="Cooling World")     # 다른 회사
    put(tmp_path, 5, sender_addr="x@acmeco.example", sender_name="Acme")                    # 낱말 하나만
    put(tmp_path, 6, sender_addr="x@co.example", sender_name="Ltd Co")                      # 꼬리 낱말만
    ids, total = find_in_store(tmp_path, Criteria(company=["AC"]))
    assert set(ids) == {a, b, c} and total == 3
    ids, _ = find_in_store(tmp_path, Criteria(company=["acme cooling"]))
    assert set(ids) == {a, b, c}


def test_company_english_first_word_equal_to_domain_token(tmp_path):
    _customers(tmp_path, [["GNC", "Ganada", "GANADA COOLING CO., LTD", "1, Test-ro,", "Seoul", None]])
    a = put(tmp_path, 1, sender_addr="kim@ganada.example", sender_name="김")
    put(tmp_path, 2, sender_addr="kim@ganadakorea.example", sender_name="박")   # 첫 낱말로 시작만 하는 다른 도메인
    ids, total = find_in_store(tmp_path, Criteria(company=["GNC"]))
    assert ids == [a] and total == 1
    ids, _ = find_in_store(tmp_path, Criteria(company=["ganada cooling"]))
    assert ids == [a]


def test_short_query_without_customer_row_still_needs_settings(tmp_path):
    _customers(tmp_path, [["AC", "Acme Cooling", "Acme Cooling Co., Ltd.", "1, Test-ro,", "Seoul", None]])
    put(tmp_path, 1, sender_addr="x@ab.example", sender_name="AB Lab")
    assert find_in_store(tmp_path, Criteria(company=["AB"])) == ([], 0)
