"""메일 보관함 · 메일기록 · 중복 거르기."""
import csv
from datetime import datetime

from workroom.mail import RECORD, STORE, mail_root
from workroom.mail.parse import KST, Attachment, Mail
from workroom.mail.store import all_meta, load_meta, mail_print, store_mail

NOW = datetime(2026, 11, 19, 10, 0, tzinfo=KST)


def make(**kw):
    base = dict(
        message_id="<abc123@acme.example>",
        sent=datetime(2026, 11, 18, 9, 30, tzinfo=KST),
        sender_name="ACME 담당", sender_addr="Buyer@Acme.example",
        to=["me@beta.example"], cc=["cc@beta.example"],
        subject="PO 1001 문의", body="본문입니다", attachments=[],
        conversation="po 1001 문의|buyer@acme.example", source="a.eml",
    )
    base.update(kw)
    return Mail(**base)


def test_store_writes_meta_body_and_attachments(tmp_path):
    mail = make(attachments=[Attachment("견적서.pdf", b"PDF1", False),
                             Attachment("a:b.png", b"IMG", True)])
    mail_id, new = store_mail(tmp_path, mail, NOW)
    assert new is True
    assert mail_id.startswith("20261118-0930-") and len(mail_id) == len("20261118-0930-") + 8
    folder = mail_root(tmp_path) / STORE / mail_id
    assert (folder / "body.txt").read_text(encoding="utf-8") == "본문입니다"
    assert (folder / "첨부" / "견적서.pdf").read_bytes() == b"PDF1"
    meta = load_meta(tmp_path, mail_id)
    assert meta["메일ID"] == mail_id and meta["제목"] == "PO 1001 문의"
    assert meta["보낸시각"].startswith("2026-11-18T09:30:00+09:00")
    assert [a["이름"] for a in meta["첨부"]] == ["견적서.pdf", "a:b.png"]
    assert meta["첨부"][1]["저장이름"] == "a_b.png" and meta["첨부"][1]["inline"] is True
    assert meta["첨부"][0]["크기"] == 4
    assert all_meta(tmp_path) == [meta]


def test_same_mail_eml_and_msg_counts_once(tmp_path):
    first, new1 = store_mail(tmp_path, make(source="a.eml"), NOW)
    again, new2 = store_mail(tmp_path, make(message_id=" <ABC123@Acme.example> ", source="a.msg"), NOW)
    assert new1 is True
    assert (again, new2) == (first, False)
    with open(mail_root(tmp_path) / RECORD, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    assert len(rows) == 1 and len(all_meta(tmp_path)) == 1


def test_no_message_id_uses_content_print(tmp_path):
    a = make(message_id="", sender_addr="")
    b = make(message_id="", sender_addr="")
    assert mail_print(a) == mail_print(b) and len(mail_print(a)) == 16
    assert mail_print(a) != mail_print(make(message_id="", subject="다른 제목"))
    assert mail_print(make(message_id="", sender_addr="X@A.example")) == mail_print(
        make(message_id="", sender_addr="x@a.example"))
    i1, n1 = store_mail(tmp_path, a, NOW)
    i2, n2 = store_mail(tmp_path, b, NOW)
    assert n1 and not n2 and i1 == i2


def test_same_attachment_names_do_not_overwrite(tmp_path):
    mail = make(attachments=[Attachment("a.pdf", b"1", False), Attachment("a.pdf", b"22", False),
                             Attachment("a.pdf", b"333", False)])
    mail_id, _ = store_mail(tmp_path, mail, NOW)
    folder = mail_root(tmp_path) / STORE / mail_id / "첨부"
    assert (folder / "a.pdf").read_bytes() == b"1"
    assert (folder / "a (2).pdf").read_bytes() == b"22"
    assert (folder / "a (3).pdf").read_bytes() == b"333"
    names = [a["저장이름"] for a in load_meta(tmp_path, mail_id)["첨부"]]
    assert names == ["a.pdf", "a (2).pdf", "a (3).pdf"]


def test_record_csv_bom_once(tmp_path):
    store_mail(tmp_path, make(), NOW)
    store_mail(tmp_path, make(message_id="<other@acme.example>", subject="둘째"), NOW)
    raw = (mail_root(tmp_path) / RECORD).read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf") and raw.count(b"\xef\xbb\xbf") == 1
    assert raw.count(b"\r\n") == 3 and b"\n" not in raw.replace(b"\r\n", b"")
    rows = list(csv.DictReader(raw.decode("utf-8-sig").splitlines()))
    assert [r["제목"] for r in rows] == ["PO 1001 문의", "둘째"]
    assert list(rows[0]) == ["가져온시각", "메일ID", "보낸시각", "보낸사람", "받는사람",
                             "제목", "대화", "첨부수", "원본", "지문"]


def test_retry_after_record_failure_does_not_duplicate(tmp_path, monkeypatch):
    import pytest
    from workroom.mail import store as st
    mail = make(attachments=[Attachment("a.pdf", b"1", False)])
    real = st._append_record
    calls = {"n": 0}

    def flaky(data, row):
        calls["n"] += 1
        if calls["n"] == 1:
            raise PermissionError("잠김")
        real(data, row)

    monkeypatch.setattr(st, "_append_record", flaky)
    with pytest.raises(st.StoreError):
        store_mail(tmp_path, mail, NOW)
    mail_id, new = store_mail(tmp_path, mail, NOW)
    assert new is False
    folder = mail_root(tmp_path) / STORE / mail_id / "첨부"
    assert sorted(p.name for p in folder.iterdir()) == ["a.pdf"]
    with open(mail_root(tmp_path) / RECORD, encoding="utf-8-sig", newline="") as f:
        assert len(list(csv.DictReader(f))) == 1


def test_locked_record_raises_before_writing(tmp_path, monkeypatch):
    import pytest
    from workroom.mail import store as st
    monkeypatch.setattr(st, "is_locked", lambda p: True)
    with pytest.raises(st.StoreError):
        store_mail(tmp_path, make(), NOW)
    assert not (mail_root(tmp_path) / STORE).exists()


def test_id_collision_with_other_print_raises(tmp_path):
    import json
    import pytest
    from workroom.mail import store as st
    mail_id, _ = store_mail(tmp_path, make(), NOW)
    meta_path = mail_root(tmp_path) / STORE / mail_id / "meta.json"
    meta = json.loads(meta_path.read_text(encoding="utf-8"))
    meta["지문"] = "0000000000000000"
    meta_path.write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
    (mail_root(tmp_path) / RECORD).unlink()
    with pytest.raises(st.StoreError):
        store_mail(tmp_path, make(), NOW)


def test_guessed_sent_excluded_from_print_and_flagged(tmp_path):
    a = make(message_id="", sent_is_guess=True)
    b = make(message_id="", sent_is_guess=True, sent=datetime(2026, 11, 19, 8, 0, tzinfo=KST))
    assert mail_print(a) == mail_print(b)
    assert mail_print(a) != mail_print(make(message_id=""))
    mail_id, _ = store_mail(tmp_path, a, NOW)
    assert load_meta(tmp_path, mail_id)["보낸시각추정"] is True
    mid2, _ = store_mail(tmp_path, make(), NOW)
    assert load_meta(tmp_path, mid2)["보낸시각추정"] is False


# ---- 최종 고침 A ----

def test_attachment_names_trimmed_and_reserved_windows_names(tmp_path):
    long = "가" * 150 + ".pdf"
    mail = make(attachments=[Attachment(long, b"1", False), Attachment("CON.txt", b"2", False),
                             Attachment("lpt1", b"3", False), Attachment("com9.tar.gz", b"4", False)])
    mail_id, _ = store_mail(tmp_path, mail, NOW)
    folder = mail_root(tmp_path) / STORE / mail_id / "첨부"
    saved = [a["저장이름"] for a in load_meta(tmp_path, mail_id)["첨부"]]
    assert len(saved[0]) <= 100 and saved[0].endswith(".pdf")
    assert saved[1:] == ["_CON.txt", "_lpt1", "_com9.tar.gz"]
    assert sorted(p.name for p in folder.iterdir()) == sorted(saved)


def test_one_attachment_failing_is_recorded_and_others_saved(tmp_path, monkeypatch):
    from workroom.mail import store as st
    real = st._write_file

    def flaky(path, data):
        if path.name == "bad.pdf":
            raise OSError("디스크 오류")
        real(path, data)

    monkeypatch.setattr(st, "_write_file", flaky)
    mail = make(attachments=[Attachment("ok.pdf", b"1", False), Attachment("bad.pdf", b"2", False),
                             Attachment("ok2.pdf", b"3", False)])
    mail_id, new = store_mail(tmp_path, mail, NOW)
    assert new is True
    meta = load_meta(tmp_path, mail_id)
    assert [a["이름"] for a in meta["첨부"]] == ["ok.pdf", "bad.pdf", "ok2.pdf"]
    assert "저장못함" not in meta["첨부"][0] and "디스크 오류" in meta["첨부"][1]["저장못함"]
    folder = mail_root(tmp_path) / STORE / mail_id / "첨부"
    assert sorted(p.name for p in folder.iterdir()) == ["ok.pdf", "ok2.pdf"]


def test_meta_written_atomically(tmp_path, monkeypatch):
    from workroom.mail import store as st
    calls = []
    real = st.os.replace

    def spy(src, dst):
        calls.append((str(src), str(dst)))
        real(src, dst)

    monkeypatch.setattr(st.os, "replace", spy)
    mail_id, _ = store_mail(tmp_path, make(), NOW)
    folder = mail_root(tmp_path) / STORE / mail_id
    assert any(dst == str(folder / "meta.json") for _, dst in calls)
    assert sorted(p.name for p in folder.iterdir()) == ["body.txt", "meta.json", "첨부"]


def test_all_meta_skips_corrupt_or_unreadable_meta(tmp_path):
    good, _ = store_mail(tmp_path, make(), NOW)
    root = mail_root(tmp_path) / STORE
    for name, raw in (("bad-json", b"{not json"), ("bad-bytes", b"\xff\xfe\x00garbage"),
                      ("deep", b"[" * 100000 + b"]" * 100000), ("not-dict", b"[1, 2]")):
        (root / name).mkdir()
        (root / name / "meta.json").write_bytes(raw)
    assert [m["메일ID"] for m in all_meta(tmp_path)] == [good]


def test_body_written_without_newline_translation(tmp_path):
    mail_id, _ = store_mail(tmp_path, make(body="첫 줄\r\n둘째 줄\n셋째"), NOW)
    raw = (mail_root(tmp_path) / STORE / mail_id / "body.txt").read_bytes()
    assert raw == "첫 줄\r\n둘째 줄\n셋째".encode("utf-8")


# ---- 최종 고침 A2 ----

def test_attachment_with_read_error_recorded_not_written(tmp_path):
    mail = make(attachments=[Attachment("깨진 메일.msg", b"", False, error="RuntimeError: 못 내보냄"),
                             Attachment("ok.pdf", b"1", False)])
    mail_id, _ = store_mail(tmp_path, mail, NOW)
    meta = load_meta(tmp_path, mail_id)
    assert meta["첨부"][0]["저장못함"] == "RuntimeError: 못 내보냄"
    assert "저장못함" not in meta["첨부"][1]
    folder = mail_root(tmp_path) / STORE / mail_id / "첨부"
    assert sorted(p.name for p in folder.iterdir()) == ["ok.pdf"]


def test_record_without_readable_meta_is_rewritten(tmp_path):
    mail = make(attachments=[Attachment("a.pdf", b"1", False)])
    mail_id, _ = store_mail(tmp_path, mail, NOW)
    folder = mail_root(tmp_path) / STORE / mail_id
    (folder / "meta.json").write_bytes(b"{broken")
    again, new = store_mail(tmp_path, mail, NOW)
    assert again == mail_id and new is True
    assert load_meta(tmp_path, mail_id)["제목"] == "PO 1001 문의"
    import shutil
    shutil.rmtree(folder)
    again, new = store_mail(tmp_path, mail, NOW)
    assert again == mail_id and new is True and (folder / "첨부" / "a.pdf").is_file()
    with open(mail_root(tmp_path) / RECORD, encoding="utf-8-sig", newline="") as f:
        assert len(list(csv.DictReader(f))) == 1


def test_load_meta_raises_plain_store_error(tmp_path):
    import pytest
    from workroom.mail import store as st
    mail_id, _ = store_mail(tmp_path, make(), NOW)
    (mail_root(tmp_path) / STORE / mail_id / "meta.json").write_bytes(b"{broken")
    with pytest.raises(st.StoreError) as e:
        load_meta(tmp_path, mail_id)
    assert mail_id in str(e.value)
    assert isinstance(e.value, ValueError)  # 예전처럼 ValueError 로 잡는 곳도 그대로 동작
    with pytest.raises(st.StoreError):
        load_meta(tmp_path, "20260101-0000-deadbeef")


def test_windows_name_more_reserved_and_suffix_within_limit(tmp_path):
    from workroom.mail import store as st
    names = ["CONIN$.txt", "conout$", "COM0.log", "lpt0"]
    long = "나" * 120 + ".xlsx"
    mail = make(attachments=[Attachment(n, b"x", False) for n in names] +
                [Attachment(long, b"1", False), Attachment(long, b"2", False)])
    mail_id, _ = store_mail(tmp_path, mail, NOW)
    saved = [a["저장이름"] for a in load_meta(tmp_path, mail_id)["첨부"]]
    assert saved[:4] == ["_CONIN$.txt", "_conout$", "_COM0.log", "_lpt0"]
    assert all(len(s) <= st.NAME_MAX for s in saved)
    assert saved[4] != saved[5] and saved[5].endswith(" (2).xlsx")
