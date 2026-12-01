"""메일을 읽고 설명만 한다(2026-12-02 대표 결정): mail-read · mail-away · mail-clear. 보관함 · 이슈 · 오늘 할 일에는 쓰지 않는다.

가짜 ACME 자료만 쓴다.
"""
import json
from email.message import EmailMessage

import pytest

from tests.test_cli import run
from workroom.mail import INBOX, ISSUES, OUTLOOK_STATE, RECORD, SETTINGS, STORE, TAKEN, TODAY, mail_root


@pytest.fixture
def box(tmp_path, monkeypatch):
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    (data / "PO입력").mkdir(parents=True)
    (repo / "작업실위치.txt").write_text(str(data), encoding="utf-8")
    monkeypatch.setenv("PO_WORKROOM_MAIL_TEMP", str(tmp_path / "temp"))
    (mail_root(data) / INBOX).mkdir(parents=True)
    return repo, data, tmp_path / "temp" / "po-workroom-mail"


def eml(n=1, subject="PO ACME-1001 delivery", sender="Buyer <buyer@acme.example>", to="me@beta.example", reply_to=None,
        body="Please confirm the delivery date. Qty 1,250 pcs.", attach=None, date="Mon, 16 Nov 2026 01:30:00 +0000"):
    msg = EmailMessage()
    msg["Message-ID"] = f"<m{n}@acme.example>"
    msg["Date"] = date
    msg["From"] = sender
    msg["To"] = to
    msg["Subject"] = subject
    if reply_to:
        msg["In-Reply-To"] = f"<m{reply_to}@acme.example>"
        msg["References"] = f"<m{reply_to}@acme.example>"
    msg.set_content(body)
    if attach:
        msg.add_attachment(attach[1].encode("utf-8"), maintype="text", subtype="plain", filename=attach[0])
    return msg.as_bytes()


def put(data, name, raw, taken=None):
    folder = mail_root(data) / INBOX
    if taken:
        folder = folder / TAKEN / taken
    folder.mkdir(parents=True, exist_ok=True)
    (folder / name).write_bytes(raw)
    return folder / name


def tree(data):
    """자료 폴더의 모든 파일과 그 내용(쓰지 않았는지 볼 때)."""
    return {str(p.relative_to(data)): p.read_bytes() for p in sorted(data.rglob("*")) if p.is_file()}


def listing(capsys, repo):
    code, out = run(capsys, "--repo", str(repo), "mail-read", "--list")
    assert code == 0, out
    return out.splitlines()[0], json.loads(out.splitlines()[1])


# ---- 목록 ----
def test_list_shows_inbox_mails_and_writes_nothing_to_the_data_folder(box, capsys):
    repo, data, temp = box
    put(data, "a.eml", eml(1))
    put(data, "b.eml", eml(2, subject="Quotation request", sender="Sales <sales@gamma.example>"))
    put(data, "memo.txt", b"x")
    put(data, "broken.msg", b"not a mail")
    before = tree(data)
    first, body = listing(capsys, repo)
    assert first == "결과: 메일입력에 메일 2통 · 읽지 못한 파일 1개"
    assert [(m["파일"], m["제목"], m["보낸사람"]) for m in body["메일"]] == [
        ("a.eml", "PO ACME-1001 delivery", "Buyer <buyer@acme.example>"), ("b.eml", "Quotation request", "Sales <sales@gamma.example>")]
    assert body["메일"][0]["보낸시각"].startswith("2026-11-16T10:30")
    assert len(body["읽지못함"]) == 1 and body["읽지못함"][0].startswith("broken.msg")
    assert body["예전"] == []
    assert tree(data) == before
    for name in (STORE, ISSUES, TODAY, RECORD, OUTLOOK_STATE):
        assert not (mail_root(data) / name).exists()


def test_empty_inbox_says_so(box, capsys):
    repo, data, temp = box
    first, body = listing(capsys, repo)
    assert first == "결과: 메일입력에 메일이 없습니다" and body == {"메일": [], "읽지못함": [], "예전": []}
    code, out = run(capsys, "--repo", str(repo), "mail-read")
    assert code == 1 and "메일입력에 메일이 없습니다" in out


def test_list_offers_earlier_mails_of_the_same_conversation_from_the_taken_folder(box, capsys):
    repo, data, temp = box
    put(data, "reply.eml", eml(2, subject="RE: PO ACME-1001 delivery", reply_to=1))
    put(data, "old.eml", eml(1), taken="2026-11-17")
    put(data, "other.eml", eml(9, subject="Holiday notice", sender="HR <hr@delta.example>"), taken="2026-11-17")
    put(data, "copy of reply.eml", eml(2, subject="RE: PO ACME-1001 delivery", reply_to=1), taken="2026-11-18")   # 이미 넣은 것과 같은 메일
    first, body = listing(capsys, repo)
    assert [m["파일"] for m in body["메일"]] == ["reply.eml"]
    assert [(m["파일"], m["제목"]) for m in body["예전"]] == [("2026-11-17/old.eml", "PO ACME-1001 delivery")]
    assert "예전 메일 1통" in first


# ---- 읽기 ----
def test_read_shows_the_mail_like_mail_show_and_keeps_the_data_folder_untouched(box, capsys):
    repo, data, temp = box
    put(data, "a.eml", eml(1, attach=("spec.txt", "Rev B drawing list")))
    before = tree(data)
    code, out = run(capsys, "--repo", str(repo), "mail-read")
    assert code == 0, out
    assert out.count("## 프로그램이 센 것") == 2
    assert "파일: a.eml" in out and "제목: PO ACME-1001 delivery" in out and "보낸 사람: Buyer <buyer@acme.example>" in out
    assert "----- 본문 시작 -----\nPlease confirm the delivery date. Qty 1,250 pcs." in out
    assert "- spec.txt" in out and "Rev B drawing list" in out
    assert tree(data) == before                                          # 메일입력의 파일도 그대로
    for name in (STORE, ISSUES, TODAY, RECORD):
        assert not (mail_root(data) / name).exists()
    assert str(temp) in out and any(p.name == "spec.txt" for p in temp.rglob("*"))   # 첨부는 임시 폴더에만


def test_read_takes_only_the_named_files_and_the_chosen_earlier_mails(box, capsys):
    repo, data, temp = box
    put(data, "reply.eml", eml(2, subject="RE: PO ACME-1001 delivery", reply_to=1, body="We need it by Dec 3.",
                               date="Tue, 17 Nov 2026 01:30:00 +0000"))
    put(data, "b.eml", eml(3, subject="Quotation request", body="Different issue."))
    put(data, "old.eml", eml(1, body="First question."), taken="2026-11-17")
    code, out = run(capsys, "--repo", str(repo), "mail-read", "reply.eml")
    assert "We need it by Dec 3." in out and "Different issue." not in out and "First question." not in out
    code, out = run(capsys, "--repo", str(repo), "mail-read", "reply.eml", "--with", "2026-11-17/old.eml")
    assert code == 0 and "We need it by Dec 3." in out and "First question." in out and "Different issue." not in out
    assert "파일: 가져온메일/2026-11-17/old.eml" in out
    assert out.index("First question.") < out.index("We need it by Dec 3.")            # 오래된 것부터


def test_read_refuses_unknown_names_and_paths_outside_the_taken_folder(box, capsys):
    repo, data, temp = box
    put(data, "a.eml", eml(1))
    (data / "secret.eml").write_bytes(eml(5, body="outside"))
    code, out = run(capsys, "--repo", str(repo), "mail-read", "none.eml")
    assert code == 1 and "none.eml" in out and "메일입력" in out
    for bad in ("../../../secret.eml", str(data / "secret.eml"), "2026-11-17/none.eml"):
        code, out = run(capsys, "--repo", str(repo), "mail-read", "a.eml", "--with", bad)
        assert code == 1 and "outside" not in out, out


def test_read_reports_unreadable_files_and_stops_when_one_is_named(box, capsys):
    repo, data, temp = box
    put(data, "a.eml", eml(1))
    put(data, "broken.msg", b"not a mail")
    code, out = run(capsys, "--repo", str(repo), "mail-read")
    assert code == 0 and "읽지 못한 파일: broken.msg" in out and "제목: PO ACME-1001 delivery" in out
    code, out = run(capsys, "--repo", str(repo), "mail-read", "broken.msg")
    assert code == 1 and "broken.msg" in out


def test_temp_folder_is_emptied_on_every_read(box, capsys):
    repo, data, temp = box
    put(data, "a.eml", eml(1, attach=("first.txt", "one")))
    run(capsys, "--repo", str(repo), "mail-read")
    (mail_root(data) / INBOX / "a.eml").unlink()
    put(data, "b.eml", eml(2, subject="Other", attach=("second.txt", "two")))
    run(capsys, "--repo", str(repo), "mail-read")
    names = {p.name for p in temp.rglob("*") if p.is_file()}
    assert "second.txt" in names and "first.txt" not in names


# ---- 옮기기 ----
def test_away_moves_the_analysed_mails_and_removes_the_temp_folder(box, capsys):
    repo, data, temp = box
    raw = put(data, "a.eml", eml(1, attach=("spec.txt", "x"))).read_bytes()
    put(data, "b.eml", eml(2, subject="Other"))
    put(data, "broken.msg", b"not a mail")
    put(data, "memo.txt", b"x")
    run(capsys, "--repo", str(repo), "mail-read", "a.eml")
    assert temp.exists()
    code, out = run(capsys, "--repo", str(repo), "mail-away", "a.eml")
    assert code == 0 and out.splitlines()[0].startswith("결과: 옮김 1통"), out
    inbox = mail_root(data) / INBOX
    assert sorted(p.name for p in inbox.iterdir() if p.is_file()) == ["b.eml", "broken.msg", "memo.txt"]
    moved = [p for p in (inbox / TAKEN).rglob("a.eml")]
    assert len(moved) == 1 and moved[0].read_bytes() == raw
    assert not temp.exists()
    code, out = run(capsys, "--repo", str(repo), "mail-away")                       # 이름이 없으면 읽을 수 있는 것 모두
    assert out.splitlines()[0].startswith("결과: 옮김 1통") and "broken.msg" in out
    assert sorted(p.name for p in inbox.iterdir() if p.is_file()) == ["broken.msg", "memo.txt"]
    for name in (STORE, ISSUES, TODAY, RECORD):
        assert not (mail_root(data) / name).exists()


def test_away_keeps_both_files_when_the_name_is_taken(box, capsys):
    repo, data, temp = box
    put(data, "a.eml", eml(1))
    run(capsys, "--repo", str(repo), "mail-away")
    put(data, "a.eml", eml(2, subject="Other"))
    run(capsys, "--repo", str(repo), "mail-away")
    assert sorted(p.name for p in (mail_root(data) / INBOX / TAKEN).rglob("*.eml")) == ["a (2).eml", "a.eml"]


def test_away_with_an_unknown_name_moves_nothing(box, capsys):
    repo, data, temp = box
    put(data, "a.eml", eml(1))
    code, out = run(capsys, "--repo", str(repo), "mail-away", "a.eml", "none.eml")
    assert code == 1 and "none.eml" in out and (mail_root(data) / INBOX / "a.eml").exists()


# ---- 예전 자료 지우기 ----
def old_stuff(data):
    root = mail_root(data)
    for rel in (f"{STORE}/20261120-1600-ba8cd8c0/meta.json", f"{STORE}/20261120-1600-ba8cd8c0/첨부/x.pdf", f"{ISSUES}/PUR1.json",
                f"{ISSUES}/지난판/PUR1_1.json", f"{TODAY}/업무정리_2026-12-01.xlsx", RECORD, OUTLOOK_STATE, SETTINGS,
                f"{INBOX}/new.eml", f"{INBOX}/{TAKEN}/2026-11-20/old.eml"):
        path = root / rel
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(b"x")


def test_clear_only_shows_what_would_go_until_yes_is_given(box, capsys):
    repo, data, temp = box
    old_stuff(data)
    before = tree(data)
    code, out = run(capsys, "--repo", str(repo), "mail-clear")
    assert code == 0 and out.splitlines()[0] == "결과: 아직 지우지 않았습니다", out
    assert "메일함: 폴더 1개" in out and "이슈: 파일 2개" in out and "오늘의업무: 파일 1개" in out
    assert RECORD in out and OUTLOOK_STATE in out and "--yes" not in out          # 사용자에게 보이는 글에 명령 글자를 쓰지 않는다
    assert tree(data) == before
    code, out = run(capsys, "--repo", str(repo), "mail-clear", "--yes")
    assert code == 0 and out.splitlines()[0] == "결과: 지웠습니다", out
    left = sorted(str(p.relative_to(mail_root(data))).replace("\\", "/") for p in mail_root(data).rglob("*") if p.is_file())
    assert left == sorted([SETTINGS, f"{INBOX}/new.eml", f"{INBOX}/{TAKEN}/2026-11-20/old.eml"])
    assert not any((mail_root(data) / name).exists() for name in (STORE, ISSUES, TODAY))
    code, out = run(capsys, "--repo", str(repo), "mail-clear", "--yes")
    assert code == 0 and out.splitlines()[0] == "결과: 지울 것이 없습니다"


def test_clear_stops_before_deleting_anything_when_a_file_is_open(box, capsys, monkeypatch):
    repo, data, temp = box
    old_stuff(data)
    before = tree(data)
    monkeypatch.setattr("workroom.mail.desk.is_locked", lambda p: p.name.endswith(".xlsx"))
    code, out = run(capsys, "--repo", str(repo), "mail-clear", "--yes")
    assert code == 1 and "업무정리_2026-12-01.xlsx" in out and "닫고" in out
    assert tree(data) == before


# ---- 설정 명령은 예전 폴더를 다시 만들지 않는다 ----
def test_setting_commands_do_not_recreate_the_old_folders(box, capsys):
    repo, data, temp = box
    for args in (("mail-me", "me@beta.example"), ("mail-domain", "beta.example"), ("mail-company", "ACME", "acme.example")):
        code, out = run(capsys, "--repo", str(repo), *args)
        assert code == 0, out
    assert (mail_root(data) / SETTINGS).exists()
    assert not any((mail_root(data) / name).exists() for name in (STORE, ISSUES, TODAY))


def test_init_prepares_only_the_inbox_and_settings(tmp_path, capsys):
    repo, data = tmp_path / "repo", tmp_path / "data2"
    repo.mkdir()
    code, out = run(capsys, "--repo", str(repo), "init", "--data", str(data))
    assert code == 0, out
    assert sorted(p.name for p in mail_root(data).iterdir()) == sorted([INBOX, SETTINGS])
