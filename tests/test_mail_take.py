"""메일입력 폴더 가져오기(mail-take) 시험. 가짜 ACME 자료만 쓴다."""
import json
from datetime import datetime
from email.message import EmailMessage

import pytest

from workroom import __main__ as cli
from workroom.mail import INBOX, STORE, TAKEN, mail_root
from workroom.mail.parse import KST
from workroom.mail.take import take_inbox


@pytest.fixture(autouse=True)
def _looks_like_data_folder(tmp_path):
    """tmp_path 를 설치한 자료 폴더처럼(검증2 G3: 메일 명령은 작업실 자료 폴더에서만 메일 폴더를 만든다)."""
    (tmp_path / "PO입력").mkdir(exist_ok=True)


NOW = datetime(2026, 11, 19, 10, 0, tzinfo=KST)


def eml_bytes(n=1):
    msg = EmailMessage()
    msg["Message-ID"] = f"<m{n}@acme.example>"
    msg["Date"] = "Mon, 16 Nov 2026 01:30:00 +0000"
    msg["From"] = "Buyer <buyer@acme.example>"
    msg["To"] = "me@beta.example"
    msg["Subject"] = f"PO ACME-100{n}"
    msg.set_content("본문")
    return msg.as_bytes()


def inbox(tmp_path):
    d = mail_root(tmp_path) / INBOX
    d.mkdir(parents=True, exist_ok=True)
    return d


def test_take_moves_files_and_leaves_inbox_empty(tmp_path):
    box = inbox(tmp_path)
    (box / "a.eml").write_bytes(eml_bytes(1))
    (box / "B.EML").write_bytes(eml_bytes(2))
    r = take_inbox(tmp_path, NOW)
    assert (r.new, r.already, r.unreadable, r.unmovable) == (2, 0, [], [])
    assert len(r.mail_ids) == 2
    assert [p for p in box.iterdir() if p.is_file()] == []
    moved = box / TAKEN / "2026-11-19"
    assert sorted(p.name for p in moved.iterdir()) == ["B.EML", "a.eml"]
    assert len(list((mail_root(tmp_path) / STORE).iterdir())) == 2


def test_take_ignores_subfolders_and_other_files(tmp_path):
    box = inbox(tmp_path)
    (box / "memo.txt").write_text("x", encoding="utf-8")
    (box / "sub").mkdir()
    (box / "sub" / "z.eml").write_bytes(eml_bytes(1))
    r = take_inbox(tmp_path, NOW)
    assert r.mail_ids == [] and r.new == 0
    assert (box / "memo.txt").exists() and (box / "sub" / "z.eml").exists()


def test_take_reports_unmovable_file(tmp_path, monkeypatch):
    box = inbox(tmp_path)
    (box / "a.eml").write_bytes(eml_bytes(1))
    import workroom.mail.take as take

    def boom(src, dst):
        raise PermissionError("잠김")

    monkeypatch.setattr(take.shutil, "move", boom)
    r = take_inbox(tmp_path, NOW)
    assert r.unmovable == ["a.eml"] and r.new == 1
    assert (box / "a.eml").exists()
    assert len(list((mail_root(tmp_path) / STORE).iterdir())) == 1


def test_take_unreadable_file_listed_and_left(tmp_path):
    box = inbox(tmp_path)
    (box / "bad.msg").write_bytes(b"not a msg")
    r = take_inbox(tmp_path, NOW)
    assert len(r.unreadable) == 1 and r.unreadable[0][0] == "bad.msg"
    assert (box / "bad.msg").exists()


def test_take_same_mail_again_is_already(tmp_path):
    box = inbox(tmp_path)
    (box / "a.eml").write_bytes(eml_bytes(1))
    first = take_inbox(tmp_path, NOW)
    (box / "a.eml").write_bytes(eml_bytes(1))
    second = take_inbox(tmp_path, NOW)
    assert (second.new, second.already) == (0, 1)
    assert second.mail_ids == first.mail_ids
    names = sorted(p.name for p in (box / TAKEN / "2026-11-19").iterdir())
    assert names == ["a (2).eml", "a.eml"]


def test_cli_mail_take_first_line(tmp_path, capsys, monkeypatch):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    assert cli.main(["mail-take"]) == 0
    assert capsys.readouterr().out.splitlines()[0] == "결과: 메일입력에 메일이 없습니다"
    (mail_root(tmp_path) / INBOX / "a.eml").write_bytes(eml_bytes(1))
    assert cli.main(["mail-take"]) == 0
    lines = capsys.readouterr().out.splitlines()
    assert lines[0] == "결과: 가져옴 1통(새 1 · 이미 있던 0)"
    data = json.loads(lines[1])
    assert len(data["메일"]) == 1 and data["읽지못함"] == [] and data["못옮김"] == []


def test_cli_mail_take_store_error_exit_1(tmp_path, capsys, monkeypatch):
    import workroom.mail.take as take
    from workroom.mail.store import StoreError

    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    (mail_root(tmp_path) / INBOX).mkdir(parents=True)
    (mail_root(tmp_path) / INBOX / "a.eml").write_bytes(eml_bytes(1))

    def boom(*a, **k):
        raise StoreError("메일기록.csv 를 엑셀에서 닫아 주세요")

    monkeypatch.setattr(take, "store_mail", boom)
    assert cli.main(["mail-take"]) == 1
    assert "엑셀에서 닫아" in capsys.readouterr().out
    assert (mail_root(tmp_path) / INBOX / "a.eml").exists()


def test_cli_mail_take_only_unreadable_first_line(tmp_path, capsys, monkeypatch):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    (mail_root(tmp_path) / INBOX).mkdir(parents=True)
    (mail_root(tmp_path) / INBOX / "bad.msg").write_bytes(b"not a msg")
    assert cli.main(["mail-take"]) == 0
    lines = capsys.readouterr().out.splitlines()
    assert lines[0] == "결과: 가져온 메일 없음 · 읽지 못한 파일 1개"
    assert len(json.loads(lines[1])["읽지못함"]) == 1


# ---- 최종 고침 B: mail-take 도 「관련」 을 낸다(I-5) ----
def test_cli_mail_take_lists_related_by_ledger_po(tmp_path, capsys, monkeypatch):
    from datetime import date
    from decimal import Decimal

    from workroom.mail.parse import Mail
    from workroom.mail.store import store_mail
    from workroom.po_ledger import LedgerRow, update_ledger

    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    old = Mail(message_id="<old@acme.example>", sent=datetime(2026, 11, 2, 9, 0, tzinfo=KST), sender_name="Buyer",
               sender_addr="buyer@acme.example", to=["me@beta.example"], cc=[], subject="order",
               body="Please see PO ACME-1001 attached", attachments=[], conversation="other", source="o.eml")
    old_id, _ = store_mail(tmp_path, old, NOW)
    update_ledger(tmp_path, NOW, lambda rows: rows + [LedgerRow(
        "ACME-1001", "ACME", date(2026, 11, 1), 1, "VTS-1", "", "", Decimal(1), Decimal(0), Decimal(1),
        "", "", "키인_x.xlsx", "", "진행 중")])
    (mail_root(tmp_path) / INBOX).mkdir(parents=True, exist_ok=True)
    (mail_root(tmp_path) / INBOX / "a.eml").write_bytes(eml_bytes(1))     # 제목 「PO ACME-1001」
    assert cli.main(["mail-take"]) == 0
    data = json.loads(capsys.readouterr().out.splitlines()[1])
    assert data["관련"] == [old_id] and old_id not in data["메일"]


# ---- 최종 고침 B2: 설정이 깨져도 가져온 메일 ID 를 잃지 않는다 ----
def test_cli_mail_take_with_broken_settings_still_prints_ids(tmp_path, capsys, monkeypatch):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    (mail_root(tmp_path) / INBOX).mkdir(parents=True)
    (mail_root(tmp_path) / "메일설정.yaml").write_text("내 주소: [me@acme.example\n", encoding="utf-8")
    (mail_root(tmp_path) / INBOX / "a.eml").write_bytes(eml_bytes(1))
    assert cli.main(["mail-take"]) == 0
    lines = capsys.readouterr().out.splitlines()
    assert lines[0] == "결과: 가져옴 1통(새 1 · 이미 있던 0)"
    data = json.loads(lines[1])
    assert len(data["메일"]) == 1 and data["관련"] == []
    assert "메일설정.yaml" in data["설정경고"][0]
    assert not (mail_root(tmp_path) / INBOX / "a.eml").exists()     # 가져온 원본은 옮겨짐
