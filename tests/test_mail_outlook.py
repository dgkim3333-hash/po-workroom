"""클래식 Outlook 읽기 시험. 진짜 Outlook 은 쓰지 않고 가짜 COM 객체를 쓴다."""
import json
from datetime import date, datetime, timedelta
from pathlib import Path

import pytest

from workroom.mail import MAIL_DIR, OUTLOOK_STATE, mail_root, outlook
from workroom.mail.find import Criteria
from workroom.mail.parse import KST, Mail
from workroom.mail.store import all_meta

NOW = datetime(2026, 11, 19, 12, 0, tzinfo=KST)


class FakeAtt:
    def __init__(self, name):
        self.FileName = name


class FakeAtts(list):
    @property
    def Count(self):
        return len(self)


class FakeItem:
    def __init__(self, n, when, subject="견적 ACME", body="본문", atts=()):
        self.n, self.when = n, when
        self.Subject, self.Body = subject, body
        self.SenderName, self.SenderEmailAddress = "ACME 담당", f"buyer{n}@acme.example"
        self.SenderEmailType = "SMTP"
        self.To, self.CC = "me@mine.example", ""
        self.ReceivedTime = self.SentOn = when
        self.Attachments = FakeAtts(FakeAtt(a) for a in atts)
        self.saved = []

    def SaveAs(self, path, kind):
        assert kind == 3
        self.saved.append(path)
        Path(path).write_text(json.dumps({"n": self.n}), encoding="utf-8")


class FakeItems:
    def __init__(self, items):
        self.items = list(items)
        self.restrict_calls = []
        self.sorted_desc = False

    @property
    def Count(self):
        return len(self.items)

    def Restrict(self, text):
        self.restrict_calls.append(text)
        return self

    def Sort(self, prop, desc=False):
        self.sorted_desc = desc
        self.items.sort(key=lambda i: i.when, reverse=desc)

    def GetFirst(self):
        return self.items[0] if self.items else None

    def __iter__(self):
        return iter(self.items)


class FakeFolder:
    def __init__(self, items):
        self.Items = FakeItems(items)


class FakeNS:
    def __init__(self, inbox, sent, accounts=2):
        self.folders = {6: FakeFolder(inbox), 5: FakeFolder(sent)}
        self.Accounts = FakeAtts(range(accounts))

    def GetDefaultFolder(self, n):
        return self.folders[n]


def _items(count, start=NOW - timedelta(days=1), step=timedelta(minutes=10), **kw):
    return [FakeItem(i, (start - step * i).replace(tzinfo=None), **kw) for i in range(count)]


@pytest.fixture(autouse=True)
def fake_reader(monkeypatch):
    """SaveAs 가 쓴 가짜 파일을 Mail 로 바꾼다(진짜 .msg 해석은 M2 시험이 맡는다)."""
    def read(path):
        n = json.loads(Path(path).read_text(encoding="utf-8"))["n"]
        return Mail(message_id=f"<m{n}@x>", sent=NOW - timedelta(minutes=n), sender_name="A",
                    sender_addr=f"b{n}@acme.example", to=[], cc=[], subject=f"s{n}", body="b",
                    source=Path(path).name)
    monkeypatch.setattr(outlook, "read_mail_file", read)


def test_check_prints_counts_with_fake_outlook():
    ns = FakeNS(_items(3), _items(2, start=NOW - timedelta(days=2)))
    lines = outlook.check(ns)
    text = "\n".join(lines)
    assert "계정 2" in text
    assert "받은편지함 3통" in text and "2026-11-18 12:00" in text
    assert "보낸편지함 2통" in text


def test_check_error_message_points_to_drag_and_drop():
    class Broken:
        def GetDefaultFolder(self, n):
            raise RuntimeError("막힘")
    with pytest.raises(outlook.OutlookError) as e:
        outlook.check(Broken())
    assert "새 Outlook" in str(e.value) and "메일입력" in str(e.value)

    def bad_factory():
        raise OSError("없음")
    with pytest.raises(outlook.OutlookError):
        outlook.connect(bad_factory)


def test_outlook_find_restricts_by_date_and_limits(tmp_path):
    inbox, sent = FakeFolder(_items(40)), FakeFolder(_items(3, start=NOW - timedelta(days=3)))
    ns = FakeNS([], [])
    ns.folders = {6: inbox, 5: sent}
    ids, total = outlook.find_in_outlook(tmp_path, ns, Criteria(limit=30), NOW)
    assert total == 43 and len(ids) == 30
    assert len(all_meta(tmp_path)) == 30
    r = inbox.Items.restrict_calls[0]
    assert "[ReceivedTime] >=" in r and "08/21/2026" in r  # since 없으면 90일 전
    assert "[SentOn] >=" in sent.Items.restrict_calls[0]
    assert inbox.Items.sorted_desc
    state = json.loads((mail_root(tmp_path) / OUTLOOK_STATE).read_text(encoding="utf-8"))
    assert state["마지막"].startswith("2026-11-18T12")
    assert not (mail_root(tmp_path) / "임시").exists() or not list((mail_root(tmp_path) / "임시").iterdir())


def test_outlook_find_uses_since_until_and_criteria(tmp_path):
    items = [FakeItem(1, datetime(2026, 11, 10, 9, 0), subject="PO 123 확인"),
             FakeItem(2, datetime(2026, 11, 11, 9, 0), subject="다른 건"),
             FakeItem(3, datetime(2026, 11, 20, 9, 0), subject="PO 123 늦음")]
    folder = FakeFolder(items)
    ns = FakeNS([], [])
    ns.folders = {6: folder, 5: FakeFolder([])}
    c = Criteria(po=["123"], since=date(2026, 11, 9), until=date(2026, 11, 15))
    ids, total = outlook.find_in_outlook(tmp_path, ns, c, NOW)
    assert total == 1 and len(ids) == 1
    assert "11/09/2026" in folder.Items.restrict_calls[0]
    assert items[1].saved == [] and items[2].saved == []  # 안 맞는 메일은 저장 시도도 안 함


def test_outlook_exchange_sender_falls_back(tmp_path):
    class Ex:
        class Sender:
            @staticmethod
            def GetExchangeUser():
                class U:
                    PrimarySmtpAddress = "real@acme.example"
                return U()
    it = FakeItem(1, datetime(2026, 11, 18, 9, 0))
    it.SenderEmailType, it.SenderEmailAddress, it.Sender = "EX", "/O=ACME/OU=X/CN=ABC", Ex.Sender
    assert outlook._sender_addr(it) == "real@acme.example"
    it.Sender = None
    assert outlook._sender_addr(it) == "/O=ACME/OU=X/CN=ABC"


def test_outlook_find_cleans_temp_on_error(tmp_path, monkeypatch):
    def boom(path):
        raise RuntimeError("읽기 실패")
    monkeypatch.setattr(outlook, "read_mail_file", boom)
    ns = FakeNS(_items(2), [])
    errors = []
    ids, total = outlook.find_in_outlook(tmp_path, ns, Criteria(), NOW, errors=errors)
    assert ids == [] and total == 2 and len(errors) == 2
    tmp = mail_root(tmp_path) / "임시"
    assert not tmp.exists() or not any(tmp.iterdir())


def test_outlook_code_never_changes_mailbox():
    forbidden = ["Send(", "Delete(", "Move(", ".Copy(", "UnRead", "FlagRequest", ".Save()",
                 ".Display(", "Close("]
    src_dir = Path(outlook.__file__).parent
    for py in src_dir.glob("*.py"):
        text = py.read_text(encoding="utf-8")
        for bad in forbidden:
            assert bad not in text, f"{py.name} 에 {bad} 가 있습니다"


def test_cli_mail_check_and_find_outlook(tmp_path, monkeypatch, capsys):
    from workroom import __main__ as cli
    ns = FakeNS(_items(2, start=datetime.now() - timedelta(hours=1)), [])
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    monkeypatch.setattr(outlook, "connect", lambda factory=None: ns)
    assert cli.main(["mail-check"]) == 0
    assert "받은편지함 2통" in capsys.readouterr().out
    assert cli.main(["mail-find", "--outlook"]) == 0
    out = capsys.readouterr().out.splitlines()
    assert out[0].startswith("결과: 찾음 2통")
    assert set(json.loads(out[1])) >= {"조건", "메일", "관련", "추정"}

    def broken(factory=None):
        raise outlook.OutlookError("새 Outlook 이거나 … 메일입력")
    monkeypatch.setattr(outlook, "connect", broken)
    assert cli.main(["mail-check"]) == 1
    assert "메일입력" in capsys.readouterr().out
