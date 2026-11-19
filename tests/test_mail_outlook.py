"""클래식 Outlook 읽기 시험. 진짜 Outlook 은 쓰지 않고 가짜 COM 객체를 쓴다."""
import json
import re
from datetime import date, datetime, timedelta
from pathlib import Path

import pytest

from workroom.mail import MAIL_DIR, OUTLOOK_STATE, mail_root, outlook
from workroom.mail.find import Criteria
from workroom.mail.parse import KST, Mail
from workroom.mail.store import all_meta


@pytest.fixture(autouse=True)
def _looks_like_data_folder(tmp_path):
    """tmp_path 를 설치한 자료 폴더처럼(검증2 G3: 메일 명령은 작업실 자료 폴더에서만 메일 폴더를 만든다)."""
    (tmp_path / "PO입력").mkdir(exist_ok=True)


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
        self.Class = 43

    def SaveAs(self, path, kind):
        assert kind == 3
        self.saved.append(path)
        Path(path).write_text(json.dumps({"n": self.n}), encoding="utf-8")


class FakeReport:
    """알림(배달 불가 보고서) 같은 메일 아닌 항목: 메일 속성이 없다."""
    Class = 46

    def __init__(self, when):
        self.when = when


class FakeItems:
    def __init__(self, items):
        self.items = list(items)
        self.sort_calls = []
        self.sorted_desc = False
        self.visited = 0
        self._pos = 0

    @property
    def Count(self):
        return len(self.items)

    def Sort(self, prop, desc=False):
        self.sort_calls.append(prop)
        self.sorted_desc = desc
        self.items.sort(key=lambda i: i.when, reverse=desc)

    def GetFirst(self):
        self._pos = 0
        return self._take()

    def GetNext(self):
        return self._take()

    def _take(self):
        if self._pos >= len(self.items):
            return None
        self.visited += 1
        self._pos += 1
        return self.items[self._pos - 1]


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
    lines = outlook.check(ns, NOW)
    assert any("최근 90일: 받은편지함 3통 · 보낸편지함 2통" in l for l in lines)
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


def test_outlook_find_sorts_newest_first_and_limits(tmp_path):
    inbox, sent = FakeFolder(_items(40)), FakeFolder(_items(3, start=NOW - timedelta(days=3)))
    ns = FakeNS([], [])
    ns.folders = {6: inbox, 5: sent}
    ids, total = outlook.find_in_outlook(tmp_path, ns, Criteria(limit=30), NOW)
    assert total == 43 and len(ids) == 30
    assert len(all_meta(tmp_path)) == 30
    assert inbox.Items.sort_calls == ["[ReceivedTime]"] and inbox.Items.sorted_desc
    assert sent.Items.sort_calls == ["[SentOn]"]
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
    assert folder.Items.visited == 3  # 11/09 보다 오래된 것은 없어 끝까지 봄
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


def test_outlook_find_stops_early_at_start_bound(tmp_path):
    old = [FakeItem(i, datetime(2026, 1, 1, 9, 0) + timedelta(minutes=i)) for i in range(50)]
    new = _items(3)
    folder = FakeFolder(old + new)
    ns = FakeNS([], [])
    ns.folders = {6: folder, 5: FakeFolder([])}
    ids, total = outlook.find_in_outlook(tmp_path, ns, Criteria(), NOW)
    assert total == 3 and len(ids) == 3
    assert folder.Items.visited == 4  # 새 3통 + 90일보다 오래된 첫 1통에서 멈춤


def test_outlook_find_skips_non_mail_items(tmp_path):
    items = _items(2) + [FakeReport(NOW.replace(tzinfo=None) - timedelta(hours=30))]
    ns = FakeNS(items, [])
    skipped, errors = [], []
    ids, total = outlook.find_in_outlook(tmp_path, ns, Criteria(), NOW, errors, skipped)
    assert total == 2 and len(ids) == 2 and len(skipped) == 1 and not errors
    assert outlook.check(ns, NOW)[1].startswith("받은편지함 3통")  # 알림이 있어도 점검은 통과


def test_outlook_find_skips_one_unreadable_mail(tmp_path):
    items = _items(3)
    class Locked(FakeItem):
        @property
        def Subject(self):
            raise RuntimeError("암호화된 메일")
        @Subject.setter
        def Subject(self, v):
            pass
    items[1] = Locked(1, items[1].when)
    ns = FakeNS(items, [])
    skipped = []
    ids, total = outlook.find_in_outlook(tmp_path, ns, Criteria(), NOW, skipped=skipped)
    assert total == 2 and len(ids) == 2 and len(skipped) == 1


def test_outlook_find_holds_only_limit_items_but_counts_all(tmp_path):
    ns = FakeNS(_items(25), [])
    ids, total = outlook.find_in_outlook(tmp_path, ns, Criteria(limit=5), NOW)
    assert total == 25 and len(ids) == 5


def test_outlook_reads_address_and_attachments_only_when_needed(tmp_path):
    it = FakeItem(1, datetime(2026, 11, 18, 9, 0))
    it.SenderEmailType = "EX"
    class Boom:
        def GetExchangeUser(self):
            raise AssertionError("주소 풀이는 조건이 없으면 하지 않는다")
    it.Sender = Boom()
    class Atts:
        def __iter__(self):
            raise AssertionError("첨부 이름은 조건이 없으면 읽지 않는다")
    it.Attachments = Atts()
    ids, total = outlook.find_in_outlook(tmp_path, FakeNS([it], []), Criteria(), NOW)
    assert total == 1 and len(ids) == 1


def test_outlook_source_label(tmp_path):
    ns = FakeNS(_items(1), [])
    ids, _ = outlook.find_in_outlook(tmp_path, ns, Criteria(), NOW)
    assert all_meta(tmp_path)[0]["원본"] == "Outlook 받은편지함"


def test_com_time_converted_to_kst():
    local = datetime(2026, 11, 18, 9, 0).astimezone()
    got = outlook._local(datetime(2026, 11, 18, 9, 0))
    assert got == local and got.utcoffset() == timedelta(hours=9)


import ast

_BAD_ATTRS = {"send", "delete", "permanentdelete", "move", "copy", "display", "close", "save",
              "unread", "flagrequest", "markastask", "remove", "quit", "reply", "replyall", "forward"}


def test_outlook_code_never_changes_mailbox():
    src_dir = Path(outlook.__file__).parent
    tree = ast.parse((src_dir / "outlook.py").read_text(encoding="utf-8"))
    for node in ast.walk(tree):
        if isinstance(node, ast.Attribute):
            assert node.attr.lower() not in _BAD_ATTRS, f"outlook.py 에 .{node.attr} 가 있습니다"
        if isinstance(node, (ast.Assign, ast.AugAssign, ast.AnnAssign)):
            targets = node.targets if isinstance(node, ast.Assign) else [node.target]
            assert not any(isinstance(t, ast.Attribute) for t in targets), "COM 개체 속성에 값을 넣습니다"
    for py in src_dir.glob("*.py"):  # 다른 파일: 단순 글자 검사
        text = py.read_text(encoding="utf-8").lower()
        for bad in (".delete(", ".send(", ".display(", "flagrequest"):
            assert bad not in text, f"{py.name} 에 {bad} 가 있습니다"
        assert not re.search(r"\bunread\b", text), f"{py.name} 에 UnRead 가 있습니다"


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


# ---- 최종 고침 A ----

class FakeRecipient:
    def __init__(self, name, address, kind=1):
        self.Name, self.Address, self.Type = name, address, kind


class NestedFolder(FakeFolder):
    def __init__(self, items, name="하위", subs=()):
        super().__init__(items)
        self.Name = name
        self.Folders = FakeAtts(subs)


def test_outlook_sender_without_at_replaced_from_com(tmp_path, monkeypatch):
    def read(path):
        n = json.loads(Path(path).read_text(encoding="utf-8"))["n"]
        return Mail(message_id=f"<m{n}@x>", sent=NOW - timedelta(minutes=n), sender_name="",
                    sender_addr="Kim", to=["me@mine.example"], cc=[], subject="s", body="b")
    monkeypatch.setattr(outlook, "read_mail_file", read)
    ns = FakeNS(_items(1), [])
    outlook.find_in_outlook(tmp_path, ns, Criteria(), NOW)
    meta = all_meta(tmp_path)[0]
    assert meta["보낸사람"] == {"이름": "ACME 담당", "주소": "buyer0@acme.example"}
    assert "buyer0@acme.example" in meta["대화"] and "kim" not in meta["대화"]


def test_outlook_sent_folder_matches_company_by_recipients(tmp_path):
    reply = FakeItem(1, datetime(2026, 11, 18, 9, 0), subject="RE: 납기")
    reply.SenderName, reply.SenderEmailAddress = "나", "me@mine.example"
    reply.To = "Kim Buyer"
    reply.Recipients = FakeAtts([FakeRecipient("Kim Buyer", "kb@acme.example"),
                                 FakeRecipient("Boss", "boss@other.example", 2)])
    other = FakeItem(2, datetime(2026, 11, 18, 8, 0), subject="딴 건")
    other.SenderName, other.SenderEmailAddress = "나", "me@mine.example"
    other.Recipients = FakeAtts([FakeRecipient("Z", "z@zeta.example")])
    inbox_mail = FakeItem(3, datetime(2026, 11, 18, 7, 0))  # buyer3@acme.example 에서 옴
    ns = FakeNS([inbox_mail], [reply, other])
    ids, total = outlook.find_in_outlook(tmp_path, ns, Criteria(company=["acme"]), NOW)
    assert total == 2 and reply.saved and not other.saved and inbox_mail.saved
    ids, total = outlook.find_in_outlook(tmp_path, ns, Criteria(sender=["kim buyer"]), NOW)
    assert total == 1


def test_outlook_searches_inbox_subfolders_with_cap(tmp_path):
    deep = NestedFolder([FakeItem(30, datetime(2026, 11, 17, 9, 0), subject="PO 9 깊은 곳")], "깊이6")
    for depth in range(5, 1, -1):
        deep = NestedFolder([], f"깊이{depth}", [deep])
    sub2 = NestedFolder([FakeItem(20, datetime(2026, 11, 16, 9, 0), subject="PO 9 손자")], "손자")
    sub1 = NestedFolder([FakeItem(10, datetime(2026, 11, 18, 9, 0), subject="PO 9 고객"),
                         FakeItem(11, datetime(2026, 1, 1, 9, 0), subject="PO 9 옛날")],
                        "ACME", [sub2])
    inbox = NestedFolder([FakeItem(1, datetime(2026, 11, 18, 10, 0), subject="PO 9 받은")],
                         "받은편지함", [sub1, deep])
    ns = FakeNS([], [])
    ns.folders = {6: inbox, 5: FakeFolder([])}
    skipped = []
    ids, total = outlook.find_in_outlook(tmp_path, ns, Criteria(po=["PO 9"]), NOW, skipped=skipped)
    assert total == 3 and len(ids) == 3  # 받은 · 고객 · 손자 (90일 밖 · 깊이 제한 밖은 뺌)
    labels = sorted(m["원본"] for m in all_meta(tmp_path))
    assert labels == ["Outlook 받은편지함", "Outlook 받은편지함/ACME",
                      "Outlook 받은편지함/ACME/손자"]
    assert sub1.Items.visited == 2  # 90일보다 오래된 첫 메일에서 멈춤


def test_outlook_subfolder_errors_are_skipped_not_fatal(tmp_path):
    class BadFolder:
        Name = "잠긴 폴더"

        @property
        def Items(self):
            raise RuntimeError("권한 없음")
    inbox = NestedFolder(_items(1), "받은편지함", [BadFolder()])
    ns = FakeNS([], [])
    ns.folders = {6: inbox, 5: FakeFolder([])}
    skipped = []
    ids, total = outlook.find_in_outlook(tmp_path, ns, Criteria(), NOW, skipped=skipped)
    assert total == 1 and any("잠긴 폴더" in s for s in skipped)


def test_outlook_body_not_read_when_subject_matches(tmp_path):
    class NoBody(FakeItem):
        @property
        def Body(self):
            raise AssertionError("본문을 읽으면 안 됨")

        @Body.setter
        def Body(self, v):
            pass
    it = NoBody(1, datetime(2026, 11, 18, 9, 0), subject="PO 123 확인")
    skipped = []
    ids, total = outlook.find_in_outlook(tmp_path, FakeNS([it], []), Criteria(po=["123"]), NOW,
                                         skipped=skipped)
    assert total == 1 and not skipped


def test_outlook_until_only_looks_back_from_until(tmp_path):
    old = FakeItem(1, datetime(2026, 5, 10, 9, 0), subject="PO 5")
    older = FakeItem(2, datetime(2025, 12, 1, 9, 0), subject="PO 5")
    ns = FakeNS([old, older], [])
    ids, total = outlook.find_in_outlook(tmp_path, ns, Criteria(until=date(2026, 5, 31)), NOW)
    assert total == 1 and old.saved and not older.saved


# ---- 검증2 고침 F: 「지난번 이후」(설계 M6 · M11.8, 메일가져오기.json) ----

def _registry_reader(monkeypatch, items):
    """SaveAs 가 쓴 번호로 그 가짜 메일의 시각 · 제목을 돌려준다."""
    by_n = {it.n: it for it in items}

    def read(path):
        it = by_n[json.loads(Path(path).read_text(encoding="utf-8"))["n"]]
        return Mail(message_id=f"<m{it.n}@x>", sent=it.when.replace(tzinfo=KST), sender_name="A",
                    sender_addr=f"b{it.n}@acme.example", to=[], cc=[], subject=it.Subject, body="b",
                    source=Path(path).name)
    monkeypatch.setattr(outlook, "read_mail_file", read)


def _ns(items):
    ns = FakeNS([], [])
    ns.folders = {6: FakeFolder(items), 5: FakeFolder([])}
    return ns


def _day(d, h=9):
    return datetime(2026, 11, d, h, 0)


def test_since_last_uses_saved_time_for_same_criteria(tmp_path, monkeypatch):
    old = FakeItem(1, datetime(2026, 10, 20, 9, 0), subject="PO 77 처음")
    other = FakeItem(2, _day(18), subject="다른 건")
    items = [old, other] + [FakeItem(10 + i, _day(10, 9 + i), subject="잡담") for i in range(5)]
    later = FakeItem(3, _day(23), subject="PO 77 늦음")
    _registry_reader(monkeypatch, items + [later])
    c = Criteria(po=["77"])
    assert outlook.start_basis(tmp_path, c, NOW)[1] == "90일"
    ids1, total1 = outlook.find_in_outlook(tmp_path, _ns(items), c, NOW)
    assert total1 == 1 and len(ids1) == 1
    state = json.loads((mail_root(tmp_path) / OUTLOOK_STATE).read_text(encoding="utf-8"))
    assert state["마지막"].startswith("2026-11-18T09")          # 예전 칸은 그대로
    # 닷새 뒤 같은 조건: 지난번(11-18 09:00) 하루 전부터만 Outlook 을 읽고, 그 앞은 보관함에서 가져온다
    later_now = NOW + timedelta(days=5)
    start, basis = outlook.start_basis(tmp_path, c, later_now)
    assert basis == "지난번 이후" and start == datetime(2026, 11, 17, 9, 0, tzinfo=KST)
    ns = _ns(items + [later])
    ids2, total2 = outlook.find_in_outlook(tmp_path, ns, c, later_now)
    assert total2 == 2 and ids2[1] == ids1[0] and len(ids2) == 2
    assert ns.folders[6].Items.visited == 3                     # 11-23 · 11-18 · (11-10 에서 멈춤)
    assert old.saved == [old.saved[0]]                          # 오래된 메일은 Outlook 에서 다시 꺼내지 않음


def test_since_last_not_used_for_other_criteria_or_incomplete_runs(tmp_path, monkeypatch):
    a = FakeItem(1, datetime(2026, 10, 20, 9, 0), subject="PO 88 예전")
    b = FakeItem(2, _day(18), subject="PO 77")
    items = [a, b] + [FakeItem(10 + i, _day(17, 9 + i), subject="PO 77 또") for i in range(3)]
    _registry_reader(monkeypatch, items)
    outlook.find_in_outlook(tmp_path, _ns(items), Criteria(po=["77"]), NOW)
    later = NOW + timedelta(days=2)
    # 다른 조건(PO 88)은 지난번에 보관하지 않은 예전 메일이 있을 수 있어 90일을 다 본다
    assert outlook.start_basis(tmp_path, Criteria(po=["88"]), later)[1] == "90일"
    ids, total = outlook.find_in_outlook(tmp_path, _ns(items), Criteria(po=["88"]), later)
    assert total == 1 and len(ids) == 1
    # 조건 글자의 대소문자 · 순서가 달라도 같은 조건
    assert outlook.start_basis(tmp_path, Criteria(po=["77 "]), later)[1] == "지난번 이후"
    # 맞은 것이 limit 보다 많아 다 보관하지 못했으면 다음에도 90일
    outlook.find_in_outlook(tmp_path, _ns(items), Criteria(words=["또"], limit=2), NOW)
    assert outlook.start_basis(tmp_path, Criteria(words=["또"]), later)[1] == "90일"
    # 날짜를 주면 날짜 지정
    assert outlook.start_basis(tmp_path, Criteria(po=["77"], since=date(2026, 11, 1)), later)[1] == "날짜 지정"
    assert outlook.start_basis(tmp_path, Criteria(po=["77"], until=date(2026, 11, 30)), later)[1] == "90일"


def test_since_last_ignores_broken_or_future_state(tmp_path):
    path = mail_root(tmp_path) / OUTLOOK_STATE
    path.parent.mkdir(parents=True)
    path.write_text("{깨짐", encoding="utf-8")
    assert outlook.start_basis(tmp_path, Criteria(po=["77"]), NOW)[1] == "90일"
    key = outlook._state_key(Criteria(po=["77"]))
    path.write_text(json.dumps({"조건별": {key: {"마지막": "2027-01-01T00:00:00+09:00", "완전": True}}}),
                    encoding="utf-8")
    assert outlook.start_basis(tmp_path, Criteria(po=["77"]), NOW)[1] == "90일"
    path.write_text(json.dumps({"조건별": {key: {"마지막": "2026-05-01T00:00:00+09:00", "완전": True}}}),
                    encoding="utf-8")   # 90일보다 오래됨
    assert outlook.start_basis(tmp_path, Criteria(po=["77"]), NOW)[1] == "90일"


def test_cli_mail_find_outlook_reports_start_basis(tmp_path, monkeypatch, capsys):
    from workroom import __main__ as cli
    ns = FakeNS(_items(2, start=datetime.now() - timedelta(hours=1)), [])
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    monkeypatch.setattr(outlook, "connect", lambda factory=None: ns)
    assert cli.main(["mail-find", "--outlook"]) == 0
    echo = json.loads(capsys.readouterr().out.splitlines()[1])["조건"]
    assert echo["시작 기준"] == "90일" and re.fullmatch(r"\d{4}-\d\d-\d\d \d\d:\d\d", echo["시작"])
    assert cli.main(["mail-find", "--outlook"]) == 0
    assert json.loads(capsys.readouterr().out.splitlines()[1])["조건"]["시작 기준"] == "지난번 이후"
    assert cli.main(["mail-find", "--outlook", "--since", "2026-11-01"]) == 0
    echo = json.loads(capsys.readouterr().out.splitlines()[1])["조건"]
    assert echo["시작 기준"] == "날짜 지정" and echo["시작"] == "2026-11-01 00:00"
    assert cli.main(["mail-find"]) == 0                       # 보관함 찾기에는 시작 기준이 없다
    assert "시작 기준" not in json.loads(capsys.readouterr().out.splitlines()[1])["조건"]
