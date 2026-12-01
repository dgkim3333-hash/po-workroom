"""변이 시험(일부러 방어를 망가뜨려 보기)에서 기존 시험이 잡지 못한 방어를 지키는 시험.

각 시험 위의 주석은 어떤 변이를 잡는지 적는다(.superpowers/verify2/1-mutation.md 의 변이 번호).
가짜 자료(ACME)만 쓴다.
"""
import ast
from datetime import datetime
from pathlib import Path

import pytest

from tests.helpers import D, ex_good
from tests.test_cli import run
from tests.test_customer_pl import sheet2
from tests.test_factory_docs import F1, F2, _raise_for_po_b, _two_pos, ci_json, fake_cidn, ready, records
from tests.test_ledger_sync import NOW as SYNC_NOW, fake_excel_cidn, lrow as ledger_row, processed, write_ship
from tests.test_mail_store import NOW as MAIL_NOW, make as make_mail
from tests.test_process import NOW as PO_NOW, put_po, work  # noqa: F401  (work 는 시험 도구)
from tests.test_tc_history import HEAD, NOW as HISTORY_NOW, put_history
from tests.test_tp import put_codes, put_tp, tp_records
from workroom.cidn import SHIP_FILE, CidnError, build_plan, make_cidn
from workroom.compute import check
from workroom.factory_docs import FACTORY_RECORD, FactoryDocError, mark_by_hand
from workroom.customer_pl import PlError, PlRow, write_pl
from workroom.factory_docs import Totals
from workroom.mail.store import store_mail
from workroom.extraction import Line
from workroom.po_ledger import read_ledger, resync_po, update_ledger
from workroom.process import process_one
from workroom.tc_history import HistoryError, register_po
from workroom.tp import TP_RECORD, WAIT
from workroom.mail import mail_root
from workroom.mail.issue import IssueError, mark_done
from workroom.mail.today import all_actions


# M05: 검산이 「수량 × 단가 = 금액」을 반올림해 견주면 1센트 미만 차이가 빠져나간다.
def test_check_flags_sub_cent_difference_between_qty_times_price_and_amount():
    ex = ex_good(lines=[Line(1, "VTS-CDU-300", "Coolant unit", D("3"), D("0.333"), D("1.00"))], total=D("1.00"))
    assert any("수량 × 단가" in r for r in check(ex))
    ex = ex_good(lines=[Line(1, "VTS-CDU-300", "Coolant unit", D("1"), D("9875.001"), D("9875.00"))], total=D("9875.00"))
    assert any("수량 × 단가" in r for r in check(ex))


# O03 · O05: outlook.py 의 AST 검사는 `item.Delete()` 같은 점(.) 호출만 본다.
# getattr(item, "Delete")() 나 목록에 없는 COM 동작(SendAndReceive 등)은 빠져나가므로,
# outlook.py 가 부르는 메서드를 읽기 전용 COM 동작 + 흔한 파이썬 메서드 목록으로 묶는다.
# 새 COM 동작을 더해야 하면 그것이 메일함을 바꾸지 않는지 확인한 뒤 _OUTLOOK_COM_CALLS 에 더한다.
_OUTLOOK_COM_CALLS = {"Dispatch", "GetNamespace", "GetDefaultFolder", "GetExchangeUser", "GetFirst", "GetNext", "GetProperty",
                      "SaveAs", "Sort"}   # 읽기 전용 COM 동작
# 파이썬 · 표준 라이브러리에서 흔히 쓰는 메서드(글자 · 목록 · 사전 · 경로 · 날짜 · json · 힙 · 임시 폴더). COM 메서드 이름과 겹치지 않는다
_PY_CALLS = {
    "append", "extend", "insert", "pop", "sort", "index", "get", "setdefault", "items", "keys", "values",
    "update", "add", "discard", "split", "rsplit", "strip", "lstrip", "rstrip", "lower", "upper", "casefold", "startswith",
    "endswith", "replace", "join", "format", "partition", "rpartition", "encode", "decode", "find", "isoformat",
    "fromisoformat", "astimezone", "combine", "date", "time", "now", "strftime", "strptime", "timestamp", "dumps", "loads",
    "heappush", "heappop", "mkdir", "mkdtemp", "rmdir", "rmtree", "unlink", "exists", "is_file", "is_dir", "read_text",
    "write_text", "read_bytes", "write_bytes", "with_name", "with_suffix", "iterdir", "glob", "resolve", "group", "match",
    "search", "fullmatch", "sub",
}
_OUTLOOK_CALLS = _OUTLOOK_COM_CALLS | _PY_CALLS
_OUTLOOK_GETATTR = {"SenderEmailAddress", "SenderEmailType", "SenderName", "Subject", "To", "CC", "Body", "Address", "Name"}


def _outlook_tree():
    from workroom.mail import outlook
    return ast.parse(Path(outlook.__file__).read_text(encoding="utf-8"))


def test_outlook_calls_only_known_read_only_methods():
    called = {n.func.attr for n in ast.walk(_outlook_tree())
              if isinstance(n, ast.Call) and isinstance(n.func, ast.Attribute)}
    assert called <= _OUTLOOK_CALLS, f"outlook.py 에 새 메서드 호출: {sorted(called - _OUTLOOK_CALLS)}"


def test_outlook_never_reaches_attributes_by_name():
    for n in ast.walk(_outlook_tree()):
        if isinstance(n, ast.Call) and isinstance(n.func, ast.Name) and n.func.id in ("setattr", "delattr", "getattr"):
            assert n.func.id == "getattr", f"outlook.py 가 {n.func.id} 를 씁니다"
            name = n.args[1]
            if isinstance(name, ast.Constant):
                assert name.value in _OUTLOOK_GETATTR, f"outlook.py 가 getattr 로 '{name.value}' 를 읽습니다"
            else:
                assert isinstance(name, ast.Name) and name.id == "prop", "outlook.py 가 getattr 에 모르는 이름을 씁니다"


# M10: 고객 CI 의 합계(공급가액 + 부가세)가 유효 15자리를 넘으면 엑셀에 정확히 담을 수 없으니 멈춰야 한다.
def test_cidn_plan_refuses_total_over_fifteen_digits():
    ex = ex_good(lines=[Line(1, "VTS-CDU-300", "Coolant unit", D("3"), D("1234567890123.45"), D("3703703670370.35"))],
                 total=D("3703703670370.35"))
    with pytest.raises(CidnError, match="15자리"):
        build_plan(ex, {}, None, D("10"))


# L05: tp-apply 는 TP기록.csv 가 엑셀에 열려 있으면 키인 파일 · PO누적을 고치기 전에 멈춰야 한다.
def test_tp_apply_locked_tp_record_changes_nothing(work, capsys, monkeypatch):
    repo, data = work
    put_codes(data)
    process_one(repo, put_po(data)[1], PO_NOW)
    keyin = data / "키인파일출력" / "키인_PO-1001.xlsx"
    before = keyin.read_bytes()
    _, tpjs = put_tp(data)
    monkeypatch.setattr("workroom.tp.is_locked", lambda p: Path(p).name == TP_RECORD)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert code == 1 and TP_RECORD in out and "열려" in out
    assert keyin.read_bytes() == before
    assert {r.tp for r in read_ledger(data)} == {""} and tp_records(data) == []


# M12: 고객 PL 의 숫자 칸도 유효 15자리를 넘으면 쓰지 않고 멈춰야 한다(파일도 남기지 않음).
def test_write_pl_refuses_number_over_fifteen_digits(tmp_path):
    path = tmp_path / "PL.xlsx"
    big = [PlRow("FG1", "", None, None, None, D("0.5"), D("1234567890.123456"), D("12346"))]
    with pytest.raises(PlError, match="15자리"):
        write_pl(path, sheet2(rows=big, totals=Totals(1, D("0.5"), D("1234567890.123456"), D("12346"))))
    assert not path.exists()


# D06: 같은 메일인지는 Message-ID 로 가른다. 본문을 다르게 읽어도(.eml · .msg · Outlook) 한 통이고,
# 내용이 같아도 Message-ID 가 다르면 다른 메일이다.
def test_message_id_decides_same_mail_not_content(tmp_path):
    first, new1 = store_mail(tmp_path, make_mail(), MAIL_NOW)
    again, new2 = store_mail(tmp_path, make_mail(body="다르게 읽힌 본문", source="a.msg"), MAIL_NOW)
    assert new1 is True and (again, new2) == (first, False)
    other, new3 = store_mail(tmp_path, make_mail(message_id="<other@acme.example>"), MAIL_NOW)
    assert new3 is True and other != first


# M27: PO누적의 출하 · 남은 수량은 출하기록의 수량 글자 그대로(소수도) 더해야 한다.
def test_resync_keeps_fractional_shipped_quantity_exact(tmp_path):
    update_ledger(tmp_path, SYNC_NOW, lambda old: old + [ledger_row("PO-1", 1, "A-1", "10.5")])
    write_ship(tmp_path, [("2026-11-15 10:00:00", "PO-1", "1", "A-1", "2.25", "x.xlsx"),
                          ("2026-11-16 10:00:00", "PO-1", "2", "A-1", "1.125", "y.xlsx")])
    resync_po(tmp_path, SYNC_NOW, "PO-1")
    row = read_ledger(tmp_path)[0]
    assert (row.shipped, row.left) == (D("3.375"), D("7.125"))


# L04: 기다리던 TP 를 PO 정리 때 넣을 때도 TP기록.csv 가 열려 있으면 넣지 않고 알려야 한다.
def test_waiting_tp_is_not_used_while_tp_record_is_open(work, capsys, monkeypatch):
    repo, data = work
    put_codes(data)
    _, tpjs = put_tp(data)
    run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    monkeypatch.setattr("workroom.tp.is_locked", lambda p: Path(p).name == TP_RECORD)
    outcome = process_one(repo, put_po(data)[1], datetime(2026, 11, 16, 11, 0, 0))
    assert outcome.status == "성공", outcome.reasons
    assert any(TP_RECORD in n and "열려" in n for n in outcome.notes)
    assert {r.tp for r in read_ledger(data)} == {""}
    assert [r["상태"] for r in tp_records(data)] == [WAIT]


# L07: factory-done 은 공장서류기록.csv 가 열려 있으면 아무것도 기록하지 않고 멈춰야 한다.
def test_factory_done_refuses_while_factory_record_is_open(work, monkeypatch):
    repo, data = work
    pdf = data / "Factory CIDN" / "ci.pdf"
    pdf.parent.mkdir(parents=True, exist_ok=True)
    pdf.write_bytes(b"%PDF fake factory ci")
    monkeypatch.setattr("workroom.factory_docs.is_locked", lambda p: Path(p).name == FACTORY_RECORD)
    with pytest.raises(FactoryDocError, match="열려"):
        mark_by_hand(repo, [pdf], PO_NOW)
    assert not (data / FACTORY_RECORD).exists()


# H04: T&C 이력에 같은 PO번호가 두 번 있으면 어느 것인지 몰라 등록하지 않아야 한다(PO누적 그대로).
def test_register_refuses_po_that_appears_twice_in_history(work):
    _, data = work
    rows = [HEAD,
            ["", None, "ACME", "ACME-PO-55", "THERMAL", None, "VTS-CDU-300", "", 97000, 0.03, None, None, 10, None, None, None, None, None],
            ["", None, "ACME", "ACME-PO-55", "THERMAL", None, "VTS-CDU-300", "", 29100, 0.03, None, None, 3, None, None, None, None, None]]
    put_history(data, rows)
    put_codes(data)
    with pytest.raises(HistoryError, match="여러 번"):
        register_po(data, "ACME-PO-55", HISTORY_NOW)
    assert read_ledger(data) == []


# I03: mail-done 의 이슈ID 는 파일 이름이 되므로 「..」 같은 경로 글자를 받지 않아야 한다(이슈 폴더 밖 파일을 고치지 않음).
def test_mail_done_refuses_issue_id_that_leaves_the_issue_folder(tmp_path):
    outside = mail_root(tmp_path) / "evil.json"
    outside.parent.mkdir(parents=True, exist_ok=True)
    (mail_root(tmp_path) / "이슈").mkdir(exist_ok=True)
    text = '{"이슈ID": "../evil", "다음 할 일": [{"순서": 1, "언제": "2026-11-19", "누구에게": "ACME", "무엇을": "회신"}]}'
    outside.write_text(text, encoding="utf-8")
    with pytest.raises(IssueError, match="모양"):
        mark_done(tmp_path, "../evil", [], datetime(2026, 11, 19, 10, 0))
    assert outside.read_text(encoding="utf-8") == text


# I09: 오늘 할 일에서 빼는 것은 「끝남: true」 뿐이다. 손으로 고친 메모의 "false" · 1 같은 값을 끝난 것으로 보지 않는다.
def test_today_treats_only_true_as_done():
    n = {"이슈ID": "ACME-1", "정리일시": "2026-11-19T10:00:00+09:00",
         "다음 할 일": [{"순서": 1, "언제": "2026-11-18", "누구에게": "ACME", "무엇을": "회신", "끝남": "false"}],
         "follow-up": [{"날짜": "2026-11-18", "무엇을": "확인", "대상": "ACME", "끝남": 1}]}
    assert [a["번호"] for a in all_actions([n])] == ["1", "F1"]


# L13: 손으로 만드는 CI · DN 은 출하기록.csv 가 엑셀에 열려 있으면 CI · DN 파일을 만들기 전에 멈춰야 한다.
def test_manual_cidn_refuses_while_ship_record_is_open(work, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    monkeypatch.setattr("workroom.cidn.is_locked", lambda p: Path(p).name == SHIP_FILE)
    with pytest.raises(CidnError, match="열려"):
        make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(6)}, SYNC_NOW)
    assert not (data / SHIP_FILE).exists() and list((data / "Factory CIDN출력").iterdir()) == []


# D04: 같은 공장 서류(같은 지문)가 한 번에 두 번 들어와도 한 번만 센다. 두 번 세면 같은 번호의 CI 두 장으로 보고
# 출하 수량을 두 배로 더한다.
def test_factory_apply_same_document_twice_counts_once(work, capsys, monkeypatch):
    repo, data = ready(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    _, js = ci_json(data, "4")
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js), str(js))
    assert code == 0, out
    assert calls == [("PO-1001", {"VTS-CDU-300": D("4")})]
    cdu = [r for r in read_ledger(data) if r.part == "VTS-CDU-300"][0]
    assert (cdu.shipped, cdu.left) == (D("4"), D("6"))


# F03: CI · DN 을 못 만든 PO 의 공장 서류도 그 PO 를 해 본 즉시 「확인필요」로 기록한다.
# 뒤 PO 에서 프로그램이 멈춰도(창 닫힘 등) 앞 서류의 실패 이유가 남아야 한다.
def test_factory_apply_records_failed_po_doc_before_a_later_crash(work, capsys, monkeypatch):
    repo, data = work
    _two_pos(data)
    fake_cidn(monkeypatch, [], fail={"PO-A"})
    _raise_for_po_b(monkeypatch, KeyboardInterrupt())
    _, a = ci_json(data, "5", name="a.pdf", number="N-A", code=F1)
    _, b = ci_json(data, "4", name="b.pdf", number="N-B", code=F2)
    with pytest.raises(KeyboardInterrupt):
        run(capsys, "--repo", str(repo), "factory-apply", str(a), str(b))
    got = [(r["원본파일"], r["상태"]) for r in records(data)]
    assert got == [("a.pdf", "확인필요")] and "엑셀이 없습니다" in records(data)[0]["사유"]
