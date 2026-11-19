"""mail-today: 오늘 할 일 모아 보기 엑셀 시험. 가짜 ACME 자료만 쓴다."""
import json
from datetime import date, datetime
from decimal import Decimal

import openpyxl
import pytest

from workroom import __main__ as cli
from workroom.mail import ISSUES, STORE, TODAY, mail_root
from workroom.mail.issue import save_issue
from workroom.mail.parse import KST
from workroom.mail.settings import ensure_mail_folders
from workroom.mail.today import SHEETS, TodayError, build_today
from workroom.po_ledger import LedgerRow, update_ledger


@pytest.fixture(autouse=True)
def _looks_like_data_folder(tmp_path):
    """tmp_path 를 설치한 자료 폴더처럼(검증2 G3: 메일 명령은 작업실 자료 폴더에서만 메일 폴더를 만든다)."""
    (tmp_path / "PO입력").mkdir(exist_ok=True)


TODAY_D = date(2026, 11, 19)
NOW = datetime(2026, 11, 19, 10, 0, tzinfo=KST)


def put_mail(data, mid):
    d = mail_root(data) / STORE / mid
    d.mkdir(parents=True, exist_ok=True)
    (d / "meta.json").write_text(json.dumps({"메일ID": mid}, ensure_ascii=False), encoding="utf-8")


def note(iid="PO4500001234-ACME", po="4500001234", **over):
    n = {
        "이슈ID": iid, "제목": "납기 문의", "PO번호들": [po], "고객": "ACME", "상대": "고객",
        "찾은 조건": "보낸 회사 ACME", "읽은 메일": ["m1"],
        "지금 상황": ["a", "b", "c"], "핵심": "공장 승인이 안 보임",
        "상태": {po: {"시스템 입력": {"값": "✔", "근거메일": ["m1"], "메모": ""},
                     "공장 승인": {"값": "?", "근거메일": [], "메모": ""},
                     "납기 회신": {"값": "-", "근거메일": [], "메모": ""}}},
        "다음 할 일": [{"순서": 1, "언제": "2026-11-18", "누구에게": "공장", "무엇을": "승인 여부 묻기",
                       "초안 번호": "A", "추정": False}],
        "follow-up": [], "초안": [{"번호": "A", "받는 사람": "f@factory.example", "제목": "Status", "본문": "Hello\nbye"}],
        "빠진 첨부": [],
    }
    n.update(over)
    return n


def ledger_row(po="4500001234", line=1, ordered="10", shipped="6", tp="TP-1"):
    return LedgerRow(po, "ACME", date(2026, 11, 1), line, "VTS-1", "", "", Decimal(ordered), Decimal(shipped),
                     Decimal(ordered) - Decimal(shipped), tp, "", "키인_x.xlsx", "", "진행 중")


@pytest.fixture
def data(tmp_path):
    ensure_mail_folders(tmp_path)
    for m in ("m1", "m2", "m3"):
        put_mail(tmp_path, m)
    return tmp_path


def sheet(path, name):
    ws = openpyxl.load_workbook(path)[name]
    return [[c for c in row] for row in ws.iter_rows(values_only=True)]


def test_sheet_order_and_headers(data):
    save_issue(data, note(), NOW)
    p = build_today(data, TODAY_D, NOW)
    assert p == mail_root(data) / TODAY / "업무정리_2026-11-19.xlsx"
    wb = openpyxl.load_workbook(p)
    assert wb.sheetnames == ["오늘 할 일", "① 답할 메일", "② PO 진행", "③ 공장 문의", "④ 빠진 첨부", "이슈 목록"]
    assert tuple(wb.sheetnames) == SHEETS
    assert [c.value for c in wb["② PO 진행"][1]] == ["PO번호", "고객", "PO 받음", "시스템 입력", "공장 승인", "TP", "출하",
                                                    "납기 회신", "고객 문의 대기", "다음 할 일", "근거 메일", "비고"]
    assert [c.value for c in wb["오늘 할 일"][1]] == ["날짜", "지난 날 수", "이슈", "누구에게", "무엇을", "초안", "추정", "번호"]


def test_no_formulas_all_text(data):
    save_issue(data, note(), NOW)
    wb = openpyxl.load_workbook(build_today(data, TODAY_D, NOW))
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                assert c.value is None or isinstance(c.value, str)
                assert not (isinstance(c.value, str) and c.value.startswith("="))


def test_due_and_overdue_actions_first(data):
    a = note("A1", "4500000001", **{"다음 할 일": [
        {"순서": 1, "언제": "2026-11-19", "누구에게": "공장", "무엇을": "오늘 일", "추정": False},
        {"순서": 2, "언제": "2026-11-15", "누구에게": "고객", "무엇을": "묵은 일", "추정": True},
        {"순서": 3, "언제": "2026-11-23", "누구에게": "사내", "무엇을": "곧 일", "추정": False},
        {"순서": 4, "언제": "2026-12-30", "누구에게": "사내", "무엇을": "먼 일", "추정": False}],
        "초안": []})
    save_issue(data, a, NOW)
    rows = sheet(build_today(data, TODAY_D, NOW), "오늘 할 일")
    texts = [r[4] for r in rows[1:] if r[4]]
    assert texts[:2] == ["묵은 일", "오늘 일"]
    assert rows[1][:2] == ["2026-11-15", "4"] and rows[1][6] == "추정"
    assert "곧 일" in texts and "먼 일" not in texts
    assert texts.index("곧 일") > texts.index("오늘 일")
    assert any(r[0] and "곧 할 일" in r[0] for r in rows)


def test_followup_included(data):
    save_issue(data, note(**{"follow-up": [{"날짜": "2026-11-17", "무엇을": "재촉", "대상": "공장"}]}), NOW)
    rows = sheet(build_today(data, TODAY_D, NOW), "오늘 할 일")
    assert any(r[4] == "재촉" and r[3] == "공장" and r[1] == "2" for r in rows)


def test_po_row_merges_ledger_and_latest_issue(data):
    save_issue(data, note("OLD", "4500001234", **{"상태": {"4500001234": {
        "공장 승인": {"값": "?", "근거메일": [], "메모": ""}}}}), datetime(2026, 11, 10, 9, 0, tzinfo=KST))
    save_issue(data, note("NEW", "4500001234"), NOW)
    update_ledger(data, NOW, lambda old: old + [ledger_row(line=1), ledger_row(line=2, ordered="4", shipped="0", tp="")])
    rows = sheet(build_today(data, TODAY_D, NOW), "② PO 진행")
    assert len(rows) == 2
    r = dict(zip(rows[0], rows[1]))
    assert r["PO번호"] == "4500001234" and r["고객"] == "ACME" and r["PO 받음"] == "✔"
    assert r["시스템 입력"] == "✔" and r["공장 승인"] == "?" and r["납기 회신"] == "-"
    assert r["TP"] == "TP-1" and r["출하"] == "6 / 10 · 0 / 4"
    assert "m1" in r["근거 메일"] and "승인 여부 묻기" in r["다음 할 일"]
    assert not r["비고"]


def test_po_not_in_ledger_marked(data):
    save_issue(data, note(), NOW)
    rows = sheet(build_today(data, TODAY_D, NOW), "② PO 진행")
    r = dict(zip(rows[0], rows[1]))
    assert r["비고"] == "PO누적에 없음(확인 필요)" and not r["PO 받음"] and r["시스템 입력"] == "✔"


def test_reply_factory_missing_and_list_sheets(data):
    save_issue(data, note("R1", "4500000002", **{
        "다음 할 일": [{"순서": 1, "언제": "2026-11-19", "누구에게": "고객", "무엇을": "납기 회신하기", "추정": False}],
        "빠진 첨부": [{"파일": "견적.pdf", "메일": "m1"}], "초안": []}), NOW)
    save_issue(data, note("F1", "4500000003", **{"상대": "공장"}), NOW)
    p = build_today(data, TODAY_D, NOW)
    reply = sheet(p, "① 답할 메일")
    assert reply[0] == ["이슈", "상대", "핵심", "기다린 날", "근거 메일"]
    assert [r[0] for r in reply[1:]] == ["R1"]
    fac = sheet(p, "③ 공장 문의")
    assert any("f@factory.example" in (r[0] or "") and r[3] == "Status" and r[4] == "Hello" for r in fac[1:])
    miss = sheet(p, "④ 빠진 첨부")
    assert any(r[0] == "R1" and "견적.pdf" in r[1] for r in miss[1:])
    issues = sheet(p, "이슈 목록")
    assert issues[0] == ["이슈ID", "제목", "상대", "정리일시", "오래됨"]
    assert {r[0] for r in issues[1:]} == {"R1", "F1"}


def test_old_issue_flagged_and_archive_ignored(data):
    save_issue(data, note(), datetime(2026, 11, 1, 9, 0, tzinfo=KST))
    save_issue(data, note(), datetime(2026, 11, 2, 9, 0, tzinfo=KST))   # 앞 판은 지난판으로 감
    issues = sheet(build_today(data, TODAY_D, NOW), "이슈 목록")
    assert len(issues) == 2 and issues[1][4] == "✔"


def test_locked_file_changes_nothing(data, monkeypatch):
    save_issue(data, note(), NOW)
    p = build_today(data, TODAY_D, NOW)
    before = p.read_bytes()
    monkeypatch.setattr("workroom.mail.today.is_locked", lambda path: True)
    with pytest.raises(TodayError) as e:
        build_today(data, TODAY_D, datetime(2026, 11, 19, 11, 0, tzinfo=KST))
    assert "닫고 다시" in str(e.value)
    assert p.read_bytes() == before
    assert not list(p.parent.glob("*.tmp")) and not list(p.parent.glob("~*"))


FIXED = datetime(2026, 11, 20, 10, 0, tzinfo=KST)


def test_cli_mail_today_prints_top_actions(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    monkeypatch.setattr("workroom.mail.today.now_kst", lambda: FIXED)
    ensure_mail_folders(tmp_path)
    put_mail(tmp_path, "m1")
    save_issue(tmp_path, note(), NOW)
    code = cli.main(["--repo", str(tmp_path), "mail-today"])
    out = capsys.readouterr().out.splitlines()
    assert code == 0
    assert out[0].startswith("결과: 만듦 ") and out[0].endswith("업무정리_2026-11-20.xlsx")
    assert out[1] == "오늘 할 일 1건"
    assert out[2] == "- 2026-11-18 · PO4500001234-ACME 1번 · 공장 · 승인 여부 묻기"


def test_cli_locked_prints_message(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    monkeypatch.setattr("workroom.mail.today.is_locked", lambda path: True)
    monkeypatch.setattr("workroom.mail.today.now_kst", lambda: FIXED)
    ensure_mail_folders(tmp_path)
    p = mail_root(tmp_path) / TODAY / "업무정리_2026-11-20.xlsx"
    p.write_bytes(b"x")
    code = cli.main(["--repo", str(tmp_path), "mail-today"])
    assert code == 1 and "닫고 다시" in capsys.readouterr().out


def test_naive_timestamp_treated_as_kst(data):
    p = mail_root(data) / ISSUES / "N1.json"
    n = note("N1")
    n["정리일시"] = "2026-11-01T09:00:00"    # 시간대 없음
    p.write_text(json.dumps(n, ensure_ascii=False), encoding="utf-8")
    issues = sheet(build_today(data, TODAY_D, NOW), "이슈 목록")
    assert issues[1][0] == "N1" and issues[1][4] == "✔"


def test_malformed_notes_are_skipped(data):
    folder = mail_root(data) / ISSUES
    (folder / "broken.json").write_text("{not json", encoding="utf-8")
    bad = note("BAD", **{"다음 할 일": [{"순서": 1, "무엇을": "언제 없음"}, "문자열", None,
                                    {"순서": 2, "언제": "2026-11-19", "누구에게": "공장", "무엇을": "남는 일"}],
                         "follow-up": "목록 아님", "초안": {"번호": "A"}, "빠진 첨부": "목록 아님", "PO번호들": "문자열"})
    bad["정리일시"] = "2026-11-19T09:00:00+09:00"
    (folder / "BAD.json").write_text(json.dumps(bad, ensure_ascii=False), encoding="utf-8")
    p = build_today(data, TODAY_D, NOW)
    rows = sheet(p, "오늘 할 일")
    assert [r[4] for r in rows[1:] if r[4]] == ["남는 일"]
    assert sheet(p, "③ 공장 문의")[1:] == [] and sheet(p, "④ 빠진 첨부")[1:] == []


def test_deep_json_and_stray_files_ignored(data):
    folder = mail_root(data) / ISSUES
    save_issue(data, note("GOOD"), NOW)
    (folder / "deep.json").write_text("[" * 100000, encoding="utf-8")
    (folder / "copy.json").write_text((folder / "GOOD.json").read_text(encoding="utf-8"), encoding="utf-8")   # 이름이 다른 사본
    nodate = note("NODATE")
    (folder / "NODATE.json").write_text(json.dumps(nodate, ensure_ascii=False), encoding="utf-8")   # 정리일시 없음
    p = build_today(data, TODAY_D, NOW)
    assert [r[0] for r in sheet(p, "이슈 목록")[1:]] == ["GOOD"]
    assert len([r for r in sheet(p, "오늘 할 일")[1:] if r[4] == "승인 여부 묻기"]) == 1


def test_wrong_typed_values_and_bad_timestamp(data):
    bad = note("ODD", **{"다음 할 일": 5, "초안": 3, "follow-up": True})
    bad["정리일시"] = "어제"
    (mail_root(data) / ISSUES / "ODD.json").write_text(json.dumps(bad, ensure_ascii=False), encoding="utf-8")
    issues = sheet(build_today(data, TODAY_D, NOW), "이슈 목록")
    assert issues[1][0] == "ODD" and issues[1][3] == "어제" and not issues[1][4]


# ---- 최종 고침 B: ① · ③ 가르기(I-1) · 끝난 일(I-9) · 단계 칸(M-7) ----
from workroom.mail.issue import mark_done


def put_meta(data, mid, sent, addr):
    d = mail_root(data) / STORE / mid
    d.mkdir(parents=True, exist_ok=True)
    (d / "meta.json").write_text(json.dumps({"메일ID": mid, "보낸시각": sent, "보낸사람": {"이름": "", "주소": addr}},
                                            ensure_ascii=False), encoding="utf-8")


def set_settings(data, text):
    (mail_root(data) / "메일설정.yaml").write_text(text, encoding="utf-8")


def test_skill_like_notes_fill_reply_and_factory_sheets(data):
    set_settings(data, "내 주소: me@acme.example\n회사:\n  Alpha: [alpha.example]\n  BETA: [beta.example]\n공장: Alpha\n")
    put_meta(data, "c1", "2026-11-16T09:00:00+09:00", "buyer@beta.example")
    save_issue(data, note("C1", "4500000011", **{"상대": "고객", "읽은 메일": ["c1"], "초안": [
        {"번호": "A", "받는 사람": "공장 담당자", "제목": "Approval?", "본문": "Dear John\nPlease"},
        {"번호": "B", "받는 사람": "고객 구매 담당", "제목": "Update", "본문": "Dear buyer"},
        {"번호": "C", "받는 사람": "x@alpha.example", "제목": "Ship date", "본문": "Hi"}],
        "다음 할 일": [
            {"순서": 1, "언제": "2026-11-19", "누구에게": "공장 담당자", "무엇을": "승인 여부 묻기", "초안 번호": "A"},
            {"순서": 2, "언제": "2026-11-19", "누구에게": "고객 구매 담당", "무엇을": "중간 답장 보내기", "초안 번호": "B"}]}),
        NOW)
    save_issue(data, note("S1", "4500000012", **{"상대": "사내", "초안": [], "다음 할 일": [
        {"순서": 1, "언제": "2026-11-19", "누구에게": "사내 영업", "무엇을": "회신 내용 공유"}]}), NOW)
    p = build_today(data, TODAY_D, NOW)
    reply = sheet(p, "① 답할 메일")
    assert [r[0] for r in reply[1:]] == ["C1"]
    assert reply[1][3] == "3"                         # 11-16 고객 메일 → 오늘 11-19 에 다시 셈
    fac = sheet(p, "③ 공장 문의")
    assert sorted(r[2] for r in fac[1:]) == ["A", "C"]      # 고객 구매 담당에게 가는 B 는 빠짐


def test_waiting_days_recomputed_not_stored(data):
    set_settings(data, "내 주소: me@acme.example\n")
    put_meta(data, "c1", "2026-11-10T09:00:00+09:00", "buyer@beta.example")
    save_issue(data, note("C2", "4500000013", **{"읽은 메일": ["c1"], "기다린날": 1, "우리차례": "모름",
                                                  "다음 할 일": [{"순서": 1, "언제": "2026-11-19", "누구에게": "John",
                                                                 "무엇을": "reply with ETA"}], "초안": []}), NOW)
    reply = sheet(build_today(data, TODAY_D, NOW), "① 답할 메일")
    assert reply[1][0] == "C2" and reply[1][3] == "9"         # 저장된 1 이 아니라 지금 셈


def test_our_turn_flag_must_be_true_not_truthy_string(data):
    save_issue(data, note("T1", "4500000014", **{"우리차례": "회신 여부 모름(보낸 메일 없음)", "상대": "기타",
                                                  "초안": [], "다음 할 일": [{"순서": 1, "언제": "2026-11-30",
                                                                             "누구에게": "사내", "무엇을": "정리"}]}), NOW)
    save_issue(data, note("T2", "4500000015", **{"우리차례": True, "상대": "기타", "초안": [],
                                                  "다음 할 일": [{"순서": 1, "언제": "2026-11-30",
                                                                 "누구에게": "사내", "무엇을": "정리"}]}), NOW)
    reply = sheet(build_today(data, TODAY_D, NOW), "① 답할 메일")
    assert [r[0] for r in reply[1:]] == ["T2"]


def test_done_items_excluded_everywhere(data):
    save_issue(data, note("D1", "4500000016", **{
        "다음 할 일": [{"순서": 1, "언제": "2026-11-18", "누구에게": "고객", "무엇을": "납기 회신하기"},
                     {"순서": 2, "언제": "2026-11-19", "누구에게": "사내", "무엇을": "남은 일"}],
        "follow-up": [{"날짜": "2026-11-17", "무엇을": "재촉", "대상": "공장"}], "초안": []}), NOW)
    mark_done(data, "D1", ["1", "F1"], NOW)
    p = build_today(data, TODAY_D, NOW)
    texts = [r[4] for r in sheet(p, "오늘 할 일")[1:] if r[4]]
    assert texts == ["남은 일"]
    assert [r[0] for r in sheet(p, "① 답할 메일")[1:]] == []
    rows = sheet(p, "② PO 진행")
    assert "남은 일" in dict(zip(rows[0], rows[1]))["다음 할 일"]


def test_po_stage_columns_follow_settings(data):
    set_settings(data, "단계: [시스템 입력, 공장 승인, 선적 서류]\n")
    save_issue(data, note("P1", "4500000017", **{"상태": {"4500000017": {
        "선적 서류": {"값": "?", "근거메일": [], "메모": ""}}}}), NOW)
    rows = sheet(build_today(data, TODAY_D, NOW), "② PO 진행")
    assert rows[0] == ["PO번호", "고객", "PO 받음", "시스템 입력", "공장 승인", "TP", "출하", "선적 서류",
                       "다음 할 일", "근거 메일", "비고"]
    assert dict(zip(rows[0], rows[1]))["선적 서류"] == "?"


def test_cli_top_lines_newest_due_first_with_numbers(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    monkeypatch.setattr("workroom.mail.today.now_kst", lambda: FIXED)
    ensure_mail_folders(tmp_path)
    put_mail(tmp_path, "m1")
    save_issue(tmp_path, note(**{"다음 할 일": [
        {"순서": 1, "언제": "2026-11-12", "누구에게": "공장", "무엇을": "오래된 일"},
        {"순서": 2, "언제": "2026-11-20", "누구에게": "고객", "무엇을": "오늘 일"}],
        "follow-up": [{"날짜": "2026-11-18", "무엇을": "재촉", "대상": "공장"}], "초안": []}), NOW)
    assert cli.main(["--repo", str(tmp_path), "mail-today"]) == 0
    out = capsys.readouterr().out.splitlines()
    assert out[1] == "오늘 할 일 3건"
    assert out[2:5] == ["- 2026-11-20 · PO4500001234-ACME 2번 · 고객 · 오늘 일",
                        "- 2026-11-18 · PO4500001234-ACME F1번 · 공장 · 재촉",
                        "- 2026-11-12 · PO4500001234-ACME 1번 · 공장 · 오래된 일"]
    rows = sheet(mail_root(tmp_path) / TODAY / "업무정리_2026-11-20.xlsx", "오늘 할 일")
    assert [r[4] for r in rows[1:4]] == ["오래된 일", "재촉", "오늘 일"]     # 엑셀은 오래된 것부터


# ---- 최종 고침 B2: 기다리기 · 재촉은 답이 아님 · 고객/공장 일이 다 끝나면 다시 센 우리차례를 쓰지 않음 ----
def test_waiting_or_chasing_is_not_a_reply(data):
    save_issue(data, note("W1", "4500000021", **{"초안": [], "다음 할 일": [
        {"순서": 1, "언제": "2026-11-19", "누구에게": "고객", "무엇을": "회신 기다리기"},
        {"순서": 2, "언제": "2026-11-19", "누구에게": "공장", "무엇을": "답 없으면 재촉"},
        {"순서": 3, "언제": "2026-11-19", "누구에게": "factory", "무엇을": "wait for reply"},
        {"순서": 4, "언제": "2026-11-19", "누구에게": "customer", "무엇을": "follow up on reply"}]}), NOW)
    assert sheet(build_today(data, TODAY_D, NOW), "① 답할 메일")[1:] == []


def test_recomputed_turn_ignored_when_all_partner_actions_done(data):
    set_settings(data, "내 주소: me@acme.example\n")
    put_meta(data, "s0", "2026-11-15T09:00:00+09:00", "me@acme.example")
    put_meta(data, "c1", "2026-11-16T09:00:00+09:00", "buyer@beta.example")   # 바깥 메일 뒤에 내 메일 없음 → 우리 차례
    save_issue(data, note("U1", "4500000022", **{"읽은 메일": ["s0", "c1"], "초안": [], "다음 할 일": [
        {"순서": 1, "언제": "2026-11-19", "누구에게": "고객", "무엇을": "견적 보내기"},
        {"순서": 2, "언제": "2026-11-19", "누구에게": "사내", "무엇을": "보고"}]}), NOW)
    assert [r[0] for r in sheet(build_today(data, TODAY_D, NOW), "① 답할 메일")[1:]] == ["U1"]
    mark_done(data, "U1", ["1"], NOW)
    assert sheet(build_today(data, TODAY_D, datetime(2026, 11, 19, 11, 0, tzinfo=KST)), "① 답할 메일")[1:] == []
