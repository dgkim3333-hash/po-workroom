"""mail-note · mail-issue-of: 이슈 메모 검사 · 저장 시험. 가짜 ACME 자료만 쓴다."""
import copy
import json
from datetime import datetime
from pathlib import Path

import pytest

from workroom import __main__ as cli
from workroom.mail import ISSUES, STORE, mail_root
from workroom.mail.issue import check_issue, find_issue, save_issue
from workroom.mail.parse import KST
from workroom.mail.settings import ensure_mail_folders


@pytest.fixture(autouse=True)
def _looks_like_data_folder(tmp_path):
    """tmp_path 를 설치한 자료 폴더처럼(검증2 G3: 메일 명령은 작업실 자료 폴더에서만 메일 폴더를 만든다)."""
    (tmp_path / "PO입력").mkdir(exist_ok=True)


NOW = datetime(2026, 11, 19, 10, 0, tzinfo=KST)


def put_mail(data, mid):
    d = mail_root(data) / STORE / mid
    d.mkdir(parents=True, exist_ok=True)
    (d / "meta.json").write_text(json.dumps({"메일ID": mid}, ensure_ascii=False), encoding="utf-8")


def good(**over):
    note = {
        "이슈ID": "PO4500001234-ACME", "제목": "납기 문의", "PO번호들": ["4500001234"],
        "고객": "ACME", "상대": "고객", "찾은 조건": "보낸 회사 ACME · 12통",
        "읽은 메일": ["m1", "m2"],
        "지금 상황": ["고객이 PO 를 보냄", "시스템 입력 메일 있음", "공장 승인 없음"],
        "핵심": "공장 승인이 안 보임",
        "상태": {"4500001234": {"시스템 입력": {"값": "✔", "근거메일": ["m1"], "메모": "입력함"},
                               "공장 승인": {"값": "?", "근거메일": [], "메모": ""}}},
        "다음 할 일": [{"순서": 1, "언제": "2026-11-19", "누구에게": "공장", "무엇을": "승인 여부 묻기",
                       "초안 번호": "A", "추정": False}],
        "follow-up": [{"날짜": "2026-11-21", "무엇을": "재촉", "대상": "공장"}],
        "초안": [{"번호": "A", "받는 사람": "f@factory.example", "제목": "Status", "본문": "Hello"}],
        "빠진 첨부": [],
    }
    note.update(over)
    return note


def setup(tmp_path):
    ensure_mail_folders(tmp_path)
    for m in ("m1", "m2"):
        put_mail(tmp_path, m)


def test_good_note_saves(tmp_path):
    setup(tmp_path)
    assert check_issue(tmp_path, good()) == []
    p = save_issue(tmp_path, good(), NOW)
    assert p == mail_root(tmp_path) / ISSUES / "PO4500001234-ACME.json"
    saved = json.loads(p.read_text(encoding="utf-8"))
    assert saved["정리일시"] == "2026-11-19T10:00:00+09:00" and saved["제목"] == "납기 문의"


def test_situation_accepts_one_string_with_newlines(tmp_path):
    setup(tmp_path)
    assert check_issue(tmp_path, good(**{"지금 상황": "a\nb\n\nc"})) == []


def test_check_mark_without_evidence_rejected(tmp_path):
    setup(tmp_path)
    note = good()
    note["상태"]["4500001234"]["시스템 입력"]["근거메일"] = []
    problems = check_issue(tmp_path, note)
    assert any("시스템 입력" in p and "근거메일" in p for p in problems)


def test_unknown_evidence_mail_id_rejected(tmp_path):
    setup(tmp_path)
    note = good()
    note["상태"]["4500001234"]["시스템 입력"]["근거메일"] = ["nope"]
    assert any("nope" in p for p in check_issue(tmp_path, note))
    assert any("zzz" in p for p in check_issue(tmp_path, good(**{"읽은 메일": ["m1", "zzz"]})))


def test_bad_status_value_and_stage_rejected(tmp_path):
    setup(tmp_path)
    note = good()
    note["상태"]["4500001234"]["공장 승인"]["값"] = "OK"
    note["상태"]["4500001234"]["없는단계"] = {"값": "-", "근거메일": [], "메모": ""}
    problems = check_issue(tmp_path, note)
    assert any("공장 승인" in p and "✔ ? -" in p for p in problems)
    assert any("없는단계" in p for p in problems)


def test_situation_must_be_3_to_5_lines(tmp_path):
    setup(tmp_path)
    assert any("지금 상황" in p for p in check_issue(tmp_path, good(**{"지금 상황": ["a", "b"]})))
    assert any("지금 상황" in p for p in check_issue(tmp_path, good(**{"지금 상황": list("abcdef")})))
    assert check_issue(tmp_path, good(**{"지금 상황": list("abcde")})) == []


def test_next_action_needs_when_who_what(tmp_path):
    setup(tmp_path)
    bad = good(**{"다음 할 일": [{"순서": 1, "언제": "11/19", "누구에게": "", "무엇을": " "}]})
    problems = check_issue(tmp_path, bad)
    assert any("언제" in p for p in problems) and any("누구에게" in p for p in problems)
    assert any("무엇을" in p for p in problems)
    assert any("다음 할 일" in p for p in check_issue(tmp_path, good(**{"다음 할 일": []})))
    six = [good()["다음 할 일"][0]] * 6
    assert any("1~5" in p for p in check_issue(tmp_path, good(**{"다음 할 일": six})))


def test_draft_number_must_exist(tmp_path):
    setup(tmp_path)
    note = good()
    note["다음 할 일"][0]["초안 번호"] = "Z"
    assert any("초안 번호 Z" in p for p in check_issue(tmp_path, note))


def test_issue_id_must_be_safe_file_name(tmp_path):
    setup(tmp_path)
    for bad in ("..\\x", "a/b", "", "a b", "a.json"):
        assert any("이슈ID" in p for p in check_issue(tmp_path, good(이슈ID=bad))), bad
    assert check_issue(tmp_path, good(이슈ID="PO-1_가")) == []


def test_partner_must_be_known(tmp_path):
    setup(tmp_path)
    assert any("상대" in p for p in check_issue(tmp_path, good(상대="외계")))


def test_resave_keeps_old_version(tmp_path):
    setup(tmp_path)
    save_issue(tmp_path, good(핵심="처음"), NOW)
    save_issue(tmp_path, good(핵심="두번째"), NOW)
    folder = mail_root(tmp_path) / ISSUES
    now = json.loads((folder / "PO4500001234-ACME.json").read_text(encoding="utf-8"))
    assert now["핵심"] == "두번째"
    old = list((folder / "지난판").glob("PO4500001234-ACME_20261119-1000*.json"))
    assert len(old) == 1 and json.loads(old[0].read_text(encoding="utf-8"))["핵심"] == "처음"
    save_issue(tmp_path, good(핵심="세번째"), NOW)  # 같은 분이라도 앞 판을 덮지 않는다
    assert len(list((folder / "지난판").glob("*.json"))) == 2


def test_find_issue_by_po_and_mail_most_recent(tmp_path):
    setup(tmp_path)
    assert find_issue(tmp_path, ["m1"], ["4500001234"]) is None
    save_issue(tmp_path, good(이슈ID="A1", **{"PO번호들": ["111"], "읽은 메일": ["m1"]}), NOW)
    save_issue(tmp_path, good(이슈ID="B1", **{"PO번호들": ["222"], "읽은 메일": ["m2"]}),
               datetime(2026, 11, 20, 9, 0, tzinfo=KST))
    found = find_issue(tmp_path, [], ["111"])
    assert found["이슈ID"] == "A1" and found["_경로"].endswith("A1.json")
    assert find_issue(tmp_path, ["m2"], [])["이슈ID"] == "B1"
    assert find_issue(tmp_path, ["m1", "m2"], ["999"])["이슈ID"] == "B1"  # 가장 최근
    assert find_issue(tmp_path, ["x"], ["999"]) is None


def run(monkeypatch, capsys, tmp_path, *args):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    code = cli.main(list(args))
    return code, capsys.readouterr().out


def test_cli_note_saves_and_rejects(tmp_path, monkeypatch, capsys):
    setup(tmp_path)
    f = tmp_path / "note.json"
    f.write_text(json.dumps(good(), ensure_ascii=False), encoding="utf-8-sig")  # BOM 허용
    code, out = run(monkeypatch, capsys, tmp_path, "mail-note", str(f))
    assert code == 0 and out.startswith("결과: 저장함 이슈\\PO4500001234-ACME.json")
    bad = copy.deepcopy(good())
    bad["지금 상황"] = ["a"]
    f.write_text(json.dumps(bad, ensure_ascii=False), encoding="utf-8")
    code, out = run(monkeypatch, capsys, tmp_path, "mail-note", str(f))
    assert code == 1 and out.splitlines()[0] == "결과: 저장하지 않음" and "지금 상황" in out
    f.write_text("{not json", encoding="utf-8")
    code, out = run(monkeypatch, capsys, tmp_path, "mail-note", str(f))
    assert code == 1 and "저장하지 않음" in out


def test_cli_issue_of(tmp_path, monkeypatch, capsys):
    setup(tmp_path)
    code, out = run(monkeypatch, capsys, tmp_path, "mail-issue-of", "m1")
    assert code == 0 and out.strip() == "없음"
    save_issue(tmp_path, good(), NOW)
    code, out = run(monkeypatch, capsys, tmp_path, "mail-issue-of", "m1")
    assert out.strip().endswith("PO4500001234-ACME.json")
    code, out = run(monkeypatch, capsys, tmp_path, "mail-issue-of", "--po", "4500001234")
    assert out.strip().endswith("PO4500001234-ACME.json")


def test_save_fills_missing_optional_keys(tmp_path):
    setup(tmp_path)
    note = good()
    for k in ("follow-up", "초안", "빠진 첨부"):
        del note[k]
    note["다음 할 일"][0].pop("초안 번호")
    saved = json.loads(save_issue(tmp_path, note, NOW).read_text(encoding="utf-8"))
    assert saved["follow-up"] == [] and saved["초안"] == [] and saved["빠진 첨부"] == []


def test_status_keys_must_be_po_or_whole_issue(tmp_path):
    setup(tmp_path)
    note = good()
    note["상태"]["9999"] = note["상태"].pop("4500001234")
    assert any("9999" in p for p in check_issue(tmp_path, note))
    ok = good(**{"PO번호들": [], "상태": {"이슈 전체": good()["상태"]["4500001234"]}})
    assert check_issue(tmp_path, ok) == []
    bad = good(**{"PO번호들": []})  # PO 가 없으면 「이슈 전체」 만
    assert any("4500001234" in p for p in check_issue(tmp_path, bad))


def test_id_with_trailing_newline_rejected(tmp_path):
    setup(tmp_path)
    assert any("이슈ID" in p for p in check_issue(tmp_path, good(이슈ID="abc\n")))
    assert any("m1" in p for p in check_issue(tmp_path, good(**{"읽은 메일": ["m1\n"]})))


def test_find_issue_ignores_unhashable_items(tmp_path):
    setup(tmp_path)
    folder = mail_root(tmp_path) / ISSUES
    (folder / "bad.json").write_text(
        json.dumps({"이슈ID": "bad", "읽은 메일": [["x"], {"a": 1}], "PO번호들": [[1]]}), encoding="utf-8")
    save_issue(tmp_path, good(), NOW)
    assert find_issue(tmp_path, ["m1"], ["4500001234"])["이슈ID"] == "PO4500001234-ACME"
    assert find_issue(tmp_path, ["x"], []) is None


def test_failed_write_keeps_current_version(tmp_path, monkeypatch):
    setup(tmp_path)
    save_issue(tmp_path, good(핵심="처음"), NOW)
    import workroom.mail.issue as issue_mod

    def boom(*a, **k):
        raise OSError("disk")
    monkeypatch.setattr(issue_mod.os, "replace", boom)
    try:
        save_issue(tmp_path, good(핵심="둘째"), NOW)
    except OSError:
        pass
    cur = mail_root(tmp_path) / ISSUES / "PO4500001234-ACME.json"
    assert json.loads(cur.read_text(encoding="utf-8"))["핵심"] == "처음"
    assert not list((mail_root(tmp_path) / ISSUES).glob("*.tmp"))


def test_cli_note_deeply_nested_json(tmp_path, monkeypatch, capsys):
    setup(tmp_path)
    f = tmp_path / "deep.json"
    f.write_text("[" * 100000 + "]" * 100000, encoding="utf-8")
    code, out = run(monkeypatch, capsys, tmp_path, "mail-note", str(f))
    assert code == 1 and "저장하지 않음" in out


def test_find_issue_skips_deeply_nested_json(tmp_path):
    setup(tmp_path)
    folder = mail_root(tmp_path) / ISSUES
    (folder / "deep.json").write_text("[" * 100000 + "]" * 100000, encoding="utf-8")
    save_issue(tmp_path, good(), NOW)
    assert find_issue(tmp_path, ["m1"], [])["이슈ID"] == "PO4500001234-ACME"


def test_unicode_digit_date_rejected(tmp_path):
    setup(tmp_path)
    note = good()
    note["다음 할 일"][0]["언제"] = "２０２６-11-19"  # 전각 숫자
    assert any("언제" in p for p in check_issue(tmp_path, note))


def test_find_issue_ignores_stray_files(tmp_path):
    setup(tmp_path)
    save_issue(tmp_path, good(), NOW)
    folder = mail_root(tmp_path) / ISSUES
    stray = json.loads((folder / "PO4500001234-ACME.json").read_text(encoding="utf-8"))
    stray["정리일시"] = "2030-01-01T00:00:00+09:00"
    (folder / "copy.json").write_text(json.dumps(stray, ensure_ascii=False), encoding="utf-8")
    (folder / "deep.json").write_text("[" * 100000, encoding="utf-8")
    found = find_issue(tmp_path, ["m1"], [])
    assert found["_경로"].endswith("PO4500001234-ACME.json")


# ---- 최종 고침 B: mail-done(I-9) · mail-note 저장 실패(M-4) ----
import pytest

from workroom.mail.issue import IssueError, item_numbers, mark_done


def test_mark_done_by_number_keeps_old_version_and_stamp(tmp_path):
    setup(tmp_path)
    save_issue(tmp_path, good(), NOW)
    later = datetime(2026, 11, 20, 9, 0, tzinfo=KST)
    path, done, already = mark_done(tmp_path, "PO4500001234-ACME", ["1번"], later)
    saved = json.loads(path.read_text(encoding="utf-8"))
    assert done == ["1"] and already == []
    assert saved["다음 할 일"][0]["끝남"] is True and "끝남" not in saved["follow-up"][0]
    assert saved["정리일시"] == "2026-11-19T10:00:00+09:00"          # 정리한 때는 그대로
    assert len(list((mail_root(tmp_path) / ISSUES / "지난판").glob("*.json"))) == 1
    assert check_issue(tmp_path, saved) == []
    _, done, already = mark_done(tmp_path, "PO4500001234-ACME", [], later)   # 번호 없으면 전부
    assert done == ["F1"] and already == ["1"]
    assert [n for n, _ in item_numbers(saved)] == ["1", "F1"]


def test_mark_done_unknown_issue_or_number(tmp_path):
    setup(tmp_path)
    save_issue(tmp_path, good(), NOW)
    with pytest.raises(IssueError) as e:
        mark_done(tmp_path, "NOPE", ["1"], NOW)
    assert "NOPE" in str(e.value)
    with pytest.raises(IssueError) as e:
        mark_done(tmp_path, "PO4500001234-ACME", ["7"], NOW)
    assert "7" in str(e.value) and "1 · F1" in str(e.value)
    with pytest.raises(IssueError):
        mark_done(tmp_path, "../x", ["1"], NOW)


def test_done_flag_must_be_bool(tmp_path):
    setup(tmp_path)
    bad = good()
    bad["다음 할 일"][0]["끝남"] = "yes"
    assert any("끝남" in p for p in check_issue(tmp_path, bad))


def test_cli_mail_done(tmp_path, monkeypatch, capsys):
    setup(tmp_path)
    save_issue(tmp_path, good(), NOW)
    code, out = run(monkeypatch, capsys, tmp_path, "mail-done", "PO4500001234-ACME", "F1")
    assert code == 0 and out.splitlines()[0] == "결과: 끝남으로 표시함 PO4500001234-ACME F1"
    code, out = run(monkeypatch, capsys, tmp_path, "mail-done", "PO4500001234-ACME", "F1")
    assert code == 0 and "이미 끝남" in out
    code, out = run(monkeypatch, capsys, tmp_path, "mail-done", "PO4500001234-ACME", "9")
    assert code == 1 and "9" in out


def test_cli_note_save_failure_is_reported(tmp_path, monkeypatch, capsys):
    setup(tmp_path)
    src = tmp_path / "note.json"
    src.write_text(json.dumps(good(), ensure_ascii=False), encoding="utf-8")

    def blocked(*a, **k):
        raise PermissionError("다른 프로그램이 파일을 잡고 있음")
    monkeypatch.setattr("workroom.mail.issue.os.replace", blocked)
    code, out = run(monkeypatch, capsys, tmp_path, "mail-note", str(src))
    assert code == 1 and out.splitlines()[0] == "결과: 저장하지 않음" and "잡고 있음" in out


def test_duplicate_order_numbers_are_renumbered(tmp_path):
    from workroom.mail.issue import item_numbers
    note = good(**{"다음 할 일": [
        {"순서": 2, "언제": "2026-11-19", "누구에게": "공장", "무엇을": "a"},
        {"순서": 1, "언제": "2026-11-19", "누구에게": "공장", "무엇을": "b"},
        {"순서": 2, "언제": "2026-11-19", "누구에게": "공장", "무엇을": "c"}], "초안": []})
    nos = [n for n, _ in item_numbers(note)]
    assert nos == ["1", "2", "3", "F1"] and len(set(nos)) == len(nos)
    ok = good()
    assert [n for n, _ in item_numbers(ok)] == ["1", "F1"]
