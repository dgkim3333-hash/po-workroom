"""퍼징(속성 시험): 이슈 메모 검사 · 저장(check_issue · save_issue)과 인용 접기(fold_quoted). 가짜 자료만 쓴다."""
import json
import tempfile
from datetime import datetime
from pathlib import Path

import pytest
from hypothesis import HealthCheck, example, given, settings
from hypothesis import strategies as st

from workroom.mail import ISSUES, mail_root
from workroom.mail.issue import check_issue, find_issue, save_issue
from workroom.mail.parse import KST, Mail
from workroom.mail.show import QUOTE_KEEP, _starts_quote, fold_quoted
from workroom.mail.store import store_mail

FUZZ = settings(max_examples=400, deadline=None, derandomize=True, suppress_health_check=[HealthCheck.too_slow])
NOW = datetime(2026, 11, 19, 10, 0, tzinfo=KST)

_json = st.recursive(
    st.one_of(st.none(), st.booleans(), st.integers(), st.floats(allow_nan=False), st.text(max_size=8)),
    lambda inner: st.one_of(st.lists(inner, max_size=4), st.dictionaries(st.text(max_size=6), inner, max_size=4)),
    max_leaves=12)


def _data_with_mail(folder: Path) -> tuple[Path, str]:
    mid, _ = store_mail(folder, Mail("<i@acme.example>", NOW, "ACME", "a@acme.example", ["me@beta.example"], [], "PO-1",
                                     "b", [], "c", "x.eml"), NOW)
    return folder, mid


def _valid(mid: str, iid="ACME-PO-1") -> dict:
    return {
        "이슈ID": iid, "제목": "PO-1 납기", "고객": "ACME", "찾은 조건": "PO-1", "핵심": "납기 확인",
        "PO번호들": ["PO-1"], "상대": "고객", "읽은 메일": [mid], "지금 상황": ["가", "나", "다"],
        "상태": {"PO-1": {"시스템 입력": {"값": "✔", "근거메일": [mid], "메모": ""}}},
        "다음 할 일": [{"순서": 1, "언제": "2026-11-20", "누구에게": "ACME", "무엇을": "회신"}],
        "초안": [], "follow-up": [], "빠진 첨부": [],
    }


_KEYS = ["이슈ID", "제목", "고객", "찾은 조건", "핵심", "PO번호들", "상대", "읽은 메일", "지금 상황", "상태", "다음 할 일",
         "초안", "follow-up", "빠진 첨부"]


@FUZZ
@given(st.one_of(_json, st.dictionaries(st.sampled_from(_KEYS), _json, max_size=14)))
def test_check_issue_random_never_raises(note):
    with tempfile.TemporaryDirectory() as d:
        out = check_issue(Path(d), note)
    assert isinstance(out, list) and all(isinstance(x, str) for x in out)


@FUZZ
@given(st.dictionaries(st.sampled_from(_KEYS), _json, max_size=5),
       st.one_of(st.from_regex(r"\A[0-9A-Za-z가-힣_-]{1,20}\Z"),
                 st.sampled_from(["CON", "nul", "COM1", "LPT9", "aux", "PRN", "CONIN", "a" * 200])))
@example({}, "CON")
def test_valid_or_mutated_note_check_then_save_reloads(mutation, iid):
    with tempfile.TemporaryDirectory() as d:
        data, mid = _data_with_mail(Path(d))
        note = _valid(mid, iid)
        note.update(mutation)
        problems = check_issue(data, note)
        assert isinstance(problems, list)
        if problems:
            return
        path = save_issue(data, note, NOW)    # check_issue 를 통과한 메모는 저장 · 다시 읽기가 되어야 한다
        assert path.parent == mail_root(data) / ISSUES
        back = json.loads(path.read_text(encoding="utf-8"))
        for k, v in note.items():
            assert back[k] == v
        assert find_issue(data, [mid], [])["이슈ID"] == iid
        save_issue(data, note, NOW)           # 두 번째 저장(앞 판을 지난판으로)도 된다
        assert json.loads(path.read_text(encoding="utf-8"))["이슈ID"] == iid


# D5(검증2 고침 G): JSON 의 \ud800 같은 짝 없는 서로게이트는 파일로 쓸 수 없다 — 검사가 그 칸을 알리고,
# 저장 · mail-note · mail-done 은 오류 화면 없이 「결과: 저장하지 않음」
def test_lone_surrogate_note_is_refused_or_saved(tmp_path, monkeypatch, capsys):
    from workroom import __main__ as cli
    from workroom.mail.issue import IssueError, mark_done
    data, mid = _data_with_mail(tmp_path)
    note = _valid(mid)
    note["핵심"] = json.loads('"\ud800 납기"')   # 메모 JSON 에 \ud800 이 적혀 있으면 json.loads 가 이 글자를 만든다
    note["초안"] = [{"번호": "1", "받는 사람": "ACME", "제목": "t", "본문": json.loads('"x\udfff"')}]
    problems = check_issue(data, note)
    assert any(p.startswith("핵심") for p in problems) and any(p.startswith("초안") for p in problems), problems
    with pytest.raises(IssueError):
        save_issue(data, note, NOW)
    assert not list((mail_root(data) / ISSUES).glob("*.json")) and not list((mail_root(data) / ISSUES).glob(".*"))

    monkeypatch.setattr(cli, "data_folder", lambda repo: data)
    src = tmp_path / "note.json"
    src.write_text(json.dumps(note, ensure_ascii=True), encoding="utf-8")    # \ud800 이 글자 그대로 적힌 JSON
    assert cli.main(["mail-note", str(src)]) == 1
    out = capsys.readouterr().out
    assert out.startswith("결과: 저장하지 않음") and "핵심" in out

    # 손으로 고친 이슈 파일에 그런 글자가 있으면 mail-done 도 저장하지 않음(지금 판은 그대로)
    good = _valid(mid)
    path = save_issue(data, good, NOW)
    bad = json.loads(path.read_text(encoding="utf-8"))
    bad["핵심"] = "\ud800"
    path.write_text(json.dumps(bad, ensure_ascii=True), encoding="utf-8")
    before = path.read_bytes()
    with pytest.raises(IssueError):
        mark_done(data, "ACME-PO-1", [], NOW)
    assert cli.main(["mail-done", "ACME-PO-1"]) == 1
    assert capsys.readouterr().out.startswith("결과: 저장하지 않음")
    assert path.read_bytes() == before


# ---------------------------------------------------------------------------------------------- 8. 인용 접기

_OWN = st.text(alphabet=st.characters(blacklist_categories=("Cs", "Zl", "Zp", "Cc")), max_size=30).filter(
    lambda s: s.strip() and not s.lstrip().startswith(">"))
_QUOTE_LINES = st.sampled_from([
    "-----Original Message-----", "---------- Forwarded message ---------", "From: ACME <a@acme.example>",
    "Sent: Wednesday, November 18, 2026 9:30 AM", "To: me@beta.example", "Subject: RE: PO-1001",
    "보낸 사람: ACME", "보낸 날짜: 2026년 11월 18일", "받는 사람: 나", "제목: 납기",
    "On Wed, Nov 18, 2026 at 9:30 AM ACME <a@acme.example> wrote:", "2026년 11월 18일 (수) 오전 9:30, ACME 님이 작성:",
    "> 이전 글", "> > 더 이전", ">", "", "  ", "see below", "아래 참고",
])


@FUZZ
@given(st.lists(st.one_of(_OWN, _QUOTE_LINES), max_size=60), st.sampled_from(["\n", "\r\n"]))
@example(["안녕하세요", "From: a", "Sent: b", "> x"], "\n")
def test_fold_quoted_keeps_own_text(lines, sep):
    body = sep.join(lines)
    out, folded = fold_quoted(body, "20261118-0930-abcdef12")
    assert isinstance(out, str) and folded >= 0
    if folded == 0:
        assert out == body
    src = body.splitlines()
    marks = [i for i in range(len(src)) if _starts_quote(src, i)]
    own = src[:marks[0]] if marks else src
    out_lines = out.splitlines()
    # 첫 인용 앞 자기 글(「>」 줄이 아닌 것)은 차례대로 모두 남는다
    it = iter(out_lines)
    for line in own:
        if not line.lstrip().startswith(">"):
            assert any(o == line for o in it), (line, out_lines)
    # 「>」 줄은 QUOTE_KEEP 줄까지만 보인다
    assert sum(1 for l in out_lines if l.lstrip().startswith(">")) <= max(QUOTE_KEEP, 0) + 0 or folded == 0
    # 다시 접어도 터지지 않고 자기 글은 그대로
    again, _ = fold_quoted(out, "20261118-0930-abcdef12")
    it2 = iter(again.splitlines())
    for line in own:
        if not line.lstrip().startswith(">"):
            assert any(o == line for o in it2)
