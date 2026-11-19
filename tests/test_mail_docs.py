"""메일 정리 스킬 · 프롬프트 · 문서 시험."""
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SKILLS = ROOT / ".claude" / "skills"

COMMANDS = {
    "mail-check": ["mail-check", "끌어다", "보안"],
    "mail-issue": ["mail-take", "mail-find", "mail-company", "mail-show", "mail-issue-of", "mail-note", "--outlook"],
    "mail-today": ["mail-today"],
}
TRIGGERS = {
    "mail-check": ["메일 연결 시험해 줘", "Outlook 연결 시험", "클래식인지 봐 줘"],
    "mail-issue": ["이 메일 정리해 줘", "메일 정리해 줘", "건 정리해 줘", "에서 온 메일 정리해 줘",
                   "다음 할 일 알려 줘", "답장 써 줘"],
    "mail-today": ["오늘 할 일 보여 줘", "오늘 할 일", "업무 정리 보여 줘"],
}


def _skill(name):
    return (SKILLS / name / "SKILL.md").read_text(encoding="utf-8")


def test_mail_skills_have_triggers_and_commands():
    for name, words in COMMANDS.items():
        text = _skill(name)
        assert f'name: "{name}"' in text
        head = text.split("---")[1]
        assert "트리거:" in head
        for trig in TRIGGERS[name]:
            assert trig in head, (name, trig)
        for word in words:
            assert word in text, (name, word)
        assert "보내지 않" in text, name
        assert "지시" in text, name
        assert "자동으로 열지" in text or name == "mail-check", name


def test_mail_issue_answer_shape_order():
    text = _skill("mail-issue")
    body = text[text.index("## 답하는 모양"):]
    order = ["찾은 조건", "지금 상황", "다음 할 일", "초안", "근거 메일", "빠진 첨부"]
    pos = [body.index(w) for w in order]
    assert pos == sorted(pos), pos


def test_mail_issue_rules():
    text = _skill("mail-issue")
    for word in ("프로그램이 센 것", "더 볼까요", "저장하지 않음", "분명히 적힌", "근거", "지난주", "추정",
                 "이슈ID", "읽은 메일", "follow-up", "빠진 첨부", "판단 불가", "반올림", "30"):
        assert word in text, word


def test_prompts_have_mail_section():
    text = (ROOT / "프롬프트_모음.txt").read_bytes().decode("utf-8")
    assert "9. 메일 정리" in text
    for word in ("이 메일 정리해 줘", "오늘 할 일 보여 줘", "메일 연결 시험해 줘", "<PO번호> 건 정리해 줘",
                 "지난주에 온 메일 정리해 줘", "납기 얘기만 정리해 줘", "도메인"):
        assert word in text, word


def test_claude_md_forbids_sending_mail():
    text = (ROOT / "CLAUDE.md").read_text(encoding="utf-8")
    for word in ("mail-check", "mail-issue", "mail-today", "메일입력", "메일기록.csv", "메일함", "보내지 않", "Outlook"):
        assert word in text, word
    assert re.search(r"메일을? 보내", text)


def test_readme_and_setup_mention_mail():
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    for word in ("이 메일 정리해 줘", "오늘 할 일 보여 줘", "메일 연결 시험해 줘", "메일\\"):
        assert word in readme, word
    setup = (ROOT / "pc-setup" / "PC준비_안내.md").read_text(encoding="utf-8")
    for word in ("메일 정리", "메일입력", "메일 연결 시험해 줘", "보내지"):
        assert word in setup, word


def test_mail_issue_temp_note_and_related():
    text = _skill("mail-issue")
    assert "%TEMP%" in text and "관련" in text and "mail-find --po" in text
    assert "안에는 쓰지 않는다" in text
    assert "`메일\이슈` (없으면" not in text
    assert "M 이 N 보다" in text and "내주소설정" in text and "읽지못함" in text


def test_mail_issue_mentions_header_problems():
    text = _skill("mail-issue")
    assert "머리글 문제" in text and "우리 차례" in text.split("머리글 문제", 1)[1].split("\n", 1)[0]
