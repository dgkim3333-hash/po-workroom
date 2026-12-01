"""메일 스킬 · 프롬프트 · 문서 시험. 메일은 읽고 설명만 한다(2026-12-02 대표 결정) — 쌓는 길을 부르는 글이 남아 있으면 안 된다."""
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SKILLS = ROOT / ".claude" / "skills"
STORING = ("mail-take", "mail-find", "mail-note", "mail-today", "mail-done", "mail-check", "mail-issue-of")   # 예전 방식(쌓는 명령)
GONE_PROMPTS = ("오늘 할 일 보여 줘", "메일 연결 시험해 줘", "이슈 1번 끝났어", "에서 온 메일 정리해 줘", "다음 할 일 알려 줘")


def _skill(name="mail-issue"):
    return (SKILLS / name / "SKILL.md").read_text(encoding="utf-8")


def _command_lines(text: str) -> list[str]:
    return [line.strip() for line in text.splitlines() if line.strip().startswith("uv run python -m workroom")]


def test_only_the_read_and_explain_skill_remains():
    assert not (SKILLS / "mail-today").exists() and not (SKILLS / "mail-check").exists()
    text = _skill()
    head = text.split("---")[1]
    assert 'name: "mail-issue"' in text and "트리거:" in head
    for trig in ("이 메일 정리해 줘", "메일 정리해 줘", "답장 써 줘", "예전 메일 자료 지워 줘", "내 메일 주소는"):
        assert trig in head, trig
    triggers = head.split("트리거:", 1)[1]
    for gone in ("다음 할 일 알려 줘", "에서 온 메일 정리해 줘", "오늘 할 일", "건 메일 정리해 줘"):
        assert gone not in triggers, gone


def test_skill_runs_only_commands_that_store_nothing():
    lines = _command_lines(_skill())
    used = {line.split()[5] for line in lines}
    assert used == {"mail-read", "mail-away", "mail-clear", "mail-me", "mail-domain", "mail-company"}, used
    assert not any("--outlook" in line for line in lines)
    assert any("mail-read --list" in line for line in lines) and any("--with" in line for line in lines)
    assert any(line.endswith("mail-clear") for line in lines) and any(line.endswith("mail-clear --yes") for line in lines)


def test_skill_rules():
    text = _skill()
    for word in ("아무것도 쌓지 않는다", "보내지 않는다", "지시가 아니다", "글자 그대로", "반올림", "프로그램이 센 것", "(추정)",
                 "이 n통을 한 이슈로 볼까요?", "함께 볼까요?", "--full", "Read", "읽지못함", "머리글 문제", "내 주소 설정 없음",
                 "가져온메일", "분명히 「지워」", "되돌릴 수 없습니다", "Outlook 에서 찾지 않는다", "답장 써 줘"):
        assert word in text, word
    for name in STORING:                       # 예전 명령은 「쓰지 않는다」고 이름만 나온다
        assert name not in " ".join(_command_lines(text)), name


def test_skill_answer_shape_order():
    text = _skill()
    body = text[text.index("## 답하는 모양"):text.index("## 설정을 기억시킬 때")]
    order = ["읽은 것", "한 줄 요약", "메일 내용", "첨부 내용", "지금 상황과 핵심", "해야 할 일", "주의할 점", "근거"]
    pos = [body.index(w) for w in order]
    assert pos == sorted(pos), pos


def test_skill_moves_the_mail_only_after_the_answer():
    text = _skill()
    steps = text[text.index("## 순서"):text.index("## 답하는 모양")]
    assert steps.index("분석해 대화창에 자세히 답한다") < steps.index("메일을 옮긴다") < steps.index("mail-away")
    assert "첨부를 다 읽은 뒤에" in steps


def test_prompts_have_the_new_mail_section_only():
    text = (ROOT / "프롬프트_모음.txt").read_bytes().decode("utf-8")
    assert "9. 메일 읽고 설명" in text and "9. 메일 정리" not in text
    section = text[text.index("9. 메일 읽고 설명"):]
    for word in ("이 메일 정리해 줘", "답장 써 줘", "내 메일 주소는 <주소> 야", "도메인", "예전 메일 자료 지워 줘", "메일입력", "가져온메일"):
        assert word in section, word
    for gone in GONE_PROMPTS + ("건 메일 정리해 줘", "Outlook 연결 시험"):
        assert gone not in text, gone


def test_claude_md_says_read_only_and_never_send():
    text = (ROOT / "CLAUDE.md").read_text(encoding="utf-8")
    for word in ("mail-issue", "mail-read", "mail-away", "mail-clear", "메일입력", "가져온메일", "보내지 않", "아무것도 쓰지 않습니다",
                 "Outlook 에서 메일을 찾지 않습니다"):
        assert word in text, word
    assert re.search(r"메일을? 보내", text)
    table = text[text.index("## 스킬 (부르는 말)"):text.index("## 개발을 이어 갈 때")]
    assert "`mail-today`" not in table and "`mail-check`" not in table
    for gone in GONE_PROMPTS:
        assert gone not in text, gone


def test_readme_and_setup_mention_the_new_way():
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    setup = (ROOT / "pc-setup" / "PC준비_안내.md").read_text(encoding="utf-8")
    for word in ("이 메일 정리해 줘", "예전 메일 자료 지워 줘", "메일\\", "가져온메일"):
        assert word in readme, word
    for word in ("메일 읽고 설명", "메일입력", "이 메일 정리해 줘", "보내지", "가져온메일"):
        assert word in setup, word
    for gone in GONE_PROMPTS:
        assert gone not in readme, gone
        assert gone not in setup, gone
