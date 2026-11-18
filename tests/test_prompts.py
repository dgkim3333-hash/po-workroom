"""프롬프트_모음.txt — 친구가 메모장에서 열어 Code 탭에 붙여 넣는 말 모음."""
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PROMPTS = ROOT / "프롬프트_모음.txt"
SKILLS = ROOT / ".claude" / "skills"


def _text():
    return PROMPTS.read_bytes().decode("utf-8")


def _triggers(skill_md: Path) -> list[str]:
    head = skill_md.read_text(encoding="utf-8").split("---")[1]
    line = next(l for l in head.splitlines() if l.startswith("description:"))
    return [t.strip(" .\"") for t in line.split("트리거:", 1)[1].split(",")]


def test_every_skill_has_a_prompt():
    text = _text()
    missing = [p.parent.name for p in sorted(SKILLS.glob("*/SKILL.md"))
               if not any(trigger.replace("○○", "").strip() and trigger in text for trigger in _triggers(p))]
    assert missing == []


def test_daily_and_setup_prompts_are_there():
    text = _text()
    for word in ("PO 정리해 줘", "새 TP 왔어", "공장 CI 왔어", "공장코드 사이트에서 찾아 줘", "사이트 시험해 줘",
                 "크롬 확장 안 됨으로 기록해 줘", "지금 어떤 방식 써", "https://www.naver.com", "<PO번호>"):
        assert word in text, word


def test_install_line_matches_readme():
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    line = next(l for l in readme.splitlines() if "irm https://" in l)
    assert line.strip() in _text()


def test_plain_text_for_notepad():
    raw = PROMPTS.read_bytes()
    assert not raw.startswith(b"\xef\xbb\xbf")
    text = raw.decode("utf-8")
    assert not re.search(r"[㈀-㏿]", text)          # 메모장 글꼴에서 깨질 수 있는 호환 기호 없음


def test_installer_makes_desktop_shortcut():
    script = (ROOT / "install.ps1").read_text(encoding="utf-8")
    assert "프롬프트_모음.txt" in script and "CreateShortcut" in script and "notepad.exe" in script


def test_docs_point_to_prompts():
    for path in (ROOT / "README.md", ROOT / "pc-setup" / "PC준비_안내.md", ROOT / "CLAUDE.md"):
        assert "프롬프트_모음.txt" in path.read_text(encoding="utf-8"), path.name
