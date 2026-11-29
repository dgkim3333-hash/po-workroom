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
                 "크롬 확장 안 됨으로 기록해 줘", "지금 어떤 방식 써", "https://www.wikipedia.org", "<PO번호>"):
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


def _box_after(text, title):
    """■ 제목 줄 뒤 첫 ┌ … └ 상자 안의 글."""
    start = text.index(title)
    return text[text.index("┌", start) + 1:text.index("└", start)].strip()


def test_markup_by_words_and_hand_cidn_and_safety_prompts():
    """11-20: 마크업 % 를 말로 넣기 · 공장 서류 없이 손으로 CI DN · 폴더 신뢰 · 안전장치가 막았을 때."""
    text = _text()
    spoken = _box_after(text, "■ 마크업표에 없는 품목의 마크업 % 를 알고 있어 말로 넣을 때")
    assert "<품목코드>" in spoken and "%" in spoken and "마크업 넣어 줘" in spoken
    hand = _box_after(text, "■ 공장 서류를 읽을 수 없거나 공장 서류 없이 출하해서 전체를 손으로 만들 때")
    assert hand == "PO번호 <PO번호> 전부 출하했어. CI DN 만들어 줘"
    assert "신뢰" in text.split("1. 매일 쓰는 것")[0]                  # 쓰는 법에 폴더 신뢰 창
    blocked = text.split("■ 「안전장치가 막았습니다」가 나왔을 때")[1].split("■")[0]
    assert "안전장치기록.txt" in blocked and "작업지시서 만들어 줘" in blocked


def test_readme_has_the_new_prompts_and_safety_notes():
    """11-20: README 도 프롬프트 모음과 같은 말 · 폴더 신뢰 · 안전장치(막혔을 때 · 개발 PC 표시)."""
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    text = _text()
    for title in ("■ 마크업표에 없는 품목의 마크업 % 를 알고 있어 말로 넣을 때",
                  "■ 공장 서류를 읽을 수 없거나 공장 서류 없이 출하해서 전체를 손으로 만들 때"):
        box = _box_after(text, title).replace("<PO번호>", "○○")
        assert box in readme, box
    install = readme.split("## 설치")[1].split("## 자료 폴더")[0]
    assert "신뢰" in install
    safety = next(line for line in readme.splitlines() if line.startswith("- **안전장치:**"))
    assert "작업지시서 만들어 줘" in safety and "안전장치기록.txt" in safety
    assert ".dev-pc" in readme.split("## 개발")[1]
    marks = readme.split("## 이럴 때는 만들지 않습니다")[1].split("## 고객 주소")[0]
    assert "마크업 넣어 줘" in marks and "캡처" in marks


def test_prompt_to_record_factory_docs_done_by_hand():
    """11-20 실제 서류 시험: 「손으로 처리함」 기록 상자를 놓치면 다시 말할 문구가 없었다."""
    box = _box_after(_text(), "■ 공장 서류 몫을 손으로 만든 뒤, 그 공장 서류가 다시 나오지 않게 기록할 때")
    assert "<공장 서류 번호>" in box and "손으로 처리함으로 기록해 줘" in box
    assert "손으로 처리함으로 기록해 줘" in _triggers(SKILLS / "cidn-make" / "SKILL.md")


def test_prompt_for_tc_history_factory_codes_is_specific():
    """2026-11-24 대표 요청: 「T&C 이력 공장코드 정리해 줘」보다 구체적인 말(무엇 · 어디서 · 몇 개씩)."""
    new = "T&C 이력에서 공장코드를 찾고 싶어. customer item code 를 10개씩 복사 상자로 보여 줘"
    assert new in _text()
    assert new in _triggers(SKILLS / "factory-capture" / "SKILL.md")
    assert new in (ROOT / "pc-setup" / "설치_순서.md").read_text(encoding="utf-8")
