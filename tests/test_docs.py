import json
import re
from pathlib import Path

import pytest

from workroom.extraction import SCHEMA_EXAMPLE
from workroom.factory_docs import FACTORY_SCHEMA_EXAMPLE
from workroom.tp import TP_SCHEMA_EXAMPLE

ROOT = Path(__file__).resolve().parent.parent
SKILLS = ROOT / ".claude" / "skills"
NAMES = ["po-process", "po-reprocess", "markup-check", "customer-po-learn", "cidn-make",
         "screen-update", "site-check", "work-order", "customer-import", "tp-update", "factory-cidn", "factory-lookup",
         "mail-check", "mail-issue", "mail-today", "factory-capture", "keyin-paste"]
SKIP_DIRS = {".git", ".venv", "__pycache__", ".pytest_cache", ".superpowers", ".hypothesis"}


def frontmatter(path):
    text = path.read_text(encoding="utf-8")
    match = re.match(r"^---\n(.*?)\n---\n", text, re.S)
    assert match, f"{path} frontmatter 없음"
    return match.group(1), text[match.end():]


@pytest.mark.parametrize("name", NAMES)
def test_skill_frontmatter(name):
    head, body = frontmatter(SKILLS / name / "SKILL.md")
    assert f'name: "{name}"' in head
    assert re.search(r'^description: ".+"$', head, re.M)
    assert body.strip()


def test_po_process_rules_in_body():
    _, body = frontmatter(SKILLS / "po-process" / "SKILL.md")
    for word in ("계산하지", "반올림", "pending", "process", "작업실위치.txt", "extraction-rules.md"):
        assert word in body


def test_po_process_uses_the_paths_the_program_hands_out():
    _, body = frontmatter(SKILLS / "po-process" / "SKILL.md")
    for word in ("읽을파일", "추출파일", "원본파일", "customer-address", "korean_address_to_english", "마크업표에 없는 품목"):
        assert word in body
    assert "<PDF 파일 이름>.json" not in body          # 이름을 직접 짓게 하지 않는다


def test_po_process_explains_same_item_rows():
    _, body = frontmatter(SKILLS / "po-process" / "SKILL.md")
    for word in ("같은 품목이 다른 율로", "모델-코드"):
        assert word in body


def test_extraction_rules_say_which_code_is_the_part_number():
    text = (SKILLS / "po-process" / "references" / "extraction-rules.md").read_text(encoding="utf-8")
    for word in ("품목코드", "모델명", "앞자리 0", "Item Code"):
        assert word in text


def test_screen_update_asks_before_writing():
    _, body = frontmatter(SKILLS / "screen-update" / "SKILL.md")
    for word in ("markup-add", "tc-fill", "확인받", "짐작하지", "앞자리 0", "--replace"):
        assert word in body


def test_site_check_only_looks():
    _, body = frontmatter(SKILLS / "site-check" / "SKILL.md")
    for word in ("보기만", "저장", "비밀번호", "사이트시험_결과.md", "대표에게"):
        assert word in body
    assert "markup-add" not in body and "tc-fill" not in body      # 시험에서는 아무것도 넣지 않는다


def test_site_check_tries_chrome_then_playwright():
    _, body = frontmatter(SKILLS / "site-check" / "SKILL.md")
    for word in ("site-method", "site-method-record", "site-wait", "mcp__playwright__", "공장코드 화면",
                 "엑셀 내보내기", "PC 프로그램", "CAPTCHA", "스스로 기록하지 않는다"):
        assert word in body, word
    assert "factory-add" not in body


def test_factory_lookup_searches_slowly_and_asks_once():
    _, body = frontmatter(SKILLS / "factory-lookup" / "SKILL.md")
    for word in ("factory-missing", "site-method", "site-wait", "factory-add", "사이트시험_결과.md",
                 "먼저 사이트 시험을 해 주세요", "CAPTCHA", "한 번", "factory-capture", "비밀번호", "20개"):
        assert word in body, word
    for word in ("저장", "등록", "승인"):
        assert word in body                     # 누르지 않는 단추로 적혀 있어야 한다


def test_factory_capture_shows_copy_boxes_and_asks_once():
    _, body = frontmatter(SKILLS / "factory-capture" / "SKILL.md")
    for word in ("factory-history", "--odd", "factory-missing", "factory-notfound", "factory-add", "--source 캡처",
                 "```text", "10개", "한 번", "검색한 고객 품목코드", "짐작하지 않는다", "키인 파일",
                 "공장코드못찾음.csv"):
        assert word in body, word
    for word in ("한 장씩", "캡처 번호", "같은 캡처", "한글"):     # 캡처 경계가 섞인 실수(2026-11-21 시험)
        assert word in body, word
    # 새 PO 경우에 T&C 이력 코드를 섞어 보여 준 일(2026-11-21 시험): 말에 따라 한 경우만 하고 섞지 않는다
    for word in ("「공장코드 캡처로 찾을게」", "② 만", "「T&C 이력 공장코드 정리해 줘」", "① 만", "섞지 않는다", "모두 채웠습니다"):
        assert word in body, word


def test_factory_capture_is_the_fallback_for_lookup_and_po_process():
    for name in ("factory-lookup", "po-process", "screen-update"):
        _, body = frontmatter(SKILLS / name / "SKILL.md")
        assert "factory-capture" in body, name


def test_claude_md_names_notfound_record():
    text = (ROOT / "CLAUDE.md").read_text(encoding="utf-8")
    assert "공장코드못찾음.csv" in text and "factory-capture" in text


def test_claude_md_names_site_record():
    text = (ROOT / "CLAUDE.md").read_text(encoding="utf-8")
    assert "사이트방식기록.csv" in text and "factory-lookup" in text


def test_work_order_hides_real_names():
    _, body = frontmatter(SKILLS / "work-order" / "SKILL.md")
    for word in ("가명", "고객 A", "workroom about", "고치지 않는다", "추정"):
        assert word in body


def test_handoff_document_covers_the_three_ways_of_working():
    text = (ROOT / "docs" / "인수인계.md").read_text(encoding="utf-8")
    for word in ("대표 PC 에서 개발", "친구 PC 에서 온 결과", "새 프로젝트", "정한 것과 이유", "확인하지 못한 것",
                 "넘어졌던 곳", "uv run pytest", "반올림", "markup-add", "tc-fill", "site-check"):
        assert word in text
    assert "docs/인수인계.md" in (ROOT / "CLAUDE.md").read_text(encoding="utf-8").replace(chr(92), "/")


def test_extraction_rules_example_matches_schema():
    text = (SKILLS / "po-process" / "references" / "extraction-rules.md").read_text(encoding="utf-8")
    block = re.search(r"```json\n(.*?)\n```", text, re.S).group(1)
    assert set(json.loads(block)) == set(SCHEMA_EXAMPLE)


def test_tp_rules_example_matches_schema():
    text = (SKILLS / "tp-update" / "references" / "tp-rules.md").read_text(encoding="utf-8")
    block = json.loads(re.search(r"```json\n(.*?)\n```", text, re.S).group(1))
    assert set(block) == set(TP_SCHEMA_EXAMPLE)
    assert set(block["품목"][0]) == set(TP_SCHEMA_EXAMPLE["품목"][0])


def test_tp_update_skill_rules():
    _, body = frontmatter(SKILLS / "tp-update" / "SKILL.md")
    for word in ("tp-pending", "tp-apply", "읽을파일", "추출파일", "계산하지", "반올림", "tp-rules.md", "새 TP 왔어", "아직 쓰지 않음"):
        assert word in body


def test_factory_rules_example_matches_schema():
    text = (SKILLS / "factory-cidn" / "references" / "factory-rules.md").read_text(encoding="utf-8")
    block = json.loads(re.search(r"```json\n(.*?)\n```", text, re.S).group(1))
    assert set(block) == set(FACTORY_SCHEMA_EXAMPLE)
    assert set(block["품목"][0]) == set(FACTORY_SCHEMA_EXAMPLE["품목"][0])
    assert set(block["짐"][0]) == set(FACTORY_SCHEMA_EXAMPLE["짐"][0])
    assert set(block["합계"]) == set(FACTORY_SCHEMA_EXAMPLE["합계"])


def test_factory_cidn_skill_rules():
    _, body = frontmatter(SKILLS / "factory-cidn" / "SKILL.md")
    for word in ("factory-pending", "factory-apply", "읽을파일", "추출파일", "계산하지", "반올림", "factory-rules.md",
                 "공장 CI 왔어", "공장 서류 왔어", "금액", "한꺼번에",
                 # 설계 25절: 공장코드표에 없는 품목은 제안 → 확인 → --match. 확인 없이 붙이지 않고, 공장 단가는 말하지 않는다
                 "제안이 나왔을 때", "--match", "--pair", "확인 없이 `--match` 를 붙이지 않는다", "후보가 하나여도 묻는다",
                 "대화에서 공장 단가를 말하지 않는다", "단가 순서", "가릴 수 없음", "후보 없음", "덮어쓰지 않는다"):
        assert word in body, word
    rules = (SKILLS / "factory-cidn" / "references" / "factory-rules.md").read_text(encoding="utf-8")
    for word in ("`공장주문일`", "Customer PO Date", "`사양코드`", "`단가`", "줄 금액 · 합계 금액을 옮기지 않는다"):
        assert word in rules, word
    _, cidn_body = frontmatter(SKILLS / "cidn-make" / "SKILL.md")
    assert "factory-cidn" in cidn_body and "공장 서류를 읽을 수 없을 때" in cidn_body


def test_claude_md_mentions_skills():
    text = (ROOT / "CLAUDE.md").read_text(encoding="utf-8")
    for name in NAMES:
        assert name in text
    assert "반올림" in text and "머리로 계산하지" in text


def test_settings_json_allows_workroom():
    settings = json.loads((ROOT / ".claude" / "settings.json").read_text(encoding="utf-8"))
    assert "Bash(uv run python -m workroom *)" in settings["permissions"]["allow"]


def text_files():
    for path in ROOT.rglob("*"):
        if path.is_file() and not (set(path.relative_to(ROOT).parts) & SKIP_DIRS) and path.name != "uv.lock" \
                and path.suffix in {".md", ".py", ".json", ".yaml", ".ps1", ".toml", ".txt", ""}:
            yield path


def test_no_forbidden_initials():
    bad = [str(p) for p in text_files() if "D" + "G" in p.read_text(encoding="utf-8", errors="ignore")]
    assert bad == []


def test_markdown_has_no_cr():
    bad = [str(p) for p in ROOT.rglob("*.md")
           if not (set(p.relative_to(ROOT).parts) & SKIP_DIRS) and b"\r" in p.read_bytes()]
    assert bad == []


def test_skills_use_memo_path_command():
    for name in ("po-process", "customer-po-learn"):
        _, body = frontmatter(SKILLS / name / "SKILL.md")
        assert "memo-path" in body


def test_cidn_skill_rules():
    _, body = frontmatter(SKILLS / "cidn-make" / "SKILL.md")
    for word in ("workroom cidn", "--qty", "계산하지", "반올림", "확인받"):
        assert word in body


def test_extraction_rules_explain_site():
    text = (SKILLS / "po-process" / "references" / "extraction-rules.md").read_text(encoding="utf-8")
    for word in ('"현장"', "파일 이름", "STOCK", "줄이지"):
        assert word in text


def test_docs_have_no_scheduled_run():
    paths = [ROOT / "README.md", ROOT / "CLAUDE.md", ROOT / "install.ps1", ROOT / "pc-setup" / "PC준비_안내.md",
             ROOT / "pc-setup" / "업무지침.md", ROOT / "docs" / "인수인계.md"]
    paths += sorted(SKILLS.glob("**/SKILL.md"))
    for path in paths:
        text = path.read_text(encoding="utf-8")
        for word in ("16시", "예정됨", "예약 작업", "예약된 작업", "지금 실행"):
            assert word not in text, f"{path.name}: {word}"


NEW_FOLDERS = ("PO입력", "Approved TP", "Factory CIDN", "T&C출력", "키인파일출력", "CIDN출력", "PO누적")
OLD_TERM = "공장 item" + " code"      # 옛 이름(설계 22절의 제안 단계에서만 쓰였다). 공장코드 로 바꿨다


def test_docs_name_new_folders_and_skills():
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    for word in NEW_FOLDERS + ("공장코드.xlsx", "키인_", "새 TP 왔어", "공장 CI 왔어", "고객표 만들어 줘"):
        assert word in readme
    claude = (ROOT / "CLAUDE.md").read_text(encoding="utf-8")
    for name in ("customer-import", "tp-update", "factory-cidn"):
        assert name in claude
    for word in NEW_FOLDERS + ("공장코드.xlsx",):
        assert word in claude


def test_claude_md_forbids_editing_ledger_codes_keyin_directly():
    text = (ROOT / "CLAUDE.md").read_text(encoding="utf-8")
    forbidden = text.split("## 하지 않는 것", 1)[1]
    for word in ("PO누적", "공장코드", "키인 파일", "factory-add", "tp-apply", "factory-apply"):
        assert word in forbidden
    assert "docs/인수인계.md" in text.replace(chr(92), "/") and "그때만" in text      # 개발 제한 해제는 대표가 말할 때만


def test_docs_do_not_use_old_folder_names_as_places():
    for path in (ROOT / "README.md", ROOT / "CLAUDE.md", ROOT / "pc-setup" / "PC준비_안내.md"):
        text = path.read_text(encoding="utf-8")
        for old in ("`C:\\PO작업실\\입력`", "`C:\\PO작업실\\출력`", "`입력`(PO PDF", "`출력`(결과)", "`입력` 폴더", "`출력` 폴더"):
            assert old not in text, f"{path.name}: {old}"


def test_po_process_reports_keyin_ledger_and_missing_factory_code():
    for path in (SKILLS / "po-process" / "SKILL.md", SKILLS / "po-process" / "references" / "extraction-rules.md"):
        text = path.read_text(encoding="utf-8")
        for word in ("키인 파일", "PO누적", "공장코드 없음"):
            assert word in text, f"{path.name}: {word}"
    _, body = frontmatter(SKILLS / "po-process" / "SKILL.md")
    assert "PO입력" in body and "T&C출력" in body and "키인파일출력" in body


def test_po_reprocess_also_cleans_keyin_and_ledger():
    _, body = frontmatter(SKILLS / "po-reprocess" / "SKILL.md")
    for word in ("키인 파일", "PO누적", "TP", "백업"):
        assert word in body


def test_work_order_names_new_folders():
    _, body = frontmatter(SKILLS / "work-order" / "SKILL.md")
    for word in ("공장서류기록.csv", "TP기록.csv", "PO누적"):
        assert word in body


def test_handoff_records_todays_decisions_and_open_questions():
    text = (ROOT / "docs" / "인수인계.md").read_text(encoding="utf-8")
    for word in NEW_FOLDERS + ("공장코드.xlsx", "TP기록.csv", "공장서류기록.csv", "소수 3자리", "숨은 시트", "예약 실행",
                              "customers-import", "tp-apply", "factory-apply", "factory-add", "check-factory", "customer-link",
                              "tp-update", "factory-cidn", "customer-import", "Task 14", "Claude in Chrome",
                              "친구 질문 14", "21", "24-1", "25", "28~31", "실제 PO"):
        assert word in text, word


def test_no_real_names_in_repo_text():
    """이 계획이 더하거나 고친 글에 옛 이름(공장 item code)이 없다. 설계 22절(제안 기록)은 그대로 둔다."""
    paths = [ROOT / "README.md", ROOT / "CLAUDE.md", ROOT / "docs" / "인수인계.md", ROOT / "workroom" / "about.py",
             ROOT / "pc-setup" / "PC준비_안내.md"] + sorted(SKILLS.glob("**/*.md")) + sorted((ROOT / "workroom").glob("*.py"))
    bad = [p.name for p in paths if OLD_TERM in p.read_text(encoding="utf-8").lower()]
    assert bad == []


def test_no_known_real_codes_in_repo_text():
    """친구 자료에서 나온 실제 품목코드 · 견적번호 모양이 저장소 글에 없다."""
    needles = ["0130" + "A0A", "Q4662" + "77", "PUR20" + "26", "에너" + "스터", "ENER" + "STER", "LAP-" + "TRN", "LPP-" + "TRN",
               "PW0" + "66-", "BMW" + "17-", "신한" + "은행"]
    # 2026-11-24 대표 결정: 설치 순서 문서의 사이트 시험 준비물 한 줄(과 그 답 줄)만 예외. 다른 곳 · 다른 코드는 그대로 막는다
    allowed = {"설치_순서.md": ("0130" + "A0A6", "BMW" + "17-16442941")}

    def text_of(p):
        text = p.read_text(encoding="utf-8", errors="ignore")
        for code in allowed.get(p.name, ()):
            assert text.count(code) <= 2, (p.name, code)       # 준비물 한 줄 + 답 한 줄까지만
            text = text.replace(code, "")
        return text
    bad = [(p.name, n) for p in text_files() for n in needles if n in text_of(p)]
    words = re.compile(r"\b(E" + r"ON|이" + r"온)\b")     # 실제 고객 약칭 · 이름(XEON 같은 글자 안은 괜찮음)
    bad += [(p.name, m.group(0)) for p in text_files() for m in words.finditer(p.read_text(encoding="utf-8", errors="ignore"))]
    assert bad == []


def test_readme_describes_built_fs_category_check():
    text = (ROOT / "README.md").read_text(encoding="utf-8")
    assert "다음 작업에서 더할 예정" not in text and "아직 없음" not in text
    assert "새 품목" in text and "처음 보는 분류" in text


def test_screen_update_skill_reads_category():
    _, body = frontmatter(SKILLS / "screen-update" / "SKILL.md")
    for word in ("FS Category", "코드=율:분류", "이 품목 분류는 무엇인가요", "처음 보는 분류"):
        assert word in body


def test_readme_says_who_may_edit_which_table():
    text = (ROOT / "README.md").read_text(encoding="utf-8")
    assert "엑셀에서 직접 고쳐도 됩니다" in text and "Claude 는" in text
    assert "고객표 · 공장코드 · PO누적 · 키인 파일을 엑셀에서 직접 고치지 않습니다" not in text
    handoff = (ROOT / "docs" / "인수인계.md").read_text(encoding="utf-8")
    assert "다음 날이나" not in handoff
    assert "원화 → 유로" in handoff


CHROME_GUIDE = ROOT / "pc-setup" / "크롬확장_설치_안내.md"
CHROME_STORE = "https://chromewebstore.google.com/detail/claude/fcoeoabgfenejglbffodgkkbkcdhcgfn"


def test_chrome_guide_has_install_and_test_steps():
    text = CHROME_GUIDE.read_text(encoding="utf-8")
    for word in (CHROME_STORE, "claude.com", "같은 계정", "https://www.wikipedia.org", "사이트 시험해 줘", "사이트시험_결과.md",
                 "아무것도 누르거나 입력하지 마", "비밀번호", "회사 보안", "다시 켰"):
        assert word in text, word


def test_chrome_guide_is_linked_from_readme_and_pc_guide():
    for path in (ROOT / "README.md", ROOT / "pc-setup" / "PC준비_안내.md"):
        assert "크롬확장_설치_안내.md" in path.read_text(encoding="utf-8"), path.name


def test_tp_update_skill_always_rereads_the_pdf():   # 최종 고침 C-7: 2번과 3번이 서로 다른 말을 하지 않게
    _, body = frontmatter(SKILLS / "tp-update" / "SKILL.md")
    assert "다시 읽지 않고" not in body
    assert "「아직 쓰지 않음」이어도" in body and "승인TP합계" in body


def test_no_control_characters_in_repo_text():
    """정규식 \b 가 백스페이스 글자(0x08)로 들어가 검사가 아무것도 못 잡은 일이 있었다(검증2). 탭 · 줄바꿈 말고 제어 글자는 없다."""
    bad = [(p.name, sorted({b for b in p.read_bytes() if b < 32 and b not in (9, 10, 13)})) for p in text_files()]
    assert [item for item in bad if item[1]] == []


def test_claude_md_keeps_in_between_notes_in_korean():
    """11-20 실제 서류 시험: 도구 사이 한 줄 안내가 영어로 두 번 나왔다(「Re-read matches…」 · 「A new mail just arrived…」)."""
    text = (ROOT / "CLAUDE.md").read_text(encoding="utf-8")
    assert "중간 안내" in text and "영어 문장을 쓰지 않습니다" in text


def test_skill_notes_do_not_show_command_names():
    """11-20 실제 서류 시험: 「손으로 처리함」 기록 메모에 「cidn 으로 손으로 만듦」이 그대로 나왔다."""
    notes = [m.group(1) for p in SKILLS.glob("*/SKILL.md")
             for m in re.finditer(r'--note "([^"]*)"', p.read_text(encoding="utf-8"))]
    assert notes and [n for n in notes if re.search(r"[a-z]{3,}", n)] == []


def test_instructions_box_is_under_my_claude():
    """2026-11-24 앱이 바뀌어 지침 칸이 「설정 → 계정 → 프로필」에서 「설정 → 내 Claude → 지침」으로 옮겨졌다."""
    for path in (ROOT / "install.ps1", ROOT / "workroom" / "pcsetup.py", ROOT / "pc-setup" / "PC준비_안내.md"):
        text = path.read_text(encoding="utf-8")
        assert "내 Claude" in text, path.name
        assert "계정 → 프로필" not in text and "**`계정`**" not in text, path.name


def test_chrome_guide_explains_popup_allow_both_ways():
    """2026-11-24 대표 요청: 회사 시스템이 결과를 새 창으로 띄울 때 팝업 허용 — 주소창에서 바로 · 설정에서 미리, 도메인 넣는 법."""
    text = CHROME_GUIDE.read_text(encoding="utf-8")
    for word in ("팝업", "주소창 오른쪽", "항상 허용", "chrome://settings/content/popups", "[*.]",
                 ".co.kr", "IP", "모든 사이트", "회사 시스템 주소 하나만"):
        assert word in text, word


def test_factory_lookup_can_also_walk_the_tc_history():
    """2026-11-24 대표 요청: T&C 이력 185개도 크롬 확장으로 조회. 말로 한 목록만 쓰고(섞지 않음), 시스템에 없는 코드는 묻고 기록."""
    head, body = frontmatter(SKILLS / "factory-lookup" / "SKILL.md")
    assert "T&C 이력 공장코드 사이트에서 찾아 줘" in head
    for word in ("factory-history --count 20", "factory-missing", "섞지 않는다", "factory-notfound", "다음 20개",
                 "다른 일", "기다"):
        assert word in body, word


# ---- 11-24 이중 검증에서 고친 설치 문서(다시 틀어지지 않게) ----

def _read(rel):
    return (ROOT / rel).read_text(encoding="utf-8")


def test_install_order_keeps_factory_pdfs_for_step_9_and_points_blocked_chrome_to_tc_capture():
    text = _read("pc-setup/설치_순서.md")
    assert "시험용 PO · TP · 공장 CI · DN · PL PDF 는 남겨 둠" in text
    assert "6번은 건너뛰고 공장코드는 7번의 캡처 길(「T&C 이력에서 공장코드를 찾고 싶어." in text
    assert "덮어썼는지(가짜 예시 양식이면" not in text and "「CI · DN 양식이 없습니다」로 멈춤" in text
    assert "70분 남짓" in text and "10번(메일)은 다음으로" in text


def test_waiting_note_in_docs_matches_the_program():
    """프로그램은 기다렸다는 알림을 출력 끝에 「알림: … 기다렸다가 했습니다」로 붙인다(옛 「… 기다립니다」 문구는 없음)."""
    from workroom import worklock
    src = (ROOT / "workroom" / "worklock.py").read_text(encoding="utf-8")
    assert "기다렸다가 했습니다" in src and "끝날 때까지 기다립니다" not in src
    for rel in ("pc-setup/설치_순서.md", "pc-setup/PC준비_안내.md", ".claude/skills/factory-lookup/SKILL.md"):
        text = _read(rel)
        assert "기다립니다」" not in text and "기다립니다…" not in text, rel
        assert "기다렸다가 했습니다" in text, rel
    assert f"{worklock.WAIT_SECONDS}초를 넘기면" in _read("pc-setup/설치_순서.md")


def test_guide_asks_keys_in_the_order_the_installer_does():
    """설치 화면은 firecrawl 키를 먼저, 주소 승인키를 나중에 묻는다 — 안내서 2절도 같은 순서."""
    text = _read("pc-setup/PC준비_안내.md")
    assert text.index("### firecrawl 키") < text.index("### 주소 승인키")


def test_factory_lookup_falls_back_to_factory_capture():
    assert "화면 캡처(factory-capture)로 넘긴다" in frontmatter(ROOT / ".claude/skills/factory-lookup/SKILL.md")[0]


def test_install_step_2_checks_package_sites_first_and_hides_the_fix():
    """2번은 설치 한 줄 전에 크롬으로 pypi · npm 주소를 열어 보고, 해결책(회사 인증서 · 막힘)은 ▶ 숨김 칸에 둔다."""
    text = _read("pc-setup/설치_순서.md")
    step2 = text[text.index("## 2. 설치 한 줄"):text.index("## 3. ")]
    assert step2.index("https://pypi.org") < step2.index("irm https://raw.githubusercontent.com")
    assert "https://registry.npmjs.org" in step2
    box = step2[step2.index("<summary>▶ 주소가 안 열리거나"):]
    box = box[:box.index("</details>")]
    assert "$env:UV_SYSTEM_CERTS = '1'" in box and "UV_NATIVE_TLS" in box and "그대로 진행" in box


def test_skills_cover_what_the_friend_role_play_test_found():
    """11-24 새 Claude 가 친구처럼 문서대로 일해 본 시험에서 빈 곳: PO 가 둘 이상 · 비슷한 PO번호 · 합계 다름."""
    cidn = _read(".claude/skills/factory-cidn/SKILL.md")
    assert "--po \\\"<PO번호>\\\"" in cidn or '--po "<PO번호>"' in cidn
    assert "고객 PL 이 만들어지지 않으니" in cidn
    assert "비슷한 PO번호: …" in _read(".claude/skills/cidn-make/SKILL.md")
    assert "`품목 금액 합과 PO 합계가 다릅니다` 이면" in _read(".claude/skills/po-process/SKILL.md")
    for rel in (".claude/skills/po-process/references/extraction-rules.md", ".claude/skills/factory-cidn/SKILL.md"):
        assert "화면 캡처를 주세요(`screen-update`)" not in _read(rel), rel


def test_install_step_4_lists_where_every_mailed_file_goes():
    """2026-11-25 대표 요청: 메일로 받은 파일 13개(표 5 · PO · TP · 공장 CI · DN · PL 6)를 어느 폴더에 넣는지 4번에 표로."""
    text = _read("pc-setup/설치_순서.md")
    step4 = text[text.index("## 4. 회사 표 넣기"):text.index("## 5. ")]
    table = step4[step4.index("**메일로 받은 파일 13개"):step4.index("1. 0번 메일의 첨부를 내려받음")]
    for folder in (r"`C:\PO작업실`", r"`C:\PO작업실\T&C이력`", r"`C:\PO작업실\PO입력`",
                   r"`C:\PO작업실\Approved TP`", r"`C:\PO작업실\Factory CIDN`"):
        assert folder in table, folder
    for when in ("8번", "9-1번", "9-2번", "2번 설치 화면"):
        assert when in table, when
    step0 = text[text.index("## 0. 가기 전"):text.index("## 1. ")]
    assert "파일 13개" in step0 and "4번 표" in step0


def test_install_order_expired_tp_answer_matches_the_skill_buttons():
    """유효기간 지난 TP 의 선택 창 단추는 「그래도 넣어 줘」 · 「새 TP 받을게」(tp-update) — 설치 순서 9-1 본문과 접는 칸도 같은 말."""
    skill = _read(".claude/skills/tp-update/SKILL.md")
    assert "「그래도 넣어 줘」 · 「새 TP 받을게」" in skill
    text = _read("pc-setup/설치_순서.md")
    step91 = text[text.index("### 9-1. 공장 승인 TP"):text.index("### 9-2. ")]
    assert "유효기간" in step91 and "「그래도 넣어 줘」" in step91            # 접는 칸을 열지 않아도 본문에서 보인다
    box = text[text.index("<summary>▶ TP 가 맞는 PO 가 없거나 유효기간이 지났을 때"):]
    box = box[:box.index("</details>")]
    assert "「그래도 넣어 줘」" in box and "「새 TP 받을게」" in box
    assert "맞을 때만 「예」" not in box


def test_site_check_reads_the_open_order_entry_screen_without_typing():
    """11-26 대표 결정: 주문 입력 도우미를 만들기 전에, 열어 둔 주문 입력 화면을 읽어 적기만 한다(칸에 넣지 않음)."""
    path = SKILLS / "site-check" / "SKILL.md"
    _, body = frontmatter(path)
    said = "chrome 에서 열어 놓은 사이트 시험해 줘"
    assert said in path.read_text(encoding="utf-8").split("---")[1]            # 부르는 말
    part = body[body.index("## 열어 둔 주문 입력 화면 읽기"):body.index("## 방식 기록")]
    for word in ("칸에 아무것도 넣지 않는다", "누르지 않는다", "칸 이름", "칸의 종류", "줄을 늘리는", "엑셀 올리기",
                 "저장", "자동으로 채워", "글자로 읽히는지", "사이트시험_결과.md", "## 주문 입력 화면"):
        assert word in part, word
    assert "마크업 조회 화면을 열어" not in part                                # 마크업 화면부터 묻지 않는다
    prompts = (ROOT / "프롬프트_모음.txt").read_text(encoding="utf-8")
    assert said in prompts and "칸에는 아무것도 넣지 마" in prompts
    row = next(l for l in (ROOT / "CLAUDE.md").read_text(encoding="utf-8").splitlines() if l.startswith("| `site-check`"))
    assert said in row and "읽기만" in row


def test_install_order_has_the_order_entry_screen_reading_step():
    """11-26 대표 요청: 설치 날 6-4 에서 주문 입력 화면도 읽어 온다(읽기만) — 말은 프롬프트 모음과 글자까지 같게."""
    said = "크롬에 주문 입력 화면을 열어 두었어. chrome 에서 열어 놓은 사이트 시험해 줘. 읽기만 하고 칸에는 아무것도 넣지 마"
    assert said in (ROOT / "프롬프트_모음.txt").read_text(encoding="utf-8")
    text = _read("pc-setup/설치_순서.md")
    step = text[text.index("### 6-4. 회사 시스템 준비"):text.index("## 7. 공장코드 첫 묶음")]
    assert said in step
    part = step[step.index("12. "):step.index(said)]
    for word in ("주문 입력 화면", "칸에 아무것도 넣지 않", "사이트시험_결과.md", "대표"):
        assert word in part, word


def test_chrome_test_site_is_not_one_the_extension_blocks():
    """11-28 친구 PC: 크롬 확장은 네이버를 열지 않는다(「This site is not allowed due to safety restrictions」) — 시험 주소는 위키백과."""
    said = "크롬에서 새 탭으로 https://www.wikipedia.org 를 열고, 페이지 제목과 화면에 보이는 언어 이름 다섯 개만 읽어 줘. 아무것도 누르거나 입력하지 마."
    for name in ("pc-setup/설치_순서.md", "pc-setup/크롬확장_설치_안내.md", "프롬프트_모음.txt"):
        text = _read(name)
        assert said in text, name
        assert "naver" not in text and "네이버 첫 화면" not in text, name
    order = _read("pc-setup/설치_순서.md")
    assert "safety restrictions" in order                       # 막힌 화면이 나오면 무엇인지 적혀 있다


def test_field_survey_guide_only_looks_and_asks_where_factory_codes_come_from():
    """11-29: 실제 PC 에서 보고 적어 오는 조사 안내. 고치지 않고, 시험용 가짜 공장코드부터 보고, 본 것과 짐작을 가른다."""
    text = _read("pc-setup/현장_조사_안내.md")
    said = "pc-setup\\현장_조사_안내.md 를 읽고 그대로 조사해 줘"
    assert said in text and said in _read("프롬프트_모음.txt")
    for word in ("보기만 한다", "조회만", "아무것도 넣지 않는다", "모르면 「모름」", "check-factory", "2026-11-17", "「캡처」",
                 "Claude 는 지우지 않는다", "다시 처리해 줘", "어디에서 보고", "두 번 다 같았나요", "대조표", "ITEM CODE",
                 "따로 뜬 창", "자기가 연 탭만", "safety restrictions", "사이트 시험해 줘", "chrome 에서 열어 놓은 사이트 시험해 줘",
                 "작업지시서\\현장조사_", "사용자가 말한 것", "짐작(확인 안 됨)"):
        assert word in text, word
    for cmd in ("markup-add", "factory-add", "tc-fill", "tp-apply", "factory-apply", "reprocess "):
        assert cmd not in text, cmd                              # 고치는 명령을 Claude 에게 시키지 않는다
    assert "공장코드표 점검해 줘" in _read("프롬프트_모음.txt")


def test_factory_order_number_skill_reads_confirms_then_writes():
    """설계 25.10: 주문을 넣은 뒤의 화면 · 접수 서류에서 공장 주문번호를 읽어 확인받고 factory-order 로만 넣는다."""
    path = SKILLS / "screen-update" / "SKILL.md"
    head = path.read_text(encoding="utf-8").split("---")[1]
    for said in ("공장 PO넘버 입력해 줘", "공장 주문번호 넣어 줘", "주문 접수 서류 왔어"):
        assert said in head, said
    _, body = frontmatter(path)
    part = body[body.index("### 공장 주문번호(공장 PO 번호)를 넣을 때"):]
    for word in ("factory-order", "Customer PO Number", "고객의 PO번호가 아니다", "글자 그대로", "짐작하지 않고", "확인받는다",
                 "「네」를 들은 뒤", "바꾸지 않았습니다", "대신 고르지 않는다", "주문 접수 확인 서류", "PO 하나에 번호 하나"):
        assert word in part, word
    assert "공장 PO넘버 입력해 줘" in _read("프롬프트_모음.txt") and "공장 PO넘버 입력해 줘" in _read("README.md")
    row = next(l for l in _read("CLAUDE.md").splitlines() if l.startswith("| `screen-update`"))
    assert "공장 PO넘버 입력해 줘" in row and "factory-order" in row
    cidn = _read(".claude/skills/factory-cidn/SKILL.md")
    assert "확인 없이 그 PO 로 만듭니다" in cidn
    # 설계 25.11: 표와 다른 공장 코드 — 보여 주고 확인받고, 표는 고치지 않는다
    for word in ("표에는 <옛 코드> — 이 PO 에만 <새 코드> 로 적습니다", "공장코드표는 고치지 않는다", "표는 그대로 두고",
                 "다른 줄로 돌리지 말고", "키인 파일도 바뀌지 않는다"):
        assert word in cidn, word
    check = _read(".claude/skills/markup-check/SKILL.md")
    assert "PO누적의 공장 코드가 공장코드표와 다른 줄" in check and "고칠 것은 없습니다" in check
