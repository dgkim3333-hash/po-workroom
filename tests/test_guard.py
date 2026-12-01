"""안전장치 훅(.claude/hooks/guard.py) 시험.

Claude 가 파일을 쓰거나 고치기(Read 는 PO입력 원본만) 직전에 Claude 앱이 이 검사 프로그램을 부른다.
확실히 막을 곳만 막고, 애매하거나 검사 프로그램이 스스로 고장 나면 통과시킨다(지금처럼 훅이 없는 것과 같아질 뿐).
"""
import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import unicodedata
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
GUARD = ROOT / ".claude" / "hooks" / "guard.py"


def load_guard():
    spec = importlib.util.spec_from_file_location("guard_under_test", GUARD)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


@pytest.fixture
def guard():
    return load_guard()


@pytest.fixture
def place(tmp_path):
    """가짜 저장소 + 가짜 자료 폴더. 저장소의 작업실위치.txt 가 자료 폴더를 가리킨다."""
    repo = tmp_path / "repo"
    data = tmp_path / "자료"
    (repo / ".claude" / "hooks").mkdir(parents=True)
    data.mkdir()
    (repo / "작업실위치.txt").write_text(str(data) + "\n", encoding="utf-8")
    return repo, data


def ask(guard, repo, tool, path, cwd=None):
    key = "notebook_path" if tool == "NotebookEdit" else "file_path"
    payload = {"hook_event_name": "PreToolUse", "tool_name": tool, "tool_input": {key: str(path)},
               "cwd": str(cwd or repo)}
    return guard.decide(payload, repo)


# ---------- 자료 폴더: 막는 곳 ----------

@pytest.mark.parametrize("rel", [
    "마크업표.xlsx", "공장코드.xlsx", "고객표.xlsx", "CIDN양식.xlsx",
    "PO누적/PO누적.xlsx", "T&C출력/T&C_PO-1001.xlsx", "키인파일출력/키인_PO-1001.xlsx", "Factory CIDN출력/CI_PO-1001.xlsx",
    "처리기록.csv", "출하기록.csv", "TP기록.csv", "공장서류기록.csv", "사이트방식기록.csv", "메일/메일기록.csv",
    "작업실설정.yaml", "실행기록.txt", "안전장치기록.txt",
    "메일/메일설정.yaml", "메일/메일가져오기.json", "메일/이슈/ISSUE-1.json", "메일/메일함/m1/body.txt",
    "메일/메일입력/a.msg", "메일/가져온메일/2026-11-20/a.msg", "메일/오늘의업무/업무정리.md",
    "PO입력/ACME_PO-1001.pdf", "Approved TP/TP-1.pdf", "Factory CIDN/CI-1.pdf", "T&C이력/이력.txt",
    "확인필요/ACME_PO-1001.txt", "백업/마크업표_20261120.txt",
    "추출/읽기용/ACME_PO-1001.pdf", "추출/처리중/PO-1001.json",
])
@pytest.mark.parametrize("tool", ["Write", "Edit", "MultiEdit", "NotebookEdit"])
def test_blocks_writing_company_files(guard, place, rel, tool):
    repo, data = place
    block = ask(guard, repo, tool, data / rel)
    assert block is not None, rel
    assert "안전장치가 막았습니다" in block.reason
    assert "우회하지" in block.reason and "대표에게 알려 주세요" in block.reason


@pytest.mark.parametrize("rel", [
    "추출/ACME_PO-1001.json", "추출/TP_TP-1.json", "추출/공장_CI-1.json",
    "고객메모/ACME.md", "사이트시험_결과.md", "작업지시서/작업지시서_20261120_1400.md",
])
def test_allows_what_claude_writes_on_purpose(guard, place, rel):
    repo, data = place
    for tool in ("Write", "Edit"):
        assert ask(guard, repo, tool, data / rel) is None, rel


def test_reading_po_originals_is_blocked_but_reading_copies_and_tables_is_not(guard, place):
    repo, data = place
    assert ask(guard, repo, "Read", data / "PO입력" / "ACME_PO-1001.pdf") is not None
    assert ask(guard, repo, "Read", data / "추출" / "읽기용" / "ACME_PO-1001.pdf") is None
    assert ask(guard, repo, "Read", data / "마크업표.xlsx") is None
    assert ask(guard, repo, "Read", data / "Approved TP" / "TP-1.pdf") is None
    assert ask(guard, repo, "Read", repo / "workroom" / "process.py") is None


def test_files_outside_both_places_are_left_alone(guard, place, tmp_path):
    repo, _ = place
    for path in (tmp_path / "임시" / "이슈메모_1.json", tmp_path / "다른자료" / "마크업표.xlsx",
                 Path(str(tmp_path / "자료") + "_시험") / "마크업표.xlsx"):    # 이름만 비슷한 옆 폴더
        assert ask(guard, repo, "Write", path) is None, path


# ---------- 저장소: 코드 · 시험 · 설정 ----------

@pytest.mark.parametrize("rel", [
    "workroom/process.py", "tests/test_flow.py", ".claude/settings.json", ".claude/settings.local.json",
    ".claude/hooks/guard.py", ".claude/skills/po-process/SKILL.md", "CLAUDE.md", "작업실위치.txt",
    "pyproject.toml", "uv.lock", "install.ps1", "pc-setup/setup.ps1", ".python-version",
])
def test_blocks_program_files(guard, place, rel):
    repo, _ = place
    block = ask(guard, repo, "Edit", repo / rel)
    assert block is not None, rel
    assert "대표에게 알려 주세요" in block.reason


def test_developer_pc_marker_opens_program_files_but_not_company_files(guard, place):
    repo, data = place
    (repo / guard.DEV_MARKER).write_text("", encoding="utf-8")
    assert ask(guard, repo, "Edit", repo / "workroom" / "process.py") is None
    assert ask(guard, repo, "Write", repo / ".claude" / "settings.json") is None
    assert ask(guard, repo, "Write", data / "마크업표.xlsx") is not None
    assert ask(guard, repo, "Read", data / "PO입력" / "a.pdf") is not None


def test_marker_name_is_kept_out_of_git():
    guard = load_guard()
    lines = (ROOT / ".gitignore").read_text(encoding="utf-8").splitlines()
    assert guard.DEV_MARKER in lines


# ---------- 경로 모양이 달라도 알아본다 ----------

def test_path_spelling_variants_are_still_blocked(guard, place):
    repo, data = place
    target = str(data / "마크업표.xlsx")
    variants = [
        target.replace("\\", "/"),
        target.upper() if os.name == "nt" else target,
        str(data / "추출" / ".." / "마크업표.xlsx"),
        str(data / "추출" / ".." / "작업실설정.yaml"),          # 「..」 을 풀지 않으면 추출 아래로 보인다
        unicodedata.normalize("NFD", target),
    ]
    for path in variants:
        assert ask(guard, repo, "Write", path) is not None, path


def test_relative_path_is_read_from_the_session_folder(guard, place):
    repo, data = place
    assert ask(guard, repo, "Write", "마크업표.xlsx", cwd=data) is not None
    assert ask(guard, repo, "Write", "workroom/x.py", cwd=repo) is not None
    assert ask(guard, repo, "Write", "추출/a.json", cwd=data) is None


def test_location_file_with_bom_and_spaces_still_works(guard, place):
    repo, data = place
    (repo / "작업실위치.txt").write_text("\ufeff  " + str(data) + "  \r\n", encoding="utf-8")
    assert ask(guard, repo, "Write", data / "마크업표.xlsx") is not None


def test_without_location_file_only_program_files_are_guarded(guard, place):
    repo, data = place
    (repo / "작업실위치.txt").unlink()
    assert ask(guard, repo, "Write", data / "마크업표.xlsx") is None
    assert ask(guard, repo, "Write", repo / "workroom" / "x.py") is not None
    (repo / "작업실위치.txt").write_text("", encoding="utf-8")
    assert ask(guard, repo, "Write", data / "마크업표.xlsx") is None


def test_location_pointing_at_drive_root_or_repo_is_ignored(guard, place):
    repo, data = place
    (repo / "작업실위치.txt").write_text(str(Path(data.anchor)), encoding="utf-8")
    assert ask(guard, repo, "Write", data / "아무엑셀.xlsx") is None        # 드라이브 전체를 자료 폴더로 보지 않는다
    assert ask(guard, repo, "Write", Path(data.anchor) / "PO입력" / "a.pdf") is None


def test_odd_payloads_pass(guard, place):
    repo, _ = place
    for payload in ({}, {"tool_name": "Write"}, {"tool_name": "Write", "tool_input": {}},
                    {"tool_name": "Write", "tool_input": {"file_path": ""}},
                    {"tool_name": "Write", "tool_input": {"file_path": 3}},
                    {"tool_name": "Bash", "tool_input": {"command": "del 마크업표.xlsx"}},
                    {"tool_name": "Write", "tool_input": "x"}, [], "x", None):
        assert guard.decide(payload, repo) is None


# ---------- 실제 실행(앱이 부르는 그대로) ----------

def run_guard(repo, stdin: bytes):
    script = repo / ".claude" / "hooks" / "guard.py"
    shutil.copy(GUARD, script)
    return subprocess.run([sys.executable, "-I", str(script)], input=stdin, capture_output=True, timeout=30)


def payload_bytes(tool, path):
    return json.dumps({"hook_event_name": "PreToolUse", "tool_name": tool, "tool_input": {"file_path": str(path)},
                       "cwd": "C:\\"}, ensure_ascii=False).encode("utf-8")


def test_blocked_call_prints_deny_json_in_ascii(place):
    repo, data = place
    done = run_guard(repo, payload_bytes("Write", data / "마크업표.xlsx"))
    assert done.returncode == 0
    out = done.stdout.decode("ascii")                    # 한글은 \uXXXX 로 — 윈도 글자판에 상관없이 깨지지 않는다
    answer = json.loads(out)["hookSpecificOutput"]
    assert answer["hookEventName"] == "PreToolUse"
    assert answer["permissionDecision"] == "deny"
    assert "안전장치가 막았습니다" in answer["permissionDecisionReason"]


def test_allowed_call_prints_nothing(place):
    repo, data = place
    done = run_guard(repo, payload_bytes("Write", data / "추출" / "a.json"))
    assert (done.returncode, done.stdout, done.stderr) == (0, b"", b"")


@pytest.mark.parametrize("stdin", [b"", b"not json", b"\xff\xfe\x00", b"[1,2]", b'{"tool_name": "Write"}'])
def test_broken_input_passes_quietly(place, stdin):
    repo, _ = place
    done = run_guard(repo, stdin)
    assert (done.returncode, done.stdout) == (0, b"")


def test_block_is_written_to_the_log(place):
    repo, data = place
    run_guard(repo, payload_bytes("Write", data / "마크업표.xlsx"))
    run_guard(repo, payload_bytes("Write", data / "추출" / "a.json"))
    lines = (data / "안전장치기록.txt").read_text(encoding="utf-8").splitlines()
    assert len(lines) == 1
    assert "막음" in lines[0] and "Write" in lines[0] and "마크업표.xlsx" in lines[0]
    assert re.match(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\t", lines[0])


def test_log_trouble_does_not_stop_the_block(place):
    repo, data = place
    (data / "안전장치기록.txt").mkdir()                 # 기록 파일 자리에 폴더가 있어 쓸 수 없다
    done = run_guard(repo, payload_bytes("Write", data / "마크업표.xlsx"))
    assert json.loads(done.stdout)["hookSpecificOutput"]["permissionDecision"] == "deny"


def test_crash_inside_the_check_passes(place):
    repo, data = place
    (repo / "작업실위치.txt").unlink()
    (repo / "작업실위치.txt").mkdir()                   # 읽을 수 없는 위치 파일 → 자료 폴더 규칙만 빠진다
    done = run_guard(repo, payload_bytes("Write", data / "마크업표.xlsx"))
    assert (done.returncode, done.stdout) == (0, b"")


# ---------- 설정 파일 ----------

def test_settings_turn_the_guard_on():
    settings = json.loads((ROOT / ".claude" / "settings.json").read_text(encoding="utf-8"))
    entries = settings["hooks"]["PreToolUse"]
    assert len(entries) == 1
    entry = entries[0]
    assert set(entry["matcher"].split("|")) == {"Write", "Edit", "MultiEdit", "NotebookEdit", "Read"}
    hook = entry["hooks"][0]
    assert hook["type"] == "command"
    assert hook["command"] == "${CLAUDE_PROJECT_DIR}/.venv/Scripts/python.exe"
    assert hook["args"] == ["-I", "${CLAUDE_PROJECT_DIR}/.claude/hooks/guard.py"]
    assert 0 < hook["timeout"] <= 30
    assert "onFailure" not in hook                     # 검사 프로그램이 고장 나면 막지 않고 통과
    assert settings["permissions"]["allow"]            # 기존 허용 목록은 그대로


def test_install_replaces_the_hooks_folder_on_update():
    text = (ROOT / "install.ps1").read_text(encoding="utf-8")
    assert "(Join-Path '.claude' 'hooks')" in text       # 옛 판의 검사 프로그램이 남지 않게 지우고 새로 넣는다


# ---------- 친구 PC 에서 끄기 · 켜기 · 상태 보기 한 줄(인수인계 11절) ----------

HANDOVER = ROOT / "docs" / "인수인계.md"
FRIEND_LOCAL = r"C:\dev\po-workroom\.claude\settings.local.json"


def switch_line(name):
    text = HANDOVER.read_text(encoding="utf-8")
    match = re.search(r"<!-- 안전장치-" + name + r" -->\n```powershell\n(.+?)\n```", text)
    assert match, name
    line = match.group(1)
    assert "\n" not in line and line.count(FRIEND_LOCAL) == 1    # 붙여 넣기 한 줄 · 친구 PC 의 설치 경로
    return line


def run_powershell(line, local):
    command = line.replace(FRIEND_LOCAL, str(local))
    done = subprocess.run(["powershell", "-NoProfile", "-Command", command], capture_output=True, timeout=60)
    assert done.returncode == 0, done.stderr.decode("cp949", "replace")
    for encoding in ("utf-8", "cp949"):
        try:
            return done.stdout.decode(encoding)
        except UnicodeDecodeError:
            pass
    return done.stdout.decode("utf-8", "replace")


@pytest.mark.skipif(shutil.which("powershell") is None, reason="Windows PowerShell 없음")
def test_switch_lines_turn_hooks_off_and_on_and_keep_other_settings(tmp_path):
    local = tmp_path / "settings.local.json"
    original = {"permissions": {"additionalDirectories": [r"C:\PO작업실"]}}
    local.write_text(json.dumps(original, ensure_ascii=False, indent=2), encoding="utf-8")

    assert "켜짐" in run_powershell(switch_line("상태"), local)
    assert "껐습니다" in run_powershell(switch_line("끄기"), local)
    raw = local.read_bytes()
    assert not raw.startswith(b"\xef\xbb\xbf")
    settings = json.loads(raw.decode("utf-8"))
    assert settings["disableAllHooks"] is True
    assert settings["permissions"]["additionalDirectories"] == [r"C:\PO작업실"]
    assert "꺼짐" in run_powershell(switch_line("상태"), local)

    run_powershell(switch_line("끄기"), local)                 # 두 번 해도 그대로
    assert json.loads(local.read_text(encoding="utf-8"))["disableAllHooks"] is True

    assert "켰습니다" in run_powershell(switch_line("켜기"), local)
    assert json.loads(local.read_text(encoding="utf-8")) == original
    assert "켜짐" in run_powershell(switch_line("상태"), local)


@pytest.mark.skipif(shutil.which("powershell") is None, reason="Windows PowerShell 없음")
def test_switch_lines_work_without_a_local_settings_file(tmp_path):
    local = tmp_path / "settings.local.json"
    assert "켜짐" in run_powershell(switch_line("상태"), local)
    assert "켰습니다" in run_powershell(switch_line("켜기"), local)      # 파일이 없으면 이미 켜진 것 — 만들지 않는다
    assert not local.exists()
    run_powershell(switch_line("끄기"), local)
    assert json.loads(local.read_text(encoding="utf-8")) == {"disableAllHooks": True}


@pytest.mark.skipif(shutil.which("powershell") is None, reason="Windows PowerShell 없음")
def test_switch_lines_handle_bom_file_from_notepad(tmp_path):
    local = tmp_path / "settings.local.json"
    local.write_bytes(b"\xef\xbb\xbf" + json.dumps({"permissions": {}}).encode("utf-8"))
    run_powershell(switch_line("끄기"), local)
    assert json.loads(local.read_text(encoding="utf-8"))["disableAllHooks"] is True


def test_friend_rules_say_not_to_go_around_the_guard():
    claude = (ROOT / "CLAUDE.md").read_text(encoding="utf-8")
    assert "안전장치(훅)가 막으면 우회하지 않습니다" in claude and "안전장치기록.txt" in claude
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    assert "「안전장치가 막았습니다」" in readme and "대표에게 보내 주세요" in readme
    handover = HANDOVER.read_text(encoding="utf-8")
    assert "## 11. 안전장치(훅)" in handover and ".dev-pc" in handover


def test_guard_tables_match_the_handover_table():
    guard = load_guard()
    handover = HANDOVER.read_text(encoding="utf-8")
    section = handover.split("## 11. 안전장치(훅)")[1]
    folders = {"\\".join(part for part in key) for key in guard.DATA_FOLDERS}
    shown = {name.casefold() for name in re.findall(r"`([^`]+)`", section)}
    missing = sorted(f for f in folders if f not in shown)
    assert missing == []                                  # 막는 폴더를 늘리면 문서 표에도 적는다


def test_handover_records_the_safety_work():
    """11-20 안전장치 · 문서 맞춤이 인수인계 머리 · 1절 · 3절 · 4절 · 5절 · 7절 · 10절에 이어져 있다."""
    text = HANDOVER.read_text(encoding="utf-8")
    part = lambda n: text[text.index(f"\n## {n}. "):text.index("\n## ", text.index(f"\n## {n}. ") + 1)]
    last = re.search(r"마지막으로 고친 날: (\d{4}-\d{2}-\d{2})", text.split("## 1.")[0])
    assert last and last.group(1) >= "2026-11-20"           # 안전장치 뒤에 고친 날이어야 한다
    assert "안전장치" in part(1)
    rules = part(3)
    assert "「안전장치 1~5」" in rules and "test_guard.py" in rules and ".dev-pc" in rules
    assert re.search(r"^\| 11-20 \| \*\*안전장치", part(4), re.M)
    checks = part(5)
    assert "안전장치시험.csv" in checks and "| 안전장치(11-20" in checks
    todo = part(7)
    assert "안전장치" in todo.split("\n1. ")[1].split("\n2. ")[0]          # 올리기 항목에 안전장치 커밋
    assert "실제 고객 약칭" in todo
    assert "2026-11-20" in text[text.index("\n## 10. "):text.index("\n## 11. ")]


@pytest.mark.parametrize("tool", ["Write", "Edit", "MultiEdit"])
@pytest.mark.parametrize("marker_there", [False, True])
def test_claude_cannot_make_or_change_the_developer_marker(guard, place, tool, marker_there):
    """친구 PC 에서 Claude 가 .dev-pc 를 만들면 코드 막기가 풀린다 — 표시 파일은 개발 PC 에서도 Claude 가 쓰지 못한다."""
    repo, _ = place
    if marker_there:
        (repo / guard.DEV_MARKER).write_text("", encoding="utf-8")
    block = ask(guard, repo, tool, repo / guard.DEV_MARKER)
    assert block is not None and block.kind == guard.CODE
    assert ask(guard, repo, tool, str(repo / guard.DEV_MARKER).upper()) is not None


def test_claude_md_covers_the_safety_rules():
    text = (ROOT / "CLAUDE.md").read_text(encoding="utf-8")
    split = text.split("## ")
    part = lambda title: next(s for s in split if s.startswith(title))
    work = part("일을 나누는 방법")
    assert r".claude\hooks\guard.py" in work and "추출 JSON" in work and "작업지시서" in work
    assert "마크업 넣어 줘" in work                          # 마크업 없는 품목을 넣는 세 길
    skills = part("스킬")
    assert "「PO번호 ○○ 전부 출하했어. CI DN 만들어 줘」" in skills and "마크업 넣어 줘" in skills
    assert ".dev-pc" in part("개발을 이어 갈 때")
    never = part("하지 않는 것")
    assert "disableAllHooks" in never and ".dev-pc" in never
