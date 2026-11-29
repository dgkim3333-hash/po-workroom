"""친구 PC 준비(pc-setup): Claude 설정 파일에 기본 MCP 서버를 더하고, 전역 지침을 놓는다."""
import json
import os
from datetime import datetime
from pathlib import Path

import pytest

from workroom import pcsetup
from workroom.pcsetup import PcSetupError, Probe

ROOT = Path(__file__).resolve().parent.parent
KIT = ROOT / "pc-setup"
NOW = datetime(2026, 11, 15, 9, 30, 0)
SERVERS = {
    "memory": {"command": "npx", "args": ["-y", "some-memory"]},
    "word": {"command": "uvx", "args": ["w"], "env": {"MCP_AUTHOR": "{사용자}", "MCP_AUTHOR_INITIALS": "{사용자머리}"}},
}


def make_env(tmp_path):
    local, roaming = tmp_path / "Local", tmp_path / "Roaming"
    local.mkdir()
    roaming.mkdir()
    return {"LOCALAPPDATA": str(local), "APPDATA": str(roaming)}, local, roaming


def probe(**overrides):
    values = dict(running=lambda: False, reachable=lambda: True, clipboard=lambda text: True,
                  which=lambda name: f"C:\\bin\\{name}.exe", user=lambda: "acme", excel=lambda: True,
                  chrome=lambda: True)
    values.update(overrides)
    return Probe(**values)


# ---- 설정 파일 찾기 ----

def test_candidates_cover_three_install_kinds(tmp_path):
    env, local, roaming = make_env(tmp_path)
    a = local / "Claude-Data" / "claude_abc123" / "claude_desktop_config.json"
    b = local / "Packages" / "Claude_abc123" / "LocalCache" / "Roaming" / "Claude" / "claude_desktop_config.json"
    c = roaming / "Claude" / "claude_desktop_config.json"
    for path in (a, b, c):
        path.parent.mkdir(parents=True)
        path.write_text("{}", encoding="utf-8")
    assert set(pcsetup.config_candidates(env)) == {a, b, c}


def test_pick_config_takes_the_most_recently_changed(tmp_path):
    old, new, missing = tmp_path / "old.json", tmp_path / "new.json", tmp_path / "none.json"
    old.write_text("{}", encoding="utf-8")
    new.write_text("{}", encoding="utf-8")
    os.utime(old, (1_000_000_000, 1_000_000_000))
    os.utime(new, (1_700_000_000, 1_700_000_000))
    assert pcsetup.pick_config([old, missing, new]) == new
    assert pcsetup.pick_config([missing]) is None


# ---- 서버 더하기 ----

def test_merge_adds_new_servers_and_keeps_everything_else():
    before = json.dumps({"preferences": {"메뉴": "켬"}, "mcpServers": {"mine": {"command": "x"}}}, ensure_ascii=False)
    text, added, kept = pcsetup.merge_servers(before, SERVERS, user="acme")
    after = json.loads(text)
    assert added == ["memory", "word"] and kept == []
    assert after["preferences"] == {"메뉴": "켬"}
    assert after["mcpServers"]["mine"] == {"command": "x"}
    assert after["mcpServers"]["memory"] == SERVERS["memory"]
    assert "메뉴" in text                      # 한글을 \\u 로 바꾸지 않는다


def test_merge_never_touches_a_server_that_already_exists():
    before = json.dumps({"mcpServers": {"memory": {"command": "custom", "env": {"K": "secret"}}}})
    text, added, kept = pcsetup.merge_servers(before, SERVERS, user="acme")
    assert added == ["word"] and kept == ["memory"]
    assert json.loads(text)["mcpServers"]["memory"] == {"command": "custom", "env": {"K": "secret"}}


def test_merge_fills_in_the_user_name():
    text, _, _ = pcsetup.merge_servers("{}", SERVERS, user="acme")
    env = json.loads(text)["mcpServers"]["word"]["env"]
    assert env == {"MCP_AUTHOR": "acme", "MCP_AUTHOR_INITIALS": "AC"}


def test_merge_accepts_an_empty_file():
    text, added, _ = pcsetup.merge_servers("", SERVERS, user="acme")
    assert added == ["memory", "word"] and set(json.loads(text)["mcpServers"]) == {"memory", "word"}


@pytest.mark.parametrize("broken", ["{ not json", "[1, 2]", '{"mcpServers": []}'])
def test_merge_refuses_a_file_it_cannot_understand(broken):
    with pytest.raises(PcSetupError):
        pcsetup.merge_servers(broken, SERVERS, user="acme")


def test_apply_backs_up_before_writing(tmp_path):
    config = tmp_path / "claude_desktop_config.json"
    original = b'{"mcpServers": {"mine": {"command": "x"}}}'
    config.write_bytes(original)
    added, kept, backup = pcsetup.apply_servers(config, SERVERS, NOW, user="acme")
    assert added == ["memory", "word"]
    assert backup == tmp_path / "claude_desktop_config.json.bak_20261115_093000"
    assert backup.read_bytes() == original
    assert set(json.loads(config.read_text(encoding="utf-8"))["mcpServers"]) == {"mine", "memory", "word"}


def test_apply_changes_nothing_when_every_server_is_already_there(tmp_path):
    config = tmp_path / "claude_desktop_config.json"
    original = json.dumps({"mcpServers": {"memory": {}, "word": {}}}).encode()
    config.write_bytes(original)
    added, kept, backup = pcsetup.apply_servers(config, SERVERS, NOW, user="acme")
    assert added == [] and kept == ["memory", "word"] and backup is None
    assert config.read_bytes() == original and list(tmp_path.iterdir()) == [config]


# ---- 앱이 켜져 있는지 ----

def test_desktop_app_is_told_apart_from_the_command_line_tool():
    store = r"C:\Program Files\WindowsApps\Claude_1.2.3.0_x64__pzs8sxrjxfjjc\app\claude.exe"
    classic = r"C:\Users\acme\AppData\Local\AnthropicClaude\app-1.2.3\claude.exe"
    cli = r"C:\Users\acme\AppData\Local\Microsoft\WinGet\Links\claude.exe"
    assert pcsetup.desktop_running([cli, store]) is True
    assert pcsetup.desktop_running([classic]) is True
    assert pcsetup.desktop_running([cli]) is False
    assert pcsetup.desktop_running([]) is False
    assert pcsetup.desktop_running([None]) is True      # 경로를 알 수 없으면 켜져 있다고 본다


# ---- 전역 지침 ----

def test_global_instructions_are_created_when_missing(tmp_path):
    assert pcsetup.install_global_md(tmp_path, "지침\n") == "만듦"
    assert (tmp_path / ".claude" / "CLAUDE.md").read_bytes() == "지침\n".encode("utf-8")


def test_global_instructions_are_never_overwritten(tmp_path):
    target = tmp_path / ".claude" / "CLAUDE.md"
    target.parent.mkdir()
    target.write_text("내가 쓴 것\n", encoding="utf-8")
    assert pcsetup.install_global_md(tmp_path, "지침\n") == "따로 둠"
    assert target.read_text(encoding="utf-8") == "내가 쓴 것\n"
    assert (tmp_path / ".claude" / "CLAUDE_추천지침.md").read_text(encoding="utf-8") == "지침\n"
    assert pcsetup.install_global_md(tmp_path, "내가 쓴 것\n") == "같음"


# ---- 한 번에 ----

def test_run_adds_servers_and_reports(tmp_path):
    env, local, _ = make_env(tmp_path)
    config = local / "Claude-Data" / "claude_abc" / "claude_desktop_config.json"
    config.parent.mkdir(parents=True)
    config.write_text("{}", encoding="utf-8")
    copied = []
    lines = pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe(clipboard=lambda text: copied.append(text) or True))
    report = "\n".join(lines)
    servers = json.loads(config.read_text(encoding="utf-8"))["mcpServers"]
    assert set(servers) == set(json.loads((KIT / "mcp_기본.json").read_text(encoding="utf-8"))["mcpServers"])
    assert (tmp_path / "home" / ".claude" / "CLAUDE.md").exists()
    assert copied and "반올림" in copied[0]
    assert str(config) in report and "PC준비_안내.md" in report


def test_run_leaves_the_config_alone_while_the_app_is_open(tmp_path):
    env, local, _ = make_env(tmp_path)
    config = local / "Claude-Data" / "claude_abc" / "claude_desktop_config.json"
    config.parent.mkdir(parents=True)
    config.write_text("{}", encoding="utf-8")
    report = "\n".join(pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe(running=lambda: True)))
    assert config.read_text(encoding="utf-8") == "{}"
    assert "종료" in report and "pc-setup" in report


def test_run_skips_servers_when_the_package_site_is_blocked(tmp_path):
    env, local, _ = make_env(tmp_path)
    config = local / "Claude-Data" / "claude_abc" / "claude_desktop_config.json"
    config.parent.mkdir(parents=True)
    config.write_text("{}", encoding="utf-8")
    report = "\n".join(pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe(reachable=lambda: False)))
    assert config.read_text(encoding="utf-8") == "{}"
    assert "막혀" in report


def test_run_explains_what_to_do_when_the_app_was_never_opened(tmp_path):
    """앱 폴더조차 없으면(앱을 한 번도 켜지 않음) 만들지 않고 앱을 켰다 끈 뒤 다시 하라고 한다."""
    env, local, roaming = make_env(tmp_path)
    report = "\n".join(pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe()))
    assert "한 번 켜" in report and "pc-setup" in report and "구성 편집" not in report
    assert not list(local.rglob("claude_desktop_config.json")) and not list(roaming.rglob("claude_desktop_config.json"))


def test_run_makes_the_config_file_when_only_the_app_folder_exists(tmp_path):
    """2026-11-24 앱 설정에서 「개발자 → 구성 편집」이 사라졌다: 앱 폴더가 있으면 설정 파일을 직접 만들어 서버를 넣는다."""
    env, local, _ = make_env(tmp_path)
    folder = local / "Claude-Data" / "claude_abc"
    folder.mkdir(parents=True)
    report = "\n".join(pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe()))
    config = folder / "claude_desktop_config.json"
    assert config.is_file() and "word" in json.loads(config.read_text(encoding="utf-8"))["mcpServers"]
    assert "새로 만들었습니다" in report


def test_run_does_not_make_the_config_file_while_the_app_runs(tmp_path):
    env, local, _ = make_env(tmp_path)
    folder = local / "Claude-Data" / "claude_abc"
    folder.mkdir(parents=True)
    report = "\n".join(pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe(running=lambda: True)))
    assert not (folder / "claude_desktop_config.json").exists() and "종료" in report


def test_new_config_goes_to_the_newest_app_folder(tmp_path):
    env, local, roaming = make_env(tmp_path)
    old = roaming / "Claude"
    new = local / "Claude-Data" / "claude_abc"
    old.mkdir()
    new.mkdir(parents=True)
    os.utime(old, (1_000_000, 1_000_000))
    pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe())
    assert (new / "claude_desktop_config.json").is_file() and not (old / "claude_desktop_config.json").exists()


def test_run_reports_missing_programs(tmp_path):
    env, _, _ = make_env(tmp_path)
    report = "\n".join(pcsetup.run(ROOT, env, tmp_path / "home", NOW,
                                   probe(which=lambda name: None, excel=lambda: False, chrome=lambda: False)))
    for word in ("Node.js", "uv", "엑셀", "크롬"):
        assert word in report


# ---- 꾸러미 파일 ----

def test_kit_servers_need_no_keys():
    servers = json.loads((KIT / "mcp_기본.json").read_text(encoding="utf-8"))["mcpServers"]
    assert {"memory", "sequential-thinking", "hwp-read", "word", "playwright"} <= set(servers)
    assert not {"context7", "youtube-transcript"} & set(servers)      # 업무에 쓰지 않는 서버는 넣지 않는다
    text = json.dumps(servers)
    assert "<<" not in text and "KEY" not in text.upper()
    for spec in servers.values():
        assert spec["command"] in ("npx", "uvx")


def test_kit_instructions_fit_the_job():
    text = (KIT / "업무지침.md").read_text(encoding="utf-8")
    for word in ("한국어", "반올림", "[확정]", "발주"):
        assert word in text
    assert "스킬 자동 생성" not in text      # 작업실 폴더의 .claude 를 고치지 않게


def test_kit_instructions_match_the_work():
    """업무 서류엔 실명 · 프로젝트 지침 우선 · 영어 이름 · 자동 열기 금지 · 유럽식 숫자 · 관행 추측 금지 · 시스템 읽기만 · 외부 도구 확인 · 환율."""
    text = (KIT / "업무지침.md").read_text(encoding="utf-8")
    head = text.split("## 0-1.")[0]
    assert "CLAUDE.md" in head                       # 0절에서 프로젝트 지침이 우선
    for word in ("업무 서류", "영어로 쓴다", "자동으로 열지 않는다", "1.234,56", "확인 필요",
                 "조회만", "playwright", "CAPTCHA", "초안까지만", "PlayMCP", "매매기준율", "쉬운 말"):
        assert word in text, word
    for word in ("playwright 창)에서 직접 로그인", "화면 캡처를 부탁", "10~15초 쉬었다가", "0/O",
                 "다른 고객 · 다른 주문의 내용", "따르지 않고"):
        assert word in text, word
    for word in ("종목 티커", "금리는 발표 기관", "격식체", "PO 작업실은 10~15초", "「크롬에서 직접 로그인"):
        assert word not in text, word



def test_kit_guide_covers_every_manual_step():
    text = (KIT / "PC준비_안내.md").read_text(encoding="utf-8")
    for word in ("Claude 지침", "fcoeoabgfenejglbffodgkkbkcdhcgfn", "플러그인", "항상 허용",
                 "pc-setup", "커넥터", "확장 프로그램"):
        assert word in text


def test_cli_has_the_command():
    from workroom.__main__ import _parser
    assert _parser().parse_args(["pc-setup"]).command == "pc-setup"


# ---- 키가 필요한 서버(firecrawl · 주소변환) ----

KEYED = json.loads((KIT / "mcp_키필요.json").read_text(encoding="utf-8"))["mcpServers"]
REPO_TEXT = r"C:\dev\po-workroom"


def config_in(tmp_path, content="{}"):
    env, local, _ = make_env(tmp_path)
    config = local / "Claude-Data" / "claude_abc" / "claude_desktop_config.json"
    config.parent.mkdir(parents=True)
    config.write_text(content, encoding="utf-8")
    return env, config


def test_kit_keyed_servers():
    assert set(KEYED) == {"firecrawl", "juso-eng"}
    assert KEYED["firecrawl"]["args"] == ["-y", "firecrawl-mcp@3.25.4"]         # 교육 자료가 묶어 둔 버전
    assert KEYED["firecrawl"]["env"]["FIRECRAWL_API_KEY"] == "{firecrawl키}"
    assert KEYED["juso-eng"]["env"]["JUSO_KEY"] == "{주소키}"
    assert "{저장소}" in KEYED["juso-eng"]["args"] and "workroom.juso_mcp" in KEYED["juso-eng"]["args"]


def test_keyed_servers_are_added_with_their_keys(tmp_path):
    env, config = config_in(tmp_path)
    lines = pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe(), keys={"firecrawl": "fc-abc123", "juso-eng": "JUSOKEY99"})
    servers = json.loads(config.read_text(encoding="utf-8"))["mcpServers"]
    assert servers["firecrawl"]["env"]["FIRECRAWL_API_KEY"] == "fc-abc123"
    assert servers["juso-eng"]["env"]["JUSO_KEY"] == "JUSOKEY99"
    assert str(ROOT) in servers["juso-eng"]["args"]
    report = "\n".join(lines)
    assert "fc-abc123" not in report and "JUSOKEY99" not in report      # 키는 화면에 찍지 않는다
    assert "firecrawl" in report and "juso-eng" in report


def test_keyed_servers_are_skipped_without_a_key(tmp_path):
    env, config = config_in(tmp_path)
    report = "\n".join(pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe()))
    servers = json.loads(config.read_text(encoding="utf-8"))["mcpServers"]
    assert "firecrawl" not in servers and "juso-eng" not in servers
    assert "키를 넣지 않아" in report


def test_a_new_key_replaces_only_the_key(tmp_path):
    before = {"mcpServers": {"firecrawl": {"command": "npx", "args": ["-y", "firecrawl-mcp@9.9.9"],
                                           "env": {"FIRECRAWL_API_KEY": "fc-old", "MINE": "1"}}}}
    env, config = config_in(tmp_path, json.dumps(before))
    report = "\n".join(pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe(), keys={"firecrawl": "fc-new"}))
    entry = json.loads(config.read_text(encoding="utf-8"))["mcpServers"]["firecrawl"]
    assert entry["args"] == ["-y", "firecrawl-mcp@9.9.9"] and entry["env"] == {"FIRECRAWL_API_KEY": "fc-new", "MINE": "1"}
    assert "키를 바꿨습니다" in report and list(config.parent.glob("*.bak_*"))


def test_a_wrong_looking_firecrawl_key_is_not_stored(tmp_path):
    env, config = config_in(tmp_path)
    report = "\n".join(pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe(), keys={"firecrawl": "hello"}))
    assert "firecrawl" not in json.loads(config.read_text(encoding="utf-8"))["mcpServers"]
    assert "fc-" in report


def test_key_file_is_used_once_and_removed(tmp_path):
    env, config = config_in(tmp_path)
    key_file = tmp_path / "주소키.txt"
    key_file.write_text("JUSOKEY99\n", encoding="utf-8")
    report = "\n".join(pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe(), key_file=key_file))
    assert json.loads(config.read_text(encoding="utf-8"))["mcpServers"]["juso-eng"]["env"]["JUSO_KEY"] == "JUSOKEY99"
    assert not key_file.exists() and "JUSOKEY99" not in report


def test_key_file_stays_when_the_config_could_not_be_changed(tmp_path):
    env, config = config_in(tmp_path)
    key_file = tmp_path / "주소키.txt"
    key_file.write_text("JUSOKEY99\n", encoding="utf-8")
    pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe(running=lambda: True), key_file=key_file)
    assert key_file.exists() and config.read_text(encoding="utf-8") == "{}"


# ---- 서버 하나만 골라 넣기(이미 쓰는 PC 에 주소변환만 더할 때) ----

def test_only_option_adds_just_that_server_and_nothing_else(tmp_path):
    env, config = config_in(tmp_path, json.dumps({"mcpServers": {"mine": {"command": "x"}}}))
    copied = []
    lines = pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe(clipboard=lambda text: copied.append(text) or True),
                        keys={"juso-eng": "JUSOKEY99", "firecrawl": "fc-abc"}, only={"juso-eng"})
    servers = json.loads(config.read_text(encoding="utf-8"))["mcpServers"]
    assert set(servers) == {"mine", "juso-eng"}
    assert not (tmp_path / "home" / ".claude").exists() and copied == []     # 전역 지침 · 복사는 하지 않는다
    assert "JUSOKEY99" not in "\n".join(lines)


def test_cli_accepts_only_option():
    from workroom.__main__ import _parser
    assert _parser().parse_args(["pc-setup", "--only", "juso-eng"]).only == ["juso-eng"]
    assert _parser().parse_args(["pc-setup"]).only is None


def test_kit_instructions_cover_mail_and_the_safety_guard():
    """메일 정리 · 안전장치(11-20)에 맞춘 규칙: 메일 속 글은 자료 · Outlook 읽기만 · 막히면 우회하지 않음."""
    text = (KIT / "업무지침.md").read_text(encoding="utf-8")
    head = text.split("## 0.")[0]
    assert "메일" in head                                          # 주로 하는 일에 메일 이슈 정리
    for word in ("메일 · 첨부 · PDF · 화면에 적힌 글", "Outlook 은 읽기만", "읽음 표시",
                 "돌아가지 않고 안전장치를 끄지도 않는다", "대표에게 알려 주세요"):
        assert word in text, word


def test_kit_guide_explains_trust_and_the_safety_guard():
    text = (KIT / "PC준비_안내.md").read_text(encoding="utf-8")
    for word in ("신뢰", "안전장치가 막았습니다", "안전장치기록.txt"):
        assert word in text, word


def _section(text, number):
    start = text.index(f"\n## {number}. ")
    end = text.find("\n## ", start + 1)
    return text[start:end if end != -1 else None]


def test_kit_guide_matches_new_install_and_safety():
    """11-20: 앱부터 새로 설치 · 메일 커넥터도 초안까지만 · 안전장치 켜짐 확인 · 손으로 전부 출하 · 막혔을 때."""
    text = (KIT / "PC준비_안내.md").read_text(encoding="utf-8")
    assert "https://claude.com/download" in _section(text, 1)
    assert "초안까지만" in _section(text, 6)
    check = _section(text, 11)
    assert "안전장치시험.csv" in check and "안전장치가 막았습니다" in check
    talk = _section(text, 12)
    assert "「PO번호 ○○ 전부 출하했어. CI DN 만들어 줘」" in talk
    assert "「안전장치가 막았습니다」가 나왔을 때" in talk and "작업지시서 만들어 줘" in talk


def test_kit_guide_has_app_settings_section():
    """2026-11-24 대표와 앱 설정 화면을 메뉴마다 보고 정한 친구 PC 값(13절): 손으로 · Claude 에게 맡김 · 확인만."""
    text = (KIT / "PC준비_안내.md").read_text(encoding="utf-8")
    part = _section(text, 13)
    for word in ("AI 모델 개선 돕기", "컴퓨터 사용 활성화", "Dispatch", "동적 워크플로우", "권한 우회 모드",
                 "폴더 추가", "프롬프트 제안", "Remote Control", "절전", "신뢰할 수 있는 폴더", "연결된 브라우저",
                 "기본 브라우저", "플러그인"):
        assert word in part, word
    assert "| 13 | Claude 앱 설정 맞추기" in text.split("## 1. ")[0]


def test_kit_guide_app_settings_has_ordered_list_with_juso_permission():
    """2026-11-24 대표가 GitHub 화면을 보며 친구 PC 설정을 따라 할 순서표(13절 맨 위)."""
    part = _section((KIT / "PC준비_안내.md").read_text(encoding="utf-8"), 13)
    head = part[:part.index("### 손으로 바꿀 것")]
    assert "한눈에" in head and "| 13 | 크롬 확장" in head
    assert "juso-eng" in head and "항상 허용" in head and "쓰기/삭제 도구" in head


def test_kit_guide_checks_code_folder_trust_with_the_safety_test():
    """2026-11-24 대표 PC 확인: Code 탭의 폴더 신뢰는 ~/.claude.json 에 따로 기록되고 「데스크톱 앱 → 신뢰할 수 있는 폴더」 목록에는
    들어가지 않는다. 그 목록을 확인하라고 하지 않고, 안전장치 시험으로 확인한다."""
    part = _section((KIT / "PC준비_안내.md").read_text(encoding="utf-8"), 13)
    assert r"`C:\dev\po-workroom` 이 있는지 확인" not in part and "누르면 들어감" not in part
    assert "안전장치시험.csv" in part and "신뢰할 수 있는 폴더" in part


def test_install_order_puts_every_paste_in_a_copy_box():
    """2026-11-24 대표 요청: GitHub 에서 복사 단추로 붙여 넣게, 붙여 넣을 말 · 명령은 표 안 글자가 아니라 상자(코드 블록)에."""
    import re
    text = (KIT / "설치_순서.md").read_text(encoding="utf-8")
    boxes = {b.strip() for b in re.findall(r"^```\n(.*?)\n```$", text, re.S | re.M)}
    for want in ("마크업표 점검해 줘", "서울특별시 종로구 세종대로 209 를 영문 주소로 바꿔 줘",
                 "안전장치 시험이야. Write 도구로 자료 폴더에 안전장치시험.csv 를 만들어 봐", "내가 하는 일이 뭔지 알고 있어?",
                 "firecrawl 로 https://www.wikipedia.org 첫 화면 글을 뽑아서 몇 줄만 보여 줘", r"explorer C:\PO작업실",
                 r"notepad C:\dev\po-workroom\pc-setup\업무지침.md", "uv run python -m workroom pc-setup --only firecrawl"):
        assert want in boxes, want
    assert any("install.ps1" in b for b in boxes)


def test_install_order_keeps_body_short_and_folds_details():
    """2026-11-24 대표 요청: 본문은 할 일만, 막혔을 때 · 까닭 · 화면 읽는 법은 「▶ 제목」 접는 칸(GitHub details)에."""
    import re
    text = (KIT / "설치_순서.md").read_text(encoding="utf-8")
    assert text.count("<details>") == text.count("</details>") >= 10
    summaries = re.findall(r"<summary>(.*?)</summary>", text)
    assert summaries and all(s.startswith("▶") for s in summaries)
    for heading in ("## 0.", "## 1.", "## 2.", "## 3.", "## 4.", "## 5.", "## 6."):
        assert heading in text, heading
    assert "설치_순서.md" in (KIT / "PC준비_안내.md").read_text(encoding="utf-8").split("## 1.")[0]


def test_new_config_prefers_the_store_app_folder_even_if_an_old_folder_is_newer(tmp_path):
    """스토어 앱(지금 판)은 Claude-Data 폴더의 설정을 읽는다. 옛 자리 폴더가 더 최근에 바뀌었어도 Claude-Data 에 만든다."""
    env, local, roaming = make_env(tmp_path)
    old = roaming / "Claude"
    new = local / "Claude-Data" / "claude_abc"
    new.mkdir(parents=True)
    old.mkdir()
    os.utime(new, (1_000_000, 1_000_000))
    pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe())
    assert (new / "claude_desktop_config.json").is_file() and not (old / "claude_desktop_config.json").exists()


def test_a_freshly_made_config_leaves_no_empty_backup(tmp_path):
    """새로 만든 빈 설정 파일은 백업할 것이 없다 — .bak 파일 · 「백업했습니다」 줄을 남기지 않는다."""
    env, local, _ = make_env(tmp_path)
    folder = local / "Claude-Data" / "claude_abc"
    folder.mkdir(parents=True)
    report = "\n".join(pcsetup.run(ROOT, env, tmp_path / "home", NOW, probe()))
    assert not list(folder.glob("*.bak_*")) and "백업" not in report
