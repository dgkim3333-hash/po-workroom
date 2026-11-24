"""친구 PC 준비: Claude 데스크톱 앱 설정 파일에 기본 MCP 서버를 더하고, 전역 지침을 놓고, 손으로 할 일을 알려 준다.

이미 있는 것은 고치지 않는다(같은 이름의 서버 · 이미 쓴 전역 지침). 설정 파일은 고치기 전에 옆에 백업을 만들고,
Claude 앱이 켜져 있으면 손대지 않는다(앱이 끌 때 덮어쓸 수 있다). 설정 파일 내용은 화면에 찍지 않는다.
"""
import getpass
import json
import shutil
import subprocess
import urllib.request
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable

KIT_FOLDER = "pc-setup"
SERVERS_FILE = "mcp_기본.json"
INSTRUCTIONS_FILE = "업무지침.md"
GUIDE_FILE = "PC준비_안내.md"
CONFIG_NAME = "claude_desktop_config.json"
GLOBAL_MD = Path(".claude") / "CLAUDE.md"
SUGGESTED_MD = Path(".claude") / "CLAUDE_추천지침.md"
PACKAGE_SITE = "https://registry.npmjs.org/"
USER_TOKEN, INITIALS_TOKEN = "{사용자}", "{사용자머리}"
KEYED_FILE = "mcp_키필요.json"          # 키가 있어야 켜지는 서버
REPO_TOKEN = "{저장소}"
KEY_TOKEN = {"firecrawl": "{firecrawl키}", "juso-eng": "{주소키}"}
KEY_ENV = {"firecrawl": "FIRECRAWL_API_KEY", "juso-eng": "JUSO_KEY"}
KEY_LABEL = {"firecrawl": "firecrawl 키", "juso-eng": "주소 승인키"}
JUSO_KEY_FILE = "주소키.txt"            # 데이터 폴더에 잠깐 두는 주소 승인키(설정 파일로 옮긴 뒤 지운다)


class PcSetupError(Exception):
    """PC 준비를 할 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


def config_candidates(env: dict) -> list[Path]:
    """앱 종류(스토어 새 위치 · 스토어 옛 위치 · 일반 설치)마다 다른 설정 파일 자리."""
    found: list[Path] = []
    local, roaming = env.get("LOCALAPPDATA"), env.get("APPDATA")
    if local:
        found += sorted(Path(local).glob(f"Claude-Data/claude_*/{CONFIG_NAME}"))
        found += sorted(Path(local).glob(f"Packages/Claude_*/LocalCache/Roaming/Claude/{CONFIG_NAME}"))
    if roaming:
        found.append(Path(roaming) / "Claude" / CONFIG_NAME)
    return [path for path in found if path.is_file()]


def config_folders(env: dict) -> list[Path]:
    """설정 파일이 들어갈 앱 폴더들(앱을 한 번이라도 켜면 생긴다). 설정 파일이 아직 없을 때 쓴다."""
    found: list[Path] = []
    local, roaming = env.get("LOCALAPPDATA"), env.get("APPDATA")
    if local:
        found += sorted(Path(local).glob("Claude-Data/claude_*"))
        found += sorted(Path(local).glob("Packages/Claude_*/LocalCache/Roaming/Claude"))
    if roaming:
        found.append(Path(roaming) / "Claude")
    return [path for path in found if path.is_dir()]


def pick_config(candidates: list[Path]) -> Path | None:
    """있는 파일 가운데 가장 최근에 바뀐 것(앱이 실제로 쓰는 파일)."""
    existing = [path for path in candidates if Path(path).is_file()]
    return max(existing, key=lambda path: path.stat().st_mtime) if existing else None


def _fill(value, tokens: dict[str, str]):
    if isinstance(value, str):
        for token, text in tokens.items():
            value = value.replace(token, text)
        return value
    if isinstance(value, list):
        return [_fill(item, tokens) for item in value]
    if isinstance(value, dict):
        return {key: _fill(item, tokens) for key, item in value.items()}
    return value


def _parse(text: str) -> dict:
    try:
        config = json.loads(text) if text.strip() else {}
    except ValueError:
        raise PcSetupError("설정 파일이 JSON 모양이 아니라 고치지 않았습니다. Claude 에게 화면을 보여 주고 먼저 고치세요") from None
    if not isinstance(config, dict) or not isinstance(config.get("mcpServers", {}), dict):
        raise PcSetupError("설정 파일의 모양이 예상과 달라 고치지 않았습니다(mcpServers 가 묶음이 아님)")
    config.setdefault("mcpServers", {})
    return config


def _dump(config: dict) -> str:
    return json.dumps(config, ensure_ascii=False, indent=2) + "\n"


def _add_plain(config: dict, servers: dict, user: str) -> tuple[list[str], list[str]]:
    tokens = {INITIALS_TOKEN: user[:2].upper(), USER_TOKEN: user}
    added, kept = [], []
    for name, spec in servers.items():
        if name in config["mcpServers"]:
            kept.append(name)
        else:
            config["mcpServers"][name] = _fill(spec, tokens)
            added.append(name)
    return added, kept


def _add_keyed(config: dict, keyed: dict, keys: dict[str, str], repo: Path) -> tuple[list[str], list[str]]:
    """키가 있는 서버만 더한다. 이미 있는 서버는 키 값만 바꾼다. 돌려주는 것: 더한 이름, 키를 바꾼 이름."""
    added, rekeyed = [], []
    for name, spec in keyed.items():
        key = keys.get(name, "")
        if not key:
            continue
        entry = config["mcpServers"].get(name)
        if entry is None:
            config["mcpServers"][name] = _fill(spec, {KEY_TOKEN[name]: key, REPO_TOKEN: str(repo)})
            added.append(name)
        elif isinstance(entry, dict) and (entry.get("env") or {}).get(KEY_ENV[name]) != key:
            entry.setdefault("env", {})[KEY_ENV[name]] = key
            rekeyed.append(name)
    return added, rekeyed


def merge_servers(text: str, servers: dict, user: str) -> tuple[str, list[str], list[str]]:
    """설정 글에 서버를 더한 새 글, 더한 이름, 이미 있어 그대로 둔 이름."""
    config = _parse(text)
    added, kept = _add_plain(config, servers, user)
    return _dump(config), added, kept


@dataclass
class Change:
    added: list[str] = field(default_factory=list)      # 새로 더한 서버(키 없는 것 · 있는 것 모두)
    kept: list[str] = field(default_factory=list)       # 이미 있어 그대로 둔 서버
    rekeyed: list[str] = field(default_factory=list)    # 키 값만 바꾼 서버
    backup: Path | None = None


def apply_config(config: Path, servers: dict, keyed: dict, keys: dict[str, str], repo: Path, now: datetime,
                 user: str) -> Change:
    """설정 파일을 고친다. 바꿀 것이 없으면 파일을 건드리지 않는다. 고치기 전 내용은 옆에 백업한다."""
    original = config.read_bytes()
    parsed = _parse(original.decode("utf-8-sig"))
    added, kept = _add_plain(parsed, servers, user)
    more, rekeyed = _add_keyed(parsed, keyed, keys, repo)
    change = Change(added + more, kept, rekeyed)
    if change.added or change.rekeyed:
        change.backup = config.with_name(f"{config.name}.bak_{now:%Y%m%d_%H%M%S}")
        change.backup.write_bytes(original)
        config.write_bytes(_dump(parsed).encode("utf-8"))
    return change


def apply_servers(config: Path, servers: dict, now: datetime, user: str) -> tuple[list[str], list[str], Path | None]:
    """키 없는 서버만 더한다. 돌려주는 것: 더한 이름, 둔 이름, 백업 파일."""
    change = apply_config(config, servers, {}, {}, Path("."), now, user)
    return change.added, change.kept, change.backup


def desktop_running(paths: list[str | None]) -> bool:
    """claude.exe 실행 파일 경로들로 데스크톱 앱이 켜져 있는지 본다. 명령줄 도구(claude)는 앱이 아니다."""
    for path in paths:
        if path is None:
            return True
        lowered = path.casefold()
        if "windowsapps" in lowered or "anthropicclaude" in lowered or "\\programs\\" in lowered:
            return True
    return False


def _running_now() -> bool:
    command = "Get-CimInstance Win32_Process -Filter \"Name='claude.exe'\" | ForEach-Object { if ($_.ExecutablePath) { $_.ExecutablePath } else { '?' } }"
    try:
        done = subprocess.run(["powershell", "-NoProfile", "-Command", command], capture_output=True, timeout=60)
    except (OSError, subprocess.TimeoutExpired):
        return True
    lines = [line.strip() for line in done.stdout.decode("mbcs", "replace").splitlines() if line.strip()]
    return desktop_running([None if line == "?" else line for line in lines])


def _reachable_now() -> bool:
    try:
        with urllib.request.urlopen(urllib.request.Request(PACKAGE_SITE, method="HEAD"), timeout=10):
            return True
    except Exception:
        return False


def _clipboard_now(text: str) -> bool:
    try:
        done = subprocess.run(["clip"], input=("﻿" + text).encode("utf-16-le"), timeout=30)
        return done.returncode == 0
    except (OSError, subprocess.TimeoutExpired):
        return False


def _excel_now() -> bool:
    from workroom.cidn import excel_available
    return excel_available()


def _chrome_now() -> bool:
    import os
    roots = [os.environ.get(name) for name in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA")]
    return any(root and (Path(root) / "Google" / "Chrome" / "Application" / "chrome.exe").is_file() for root in roots)


@dataclass
class Probe:
    """PC 를 살펴보는 손. 시험에서는 가짜로 바꾼다."""
    running: Callable[[], bool] = _running_now
    reachable: Callable[[], bool] = _reachable_now
    clipboard: Callable[[str], bool] = _clipboard_now
    which: Callable[[str], str | None] = shutil.which
    user: Callable[[], str] = getpass.getuser
    excel: Callable[[], bool] = _excel_now
    chrome: Callable[[], bool] = _chrome_now


def install_global_md(home: Path, text: str) -> str:
    """전역 지침(~\\.claude\\CLAUDE.md). 없으면 만들고, 이미 있으면 건드리지 않고 옆에 추천본을 둔다."""
    target = Path(home) / GLOBAL_MD
    data = text.encode("utf-8")
    if not target.exists():
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(data)
        return "만듦"
    if target.read_bytes().replace(b"\r\n", b"\n") == data.replace(b"\r\n", b"\n"):   # 메모장으로 저장하면 줄 끝이 바뀐다
        return "같음"
    (Path(home) / SUGGESTED_MD).write_bytes(data)
    return "따로 둠"


def run(repo: Path, env: dict, home: Path, now: datetime, probe: Probe | None = None,
        keys: dict[str, str] | None = None, key_file: Path | None = None, only: set[str] | None = None) -> list[str]:
    """PC 준비를 하고 한 일 · 안 한 일 · 손으로 할 일을 줄 목록으로 돌려준다. 키는 어디에도 찍지 않는다.

    keys: 키가 필요한 서버의 키({"firecrawl": …, "juso-eng": …}). key_file: 주소 승인키를 잠깐 적어 둔 파일(쓰고 나면 지운다).
    only: 이 이름의 서버만 다룬다(전역 지침 · 붙여 넣을 글은 건드리지 않는다). 이미 쓰는 PC 에 서버 하나만 더할 때.
    """
    probe = probe or Probe()
    kit = Path(repo) / KIT_FOLDER
    servers = json.loads((kit / SERVERS_FILE).read_text(encoding="utf-8"))["mcpServers"]
    keyed = json.loads((kit / KEYED_FILE).read_text(encoding="utf-8"))["mcpServers"]
    instructions = (kit / INSTRUCTIONS_FILE).read_text(encoding="utf-8")
    if only is not None:
        servers = {name: spec for name, spec in servers.items() if name in only}
        keyed = {name: spec for name, spec in keyed.items() if name in only}
    keys = {name: (value or "").strip() for name, value in (keys or {}).items()}
    from_file = False
    if not keys.get("juso-eng") and key_file is not None and Path(key_file).is_file():
        keys["juso-eng"] = Path(key_file).read_text(encoding="utf-8-sig").strip()
        from_file = bool(keys["juso-eng"])
    key_notes = []
    if keys.get("firecrawl") and not keys["firecrawl"].startswith("fc-"):
        key_notes.append("   [안 함] firecrawl: 넣은 값이 fc- 로 시작하지 않아 키로 쓰지 않았습니다. 키를 다시 확인하세요.")
        keys["firecrawl"] = ""
    lines = ["PC 준비를 시작합니다.", "", "1. 준비 프로그램"]

    missing = []
    for label, ok, need in (
        ("Node.js(npx)", probe.which("npx") is not None, "MCP 서버를 켜는 데 필요"),
        ("uv(uvx)", probe.which("uvx") is not None, "PO 작업실과 워드 서버에 필요"),
        ("엑셀", probe.excel(), "CI · DN 을 만드는 데 필요"),
        ("크롬", probe.chrome(), "Claude in Chrome 을 쓸 때만 필요"),
    ):
        lines.append(f"   [{'있음' if ok else '없음'}] {label}" + ("" if ok else f" — {need}"))
        if not ok:
            missing.append(label)

    lines += ["", "2. 기본 MCP 서버"]
    config = pick_config(config_candidates(env))
    new_config = False
    if config is None:                       # 2026-11-24 앱 설정의 「개발자 → 구성 편집」이 사라져, 앱 폴더에 직접 만든다
        folders = config_folders(env)
        store = [path for path in folders if path.parent.name == "Claude-Data"]   # 지금 스토어 앱이 읽는 자리를 먼저
        if folders:
            config = max(store or folders, key=lambda path: path.stat().st_mtime) / CONFIG_NAME
            new_config = True
    if config is None:
        lines.append("   [안 함] Claude 앱 폴더를 찾지 못했습니다(앱을 아직 한 번도 켜지 않았습니다). Claude 앱을 한 번 켜서 로그인한 뒤 "
                     "트레이에서 「종료」하고, 이 명령(pc-setup)을 다시 하세요.")
    elif probe.which("npx") is None:
        lines.append("   [안 함] Node.js 가 없어 서버를 더하지 않았습니다. Node.js 를 설치한 뒤 이 명령(pc-setup)을 다시 하세요.")
    elif not probe.reachable():
        lines.append("   [안 함] 서버 꾸러미를 받는 곳(registry.npmjs.org)이 막혀 있어 서버를 더하지 않았습니다. "
                     "회사 보안 때문일 수 있습니다. PO 작업실은 이 서버들이 없어도 돕니다.")
    elif probe.running():
        lines.append("   [안 함] Claude 앱이 켜져 있어 설정 파일을 고치지 않았습니다. 작업 표시줄 오른쪽 트레이의 Claude 아이콘에서 "
                     "「종료」를 누른 뒤 이 명령(pc-setup)을 다시 하세요.")
    else:
        if new_config:
            config.write_text("{}", encoding="utf-8")
            lines.append(f"   [함] 설정 파일이 없어 새로 만들었습니다: {config}")
        try:
            change = apply_config(config, servers, keyed, keys, Path(repo), now, probe.user())
            if new_config and change.backup:                     # 방금 만든 빈 파일은 백업할 것이 없다
                change.backup.unlink(missing_ok=True)
                change.backup = None
        except PcSetupError as e:
            lines.append(f"   [안 함] {e}")
        else:
            lines.append(f"   설정 파일: {config}")
            if change.added:
                lines.append(f"   [함] 서버 {len(change.added)}개를 더했습니다: {', '.join(change.added)}")
            for name in change.rekeyed:
                lines.append(f"   [함] {name} 의 키를 바꿨습니다.")
            if change.backup:
                lines.append(f"   [함] 고치기 전 파일을 백업했습니다: {change.backup.name}")
            if change.kept:
                lines.append(f"   [그대로] 이미 있어 건드리지 않았습니다: {', '.join(change.kept)}")
            if not change.added and not change.rekeyed:
                lines.append("   [그대로] 더하거나 바꿀 것이 없습니다.")
            lines += key_notes
            now_there = json.loads(config.read_text(encoding="utf-8-sig")).get("mcpServers", {})
            for name in keyed:
                if name not in now_there and not keys.get(name):
                    lines.append(f"   [안 함] {name}: {KEY_LABEL[name]}를 넣지 않아 건너뜁니다. 키를 받은 뒤 이 명령(pc-setup)을 다시 하세요.")
            if from_file and ("juso-eng" in change.added or "juso-eng" in change.rekeyed):
                Path(key_file).unlink(missing_ok=True)
                lines.append(f"   [함] 주소 승인키를 설정 파일로 옮기고 {Path(key_file).name} 는 지웠습니다.")

    if only is not None:
        return lines + ["", "서버만 다뤘습니다. Claude 앱을 다시 켜면 반영됩니다."]

    lines += ["", "3. 전역 지침(Code 탭용)"]
    state = install_global_md(home, instructions)
    target = Path(home) / GLOBAL_MD
    if state == "만듦":
        lines.append(f"   [함] 만들었습니다: {target}")
    elif state == "같음":
        lines.append(f"   [그대로] 이미 같은 내용입니다: {target}")
    else:
        lines.append(f"   [그대로] 이미 쓰던 지침이 있어 건드리지 않았습니다: {target}")
        lines.append(f"   [함] 추천 지침을 옆에 따로 두었습니다: {Path(home) / SUGGESTED_MD}")

    lines += ["", "4. Claude 지침(채팅 · Cowork 용)"]
    if probe.clipboard(instructions):
        lines.append("   [함] 붙여 넣을 글을 복사해 두었습니다. Claude 앱 「설정 → 내 Claude」 맨 위 「지침」 칸에서 "
                     "Ctrl+V 를 누르고 저장하세요.")
    else:
        lines.append(f"   [안 함] 복사하지 못했습니다. {kit / INSTRUCTIONS_FILE} 를 열어 전체를 복사해 붙여 넣으세요.")

    lines += ["", "남은 일(화면에서 직접)", f"   안내서: {kit / GUIDE_FILE}"]
    if missing:
        lines.append(f"   먼저 설치할 것: {', '.join(missing)}")
    return lines
