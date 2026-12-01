"""안전장치 훅 — Claude 가 파일을 쓰거나 고치기 직전(Read 는 PO입력 원본만)에 Claude 앱이 부르는 검사 프로그램.

회사 표 · 장부 · 기록 · 원본 서류와 프로그램 코드를 Claude 가 직접 건드리지 못하게 막는다. 넣을 것은 늘 프로그램 명령으로 넣는다.
- 확실히 막을 곳일 때만 막는다(deny). 그 밖에는 아무 말도 하지 않는다(평소 허용 절차 그대로).
- 입력이 이상하거나 이 프로그램이 스스로 고장 나면 막지 않고 통과한다 — 최악이어도 훅이 없던 때와 같다.
- 저장소 맨 위에 DEV_MARKER 파일이 있으면(대표 개발 PC) 프로그램 코드 쪽만 풀린다. 회사 자료는 계속 막는다.
- 표준 라이브러리만 쓴다. 출력은 ASCII JSON(\\uXXXX)이라 윈도 글자판에 상관없이 깨지지 않는다.
- 막은 일은 자료 폴더의 LOG_FILE 에 한 줄씩 남긴다(못 남겨도 막기는 그대로).
켜고 끄는 법 · 막는 곳 표는 docs/인수인계.md 「안전장치(훅)」.
"""
import json
import os
import sys
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

DEV_MARKER = ".dev-pc"
LOCATION_FILE = "작업실위치.txt"
LOG_FILE = "안전장치기록.txt"

WRITE_TOOLS = {"Write", "Edit", "MultiEdit", "NotebookEdit"}
READ_TOOLS = {"Read"}

TABLE, SETTING, PROGRAM, ORIGINAL, ORIGINAL_READ, CODE = "표", "설정", "프로그램 전용", "원본", "원본 열기", "코드"

TABLE_SUFFIXES = {".xlsx", ".xlsm", ".xls", ".csv"}          # 자료 폴더 어디에 있든: 회사 표 · 장부 · 기록 · 결과 엑셀
DATA_FOLDERS = {                                               # 자료 폴더 안 폴더(이 아래 전부)
    ("po입력",): ORIGINAL, ("approved tp",): ORIGINAL, ("factory cidn",): ORIGINAL, ("t&c이력",): ORIGINAL,
    ("메일", "메일입력"): ORIGINAL, ("메일", "가져온메일"): ORIGINAL,
    ("t&c출력",): TABLE, ("키인파일출력",): TABLE, ("cidn출력",): TABLE, ("factory cidn출력",): TABLE, ("고객po기반 cidn출력",): TABLE, ("po누적",): TABLE, ("메일", "오늘의업무"): TABLE,
    ("확인필요",): PROGRAM, ("백업",): PROGRAM, ("추출", "읽기용"): PROGRAM, ("추출", "처리중"): PROGRAM,
    ("메일", "메일함"): PROGRAM, ("메일", "이슈"): PROGRAM,
}
DATA_FILES = {                                                 # 자료 폴더 안 낱 파일
    ("작업실설정.yaml",): SETTING, ("메일", "메일설정.yaml"): SETTING,
    ("실행기록.txt",): PROGRAM, (LOG_FILE,): PROGRAM, ("메일", "메일가져오기.json"): PROGRAM,
}
READ_BLOCKED = {("po입력",)}                                   # 읽기도 막는 곳(원본은 읽기용 사본으로 읽는다)
REPO_FOLDERS = {"workroom", "tests", ".claude", "pc-setup"}
REPO_FILES = {"claude.md", LOCATION_FILE, "pyproject.toml", "uv.lock", "install.ps1", ".python-version"}

WHY = {
    TABLE: "회사 표 · 장부 · 기록 · 결과 파일은 Claude 가 직접 쓰거나 고칠 수 없습니다. 표에 넣을 것은 프로그램 명령"
           "(markup-add · factory-add · tc-fill · tp-apply · factory-apply 등)으로, 넣기 전에 값을 보여 주고 확인받아 넣습니다.",
    SETTING: "설정 파일은 Claude 가 직접 고칠 수 없습니다. 프로그램 명령(mail-me · mail-domain · mail-company 등)으로 바꿉니다.",
    PROGRAM: "이 파일 · 폴더(기록 · 백업 · 확인필요 · 읽기용 사본 · 메일함 · 이슈 메모 등)는 프로그램만 고칩니다. "
             "이슈 메모는 mail-note 로 저장합니다.",
    ORIGINAL: "원본 서류(PO입력 · Approved TP · Factory CIDN · T&C이력 · 메일입력)는 고치거나 옮기지 않습니다.",
    ORIGINAL_READ: "PO입력 의 원본 PDF 는 열지 않습니다. pending 이 알려 주는 읽을파일(추출\\읽기용 사본)을 읽으세요.",
    CODE: "프로그램 코드 · 시험 · 스킬 · 설정(.claude) · 작업실위치.txt 는 고치지 않습니다. 프로그램을 바꿔야 하는 일이면 "
          "대표가 고칩니다.",
}
COMMON = ("다른 방법(명령 창 · 파이썬 · 복사해서 바꾸기 등)으로 우회하지 말고 안전장치를 끄려 하지도 말고, 사용자에게 이 내용을 쉬운 "
          "말로 그대로 알리세요. 정상 작업인데 계속 막히면 사용자에게 「대표에게 알려 주세요」라고 안내하세요.")


@dataclass
class Block:
    kind: str
    path: str
    reason: str


def _key(path: Path) -> tuple:
    return tuple(part.casefold() for part in path.parts)          # 글자 모양(NFC)은 _resolve 에서 맞춘다


def _resolve(text: str, cwd) -> Path:
    text = unicodedata.normalize("NFC", text).strip()
    if text.startswith("\\\\?\\"):
        text = text[4:]
    path = Path(text)
    if not path.is_absolute():
        path = Path(cwd if isinstance(cwd, str) and cwd else os.getcwd()) / path
    try:
        return Path(os.path.realpath(path))
    except (OSError, ValueError):
        return Path(os.path.abspath(path))


def _under(key: tuple, base: tuple):
    return key[len(base):] if len(key) > len(base) and key[:len(base)] == base else None


def data_folder(repo: Path):
    """작업실위치.txt 가 가리키는 자료 폴더. 없거나 읽을 수 없거나 드라이브 전체면 None(자료 폴더 규칙을 쓰지 않는다)."""
    try:
        text = (Path(repo) / LOCATION_FILE).read_text(encoding="utf-8-sig").strip()
    except (OSError, ValueError):
        return None
    if not text:
        return None
    path = _resolve(text, str(repo))
    return path if len(path.parts) > 1 else None


def _data_kind(rel: tuple, reading: bool):
    if reading:
        return ORIGINAL_READ if any(rel[:len(f)] == f for f in READ_BLOCKED) else None
    for folder, kind in DATA_FOLDERS.items():
        if len(rel) > len(folder) and rel[:len(folder)] == folder:
            return kind
    if rel in DATA_FILES:
        return DATA_FILES[rel]
    if os.path.splitext(rel[-1])[1] in TABLE_SUFFIXES:
        return TABLE
    return None


def decide(payload, repo: Path):
    """막을 일이면 Block, 아니면 None. 모양이 이상한 입력은 None(통과)."""
    if not isinstance(payload, dict):
        return None
    tool = payload.get("tool_name")
    reading = tool in READ_TOOLS
    if not (reading or tool in WRITE_TOOLS):
        return None
    tool_input = payload.get("tool_input")
    if not isinstance(tool_input, dict):
        return None
    text = tool_input.get("notebook_path" if tool == "NotebookEdit" else "file_path")
    if not isinstance(text, str) or not text.strip():
        return None
    target = _key(_resolve(text, payload.get("cwd")))
    kind = None
    data = data_folder(repo)
    if data is not None:
        rel = _under(target, _key(data))
        if rel:
            kind = _data_kind(rel, reading)
    if kind is None and not reading:
        rel = _under(target, _key(_resolve(str(repo), None)))
        if rel == (DEV_MARKER,):                 # 표시 파일은 개발 PC 에서도 Claude 가 만들거나 고치지 못한다(만들면 막기가 풀림)
            kind = CODE
        elif rel and not (Path(repo) / DEV_MARKER).exists() and (rel[0] in REPO_FOLDERS or (len(rel) == 1 and rel[0] in REPO_FILES)):
            kind = CODE
    if kind is None:
        return None
    return Block(kind, text, f"안전장치가 막았습니다: {text} — {WHY[kind]} {COMMON}")


def _log(repo: Path, tool, block: Block) -> None:
    data = data_folder(repo)
    if data is None:
        return
    clean = lambda s: " ".join(str(s).split())
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S}\t막음\t{clean(tool)}\t{clean(block.path)}\t{block.kind}\n"
    with open(data / LOG_FILE, "a", encoding="utf-8") as f:
        f.write(line)


def main() -> int:
    repo = Path(__file__).resolve().parents[2]
    try:
        payload = json.loads(sys.stdin.buffer.read().decode("utf-8"))
        block = decide(payload, repo)
    except Exception:          # 고장 나면 통과(막지 않는다)
        return 0
    if block is None:
        return 0
    try:
        _log(repo, payload.get("tool_name"), block)
    except Exception:
        pass
    answer = {"hookSpecificOutput": {"hookEventName": "PreToolUse", "permissionDecision": "deny",
                                     "permissionDecisionReason": block.reason}}
    sys.stdout.write(json.dumps(answer, ensure_ascii=True))
    sys.stdout.flush()
    return 0


if __name__ == "__main__":
    sys.exit(main())
