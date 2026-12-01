"""자료 폴더를 고치는 명령이 한 번에 하나씩만 돌게 하는 차례 표시(설계 24.17).

두 Code 세션(예: 크롬 확장으로 공장코드를 조회하며 넣는 세션과 PO 를 정리하는 세션)이 같은 몇 초에 PO누적 · 키인 파일을
저장하면 한쪽이 고친 줄이 덮여 사라질 수 있다. 명령을 시작할 때 자료 폴더에 `작업중.lock` 을 만들고 끝나면 지운다. 이미 있으면
앞 명령이 끝날 때까지 기다린다(최대 WAIT_SECONDS). 앞 명령의 프로그램이 이미 꺼졌거나 표시가 아주 오래됐으면 남은 표시로 보고
치운다. 조회 사이에 쉬는 `site-wait` · 설치 명령 · 메일 명령(자료 폴더의 메일 폴더만 쓰고 엑셀 표는 고치지 않음)은 차례를
받지 않는다.
"""
import json
import os
import sys
import time
from contextlib import contextmanager
from pathlib import Path

LOCK_NAME = "작업중.lock"
WAIT_SECONDS = 90           # 앞 명령을 기다리는 최대 시간(Claude 의 명령 도구가 보통 120초에 끊으므로 그보다 짧게)
STALE_SECONDS = 30 * 60     # 이보다 오래된 표시는 남은 것으로 본다
YOUNG_SECONDS = 10          # 내용이 없거나 깨진 표시라도 이보다 새것이면 앞 명령이 막 쓰는 중으로 보고 기다린다
NO_LOCK = {
    "init", "pc-setup", "samples", "about", "memo-path", "site-wait", "site-method",
    "mail-show", "mail-issue-of", "mail-check",
}
# 메일 폴더만 고치는 메일 명령은 메일 명령끼리만 차례를 지킨다(메일 폴더 안의 표시, PO 일을 막지 않음).
# 동시에 하면 메일설정의 한쪽 기억이 빠지거나 메일기록 줄이 겹쳤다(검증6).
MAIL_LOCK = {"mail-read", "mail-away", "mail-clear", "mail-take", "mail-find", "mail-note", "mail-company", "mail-me", "mail-domain", "mail-done"}
DENIED_TRIES = 50           # 표시를 만들 때 「권한 없음」을 몇 번까지 참나(지워지는 중인 파일이면 곧 풀린다)
LATE: list[str] = []        # 오류로 끝난 명령의 「기다렸다」 알림 — main 이 오류 글 뒤에 찍는다


class Busy(Exception):
    """앞 명령이 끝나지 않아 차례를 받지 못했다. 메시지는 사용자에게 그대로 보인다."""


def _alive(pid: int) -> bool:
    """그 번호의 프로그램이 아직 돌고 있는가. 알 수 없으면 돈다고 본다(남의 표시를 함부로 치우지 않게)."""
    if pid <= 0:
        return False
    if sys.platform == "win32":
        import ctypes
        handle = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)   # PROCESS_QUERY_LIMITED_INFORMATION
        if not handle:
            return ctypes.windll.kernel32.GetLastError() == 5            # 권한 없음 = 있긴 함
        try:
            code = ctypes.c_ulong()
            if not ctypes.windll.kernel32.GetExitCodeProcess(handle, ctypes.byref(code)):
                return True
            return code.value == 259                                      # STILL_ACTIVE
        finally:
            ctypes.windll.kernel32.CloseHandle(handle)
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    return True


def _holder(path: Path) -> dict | None:
    try:
        body = json.loads(path.read_text(encoding="utf-8"))
        return body if isinstance(body, dict) else {}
    except FileNotFoundError:
        return None
    except (ValueError, OSError):
        return {}


def _age(path: Path) -> float:
    """표시 파일이 만들어진 뒤 지난 초(알 수 없으면 0 — 새것으로 본다)."""
    try:
        return time.time() - path.stat().st_mtime
    except OSError:
        return 0.0


def _remove(path: Path) -> bool:
    """표시를 지운다. Windows 에서 다른 프로그램이 그 파일을 막 열어 둔 참이면 지우지 못한다(False)."""
    try:
        path.unlink(missing_ok=True)
        return True
    except PermissionError:
        return False


@contextmanager
def data_lock(data: Path, command: str, wait_seconds: float | None = None, alive=None, now=None, sleep=None):
    """자료 폴더의 차례를 받아 일하고 끝나면 돌려준다. 앞 명령이 끝나지 않으면 Busy.

    기다렸으면 그 알림은 명령의 출력 뒤에 붙인다(스킬은 출력 첫 줄을 결과로 읽는다).
    """
    alive = alive or _alive
    now = now or time.time
    sleep = sleep or time.sleep
    wait = WAIT_SECONDS if wait_seconds is None else wait_seconds
    path = Path(data) / LOCK_NAME
    me = json.dumps({"pid": os.getpid(), "명령": command, "시작": now()}, ensure_ascii=False)
    waited = 0.0
    whom = ""
    denied = 0
    while True:
        try:
            fd = os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        except PermissionError:
            # Windows 는 지워지는 중인 표시를 만들려 하면 「권한 없음」을 낸다 — 잠깐 뒤 다시(검증6).
            # 폴더에 쓸 수 없는 경우면 계속 같으므로 몇 번 뒤 그대로 올린다(main 이 쉬운 말로 알림).
            denied += 1
            if denied >= DENIED_TRIES:
                raise
            sleep(0.1)
            continue
        except FileExistsError:
            body = _holder(path)
            if body is None:
                continue                                   # 막 지워졌다 — 다시 잡아 본다
            pid, started = body.get("pid"), body.get("시작")
            broken = not isinstance(pid, int) or not isinstance(started, (int, float))
            if broken:
                # 앞 명령이 표시를 막 만들고 아직 내용을 쓰기 전일 수 있다 — 새것이면 지우지 않고 기다린다
                stale = _age(path) >= YOUNG_SECONDS
            else:
                # 명령마다 새 프로그램으로 돌므로 내 번호가 적힌 표시는 앞 명령이 남긴 것이다(같은 프로그램 안에서 멈춘 경우)
                stale = pid == os.getpid() or now() - started > STALE_SECONDS or not alive(pid)
            if stale:
                if _holder(path) != body:
                    continue                               # 그새 다른 명령이 바꿨다 — 처음부터 다시 본다
                if _remove(path):
                    continue
                # 지우지 못했다(다른 프로그램이 열어 둔 참) — 잠깐 뒤 다시 본다
            whom = body.get("명령") or "?"
            if waited >= wait:
                raise Busy(f"다른 일({whom})이 자료 폴더에 저장하는 중이라 {int(waited)}초 기다렸지만 끝나지 않아 "
                           "아무것도 바꾸지 않았습니다. 다른 Code 창의 일이 끝난 뒤 다시 말씀해 주세요") from None
            sleep(1.0)
            waited += 1.0
            continue
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(me)
        break
    failed = False
    try:
        yield
    except BaseException:
        failed = True
        raise
    finally:
        if waited:
            note = f"알림: 다른 일({whom})이 자료 폴더에 저장하는 중이라 {int(waited)}초 기다렸다가 했습니다"
            if failed:
                LATE.append(note)                          # 오류 글보다 먼저 찍히지 않게(스킬은 첫 줄을 결과로 읽음, 검증6)
            else:
                print(note, flush=True)
        body = _holder(path)
        if body is not None and body.get("pid") == os.getpid() and body.get("명령") == command:
            for _ in range(5):                             # 다른 창이 막 읽는 중이면 잠깐 뒤 다시(못 지우면 꺼진 뒤 다음 명령이 치운다)
                if _remove(path):
                    break
                time.sleep(0.1)
