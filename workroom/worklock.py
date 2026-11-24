"""자료 폴더를 고치는 명령이 한 번에 하나씩만 돌게 하는 차례 표시(설계 24.17).

두 Code 세션(예: 크롬 확장으로 공장코드를 조회하며 넣는 세션과 PO 를 정리하는 세션)이 같은 몇 초에 PO누적 · 키인 파일을
저장하면 한쪽이 고친 줄이 덮여 사라질 수 있다. 명령을 시작할 때 자료 폴더에 `작업중.lock` 을 만들고 끝나면 지운다. 이미 있으면
앞 명령이 끝날 때까지 기다린다(최대 WAIT_SECONDS). 앞 명령의 프로그램이 이미 꺼졌거나 표시가 아주 오래됐으면 남은 표시로 보고
치운다. 조회 사이에 쉬는 `site-wait` · 자료 폴더 밖만 쓰는 메일 명령 · 설치 명령은 차례를 받지 않는다.
"""
import json
import os
import sys
import time
from contextlib import contextmanager
from pathlib import Path

LOCK_NAME = "작업중.lock"
WAIT_SECONDS = 180          # 앞 명령을 기다리는 최대 시간
STALE_SECONDS = 30 * 60     # 이보다 오래된 표시는 남은 것으로 본다
NO_LOCK = {
    "init", "pc-setup", "samples", "about", "memo-path", "site-wait", "site-method",
    "mail-take", "mail-find", "mail-show", "mail-note", "mail-issue-of", "mail-check", "mail-company", "mail-me",
    "mail-domain", "mail-done",
}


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


@contextmanager
def data_lock(data: Path, command: str, wait_seconds: float | None = None, alive=None, now=None, sleep=None):
    """자료 폴더의 차례를 받아 일하고 끝나면 돌려준다. 앞 명령이 끝나지 않으면 Busy."""
    alive = alive or _alive
    now = now or time.time
    sleep = sleep or time.sleep
    wait = WAIT_SECONDS if wait_seconds is None else wait_seconds
    path = Path(data) / LOCK_NAME
    me = json.dumps({"pid": os.getpid(), "명령": command, "시작": now()}, ensure_ascii=False)
    waited = 0.0
    told = False
    while True:
        try:
            fd = os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        except FileExistsError:
            body = _holder(path)
            if body is None:
                continue                                   # 막 지워졌다 — 다시 잡아 본다
            pid, started = body.get("pid"), body.get("시작")
            # 명령마다 새 프로그램으로 돌므로 내 번호가 적힌 표시는 앞 명령이 남긴 것이다(같은 프로그램 안에서 멈춘 경우)
            stale = (not isinstance(pid, int) or not isinstance(started, (int, float)) or pid == os.getpid()
                     or now() - started > STALE_SECONDS or not alive(pid))
            if stale:
                path.unlink(missing_ok=True)
                continue
            if waited >= wait:
                raise Busy(f"다른 일({body.get('명령') or '?'})이 자료 폴더에 저장하는 중이라 {int(waited)}초 기다렸지만 끝나지 않아 "
                           "아무것도 바꾸지 않았습니다. 다른 Code 창의 일이 끝난 뒤 다시 말씀해 주세요") from None
            if not told:
                print(f"다른 일({body.get('명령') or '?'})이 자료 폴더에 저장하는 중이라 끝날 때까지 기다립니다…", flush=True)
                told = True
            sleep(1.0)
            waited += 1.0
            continue
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(me)
        break
    try:
        yield
    finally:
        body = _holder(path)
        if body is not None and body.get("pid") == os.getpid() and body.get("명령") == command:
            path.unlink(missing_ok=True)
