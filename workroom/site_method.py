"""회사 사이트를 보는 방식과 「안 됨」 기록(사이트방식기록.csv).

순서는 크롬 확장(Claude in Chrome) → playwright → 화면 캡처. 사용자가 「안 됨」이라고 이유와 함께 말한 방식은
기록에 남기고 다시 권하지 않는다. 화면 캡처는 사용자가 캡처를 주는 방식이라 언제나 마지막 길로 남는다.
기록은 줄을 덧붙이기만 하고, 같은 방식은 가장 나중 줄이 이긴다. 단 「안 됨」은 되살리지 않는다(설계 24.15):
「안 됨」 뒤의 「됨」은 기록하지 않고, 파일에 「됨」 줄이 더 있어도 「안 됨」이 남는다. 되살리기는 대표가 csv 에서 그 줄을 지운다.
"""
import random
import re
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

RECORD_FILE = "사이트방식기록.csv"
COLUMNS = ["기록일시", "방식", "상태", "이유"]
CHROME, PLAYWRIGHT, CAPTURE = "크롬확장", "playwright", "화면캡처"
ORDER = (CHROME, PLAYWRIGHT, CAPTURE)
WORKS, FAILED = "됨", "안 됨"
WAIT_MIN, WAIT_MAX = 10, 15   # 조회 하나마다 쉬는 시간(초, 무작위)

_ALIASES = {
    CHROME: ("크롬확장", "크롬", "chrome", "claudeinchrome", "크롬확장프로그램", "확장"),
    PLAYWRIGHT: ("playwright", "플레이라이트"),
    CAPTURE: ("화면캡처", "화면캡쳐", "캡처", "캡쳐"),
}
_STATES = {"됨": WORKS, "안됨": FAILED, "안돼": FAILED, "실패": FAILED}


class SiteMethodError(Exception):
    """기록할 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass
class MethodState:
    state: str
    when: str
    reason: str


def _squash(text: str) -> str:
    return re.sub(r"\s+", "", str(text or "")).lower()


def method_name(text: str) -> str:
    key = _squash(text)
    for method, names in _ALIASES.items():
        if key in names:
            return method
    raise SiteMethodError(f"「{text}」는 어느 방식인지 모르겠습니다. 크롬확장 · playwright · 화면캡처 중에서 고르세요")


def state_name(text: str) -> str:
    key = _squash(text)
    if key in _STATES:
        return _STATES[key]
    raise SiteMethodError(f"「{text}」는 상태로 쓸 수 없습니다. 됨 · 안 됨 중에서 고르세요")


def states(data: Path) -> dict[str, MethodState]:
    """방식마다 가장 나중 기록. 기록이 없는 방식은 빠진다."""
    from workroom.records import read_record_csv
    path = Path(data) / RECORD_FILE
    found: dict[str, MethodState] = {}
    if not path.exists() or path.stat().st_size == 0:
        return found
    for row in read_record_csv(path, ["방식", "상태"]):      # 글자 깨짐 · 잘림은 큰 기록과 같게 쉬운 안내로 멈춤(검증6)
        method = row.get("방식", "")
        if method in ORDER:
            if found.get(method) and found[method].state == FAILED and row.get("상태", "") != FAILED:
                continue          # 「안 됨」은 뒤의 「됨」으로 되살아나지 않는다
            found[method] = MethodState(row.get("상태", ""), row.get("기록일시", ""), row.get("이유", ""))
    return found


def current(data: Path) -> str:
    """지금 쓸 방식: 순서대로 보아 「안 됨」이 아닌 첫 방식(화면 캡처는 언제나 됨)."""
    known = states(data)
    for method in ORDER:
        if method == CAPTURE or known.get(method, MethodState("", "", "")).state != FAILED:
            return method
    return CAPTURE


def record(data: Path, method: str, state: str, reason: str, now: datetime) -> None:
    reason = " ".join(str(reason or "").split())
    if method not in ORDER:
        raise SiteMethodError(f"「{method}」는 방식 이름이 아닙니다")
    if state not in (WORKS, FAILED):
        raise SiteMethodError(f"「{state}」는 상태로 쓸 수 없습니다. 됨 · 안 됨 중에서 고르세요")
    if state == FAILED and method == CAPTURE:
        raise SiteMethodError("화면 캡처는 「안 됨」으로 기록하지 않습니다. 캡처를 주는 마지막 방법이기 때문입니다")
    if state == FAILED and not reason:
        raise SiteMethodError("「안 됨」은 이유와 함께 기록합니다(예: 회사가 확장 설치를 막음 · 사이트 글자를 읽을 수 없음)")
    if state == WORKS and states(data).get(method, MethodState("", "", "")).state == FAILED:
        raise SiteMethodError(f"{method} 는 이미 「안 됨」으로 기록되어 있어 「됨」으로 되살리지 않습니다. "
                              f"다시 쓰려면 대표에게 알려 주세요(대표가 {RECORD_FILE} 에서 그 줄을 지웁니다)")
    from workroom.records import append_record_csv
    path = Path(data) / RECORD_FILE
    try:
        if path.exists() and path.stat().st_size == 0:
            path.unlink()                                  # 빈 파일은 처음처럼(머리글부터)
        append_record_csv(path, COLUMNS, ["방식", "상태"],  # 끝 줄바꿈 없는 파일도 앞 줄에 붙지 않게(큰 기록과 같게, 검증6)
                          [{"기록일시": now.strftime("%Y-%m-%d %H:%M"), "방식": method, "상태": state, "이유": reason}])
    except PermissionError as e:
        raise SiteMethodError(f"{RECORD_FILE} 가 엑셀에 열려 있어 기록하지 못했습니다. 닫고 다시 하세요") from e


def report(data: Path) -> list[str]:
    known = states(data)
    lines = [f"지금 쓸 방식: {current(data)}"]
    for method in ORDER:
        if method == CAPTURE:
            lines.append(f"{CAPTURE}: 언제나 됨(마지막 방법 · 사용자가 캡처를 줌)")
            continue
        got = known.get(method)
        if got is None:
            lines.append(f"{method}: 기록 없음")
        elif got.state == FAILED:
            lines.append(f"{method}: 안 됨({got.when} · {got.reason}) — 다시 권하지 않음")
        else:
            lines.append(f"{method}: {got.state}({got.when})")
    return lines


def pause(sleep=None) -> float:
    """회사 사이트에서 품목 하나를 조회한 뒤 10~15초 사이 무작위로 쉰다. 쉰 초를 돌려준다."""
    seconds = round(random.uniform(WAIT_MIN, WAIT_MAX), 1)
    (sleep or time.sleep)(seconds)
    return seconds
