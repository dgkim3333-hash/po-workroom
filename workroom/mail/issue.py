"""이슈 메모: Claude 가 쓴 이슈 JSON 의 모양을 검사하고 이슈\\<이슈ID>.json 으로 저장한다."""
from __future__ import annotations

import json
import os
import re
import shutil
from datetime import date, datetime
from pathlib import Path

from workroom.mail import ISSUES, mail_root
from workroom.mail.parse import to_kst
from workroom.mail.settings import load_mail_settings
from workroom.mail.store import load_meta

OLD_DIR = "지난판"
ALL_PO = "이슈 전체"
PARTNERS = ("고객", "공장", "사내", "기타")
STATUS_VALUES = ("✔", "?", "-")
ID_RE = re.compile(r"^[0-9A-Za-z가-힣_-]+$")
DATE_RE = re.compile(r"^[0-9]{4}-[0-9]{2}-[0-9]{2}$")


class IssueError(Exception):
    """이슈 메모를 찾거나 고칠 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


class IssueWriteError(IssueError):
    """메모를 파일로 쓸 수 없을 때(짝 없는 서로게이트 같은 글자). 지금 판은 그대로 남는다."""


def printable(text) -> str:
    """화면 · 파일에 쓸 수 있는 글자로(짝 없는 서로게이트는 \\ud800 처럼 보이게)."""
    return str(text).encode("utf-8", "backslashreplace").decode("utf-8")


def _unwritable(value) -> bool:
    """utf-8 로 쓸 수 없는 글자(짝 없는 서로게이트)가 키나 값 어딘가에 있나."""
    stack = [value]
    while stack:
        v = stack.pop()
        if isinstance(v, str):
            try:
                v.encode("utf-8")
            except UnicodeEncodeError:
                return True
        elif isinstance(v, dict):
            stack.extend(v.keys())
            stack.extend(v.values())
        elif isinstance(v, list):
            stack.extend(v)
    return False


def _blank(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def _is_date(v) -> bool:
    if not isinstance(v, str) or not DATE_RE.fullmatch(v):
        return False
    try:
        date.fromisoformat(v)
    except ValueError:
        return False
    return True


def situation_lines(value) -> list[str]:
    """지금 상황을 줄 목록으로(목록 · 줄바꿈 글 모두 받음). 빈 줄은 뺀다."""
    if isinstance(value, str):
        value = value.splitlines()
    if not isinstance(value, list):
        return []
    return [str(x).strip() for x in value if str(x).strip()]


def _mail_exists(data: Path, mail_id) -> bool:
    # 메일ID 가 파일 경로로 쓰이므로 안전한 글자만 허용한 뒤 보관함에서 찾는다.
    if not isinstance(mail_id, str) or not ID_RE.fullmatch(mail_id):
        return False
    try:
        load_meta(data, mail_id)
    except (OSError, ValueError):
        return False
    return True


def _check_status(data: Path, note: dict, stages: list[str], out: list[str]) -> None:
    pos = note.get("PO번호들")
    allowed = {ALL_PO} | {p for p in pos if isinstance(p, str)} if isinstance(pos, list) else {ALL_PO}
    status = note.get("상태")
    if not isinstance(status, dict) or not status:
        out.append("상태: PO번호(또는 「이슈 전체」)마다 단계 값을 적어야 합니다")
        return
    for po, stage_map in status.items():
        if po not in allowed:
            out.append(f"상태[{po}]: PO번호들에 없는 키입니다(쓸 수 있는 키: {' · '.join(sorted(allowed))})")
            continue
        if not isinstance(stage_map, dict) or not stage_map:
            out.append(f"상태[{po}]: 단계 값이 비어 있습니다")
            continue
        for stage, cell in stage_map.items():
            where = f"상태[{po}][{stage}]"
            if stage not in stages:
                out.append(f"{where}: 메일설정.yaml 에 없는 단계입니다(쓸 수 있는 단계: {' · '.join(stages)})")
                continue
            if not isinstance(cell, dict):
                out.append(f"{where}: {{값, 근거메일, 메모}} 모양이어야 합니다")
                continue
            val = cell.get("값")
            if val not in STATUS_VALUES:
                out.append(f"{where}: 값은 ✔ ? - 중 하나여야 합니다(받은 값: {val!r})")
            evid = cell.get("근거메일")
            if evid is None or evid == "":
                evid = []
            if isinstance(evid, str):
                evid = [evid]
            if not isinstance(evid, list):
                out.append(f"{where}: 근거메일은 메일ID 목록이어야 합니다")
                continue
            if val == "✔" and not evid:
                out.append(f"{where}: ✔ 인데 근거메일이 비어 있습니다")
            for mid in evid:
                if not _mail_exists(data, mid):
                    out.append(f"{where}: 근거메일 {mid} 이(가) 보관함에 없습니다")


def _check_actions(note: dict, draft_nos: set, out: list[str]) -> None:
    acts = note.get("다음 할 일")
    if not isinstance(acts, list) or not 1 <= len(acts) <= 5:
        n = len(acts) if isinstance(acts, list) else 0
        out.append(f"다음 할 일: 1~5개여야 합니다(지금 {n}개)")
        return
    for i, a in enumerate(acts, 1):
        where = f"다음 할 일 {i}번째"
        if not isinstance(a, dict):
            out.append(f"{where}: {{순서, 언제, 누구에게, 무엇을}} 모양이어야 합니다")
            continue
        if not _is_date(a.get("언제")):
            out.append(f"{where}: 언제는 YYYY-MM-DD 날짜여야 합니다(받은 값: {a.get('언제')!r})")
        if _blank(a.get("누구에게")):
            out.append(f"{where}: 누구에게가 비어 있습니다")
        if _blank(a.get("무엇을")):
            out.append(f"{where}: 무엇을이 비어 있습니다")
        no = a.get("초안 번호")
        if not _blank(no) and str(no) not in draft_nos:
            out.append(f"{where}: 초안 번호 {no} 이(가) 초안 목록에 없습니다")
        if "추정" in a and not isinstance(a["추정"], bool):
            out.append(f"{where}: 추정은 true/false 여야 합니다")
        if "끝남" in a and not isinstance(a["끝남"], bool):
            out.append(f"{where}: 끝남은 true/false 여야 합니다")


def check_issue(data: Path, note: dict) -> list[str]:
    """문제 목록(빈 목록 = 통과)."""
    data = Path(data)
    out: list[str] = []
    if not isinstance(note, dict):
        return ["이슈 메모는 JSON 객체(중괄호)여야 합니다"]
    for key, value in note.items():   # 파일에 쓸 수 없는 글자(JSON 의 \ud800 같은 짝 없는 서로게이트)
        if _unwritable(key) or _unwritable(value):
            out.append(f"{printable(key)}: 파일에 쓸 수 없는 글자(짝 없는 서로게이트, 예: \\ud800)가 있습니다. 그 글자를 지우고 다시 저장하세요")
    iid = note.get("이슈ID")
    if _blank(iid) or not isinstance(iid, str):
        out.append("이슈ID: 비어 있습니다")
    elif not ID_RE.fullmatch(iid):
        out.append("이슈ID: 글자 · 숫자 · 한글 · - · _ 만 쓸 수 있습니다(파일 이름이 됩니다)")
    for key in ("제목", "고객", "찾은 조건", "핵심"):
        if _blank(note.get(key)) or not isinstance(note.get(key), str):
            out.append(f"{key}: 비어 있습니다")
    pos = note.get("PO번호들")
    if not isinstance(pos, list) or any(not isinstance(p, str) for p in pos):
        out.append("PO번호들: 글자 목록이어야 합니다(없으면 빈 목록)")
    if note.get("상대") not in PARTNERS:
        out.append(f"상대: {' / '.join(PARTNERS)} 중 하나여야 합니다(받은 값: {note.get('상대')!r})")
    read = note.get("읽은 메일")
    if not isinstance(read, list) or not read:
        out.append("읽은 메일: 메일ID 목록이 비어 있습니다")
    else:
        for mid in read:
            if not _mail_exists(data, mid):
                out.append(f"읽은 메일: {mid} 이(가) 보관함에 없습니다")
    n = len(situation_lines(note.get("지금 상황")))
    if not 3 <= n <= 5:
        out.append(f"지금 상황: 3~5줄이어야 합니다(지금 {n}줄)")
    _check_status(data, note, load_mail_settings(data).stages, out)

    drafts = note.get("초안", [])
    draft_nos: set = set()
    if not isinstance(drafts, list):
        out.append("초안: 목록이어야 합니다")
    else:
        for i, d in enumerate(drafts, 1):
            if not isinstance(d, dict):
                out.append(f"초안 {i}번째: {{번호, 받는 사람, 제목, 본문}} 모양이어야 합니다")
                continue
            if _blank(d.get("번호")):
                out.append(f"초안 {i}번째: 번호가 비어 있습니다")
            else:
                draft_nos.add(str(d["번호"]))
            for key in ("받는 사람", "제목", "본문"):
                if _blank(d.get(key)):
                    out.append(f"초안 {i}번째: {key}이(가) 비어 있습니다")
    _check_actions(note, draft_nos, out)

    fu = note.get("follow-up", [])
    if not isinstance(fu, list):
        out.append("follow-up: 목록이어야 합니다")
    else:
        for i, f in enumerate(fu, 1):
            if not isinstance(f, dict):
                out.append(f"follow-up {i}번째: {{날짜, 무엇을, 대상}} 모양이어야 합니다")
                continue
            if not _is_date(f.get("날짜")):
                out.append(f"follow-up {i}번째: 날짜는 YYYY-MM-DD 여야 합니다(받은 값: {f.get('날짜')!r})")
            for key in ("무엇을", "대상"):
                if _blank(f.get(key)):
                    out.append(f"follow-up {i}번째: {key}이(가) 비어 있습니다")
            if "끝남" in f and not isinstance(f["끝남"], bool):
                out.append(f"follow-up {i}번째: 끝남은 true/false 여야 합니다")
    if not isinstance(note.get("빠진 첨부", []), list):
        out.append("빠진 첨부: 목록이어야 합니다")
    return out


def save_issue(data: Path, note: dict, now: datetime, keep_stamp: bool = False) -> Path:
    """이슈\\<이슈ID>.json 으로 저장. 이미 있으면 이슈\\지난판\\ 으로 옮긴 뒤 쓴다.
    keep_stamp 면 메모의 정리일시를 그대로 둔다(끝남 표시처럼 다시 정리한 것이 아닐 때)."""
    folder = mail_root(Path(data)) / ISSUES
    folder.mkdir(parents=True, exist_ok=True)
    iid = note["이슈ID"]
    path = folder / f"{iid}.json"
    stamp = to_kst(now)
    saved = dict(note)
    saved["이슈ID"] = iid
    if not (keep_stamp and note.get("정리일시")):
        saved["정리일시"] = stamp.isoformat()
    for key in ("follow-up", "초안", "빠진 첨부"):
        saved.setdefault(key, [])
    # 먼저 임시 파일에 다 쓴다. 쓰다 실패해도 지금 판은 그대로 남는다.
    tmp = folder / f".{iid}.tmp"
    try:
        text = json.dumps(saved, ensure_ascii=False, indent=2)
        try:
            data_bytes = text.encode("utf-8")
        except UnicodeEncodeError as e:
            raise IssueWriteError("이슈 메모에 파일에 쓸 수 없는 글자(짝 없는 서로게이트, 예: \\ud800)가 있어 "
                                  "저장하지 않았습니다(지금 판은 그대로)") from e
        tmp.write_bytes(data_bytes)
        _keep_old(folder, path, iid, stamp)
        os.replace(tmp, path)
    except BaseException:
        tmp.unlink(missing_ok=True)
        raise
    return path


def _keep_old(folder: Path, path: Path, iid: str, stamp: datetime) -> None:
    if path.exists():
        old = folder / OLD_DIR
        old.mkdir(parents=True, exist_ok=True)
        target = old / f"{iid}_{stamp:%Y%m%d-%H%M}.json"
        n = 2
        while target.exists():  # 같은 분에 또 저장해도 앞 판을 덮지 않는다
            target = old / f"{iid}_{stamp:%Y%m%d-%H%M}_{n}.json"
            n += 1
        shutil.copy2(path, target)  # 지금 판은 새 판이 자리 잡을 때까지 그대로 둔다


def _strs(value) -> set:
    return {x for x in value if isinstance(x, str)} if isinstance(value, list) else set()


def find_issue(data: Path, mail_ids: list[str], po_numbers: list[str]) -> dict | None:
    """같은 메일 · 같은 PO 를 가진 가장 최근(정리일시) 이슈. 메모에 「_경로」 를 붙여 돌려준다."""
    folder = mail_root(Path(data)) / ISSUES
    if not folder.is_dir():
        return None
    mids, pos = set(mail_ids or []), set(po_numbers or [])
    best = None
    for p in sorted(folder.glob("*.json")):
        try:
            note = json.loads(p.read_text(encoding="utf-8-sig"))
        except (OSError, ValueError, RecursionError):
            continue
        if not isinstance(note, dict) or note.get("이슈ID") != p.stem or not note.get("정리일시"):
            continue   # 떠도는 사본 · 임시 메모는 이슈로 세지 않는다
        if not (mids & _strs(note.get("읽은 메일")) or pos & _strs(note.get("PO번호들"))):
            continue
        if best is None or str(note.get("정리일시", "")) > str(best.get("정리일시", "")):
            best = dict(note)
            best["_경로"] = str(p)
    return best


def item_numbers(note: dict) -> list[tuple[str, dict]]:
    """다음 할 일 · follow-up 의 번호(다음 할 일은 순서, 없으면 몇 번째 / follow-up 은 F1 · F2 …)와 그 항목."""
    out: list[tuple[str, dict]] = []
    acts = [a for a in (note.get("다음 할 일") if isinstance(note.get("다음 할 일"), list) else []) if isinstance(a, dict)]
    orders = [a.get("순서") for a in acts]
    by_order = all(isinstance(o, int) and not isinstance(o, bool) for o in orders) and len(set(orders)) == len(orders)
    for i, a in enumerate(acts, 1):   # 순서가 빠졌거나 겹치면 모두 놓인 차례(1 · 2 · 3 …)로 번호를 매긴다
        out.append((str(a["순서"]) if by_order else str(i), a))
    fus = note.get("follow-up")
    for i, f in enumerate(fus if isinstance(fus, list) else [], 1):
        if isinstance(f, dict):
            out.append((f"F{i}", f))
    return out


def _norm_no(text: str) -> str:
    return str(text).strip().lstrip("#").removesuffix("번").strip().upper()


def mark_done(data: Path, iid: str, numbers: list[str], now: datetime) -> tuple[Path, list[str], list[str]]:
    """이슈 메모의 다음 할 일 · follow-up 을 끝남으로 표시한다(번호가 없으면 전부).
    (경로, 이번에 끝남으로 한 번호, 이미 끝난 번호). 앞 판은 지난판에 남기고 정리일시는 그대로 둔다."""
    if not isinstance(iid, str) or not ID_RE.fullmatch(iid):
        raise IssueError(f"이슈ID 모양이 아닙니다: {iid}")
    path = mail_root(Path(data)) / ISSUES / f"{iid}.json"
    try:
        note = json.loads(path.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError, RecursionError):
        note = None
    if not isinstance(note, dict) or note.get("이슈ID") != iid:
        raise IssueError(f"이슈 메모를 찾지 못했습니다: {iid}")
    items = item_numbers(note)
    known = [no for no, _ in items]
    wanted = list(dict.fromkeys(_norm_no(n) for n in numbers if _norm_no(n))) or known
    unknown = [n for n in wanted if n not in known]
    if unknown:
        raise IssueError(f"없는 번호: {', '.join(unknown)} (이 이슈의 번호: {' · '.join(known) or '없음'})")
    done, already = [], []
    for no, item in items:
        if no not in wanted:
            continue
        if item.get("끝남") is True:
            already.append(no)
            continue
        item["끝남"] = True
        item["끝낸시각"] = to_kst(now).isoformat()
        done.append(no)
    if done:
        save_issue(data, note, now, keep_stamp=True)
    return path, done, already
