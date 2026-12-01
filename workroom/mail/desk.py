"""메일을 읽고 설명만 한다(2026-12-02 대표 결정). 보관함 · 이슈 메모 · 오늘 할 일 · 메일기록에는 쓰지 않는다.

- 읽을 때: 메일입력의 메일(과 사용자가 함께 보자고 한 가져온메일의 예전 메일)을 PC 임시 폴더에 잠깐 풀어 `mail-show` 와 같은 모양으로 보여 준다.
- 분석이 끝나면: 그 메일을 메일입력\\가져온메일\\날짜 로 옮기고 임시 폴더를 지운다.
- 예전 방식이 쌓아 둔 것(메일함 · 이슈 · 오늘의업무 · 메일기록 · 메일가져오기)은 사용자가 지우라고 할 때 지운다.
"""
from __future__ import annotations

import json
import os
import shutil
import tempfile
from datetime import datetime
from pathlib import Path

from workroom.excel_out import is_locked
from workroom.mail import INBOX, ISSUES, OUTLOOK_STATE, RECORD, STORE, TAKEN, TODAY, mail_root
from workroom.mail.parse import KST, MailReadError, read_mail_file, to_kst
from workroom.mail.store import StoreError, all_meta, store_mail
from workroom.mail.take import EXTS, _free_name

TEMP_ENV = "PO_WORKROOM_MAIL_TEMP"     # 시험에서 임시 폴더 자리를 바꿀 때
TEMP_NAME = "po-workroom-mail"


class DeskError(StoreError):
    """메시지는 사용자에게 그대로 보인다."""


def scratch() -> Path:
    """메일을 잠깐 풀어 두는 PC 임시 폴더(자료 폴더 밖)."""
    return Path(os.environ.get(TEMP_ENV) or tempfile.gettempdir()) / TEMP_NAME


def drop_scratch() -> None:
    shutil.rmtree(scratch(), ignore_errors=True)


def _fresh_scratch() -> Path:
    drop_scratch()
    root = scratch()
    root.mkdir(parents=True, exist_ok=True)
    return root


def inbox_files(data: Path) -> list[Path]:
    """메일입력 바로 아래의 .eml · .msg(하위 폴더 제외), 이름순."""
    inbox = mail_root(data) / INBOX
    if not inbox.is_dir():
        return []
    return sorted((p for p in inbox.iterdir() if p.is_file() and p.suffix.lower() in EXTS), key=lambda p: p.name.lower())


def taken_files(data: Path) -> list[Path]:
    """가져온메일 아래(날짜 폴더 안)의 .eml · .msg, 경로순."""
    root = mail_root(data) / INBOX / TAKEN
    if not root.is_dir():
        return []
    return sorted((p for p in root.rglob("*") if p.is_file() and p.suffix.lower() in EXTS), key=lambda p: str(p).lower())


def _taken_name(data: Path, path: Path) -> str:
    return path.relative_to(mail_root(data) / INBOX / TAKEN).as_posix()


def _pick_inbox(data: Path, names: list[str]) -> list[Path]:
    files = inbox_files(data)
    if not names:
        return files
    by_name = {p.name.lower(): p for p in files}
    missing = [n for n in names if n.lower() not in by_name]
    if missing:
        raise DeskError(f"메일입력 폴더에 없는 파일입니다: {', '.join(missing)}")
    return list(dict.fromkeys(by_name[n.lower()] for n in names))


def _pick_taken(data: Path, names: list[str]) -> list[Path]:
    by_name = {_taken_name(data, p).lower(): p for p in taken_files(data)}
    picked = []
    for name in names:
        key = str(name).replace("\\", "/").strip().lower()
        if key not in by_name:          # 목록에 있는 경로만(다른 폴더의 파일을 읽지 않는다)
            raise DeskError(f"가져온메일 폴더에 없는 파일입니다: {name}")
        picked.append(by_name[key])
    return list(dict.fromkeys(picked))


def _sender(meta: dict) -> str:
    s = meta.get("보낸사람", {})
    return f"{s.get('이름', '')} <{s.get('주소', '')}>".strip()


def _row(name: str, meta: dict) -> dict:
    return {"파일": name, "제목": meta.get("제목", ""), "보낸시각": meta.get("보낸시각", ""), "보낸사람": _sender(meta)}


def _unpack(root: Path, files: list[tuple[str, Path]], now: datetime, strict: bool = False):
    """파일들을 임시 폴더에 풀어 (메일ID → 보여 줄 이름, 읽지 못한 것들). 같은 메일이 두 번이면 먼저 것만."""
    names: dict[str, str] = {}
    bad: list[tuple[str, str]] = []
    for name, path in files:
        try:
            mail = read_mail_file(path)
        except MailReadError as e:
            if strict:
                raise DeskError(str(e)) from None
            bad.append((name, str(e)))
            continue
        mail_id, is_new = store_mail(root, mail, now)
        if is_new:
            names[mail_id] = name
    return names, bad


def _my_addresses(data: Path) -> frozenset[str]:
    from workroom.mail.settings import MailSettingsError, load_mail_settings
    try:
        return frozenset(a.strip().lower() for a in load_mail_settings(data).my_addresses if a.strip())
    except MailSettingsError:
        return frozenset()


def listing(data: Path, now: datetime) -> dict:
    """메일입력의 메일 · 읽지 못한 파일 · 가져온메일에 있는 같은 대화(또는 같은 PO)의 예전 메일. 자료 폴더에는 쓰지 않는다."""
    from workroom.mail.find import _body, _low, _searchable, newest_first_key, same_conversation
    from workroom.mail.show import ledger_po_numbers, po_numbers_seen
    root = _fresh_scratch()
    try:
        mine, bad = _unpack(root, [(p.name, p) for p in inbox_files(data)], now)
        old, _ = _unpack(root, [(_taken_name(data, p), p) for p in taken_files(data)], now) if mine else ({}, [])
        metas = {m["메일ID"]: m for m in all_meta(root)}
        seeds = [metas[i] for i in mine]
        texts = [m.get("제목", "") for m in seeds] + [_body(root, i) for i in mine] + [
            a.get("이름", "") for m in seeds for a in m.get("첨부", [])]
        pos = [_low(p) for p in po_numbers_seen(texts, ledger_po_numbers(data)[0]) if p]
        me = _my_addresses(data)
        earlier = [metas[i] for i in old
                   if any(same_conversation(g, metas[i], me) for g in seeds)
                   or (pos and any(p in _searchable(metas[i], _body(root, i)) for p in pos))]
        earlier.sort(key=newest_first_key)
        return {"메일": [_row(mine[m["메일ID"]], m) for m in sorted(seeds, key=lambda m: mine[m["메일ID"]].lower())],
                "읽지못함": [f"{n}: {why}" for n, why in bad],
                "예전": [_row(old[m["메일ID"]], m) for m in earlier]}
    finally:
        drop_scratch()


def unpack_for_reading(data: Path, names: list[str], with_names: list[str], now: datetime):
    """읽을 메일을 임시 폴더에 푼다. (임시 폴더, 오래된 것부터의 메일ID들, 메일ID → 보여 줄 이름, 읽지 못한 것들)."""
    from workroom.mail.find import newest_first_key
    picked = _pick_inbox(data, names)
    extra = _pick_taken(data, with_names)
    if not picked:
        raise DeskError("메일입력에 메일이 없습니다. 메일을 메일입력 폴더에 끌어다 넣은 뒤 다시 말씀해 주세요")
    root = _fresh_scratch()
    try:
        shown, bad = _unpack(root, [(p.name, p) for p in picked], now, strict=bool(names))
        more, _ = _unpack(root, [(f"{TAKEN}/{_taken_name(data, p)}", p) for p in extra], now, strict=True)
    except Exception:
        drop_scratch()
        raise
    shown.update(more)
    if not shown:
        drop_scratch()
        raise DeskError("읽을 수 있는 메일이 없습니다: " + "; ".join(f"{n}: {why}" for n, why in bad))
    metas = sorted((m for m in all_meta(root) if m["메일ID"] in shown), key=newest_first_key)
    return root, [m["메일ID"] for m in metas], shown, bad


def put_away(data: Path, names: list[str], now: datetime) -> tuple[list[str], list[str], list[str]]:
    """분석한 메일을 가져온메일\\날짜 로 옮기고 임시 폴더를 지운다. (옮긴 것, 못 옮긴 것, 읽지 못해 그대로 둔 것)."""
    picked = _pick_inbox(data, names)
    moved, stuck, skipped = [], [], []
    target = mail_root(data) / INBOX / TAKEN / f"{to_kst(now):%Y-%m-%d}"
    for path in picked:
        if not names:                   # 이름 없이 모두 옮길 때: 읽지 못하는 파일은 분석한 것이 아니므로 그대로 둔다
            try:
                read_mail_file(path)
            except MailReadError:
                skipped.append(path.name)
                continue
        target.mkdir(parents=True, exist_ok=True)
        try:
            shutil.move(str(path), str(_free_name(target, path.name)))
            moved.append(path.name)
        except OSError:
            stuck.append(path.name)
    drop_scratch()
    return moved, stuck, skipped


def old_stuff(data: Path) -> list[tuple[str, Path, str]]:
    """예전 방식이 쌓아 둔 것: (이름, 경로, 몇 개인지 글)."""
    root = mail_root(data)
    found = []
    store = root / STORE
    if store.exists():
        found.append((STORE, store, f"폴더 {sum(1 for p in store.iterdir() if p.is_dir())}개"))
    for name in (ISSUES, TODAY):
        folder = root / name
        if folder.exists():
            found.append((name, folder, f"파일 {sum(1 for p in folder.rglob('*') if p.is_file())}개"))
    for name in (RECORD, OUTLOOK_STATE):
        if (root / name).exists():
            found.append((name, root / name, "파일 1개"))
    return found


def clear_old(data: Path, yes: bool) -> list[str]:
    """예전 자료를 보여 주거나(yes=False) 지운다. 열려 있는 파일이 있으면 아무것도 지우지 않고 DeskError."""
    found = old_stuff(data)
    if not found:
        return ["결과: 지울 것이 없습니다"]
    lines = [f"  {name}: {count}" for name, _, count in found]
    if not yes:
        return ["결과: 아직 지우지 않았습니다", "지울 것(지우면 되돌릴 수 없습니다):"] + lines + [
            "남기는 것: 메일입력 · 가져온메일 · 메일설정.yaml"]
    files = [p for _, path, _ in found for p in ([path] if path.is_file() else [q for q in path.rglob("*") if q.is_file()])]
    held = [p.name for p in files if is_locked(p)]
    if held:
        raise DeskError(f"열려 있는 파일이 있어 아무것도 지우지 않았습니다: {', '.join(held)}. 닫고 다시 말씀해 주세요")
    for _, path, _ in found:
        if path.is_dir():
            shutil.rmtree(path)
        else:
            path.unlink()
    return ["결과: 지웠습니다"] + lines


def list_lines(data: Path, now: datetime) -> list[str]:
    body = listing(data, now)
    if not body["메일"] and not body["읽지못함"]:
        first = "결과: 메일입력에 메일이 없습니다"
    else:
        first = f"결과: 메일입력에 메일 {len(body['메일'])}통"
        if body["읽지못함"]:
            first += f" · 읽지 못한 파일 {len(body['읽지못함'])}개"
        if body["예전"]:
            first += f" · 같은 대화의 예전 메일 {len(body['예전'])}통(가져온메일)"
    return [first, json.dumps(body, ensure_ascii=False)]


def now_kst() -> datetime:
    return datetime.now(KST)
