"""클래식 Outlook(COM)에서 메일을 읽어 보관함에 넣는다. 읽기만 한다.

메일함을 바꾸는 호출(보내기 · 지우기 · 옮기기 · 읽음 표시 등)은 어디에도 쓰지 않는다.
메일 한 통을 임시 파일로 내려받는 SaveAs 만 쓴다(파일을 쓰는 것이지 메일함을 바꾸지 않는다).
"""
from __future__ import annotations

import heapq
import json
import shutil
import tempfile
from dataclasses import replace
from itertools import chain
from datetime import datetime, timedelta
from pathlib import Path

from workroom.mail import OUTLOOK_STATE, mail_root
from workroom.mail.find import Criteria, _customer_names, match
from workroom.mail.parse import KST, Mail, mail_conversation, read_mail_file
from workroom.mail.settings import load_mail_settings
from workroom.mail.store import StoreError, store_mail

INBOX, SENT = 6, 5  # olFolderInbox · olFolderSentMail
MSG_FORMAT = 3  # olMSG
MAIL_CLASS = 43  # olMail (알림 · 회의 요청 같은 다른 종류는 건너뛴다)
LABELS = {INBOX: "Outlook 받은편지함", SENT: "Outlook 보낸편지함"}
DEFAULT_DAYS = 90
MAX_DEPTH = 4  # 받은편지함 아래 몇 단계까지 볼까
MAX_FOLDERS = 60  # 하위 폴더를 몇 개까지 볼까
FOLDER_TAG = "[폴더] "  # skipped 중 폴더 단위 알림(열지 못한 폴더 · 개수 상한)의 머리표. 명령이 이것으로 가른다
SENDER_SMTP_PROP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"  # PR_SENDER_SMTP_ADDRESS
TEMP_DIR = "임시"
HELP = ("Outlook 을 읽지 못했습니다. 새 Outlook 이거나 회사 설정이 막았을 수 있습니다. "
        "메일을 끌어다 메일입력에 넣어 주세요")


class OutlookError(Exception):
    """Outlook 에 연결하거나 읽지 못했을 때. 메시지는 그대로 사용자에게 보여 준다."""


def connect(factory=None):
    """MAPI 이름공간. 시험은 factory 로 가짜를 넘긴다."""
    try:
        if factory is not None:
            return factory()
        import win32com.client  # Windows 에만 있다
        return win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    except Exception as e:
        raise OutlookError(f"{HELP} ({type(e).__name__})") from e


def _local(dt) -> datetime:
    """COM 시각(시간대 표시는 믿지 않고 PC 현지 시각으로 본다)을 한국 시각으로."""
    naive = datetime(dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second)
    return naive.astimezone().astimezone(KST)


def _now_kst(now: datetime) -> datetime:
    return now.astimezone().astimezone(KST) if now.tzinfo is None else now.astimezone(KST)


def _fmt(dt: datetime) -> str:
    return dt.strftime("%Y-%m-%d %H:%M")


def _is_mail(item) -> bool:
    try:
        return int(item.Class) == MAIL_CLASS
    except Exception:
        return False


def _walk(folder, prop: str, start: datetime | None, skipped: list[str] | None = None):
    """폴더를 최근순으로 걸으며 (메일, 한국시각)을 낸다. start 보다 오래된 메일이 나오면 멈춘다.

    날짜 글자를 쓰지 않는다(Windows 언어마다 달라서). 메일이 아닌 항목 · 읽지 못한 항목은 건너뛴다.
    """
    items = folder.Items
    items.Sort(f"[{prop}]", True)
    item = items.GetFirst()
    while item is not None:
        try:
            if not _is_mail(item):
                raise ValueError("메일이 아닌 항목")
            when = _local(getattr(item, prop))
        except Exception as e:
            if skipped is not None:
                skipped.append(f"{type(e).__name__}: {e}")
            when = None
        if when is not None:
            if start is not None and when < start:
                return
            yield item, when
        item = items.GetNext()


def _newest(folder, prop: str) -> tuple[int, str]:
    n = int(folder.Items.Count)
    for item, when in _walk(folder, prop, None):
        return n, _fmt(when)
    return n, "없음"


def _recent_count(folder, prop: str, start: datetime) -> int:
    return sum(1 for _ in _walk(folder, prop, start))


def check(ns, now: datetime | None = None) -> list[str]:
    """연결 점검 줄: 계정 수 · 받은편지함 · 보낸편지함 개수와 가장 최근 시각 · 최근 90일 통수."""
    start = _now_kst(now or datetime.now()) - timedelta(days=DEFAULT_DAYS)
    try:
        try:
            accounts = int(ns.Accounts.Count)
        except Exception:
            accounts = 0
        inbox, sent = ns.GetDefaultFolder(INBOX), ns.GetDefaultFolder(SENT)
        n_in, last_in = _newest(inbox, "ReceivedTime")
        n_out, last_out = _newest(sent, "SentOn")
        r_in = _recent_count(inbox, "ReceivedTime", start)
        r_out = _recent_count(sent, "SentOn", start)
    except Exception as e:
        raise OutlookError(f"{HELP} ({type(e).__name__})") from e
    return [f"Outlook 연결됨: 계정 {accounts}개",
            f"받은편지함 {n_in}통 · 가장 최근 {last_in}",
            f"보낸편지함 {n_out}통 · 가장 최근 {last_out}",
            f"최근 {DEFAULT_DAYS}일: 받은편지함 {r_in}통 · 보낸편지함 {r_out}통"]


def _sender_addr(item) -> str:
    """보낸 사람 주소. Exchange 주소(/O=…)는 SMTP 주소로 바꿔 본다(읽기만)."""
    addr = str(getattr(item, "SenderEmailAddress", "") or "")
    if str(getattr(item, "SenderEmailType", "") or "").upper() == "EX" or addr.startswith("/"):
        try:
            smtp = item.Sender.GetExchangeUser().PrimarySmtpAddress
            if smtp:
                return str(smtp)
        except Exception:
            pass
    if "@" not in addr:
        try:
            smtp = str(item.PropertyAccessor.GetProperty(SENDER_SMTP_PROP) or "")
            if "@" in smtp:
                return smtp
        except Exception:
            pass
    return addr


def _split(text) -> list[str]:
    return [p.strip() for p in str(text or "").split(";") if p.strip()]


def _recipient_addr(r) -> str:
    addr = str(getattr(r, "Address", "") or "")
    if "@" not in addr or addr.startswith("/"):
        try:
            smtp = r.AddressEntry.GetExchangeUser().PrimarySmtpAddress
            if smtp:
                return str(smtp)
        except Exception:
            pass
    return addr if "@" in addr else ""


def _recipients(item) -> list[dict]:
    """받는 사람 · 참조의 (이름, 주소). 읽기만 한다."""
    out = []
    for r in item.Recipients:
        out.append({"이름": str(getattr(r, "Name", "") or ""), "주소": _recipient_addr(r)})
    return out


def _meta_of(item, when: datetime, c: Criteria, sent: bool = False) -> dict:
    """조건 검사용 값. 주소 풀이 · 첨부 이름은 조건이 쓸 때만 읽는다.

    보낸편지함 메일은 「방향: 보냄」을 달고, 회사 · 보낸 사람 조건이 있으면 받는 사람 주소를 읽는다.
    """
    sender = {"이름": str(getattr(item, "SenderName", "") or ""), "주소": ""}
    meta = {"제목": str(getattr(item, "Subject", "") or ""), "보낸시각": when.isoformat(),
            "보낸사람": sender, "받는사람": _split(getattr(item, "To", "")),
            "참조": _split(getattr(item, "CC", "")), "첨부": []}
    if sent:
        meta["방향"] = "보냄"
        meta["원본"] = LABELS[SENT]
        if c.sender or c.company:
            try:
                meta["받는사람상세"] = _recipients(item)
            except Exception:
                meta["받는사람상세"] = [{"이름": n, "주소": n if "@" in n else ""}
                                     for n in meta["받는사람"] + meta["참조"]]
    elif c.sender or c.company:
        sender["주소"] = _sender_addr(item)
    if c.po or c.words:
        meta["첨부"] = [{"이름": str(a.FileName)} for a in item.Attachments]
    return meta


def _write_state(data: Path, newest: datetime | None) -> None:
    if newest is None:
        return
    path = mail_root(data) / OUTLOOK_STATE
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps({"마지막": newest.isoformat()}, ensure_ascii=False), encoding="utf-8")


def _subfolders(folder, label: str, depth: int, budget: list[int], skipped: list[str] | None):
    """하위 폴더를 (폴더, 이름표)로 차례로 낸다. MAX_DEPTH 단계 · MAX_FOLDERS 개까지만 본다(읽기만)."""
    if depth >= MAX_DEPTH:
        return
    try:
        subs = list(folder.Folders)
    except AttributeError:
        return
    except Exception as e:
        if skipped is not None:
            skipped.append(f"{FOLDER_TAG}{label}: 하위 폴더 목록을 읽지 못함 ({type(e).__name__})")
        return
    for sub in subs:
        if budget[0] <= 0:
            if skipped is not None:
                skipped.append(f"{FOLDER_TAG}{label}: 하위 폴더가 많아 {MAX_FOLDERS}개까지만 봤습니다")
            return
        budget[0] -= 1
        try:
            name = str(sub.Name)
        except Exception:
            name = "이름 없음"
        sub_label = f"{label}/{name}"
        yield sub, sub_label
        yield from _subfolders(sub, sub_label, depth + 1, budget, skipped)


def _start_bound(c: Criteria, now: datetime, end: datetime | None) -> datetime:
    if c.since:
        return datetime.combine(c.since, datetime.min.time(), KST)
    back = _now_kst(now) - timedelta(days=DEFAULT_DAYS)
    if end is not None:  # --until 만 주면 그날에서 90일 거슬러 본다
        return min(end - timedelta(days=DEFAULT_DAYS), back)
    return back


def find_in_outlook(data: Path, ns, c: Criteria, now: datetime,
                    errors: list[str] | None = None,
                    skipped: list[str] | None = None) -> tuple[list[str], int]:
    """받은편지함(하위 폴더 포함) · 보낸편지함에서 조건에 맞는 최근 limit 통을 보관함에 넣는다.

    (메일ID 목록, 전체 맞은 수). 메일이 아니거나 읽지 못한 항목 · 열지 못한 하위 폴더는 skipped 에,
    보관하지 못한 메일은 errors 에 이유를 적고 건너뛴다. 받은편지함 · 보낸편지함 자체를 못 열 때만 OutlookError.
    """
    data = Path(data)
    settings = load_mail_settings(data)
    names = _customer_names(data) if c.company else {}
    limit = max(c.limit, 0)
    end = datetime.combine(c.until + timedelta(days=1), datetime.min.time(), KST) if c.until else None
    start = _start_bound(c, now, end)
    heap: list = []  # 가장 최근 limit 통만 쥔다: (시각, 순번, 메일, 이름표)
    seq, total, newest = 0, 0, None
    for folder_id, prop in ((INBOX, "ReceivedTime"), (SENT, "SentOn")):
        sent = folder_id == SENT
        try:
            root = ns.GetDefaultFolder(folder_id)
        except Exception as e:
            raise OutlookError(f"{HELP} ({type(e).__name__})") from e
        folders = [(root, LABELS[folder_id])]
        if folder_id == INBOX:
            folders = chain(folders, _subfolders(root, LABELS[folder_id], 0, [MAX_FOLDERS], skipped))
        for folder, label in folders:
            try:
                for item, when in _walk(folder, prop, start, skipped):
                    newest = when if newest is None or when > newest else newest
                    if end is not None and when >= end:
                        continue
                    try:
                        meta = _meta_of(item, when, c, sent)
                        ok = match(meta, lambda item=item: str(getattr(item, "Body", "") or ""),
                                   c, settings, names)
                    except Exception as e:  # 암호화 · 권한 문제 같은 한 통의 사정
                        if skipped is not None:
                            skipped.append(f"{type(e).__name__}: {e}")
                        continue
                    if not ok:
                        continue
                    total += 1
                    if limit:
                        seq += 1
                        heapq.heappush(heap, (when, seq, item, label))
                        if len(heap) > limit:
                            heapq.heappop(heap)
            except Exception as e:
                if folder is root:
                    raise OutlookError(f"{HELP} ({type(e).__name__})") from e
                if skipped is not None:
                    skipped.append(f"{FOLDER_TAG}{label}: 폴더를 읽지 못함 ({type(e).__name__}: {e})")
    keep = sorted(heap, key=lambda k: (k[0], k[1]), reverse=True)
    ids: list[str] = []
    tmp_root = mail_root(data) / TEMP_DIR
    tmp_root.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.mkdtemp(dir=tmp_root))
    try:
        for n, (when, _seq, item, label) in enumerate(keep):
            path = work / f"{n}.msg"
            try:
                item.SaveAs(str(path), MSG_FORMAT)
                mail = _with_com_sender(read_mail_file(path), item)
                mail_id, _new = store_mail(data, replace(mail, source=label), now)
            except StoreError:
                raise
            except Exception as e:
                if errors is not None:
                    errors.append(f"{when:%Y-%m-%d %H:%M} 메일: {e}")
                continue
            ids.append(mail_id)
    finally:
        shutil.rmtree(work, ignore_errors=True)
        try:
            tmp_root.rmdir()
        except OSError:
            pass
    _write_state(data, newest)
    return ids, total


def _with_com_sender(mail: Mail, item) -> Mail:
    """.msg 에서 보낸 사람 주소를 못 찾았으면(이름만 있음) Outlook 에서 SMTP 주소를 읽어 채운다."""
    if "@" in (mail.sender_addr or ""):
        return mail
    addr = _sender_addr(item)
    addr = addr if "@" in addr and not addr.startswith("/") else ""
    name = str(getattr(item, "SenderName", "") or "") or mail.sender_name
    people = ([addr] if addr else []) + list(mail.to) + list(mail.cc)
    return replace(mail, sender_addr=addr, sender_name=name,
                   conversation=mail_conversation(mail.subject, people, mail.thread))
