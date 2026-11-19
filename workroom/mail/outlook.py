"""클래식 Outlook(COM)에서 메일을 읽어 보관함에 넣는다. 읽기만 한다.

메일함을 바꾸는 호출(보내기 · 지우기 · 옮기기 · 읽음 표시 등)은 어디에도 쓰지 않는다.
메일 한 통을 임시 파일로 내려받는 SaveAs 만 쓴다(파일을 쓰는 것이지 메일함을 바꾸지 않는다).
"""
from __future__ import annotations

import json
import shutil
import tempfile
from datetime import datetime, timedelta
from pathlib import Path

from workroom.mail import OUTLOOK_STATE, mail_root
from workroom.mail.find import Criteria, _customer_names, match
from workroom.mail.parse import KST, read_mail_file
from workroom.mail.settings import load_mail_settings
from workroom.mail.store import store_mail

INBOX, SENT = 6, 5  # olFolderInbox · olFolderSentMail
MSG_FORMAT = 3  # olMSG
DEFAULT_DAYS = 90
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
    """COM 시각(시간대 표시가 어떻든 PC 현지 시각 그대로)을 한국 시각으로."""
    return datetime(dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second, tzinfo=KST)


def _fmt(dt: datetime) -> str:
    return dt.strftime("%Y-%m-%d %H:%M")


def _count_and_newest(folder, prop: str) -> tuple[int, str]:
    items = folder.Items
    n = int(items.Count)
    if n == 0:
        return 0, "없음"
    items.Sort(f"[{prop}]", True)
    first = items.GetFirst()
    return n, _fmt(_local(getattr(first, prop)))


def check(ns) -> list[str]:
    """연결 점검 줄: 계정 수 · 받은편지함 · 보낸편지함 개수와 가장 최근 시각."""
    try:
        try:
            accounts = int(ns.Accounts.Count)
        except Exception:
            accounts = 0
        n_in, last_in = _count_and_newest(ns.GetDefaultFolder(INBOX), "ReceivedTime")
        n_out, last_out = _count_and_newest(ns.GetDefaultFolder(SENT), "SentOn")
    except Exception as e:
        raise OutlookError(f"{HELP} ({type(e).__name__})") from e
    return [f"Outlook 연결됨: 계정 {accounts}개",
            f"받은편지함 {n_in}통 · 가장 최근 {last_in}",
            f"보낸편지함 {n_out}통 · 가장 최근 {last_out}"]


def _sender_addr(item) -> str:
    """보낸 사람 주소. Exchange 주소(/O=…)는 SMTP 주소로 바꿔 본다."""
    addr = str(getattr(item, "SenderEmailAddress", "") or "")
    if str(getattr(item, "SenderEmailType", "") or "").upper() == "EX" or addr.startswith("/"):
        try:
            smtp = item.Sender.GetExchangeUser().PrimarySmtpAddress
            if smtp:
                return str(smtp)
        except Exception:
            pass
    return addr


def _split(text) -> list[str]:
    return [p.strip() for p in str(text or "").split(";") if p.strip()]


def _meta_of(item, when: datetime) -> dict:
    atts = []
    try:
        atts = [{"이름": str(a.FileName)} for a in item.Attachments]
    except Exception:
        pass
    return {"제목": str(getattr(item, "Subject", "") or ""), "보낸시각": when.isoformat(),
            "보낸사람": {"이름": str(getattr(item, "SenderName", "") or ""), "주소": _sender_addr(item)},
            "받는사람": _split(getattr(item, "To", "")), "첨부": atts}


def _restrict(folder, prop: str, c: Criteria, now: datetime):
    start = datetime.combine(c.since, datetime.min.time()) if c.since else \
        (now - timedelta(days=DEFAULT_DAYS)).replace(tzinfo=None)
    expr = f"[{prop}] >= '{start.strftime('%m/%d/%Y %I:%M %p')}'"
    if c.until:
        end = datetime.combine(c.until + timedelta(days=1), datetime.min.time())
        expr += f" AND [{prop}] < '{end.strftime('%m/%d/%Y %I:%M %p')}'"
    items = folder.Items.Restrict(expr)
    items.Sort(f"[{prop}]", True)
    return items


def _write_state(data: Path, newest: datetime | None) -> None:
    if newest is None:
        return
    path = mail_root(data) / OUTLOOK_STATE
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps({"마지막": newest.isoformat()}, ensure_ascii=False), encoding="utf-8")


def find_in_outlook(data: Path, ns, c: Criteria, now: datetime,
                    errors: list[str] | None = None) -> tuple[list[str], int]:
    """받은편지함 · 보낸편지함에서 조건에 맞는 최근 limit 통을 보관함에 넣는다.

    (메일ID 목록, 전체 맞은 수). 못 읽은 메일은 errors 에 이유를 적고 건너뛴다.
    """
    data = Path(data)
    settings = load_mail_settings(data)
    names = _customer_names(data) if c.company else {}
    hits, newest = [], None
    try:
        for folder_id, prop in ((INBOX, "ReceivedTime"), (SENT, "SentOn")):
            for item in _restrict(ns.GetDefaultFolder(folder_id), prop, c, now):
                when = _local(getattr(item, prop))
                newest = when if newest is None or when > newest else newest
                meta = _meta_of(item, when)
                if match(meta, lambda item=item: str(getattr(item, "Body", "") or ""),
                         c, settings, names):
                    hits.append((when, item))
    except OutlookError:
        raise
    except Exception as e:
        raise OutlookError(f"{HELP} ({type(e).__name__})") from e
    hits.sort(key=lambda h: h[0], reverse=True)
    ids: list[str] = []
    tmp_root = mail_root(data) / TEMP_DIR
    tmp_root.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.mkdtemp(dir=tmp_root))
    try:
        for n, (when, item) in enumerate(hits[:max(c.limit, 0)]):
            path = work / f"{n}.msg"
            try:
                item.SaveAs(str(path), MSG_FORMAT)
                mail_id, _new = store_mail(data, read_mail_file(path), now)
            except Exception as e:
                if type(e).__name__ == "StoreError":
                    raise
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
    return ids, len(hits)
