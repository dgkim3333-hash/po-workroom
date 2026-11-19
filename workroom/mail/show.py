"""Claude 가 읽을 글: 첨부 글 바꾸기 · 빠진 첨부 후보 · 기다림 계산. 읽기만 하고 판단은 Claude 가 한다."""
from __future__ import annotations

import html
import re
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path

from workroom.mail.parse import read_mail_file, to_kst
from workroom.mail.settings import MailSettings

PDF_EXT = {".pdf"}
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".gif"}
_EXT = r"(?:pdf|xlsx?|docx?|csv|zip)"
_QUOTED = re.compile(r"[\"'“‘「『]([^\"'”’」』\n]{1,120}?\.%s)[\"'”’」』]" % _EXT, re.IGNORECASE)
_TOKEN = re.compile(r"(?<![\w\-.])[\w\-.()가-힣]+\.%s(?![\w])" % _EXT, re.IGNORECASE)


def _cell(v) -> str:
    return str(v).strip()


def _xlsx_text(path: Path, max_cells: int) -> tuple[str, str]:
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    lines, count, cut = [], 0, False
    try:
        for ws in wb.worksheets:
            lines.append(f"[시트 {ws.title}]")
            for row in ws.iter_rows(values_only=True):
                vals = []
                for v in row:
                    if v is None or _cell(v) == "":
                        continue
                    if count >= max_cells:
                        cut = True
                        break
                    count += 1
                    vals.append(_cell(v))
                if vals:
                    lines.append(" | ".join(vals))
                if cut:
                    break
            if cut:
                break
    finally:
        wb.close()
    return "\n".join(lines), "잘림" if cut else "읽음"


def _xls_text(path: Path, max_cells: int) -> tuple[str, str]:
    import xlrd

    wb = xlrd.open_workbook(str(path))
    lines, count, cut = [], 0, False
    for ws in wb.sheets():
        lines.append(f"[시트 {ws.name}]")
        for r in range(ws.nrows):
            vals = []
            for v in ws.row_values(r):
                if v == "" or v is None:
                    continue
                if count >= max_cells:
                    cut = True
                    break
                count += 1
                vals.append(_cell(v))
            if vals:
                lines.append(" | ".join(vals))
            if cut:
                break
        if cut:
            break
    return "\n".join(lines), "잘림" if cut else "읽음"


def _docx_text(path: Path) -> tuple[str, str]:
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8", errors="replace")
    lines = []
    for para in xml.split("</w:p>"):
        t = "".join(re.findall(r"<w:t(?:\s[^>]*)?>([^<]*)</w:t>", para))
        t = html.unescape(t).strip()
        if t:
            lines.append(t)
    return "\n".join(lines), "읽음"


def _mail_text(path: Path) -> tuple[str, str]:
    m = read_mail_file(path)
    head = (f"보낸 사람: {m.sender_name} <{m.sender_addr}>\n받는 사람: {', '.join(m.to)}\n"
            f"제목: {m.subject}\n날짜: {to_kst(m.sent):%Y-%m-%d %H:%M}\n")
    return head + "\n" + m.body, "읽음"


def attachment_text(path: Path, max_cells: int = 2000) -> tuple[str, str]:
    """(글, 상태). 상태: 읽음 · 잘림 · PDF · 그림 · 읽지 못함: 이유. PDF · 그림은 경로만(Claude 가 읽음)."""
    path = Path(path)
    ext = path.suffix.lower()
    try:
        if ext in PDF_EXT:
            return "", "PDF"
        if ext in IMAGE_EXT:
            return "", "그림"
        if ext == ".xlsx":
            return _xlsx_text(path, max_cells)
        if ext == ".xls":
            return _xls_text(path, max_cells)
        if ext == ".docx":
            return _docx_text(path)
        if ext in (".eml", ".msg"):
            return _mail_text(path)
        if ext in (".csv", ".txt"):
            raw = path.read_bytes()
            for cs in ("utf-8-sig", "cp949"):
                try:
                    return raw.decode(cs), "읽음"
                except UnicodeDecodeError:
                    continue
            return "", "읽지 못함: 글자 모양을 알 수 없음"
        if ext == ".zip":
            return "", "읽지 못함: 압축 파일은 풀어 읽지 않음"
        return "", f"읽지 못함: {ext or '확장자 없음'} 파일은 읽을 수 없음"
    except Exception as e:  # 암호 · 깨진 파일 · 없는 파일 모두 조용히 넘기지 않는다
        return "", f"읽지 못함: {type(e).__name__} {e}".strip()[:200]


def missing_attachments(metas: list[dict], bodies: dict[str, str]) -> list[dict]:
    """본문에 적힌 파일 이름 중 이 메일들의 첨부 어디에도 없는 것."""
    have = set()
    for m in metas:
        for a in m.get("첨부", []):
            have.add(str(a.get("이름", "")).lower())
            have.add(str(a.get("저장이름", "")).lower())
    out, seen = [], set()
    for m in metas:
        mid = m["메일ID"]
        body = bodies.get(mid, "") or ""
        names = [n.strip() for n in _QUOTED.findall(body)]
        names += _TOKEN.findall(_QUOTED.sub(" ", body))
        for name in names:
            key = (mid, name.lower())
            if key in seen or name.lower() in have:
                continue
            seen.add(key)
            out.append({"언급메일": mid, "파일": name})
    return out


def po_numbers_seen(texts: list[str], ledger_pos: list[str]) -> list[str]:
    """PO누적에 있는 번호 중 글에 보이는 것(대소문자 무시, PO누적 순서)."""
    blob = "\n".join(texts).lower()
    seen = []
    for po in ledger_pos:
        if po and po.lower() in blob and po not in seen:
            seen.append(po)
    return seen


def add_business_days(start: date, days: int) -> date:
    """토 · 일만 빼고 영업일을 더한다(공휴일은 반영하지 않음)."""
    d = start
    while days > 0:
        d += timedelta(days=1)
        if d.weekday() < 5:
            days -= 1
    return d


def _addr(meta: dict) -> str:
    return (meta.get("보낸사람", {}).get("주소") or "").strip().lower()


def _domain(addr: str) -> str:
    return addr.rpartition("@")[2]


def _is_factory(domain: str, settings: MailSettings) -> bool:
    for name, domains in settings.companies.items():
        if ("공장" in name or "factory" in name.lower()) and domain in {d.lower() for d in domains}:
            return True
    return False


def waiting(metas: list[dict], settings: MailSettings, today: date) -> dict:
    """누구 차례인지 · 기다린 날(달력 날) · 기본 follow-up 날짜."""
    mine = {a.lower() for a in settings.my_addresses}
    company = {d.lower() for d in settings.company_domains}

    def when(m):
        return to_kst(datetime.fromisoformat(m["보낸시각"]))

    ordered = sorted(metas, key=when)
    outside = [m for m in ordered if _addr(m) not in mine and _domain(_addr(m)) not in company]
    sent = [m for m in ordered if _addr(m) in mine]
    res = {"우리차례": False, "기다린날": None, "기본followup": None,
           "마지막바깥메일": None, "내주소설정": bool(mine)}
    if not outside:
        return res
    last = outside[-1]
    res["마지막바깥메일"] = last["메일ID"]
    res["기다린날"] = (today - when(last).date()).days
    days = settings.factory_days if _is_factory(_domain(_addr(last)), settings) else settings.customer_days
    res["기본followup"] = add_business_days(today, days).isoformat()
    if not mine:
        res["우리차례"] = "내 주소 설정 없음(메일설정.yaml 의 내 주소를 적어야 우리 차례를 셉니다)"
    elif not sent:
        res["우리차례"] = "회신 여부 모름(보낸 메일 없음)"
    else:
        res["우리차례"] = not any(when(m) > when(last) for m in sent)
    return res
