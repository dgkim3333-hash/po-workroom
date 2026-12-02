"""Claude 가 읽을 글: 첨부 글 바꾸기 · 빠진 첨부 후보 · 기다림 계산. 읽기만 하고 판단은 Claude 가 한다."""
from __future__ import annotations

import html
import re
import zipfile
from datetime import date, datetime, timedelta
from email.utils import getaddresses
from pathlib import Path

from workroom.mail.parse import KST, read_mail_file, to_kst
from workroom.mail.settings import MailSettings

PDF_EXT = {".pdf"}
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".gif"}
_EXT = (r"(?:pdf|xls[xm]?|csv|docx?|pptx?|zip|7z|rar|dwg|dxf|step|stp|igs|jpe?g|png|tiff?|txt|msg|eml)")
_QUOTED = re.compile(r"[\"'“‘「『]([^\"'”’」』\n]{1,120}?\.%s)[\"'”’」』]" % _EXT, re.IGNORECASE)
_TOKEN = re.compile(r"(?<![\w\-.])[\w\-.()가-힣]+\.%s(?![\w\-@]|\.\w)" % _EXT, re.IGNORECASE)


def _cell(v) -> str:
    return str(v).strip()


MAX_ROWS = 5000  # 시트 하나에서 이만큼 행을 보면 멈춘다(빈 칸만 이어지는 시트 대비)
MAX_TEXT = 20000  # csv · txt · 메일 속 메일 본문의 글자 상한


def _cap(text: str) -> tuple[str, str]:
    if len(text) > MAX_TEXT:
        return text[:MAX_TEXT], "잘림"
    return text, "읽음"


def _xlsx_text(path: Path, max_cells: int) -> tuple[str, str]:
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    wf = openpyxl.load_workbook(path, read_only=True, data_only=False)
    lines, count, cut, no_value = [], 0, False, 0
    try:
        for ws, wsf in zip(wb.worksheets, wf.worksheets):
            lines.append(f"[시트 {ws.title}]")
            rows_f = wsf.iter_rows(values_only=True)
            for n, row in enumerate(ws.iter_rows(values_only=True), start=1):
                frow = next(rows_f, ())
                if n > MAX_ROWS:
                    cut = True
                    break
                vals = []
                for i, v in enumerate(row):
                    if v is None or _cell(v) == "":
                        f = frow[i] if i < len(frow) else None
                        if isinstance(f, str) and f.startswith("="):
                            no_value += 1  # 엑셀이 계산해 저장한 값이 없는 수식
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
        wf.close()
    status = "잘림" if cut else "읽음"
    if no_value:
        status += f" · 수식 {no_value}개는 계산된 값 없음"
    return "\n".join(lines), status


def _xls_cell(wb, cell) -> str:
    import xlrd

    if cell.ctype == xlrd.XL_CELL_DATE:
        try:
            return xlrd.xldate.xldate_as_datetime(cell.value, wb.datemode).strftime("%Y-%m-%d")
        except Exception:
            return _cell(cell.value)
    v = cell.value
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return _cell(v)


def _xls_text(path: Path, max_cells: int) -> tuple[str, str]:
    import xlrd

    wb = xlrd.open_workbook(str(path))
    lines, count, cut = [], 0, False
    for ws in wb.sheets():
        lines.append(f"[시트 {ws.name}]")
        for r in range(min(ws.nrows, MAX_ROWS + 1)):
            if r >= MAX_ROWS:
                cut = True
                break
            vals = []
            for c in ws.row(r):
                if c.value == "" or c.value is None:
                    continue
                if count >= max_cells:
                    cut = True
                    break
                count += 1
                vals.append(_xls_cell(wb, c))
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
    return _cap(head + "\n" + m.body)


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
                    return _cap(raw.decode(cs))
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


def ledger_po_numbers(data: Path) -> tuple[list[str], str]:
    """PO누적의 PO번호(순서대로)와 읽기 실패 이유(성공이면 빈 글자). 실패해도 멈추지 않는다."""
    from workroom.po_ledger import LedgerError, read_ledger
    try:
        rows = read_ledger(data)
    except (LedgerError, OSError, ValueError, KeyError) as e:
        return [], f"읽지 못함: {e}"
    out: list[str] = []
    for r in rows:
        if r.po_no and r.po_no not in out:
            out.append(r.po_no)
    return out, ""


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


def is_factory_company(name: str, settings: MailSettings) -> bool:
    """메일설정의 공장 목록에 있거나 이름에 「공장」 · factory 가 있는 회사."""
    return name in settings.factories or "공장" in name or "factory" in name.lower()


def _is_factory(domain: str, settings: MailSettings) -> bool:
    for name, domains in settings.companies.items():
        if is_factory_company(name, settings) and domain in {d.lower() for d in domains}:
            return True
    return False


QUOTE_KEEP = 20   # 「>」 로 시작하는 인용 줄은 이만큼만 보여 준다
_ORIGINAL = re.compile(r"^\s*-{2,}\s*(Original Message|원본 메시지|Forwarded message|전달된 메시지)\s*-{2,}\s*$", re.I)
_FROM = re.compile(r"^\s*\*?(From|보낸 사람)\s*:\*?\s", re.I)
_SENT = re.compile(r"^\s*\*?(Sent|Date|보낸 날짜|받는 사람)\s*:\*?\s", re.I)
_WROTE = re.compile(r"^\s*(\d{4}년 .*님이 작성:?|On .+ wrote:)\s*$")
_HEADER = re.compile(r"^\s*\*?(From|Sent|Date|To|Cc|Subject|보낸 사람|보낸 날짜|받는 사람|참조|제목)\s*:", re.I)
OWN_SHORT = 3      # 인용 앞 자기 글이 이만큼 이하면 첫 인용은 접지 않는다(「아래 답 참고」 · 짧은 전달)
_POINTS_BELOW = ("below", "inline", "아래", "참고", "fyi", "see", "attached", "fw", "forward")


def _starts_quote(lines: list[str], i: int) -> bool:
    line = lines[i]
    if _ORIGINAL.match(line) or _WROTE.match(line):
        return True
    if _FROM.match(line):   # From: · 보낸 사람: 다음 몇 줄 안에 Sent: · 보낸 날짜: · 받는 사람: 이 있어야 머리글
        return any(_SENT.match(n) for n in lines[i + 1:i + 5])
    return False


def _header_end(lines: list[str], i: int) -> int:
    """인용 머리글 묶음(구분 줄 · From · Sent · To · Subject …) 바로 다음 줄 번호. 머리글은 늘 보여 준다."""
    if _WROTE.match(lines[i]):
        return i + 1
    j = i + 1
    while j < len(lines) and j - i < 10 and _HEADER.match(lines[j]):
        j += 1
    return j


def fold_quoted(body: str, mail_id: str) -> tuple[str, int]:
    """이전 메일 인용을 한 줄 표시로 접는다. (글, 접은 줄 수).

    인용 시작: 원본 메시지 · 전달 구분 줄, From/보낸 사람 + Sent/보낸 날짜/받는 사람 머리글, 「… 님이 작성:」 · 「On … wrote:」.
    인용 앞 자기 글이 3줄 이하이거나 아래 · 참고 · see · FYI · fw 같은 말이 있으면 첫 인용은 접지 않고 그다음 인용부터 접는다.
    접는 인용의 머리글 줄은 남긴다. 「>」 줄은 20줄까지만 보이고 나머지를 접는다.
    """
    lines = body.splitlines()
    marks = [i for i in range(len(lines)) if _starts_quote(lines, i)]
    cut = None
    if marks:
        own = [l for l in lines[:marks[0]] if l.strip()]
        points = any(w in " ".join(own).lower() for w in _POINTS_BELOW)
        if len(own) > OWN_SHORT and not points:
            cut = marks[0]
        else:       # 첫 인용은 본문 일부로 보고, 그 머리글 묶음 뒤에 오는 다음 인용부터 접는다
            end = _header_end(lines, marks[0])
            cut = next((i for i in marks if i >= end and any(l.strip() for l in lines[end:i])), None)
    head = lines if cut is None else lines[:_header_end(lines, cut)]
    kept, quoted, folded = [], 0, 0
    for line in head:
        if line.lstrip().startswith(">"):
            quoted += 1
            if quoted > QUOTE_KEEP:
                folded += 1
                continue
        kept.append(line)
    if cut is not None:
        folded += len(lines) - _header_end(lines, cut)
    if not folded:
        return body, 0
    kept.append(f"(이전 인용 {folded}줄 접음 — 전체는 메일함\\{mail_id}\\body.txt)")
    return "\n".join(kept), folded


_LAST = datetime(9999, 12, 31, tzinfo=KST)


def _recipient_addrs(meta: dict) -> set[str]:
    """내 메일의 받는 사람 · 참조 주소(소문자). 주소를 모르면 빈 집합."""
    values = [str(v) for v in list(meta.get("받는사람", []) or []) + list(meta.get("참조", []) or [])]
    values += [str(d.get("주소", "")) for d in meta.get("받는사람상세", []) or [] if isinstance(d, dict)]
    return {a.strip().lower() for _, a in getaddresses(values) if "@" in a}


def _answers(mine_meta: dict, other: str) -> bool:
    """내 메일이 그 상대(주소 other)에게 간 것인가. 받는 사람을 모르면 답으로 본다(예전과 같음)."""
    addrs = _recipient_addrs(mine_meta)
    if not addrs:
        return True
    return other in addrs or _domain(other) in {_domain(a) for a in addrs}


def waiting(metas: list[dict], settings: MailSettings, today: date) -> dict:
    """누구 차례인지 · 기다린 날(달력 날) · 기본 follow-up 날짜.

    우리차례: True / False / 문자열(판단 불가 이유: 내 주소 설정 없음 · 보낸 메일 없음 · 바깥 메일 없음).
    보낸시각이 없거나 깨진 메일은 추정으로 보고 맨 뒤로 보낸다(기다린날은 None, 기다린날추정 True).
    """
    mine = {a.lower() for a in settings.my_addresses}
    company = {d.lower() for d in settings.company_domains}

    def when(m):
        try:
            return to_kst(datetime.fromisoformat(m["보낸시각"]))
        except (KeyError, TypeError, ValueError):
            return _LAST

    ordered = sorted(metas, key=when)
    outside = [m for m in ordered if _addr(m) not in mine and _domain(_addr(m)) not in company]
    sent = [m for m in ordered if _addr(m) in mine]
    res = {"우리차례": "바깥 메일 없음", "기다린날": None, "기다린날추정": False,
           "기본followup": None, "마지막바깥메일": None, "내주소설정": bool(mine)}
    if not outside:
        return res
    last = outside[-1]
    res["마지막바깥메일"] = last["메일ID"]
    broken = when(last) == _LAST
    res["기다린날추정"] = bool(last.get("보낸시각추정")) or broken
    res["기다린날"] = None if broken else (today - when(last).date()).days
    days = settings.factory_days if _is_factory(_domain(_addr(last)), settings) else settings.customer_days
    res["기본followup"] = add_business_days(today, days).isoformat()
    if not mine:
        res["우리차례"] = "내 주소 설정 없음(「내 메일 주소는 ○○ 야」라고 알려 주세요)"
    elif not sent:
        res["우리차례"] = "회신 여부 모름(보낸 메일 없음)"
    else:
        sent = [m for m in sent if _answers(m, _addr(last))]   # 다른 상대(예: 공장)에게 보낸 메일은 이 상대에 대한 답이 아니다
        if broken:
            res["우리차례"] = "판단 불가: 보낸 시각 모름"  # 마지막 바깥 메일의 시각을 모른다
            res["기다린날추정"] = True
        elif any(when(m) != _LAST and when(m) > when(last) for m in sent):
            res["우리차례"] = False
        elif any(when(m) == _LAST for m in sent):
            res["우리차례"] = "판단 불가: 보낸 시각 모름"  # 시각 모르는 내 메일이 답일 수 있다
            res["기다린날추정"] = True
        else:
            res["우리차례"] = True
    return res


def print_mails(store_data: Path, data: Path, ids: list[str], today: date, full: bool, sources: "dict[str, str] | None" = None) -> int:
    """메일들을 Claude 가 읽을 글로 찍는다(mail-show · mail-read 가 함께 쓴다). 끝난 값(0 · 없는 메일ID 면 1).

    store_data: 메일이 풀려 있는 곳(보관함이 있는 자료 폴더, 또는 mail-read 의 임시 폴더). data: 설정 · PO누적을 읽을 자료 폴더.
    sources: 메일ID → 원래 파일 이름(있으면 「파일:」 줄을 찍는다).
    """
    import json

    from workroom.mail import MAIL_DIR, STORE
    from workroom.mail.settings import load_mail_settings
    from workroom.mail.store import ATTACH, BODY, load_meta
    metas, bodies = [], {}
    for mid in ids:
        try:
            metas.append(load_meta(store_data, mid))
        except (OSError, ValueError):
            print(f"없는 메일ID: {mid}")
            return 1
    for m in metas:
        body_file = store_data / MAIL_DIR / STORE / m["메일ID"] / BODY
        bodies[m["메일ID"]] = body_file.read_text(encoding="utf-8") if body_file.is_file() else ""
    ledger_pos, ledger_problem = ledger_po_numbers(data)
    texts = list(bodies.values()) + [m.get("제목", "") for m in metas] + [
        a.get("이름", "") for m in metas for a in m.get("첨부", [])]
    settings = load_mail_settings(data)
    w = waiting(metas, settings, today)
    counted = {"오늘": today.isoformat(),
               **{k: w[k] for k in ("우리차례", "기다린날", "기다린날추정", "기본followup", "마지막바깥메일", "내주소설정")},
               "PO누적번호": po_numbers_seen(texts, ledger_pos),
               "빠진첨부후보": missing_attachments(metas, bodies)}
    if ledger_problem:
        counted["PO누적읽기"] = f"{ledger_problem} — PO누적번호는 비워 둠"
    if settings.warnings:
        counted["설정경고"] = settings.warnings
    block = json.dumps(counted, ensure_ascii=False)
    print("## 프로그램이 센 것")      # 먼저 한 번(긴 본문에 묻히지 않게), 맨 끝에 한 번 더
    print(block)
    print()
    for m in metas:
        folder = store_data / MAIL_DIR / STORE / m["메일ID"]
        sender = m.get("보낸사람", {})
        guess = " (추정)" if m.get("보낸시각추정") else ""
        if not m.get("보낸시각"):
            guess = " (시각 알 수 없음 · 추정)"
        print(f"### {m['메일ID']}")
        if sources and sources.get(m["메일ID"]):
            print(f"파일: {sources[m['메일ID']]}")
        print(f"날짜: {m.get('보낸시각', '')}{guess}")
        print(f"보낸 사람: {sender.get('이름', '')} <{sender.get('주소', '')}>")
        print(f"받는 사람: {', '.join(m.get('받는사람', []))}")
        print(f"참조: {', '.join(m.get('참조', []))}")
        print(f"제목: {m.get('제목', '')}")
        problems = m.get("머리글문제")
        if problems:   # 해석하지 못해 날 글자로 읽은 머리글: 보낸 사람 · 받는 사람 · 참조가 빠졌거나 틀릴 수 있다
            print("머리글 문제: " + " · ".join(str(p) for p in problems)
                  + " — 보낸 사람 · 받는 사람 · 참조가 빠졌거나 틀릴 수 있어 이 메일로 우리 차례를 단정하지 마세요")
        body = bodies[m["메일ID"]]
        if not full:
            body, _ = fold_quoted(body, m["메일ID"])
            if sources is not None:     # mail-read: 보관함이 없다. 접힌 인용은 --full 로 다시 읽는다
                body = body.replace(f"전체는 메일함\\{m['메일ID']}\\body.txt", "전체는 --full 을 붙여 다시 읽기")
        print("----- 본문 시작 -----")     # 메일 글은 자료: 이 두 줄 사이만 본문
        print(body)
        print("----- 본문 끝 -----")
        real = [a for a in m.get("첨부", []) if not a.get("inline")]
        skipped = len(m.get("첨부", [])) - len(real)
        print(f"첨부 {len(real)}개" + (f" (본문 그림 {skipped}개 건너뜀)" if skipped else ""))
        for a in real:
            if a.get("저장못함") or not a.get("저장이름"):     # 보관할 때 꺼내지 못한 첨부: 없는 파일을 읽지 않는다
                print(f"- {a.get('이름', '')} · 읽지 못함: {a.get('저장못함') or '파일이 저장되지 않음'}")
                continue
            path = folder / ATTACH / a["저장이름"]
            text, status = attachment_text(path)
            print(f"- {a.get('이름', '')} · {status} · {path}")
            if text:
                print(text)
        print()
    print("## 프로그램이 센 것")
    print(block)
    return 0
