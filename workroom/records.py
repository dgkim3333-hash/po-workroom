"""처리기록.csv 와 대기목록.

같은 PDF(파일 내용 sha256 지문이 같음)는 이름이 달라도 한 번만 처리한다. 상태는 성공 · 확인필요 · 보류 · 취소 · 따로 둠.
확인필요는 다음 날, 또는 마크업표 · 작업실설정 · 그 고객의 고객메모가 바뀐 뒤 다시 시도한다.
따로 둠은 사용자가 「이 PO 는 다시 읽지 말라」고 한 것(po-hold)이라 되돌리기(po-hold --undo · 다시 처리) 전에는 다시 나오지 않는다.
"""
import csv
import hashlib
import io
import os
import re
import shutil
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

from workroom.config import OLD_IN, PO_IN, SETTINGS_FILE, ConfigError
from workroom.markup import MARKUP_FILE

RECORD_FILE = "처리기록.csv"
RECORD_COLUMNS = ["처리일시", "원본파일", "원본지문", "상태", "PO번호", "고객명", "마크업지문", "설정지문", "고객메모지문", "사유"]
SUCCESS, CHECK, HOLD, CANCEL = "성공", "확인필요", "보류", "취소"
SET_ASIDE = "따로 둠"      # 사용자가 따로 둔 PO(손으로 처리 · 수정본 기다림). 대기목록에 다시 나오지 않는다
MEMO_FOLDER = "고객메모"
EXTRACT_FOLDER = "추출"
READ_FOLDER = "읽기용"     # 추출 폴더 안. Claude 가 읽을 PDF 사본을 잠깐 두는 곳
SHORT_PRINT = 16          # 파일 이름에 쓰는 지문 앞자리 수
_BAD = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


# ---- 기록 csv(처리기록 · 출하기록 · TP기록 · 공장서류기록) 안전하게 읽고 쓰기(검증2 F5) ----
BOM = b"\xef\xbb\xbf"


class RecordFileError(ConfigError):
    """기록 csv 가 망가졌을 때(0바이트 · 머리글 없음 · 끝이 잘림). 빈 기록으로 보면 이미 만든 것을 또 만들 수 있어 멈춘다."""


def _broken(path: Path, why: str) -> RecordFileError:
    return RecordFileError(f"{Path(path).name} 파일이 망가졌습니다({why}). 빈 기록으로 보고 계속하면 이미 만든 서류를 또 만들 수 있어 "
                           f"멈췄습니다. 대표에게 알려 주세요(백업 폴더에 「{Path(path).stem}_날짜시각」 사본이 있으면 그것으로 되돌릴 수 있습니다)")


broken_record = _broken      # 다른 모듈이 칸 내용을 더 볼 때(출하기록 공장서류 칸 등) 같은 글로 멈추게


def _parse_record(path: Path, raw: bytes, required: list[str]) -> list[list[str]]:
    """기록 파일 바이트를 줄 목록으로. 0바이트 · 글자 깨짐 · 머리글에 꼭 있어야 할 칸이 없음 · 마지막 줄이 잘림이면 RecordFileError."""
    if not raw:
        raise _broken(path, "0바이트")
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        raise _broken(path, "글자가 깨졌습니다") from None
    try:
        rows = list(csv.reader(io.StringIO(text, newline="")))
    except csv.Error:
        raise _broken(path, "csv 모양이 아닙니다") from None
    header = [h.strip() for h in rows[0]] if rows else []
    if not rows or any(col not in header for col in required):
        raise _broken(path, "첫 줄 머리글이 없거나 달라졌습니다")
    if not text.endswith(("\n", "\r")):
        last = rows[-1]
        if len(rows) > 1 and len(last) != len(header):
            raise _broken(path, "마지막 줄이 중간에 잘렸습니다")
    return rows


def read_record_csv(path: Path, required: list[str]) -> list[dict]:
    """기록 csv 를 읽는다. 없는 파일은 빈 기록. 있는데 망가졌으면 RecordFileError(빈 기록으로 보지 않는다)."""
    path = Path(path)
    if not path.exists():
        return []
    rows = _parse_record(path, path.read_bytes(), required)
    header = [h.strip() for h in rows[0]]
    return [{h: (row[i] if i < len(row) else "") for i, h in enumerate(header)} for row in rows[1:] if row]


def rewrite_record_csv(path: Path, columns: list[str], rows: list[dict]) -> None:
    """기록 csv 를 통째로 다시 쓴다. 같은 폴더 임시 파일에 다 쓴 뒤 os.replace(쓰다 꺼져도 원래 파일은 그대로)."""
    path = Path(path)
    buffer = io.StringIO()
    writer = csv.writer(buffer, lineterminator="\r\n")
    writer.writerow(columns)
    for row in rows:
        writer.writerow([str(row.get(col, "") or "").replace("\r", " ").replace("\n", " ") for col in columns])
    temp = path.with_name(f"~{path.name}.tmp")
    with open(temp, "wb") as f:
        f.write(BOM + buffer.getvalue().encode("utf-8"))
        f.flush()
        os.fsync(f.fileno())
    os.replace(temp, path)


def append_record_csv(path: Path, columns: list[str], required: list[str], rows: list[dict]) -> None:
    """기록 csv 에 줄을 덧붙인다. 처음이면 BOM 과 머리글. 옛 머리글(칸이 모자람)이면 먼저 지금 칸으로 바꿔 다시 쓴다(임시 파일 + 교체).

    있는 파일이 망가졌으면(0바이트 · 머리글 없음 · 마지막 줄 잘림) 덧붙이지 않고 RecordFileError. 줄 끝은 CRLF(메모장 · 엑셀 모두 읽음).
    """
    path = Path(path)
    lead = b""
    if path.exists():
        raw = path.read_bytes()
        parsed = _parse_record(path, raw, required)
        header = [h.strip() for h in parsed[0]]
        if header != columns:
            if any(col not in columns for col in header):
                raise _broken(path, "모르는 칸이 있는 머리글입니다")
            rewrite_record_csv(path, columns, [dict(zip(header, row)) for row in parsed[1:] if row])
        elif not raw.endswith((b"\n", b"\r")):
            lead = b"\r\n"                             # 손으로 고쳐 마지막 줄 끝에 줄바꿈이 없는 파일
        new = False
    else:
        new = True
    buffer = io.StringIO()
    writer = csv.writer(buffer, lineterminator="\r\n")
    if new:
        writer.writerow(columns)
    for row in rows:
        writer.writerow([str(row.get(col, "") or "").replace("\r", " ").replace("\n", " ") for col in columns])
    with open(path, "ab") as f:
        f.write((BOM if new else lead) + buffer.getvalue().encode("utf-8"))


def fingerprint(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            digest.update(block)
    return digest.hexdigest()


def _file_print(path: Path) -> str:
    return fingerprint(path) if path.is_file() else ""


def safe_name(text: str) -> str:
    """파일 이름에 못 쓰는 글자를 _ 로 바꾸고 끝의 마침표 · 공백을 뗀다."""
    name = _BAD.sub("_", text).rstrip(" .")
    return name or "_"


def memo_path(data: Path, customer: str) -> Path:
    return Path(data) / MEMO_FOLDER / f"{safe_name(customer)}.md"


def context_prints(data: Path, customer: str) -> dict:
    """확인필요를 다시 시도할지 가르는 지문들."""
    data = Path(data)
    return {
        "마크업지문": _file_print(data / MARKUP_FILE),
        "설정지문": _file_print(data / SETTINGS_FILE),
        "고객메모지문": _file_print(memo_path(data, customer)) if customer else "",
    }


RECORD_REQUIRED = ["처리일시", "원본파일", "원본지문", "상태"]   # 옛 처리기록에도 있던 칸. 없으면 망가진 파일


def append_record(data: Path, row: dict) -> None:
    """한 줄 덧붙인다. 처음이면 BOM 과 머리글을 쓴다. 있는 파일이 망가졌으면 RecordFileError."""
    append_record_csv(Path(data) / RECORD_FILE, RECORD_COLUMNS, RECORD_REQUIRED, [row])


def read_records(data: Path) -> list[dict]:
    """처리기록의 줄들. 파일이 없으면 빈 목록, 망가졌으면 RecordFileError."""
    return read_record_csv(Path(data) / RECORD_FILE, RECORD_REQUIRED)


def latest_by_fingerprint(data: Path) -> dict[str, dict]:
    latest = {}
    for row in read_records(data):
        latest[row.get("원본지문", "")] = row
    return latest


def success_by_po(data: Path, po_no: str) -> list[dict]:
    """지금 성공 상태인 기록 중 그 PO번호의 것."""
    return [row for row in latest_by_fingerprint(data).values()
            if row.get("상태") == SUCCESS and row.get("PO번호") == po_no]


def po_key(po_no: str) -> str:
    """같은 PO 인지 볼 때 쓰는 열쇠: 대소문자 · 공백 · - # _ / 를 무시한다(PO-1001 = po 1001)."""
    return re.sub(r"[\s\-#_/]", "", po_no).casefold()


def similar_po_hint(data: Path, po_no: str) -> str:
    """그 PO번호로는 없지만 표기만 다른(- / _ 공백 대소문자) 처리된 PO 가 있으면 알려 줄 글. 없으면 빈 글자. 대신 고르지는 않는다."""
    near = list(dict.fromkeys(row.get("PO번호", "") for row in success_like_po(data, po_no) if row.get("PO번호", "") != po_no))
    if not near:
        return ""
    return f"비슷한 PO번호: {', '.join(near)}. 그 번호가 맞으면 그 번호 그대로 다시 말씀해 주세요"


def success_like_po(data: Path, po_no: str) -> list[dict]:
    """지금 성공 상태인 기록 중 PO번호 열쇠가 같은 것(표기가 조금 달라도)."""
    key = po_key(po_no)
    return [row for row in latest_by_fingerprint(data).values()
            if row.get("상태") == SUCCESS and po_key(row.get("PO번호", "")) == key]


def work_names(data: Path, print_: str) -> tuple[Path, Path]:
    """그 PDF 의 읽기용 사본 자리와 추출 JSON 자리. 고객이 붙인 이름 대신 지문으로 짓는다(영문 · 숫자뿐이라 어디서나 열린다)."""
    short = print_[:SHORT_PRINT]
    folder = Path(data) / EXTRACT_FOLDER
    return folder / READ_FOLDER / f"{short}.pdf", folder / f"{short}.json"


def prepare_reading(data: Path, source: Path, print_: str) -> tuple[Path, Path]:
    """읽기용 사본을 만들고(이미 있으면 그대로) 사본 자리와 추출 JSON 자리를 돌려준다. 원본은 건드리지 않는다."""
    copy, target = work_names(data, print_)
    copy.parent.mkdir(parents=True, exist_ok=True)
    if not copy.exists() or copy.stat().st_size != Path(source).stat().st_size:
        shutil.copyfile(source, copy)
    return copy, target


def drop_reading(data: Path, print_: str) -> None:
    """다 쓴 읽기용 사본을 지운다."""
    if print_:
        work_names(data, print_)[0].unlink(missing_ok=True)


@dataclass
class Pending:
    path: Path
    fingerprint: str
    previous: str


def _record_day(row: dict) -> date | None:
    try:
        return date.fromisoformat(row.get("처리일시", "")[:10])
    except ValueError:
        return None


def _should_retry(data: Path, row: dict, today: date) -> bool:
    day = _record_day(row)
    if day is None or day < today:
        return True
    now = context_prints(data, row.get("고객명", ""))
    return any(row.get(key, "") != value for key, value in now.items())


def old_inbox_pdfs(data: Path) -> list[Path]:
    """옛 입력 폴더 바로 아래의 PDF(폴더가 없으면 빈 목록). 새 PO입력 으로 옮기라고 알리는 데만 쓴다."""
    old = Path(data) / OLD_IN
    if not old.is_dir():
        return []
    return sorted(p for p in old.iterdir() if p.is_file() and p.suffix.lower() == ".pdf")


def pending(data: Path, today: date) -> list[Pending]:
    """PO입력 폴더(하위 폴더 제외)의 PDF 중 처리할 것. 같은 지문은 하나만."""
    inbox = Path(data) / PO_IN
    latest = latest_by_fingerprint(data)
    found, seen = [], set()
    if not inbox.is_dir():
        return found
    for path in sorted(p for p in inbox.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"):
        print_ = fingerprint(path)
        if print_ in seen:
            continue
        seen.add(print_)
        row = latest.get(print_)
        status = row.get("상태", "") if row else ""
        if status in (SUCCESS, SET_ASIDE):
            continue
        if status == CHECK and not _should_retry(data, row, today):
            continue
        found.append(Pending(path, print_, status))
    return found


# ---- 정리한 PO 의 읽기용 사본 다시 만들기 · 확인필요 PO 따로 두기(검증2 P3 · P5 · P6) ----
class RecordError(Exception):
    """po-copy · po-hold 를 할 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


def _stamp(now: datetime) -> str:
    return now.strftime("%Y-%m-%d %H:%M:%S")


def _inbox_file(data: Path, name: str, print_: str) -> Path | None:
    """PO입력 폴더(하위 폴더 제외)에서 지문이 같은 PDF. 지문을 모를 때만 이름(NFC)으로 찾는다(같은 이름의 다른 파일을 집지 않게)."""
    inbox = Path(data) / PO_IN
    if not inbox.is_dir():
        return None
    files = [p for p in inbox.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"]
    if print_:
        named = [p for p in files if unicodedata.normalize("NFC", p.name) == unicodedata.normalize("NFC", name or "")]
        for path in named + [p for p in files if p not in named]:     # 이름이 같은 것부터 지문을 본다(빠르게)
            if fingerprint(path) == print_:
                return path
        return None
    want = unicodedata.normalize("NFC", name or "")
    for path in files:
        if want and unicodedata.normalize("NFC", path.name) == want:
            return path
    return None


def read_copy(data: Path, po_no: str) -> tuple[Path, Path, dict]:
    """정리한(또는 기록이 있는) PO 의 읽기용 사본을 원본에서 복사해 만든다. (사본, 추출 JSON 자리, 기록 줄).

    원본은 열거나 옮기지 않고 복사만 한다. 다음 대기목록(pending) 때 성공한 PO 의 사본은 지운다(clean_reading).
    """
    data = Path(data)
    key = po_key(po_no)
    rows = [row for row in latest_by_fingerprint(data).values() if key and po_key(row.get("PO번호", "")) == key]
    if not rows:
        raise RecordError(f"PO번호 {po_no} 로 정리한 기록이 없습니다({RECORD_FILE})")
    done = [row for row in rows if row.get("상태") == SUCCESS]
    row = (done or rows)[-1]
    source = _inbox_file(data, row.get("원본파일", ""), row.get("원본지문", ""))
    if source is None:
        raise RecordError(f"{PO_IN} 폴더에 PO {row.get('PO번호')} 의 원본 '{row.get('원본파일')}' 가 없습니다(옮겼거나 지웠으면 "
                          "그 PDF 를 대화창에 끌어다 붙여 주세요)")
    copy, target = prepare_reading(data, source, row.get("원본지문", ""))
    return copy, target, row


def clean_reading(data: Path) -> int:
    """읽기용 폴더에서 이미 정리됐거나(성공) 따로 둔 PDF 의 사본을 지운다. 지운 개수."""
    folder = Path(data) / EXTRACT_FOLDER / READ_FOLDER
    if not folder.is_dir():
        return 0
    done = {fp[:SHORT_PRINT] for fp, row in latest_by_fingerprint(data).items() if fp and row.get("상태") in (SUCCESS, SET_ASIDE)}
    count = 0
    for path in folder.glob("*.pdf"):
        if path.stem in done:
            try:
                path.unlink()
                count += 1
            except OSError:
                pass                                   # 열려 있으면 다음에
    return count


def _find_for_hold(data: Path, key: str) -> tuple[str, str, dict | None]:
    """원본파일 이름 · 지문(앞 16자 이상) · PO번호로 (원본파일, 지문, 마지막 기록 줄)을 찾는다."""
    data = Path(data)
    latest = latest_by_fingerprint(data)
    text = key.strip()
    if len(text) >= SHORT_PRINT and all(c in "0123456789abcdef" for c in text.lower()):
        hits = [fp for fp in latest if fp.startswith(text.lower())]
        if len(hits) == 1:
            return latest[hits[0]].get("원본파일", ""), hits[0], latest[hits[0]]
        inbox = Path(data) / PO_IN
        files = [p for p in inbox.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"] if inbox.is_dir() else []
        found = [(p, fingerprint(p)) for p in files]
        found = [(p, fp) for p, fp in found if fp.startswith(text.lower())]
        if len(found) == 1:
            return found[0][0].name, found[0][1], latest.get(found[0][1])
    path = _inbox_file(data, text, "")
    if path is not None:
        fp = fingerprint(path)
        return path.name, fp, latest.get(fp)
    pk = po_key(text)
    rows = [row for row in latest.values() if pk and po_key(row.get("PO번호", "")) == pk and row.get("상태") != SUCCESS]
    if not rows:     # 그 PO번호가 이미 정리됐으면 「이미 정리된 PO」로 알린다(set_aside)
        rows = [row for row in latest.values() if pk and po_key(row.get("PO번호", "")) == pk][-1:]
    if len(rows) > 1:
        raise RecordError(f"PO번호 {text} 의 기록이 둘 이상입니다({', '.join(r.get('원본파일', '') for r in rows)}). 원본파일 이름으로 정해 주세요")
    if rows:
        return rows[0].get("원본파일", ""), rows[0].get("원본지문", ""), rows[0]
    raise RecordError(f"'{text}' 에 맞는 PO PDF 를 찾지 못했습니다. 대기목록(pending)의 원본파일 이름이나 지문, 또는 PO번호를 적어 주세요")


def set_aside(data: Path, key: str, note: str, now: datetime, undo: bool = False) -> str:
    """확인필요 등으로 매번 다시 나오는 PO 를 따로 둔다(다시 읽지 않음). undo 면 대기목록에 되돌린다. 사용자에게 보일 한 줄."""
    data = Path(data)
    note = " ".join(str(note or "").split())
    name, print_, row = _find_for_hold(data, key)
    status = (row or {}).get("상태", "")
    po_no = (row or {}).get("PO번호", "")
    shown = f"{name}" + (f" (PO번호 {po_no})" if po_no else "")
    if undo:
        if status != SET_ASIDE:
            raise RecordError(f"{shown} 는 따로 둔 PO 가 아닙니다")
        new = {"처리일시": _stamp(now), "원본파일": name, "원본지문": print_, "상태": CANCEL, "PO번호": po_no,
               "고객명": (row or {}).get("고객명", ""), "사유": "따로 둔 것을 되돌림"}
        new.update(context_prints(data, new["고객명"]))
        append_record(data, new)
        return f"되돌림: {shown} — 다음 「PO 정리해 줘」 때 다시 읽습니다"
    if status == SUCCESS:
        raise RecordError(f"{shown} 는 이미 정리된 PO 입니다. 따로 둘 필요가 없습니다(다시 만들려면 「PO번호 {po_no} 다시 처리해 줘」)")
    if status == SET_ASIDE:
        return f"따로 둠: {shown} — 이미 따로 둔 PO 입니다({(row or {}).get('사유', '')})"
    if not note:
        raise RecordError("따로 두는 이유를 --note 로 적어 주세요(예: 고객에게 수정본 요청 · 손으로 처리함)")
    new = {"처리일시": _stamp(now), "원본파일": name, "원본지문": print_, "상태": SET_ASIDE, "PO번호": po_no,
           "고객명": (row or {}).get("고객명", ""), "사유": note}
    new.update(context_prints(data, new["고객명"]))
    append_record(data, new)
    memo = data / "확인필요" / f"{safe_name(name or 'unknown')}.txt"     # 확인필요 메모에도 따로 뒀다고 남긴다
    if memo.exists():
        try:
            with open(memo, "ab") as f:
                f.write(f"따로 둠({_stamp(now)}): {note}\r\n".encode("utf-8"))
        except OSError:
            pass
    return (f"따로 둠: {shown} — 다음 「PO 정리해 줘」부터 대기목록에 나오지 않습니다(원본은 {PO_IN} 에 그대로). "
            f"되돌리려면 po-hold \"{name}\" --undo. 고객이 보낸 수정본은 새 파일이라 그대로 대기목록에 나옵니다")


def release_set_aside(data: Path, po_no: str, now: datetime) -> list[str]:
    """다시 처리(reprocess) 때: 그 PO번호로 따로 둔 PDF 를 대기목록에 되돌린다. 되돌린 원본파일 이름들."""
    key = po_key(po_no)
    back = []
    for fp, row in latest_by_fingerprint(data).items():
        if row.get("상태") == SET_ASIDE and key and po_key(row.get("PO번호", "")) == key:
            new = {"처리일시": _stamp(now), "원본파일": row.get("원본파일", ""), "원본지문": fp, "상태": CANCEL,
                   "PO번호": row.get("PO번호", ""), "고객명": row.get("고객명", ""), "사유": "다시 처리 요청(따로 둔 것을 되돌림)"}
            new.update(context_prints(data, new["고객명"]))
            append_record(data, new)
            back.append(row.get("원본파일", ""))
    return back
