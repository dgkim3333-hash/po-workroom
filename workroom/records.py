"""처리기록.csv 와 대기목록.

같은 PDF(파일 내용 sha256 지문이 같음)는 이름이 달라도 한 번만 처리한다. 상태는 성공 · 확인필요 · 보류 · 취소.
확인필요는 다음 날, 또는 마크업표 · 작업실설정 · 그 고객의 고객메모가 바뀐 뒤 다시 시도한다.
"""
import csv
import hashlib
import io
import re
import shutil
from dataclasses import dataclass
from datetime import date
from pathlib import Path

from workroom.config import OLD_IN, PO_IN, SETTINGS_FILE
from workroom.markup import MARKUP_FILE

RECORD_FILE = "처리기록.csv"
RECORD_COLUMNS = ["처리일시", "원본파일", "원본지문", "상태", "PO번호", "고객명", "마크업지문", "설정지문", "고객메모지문", "사유"]
SUCCESS, CHECK, HOLD, CANCEL = "성공", "확인필요", "보류", "취소"
MEMO_FOLDER = "고객메모"
EXTRACT_FOLDER = "추출"
READ_FOLDER = "읽기용"     # 추출 폴더 안. Claude 가 읽을 PDF 사본을 잠깐 두는 곳
SHORT_PRINT = 16          # 파일 이름에 쓰는 지문 앞자리 수
_BAD = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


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


def append_record(data: Path, row: dict) -> None:
    """한 줄 덧붙인다. 처음이면 BOM 과 머리글을 쓴다. 줄 끝은 CRLF(메모장 · 엑셀 모두 읽음)."""
    path = Path(data) / RECORD_FILE
    buffer = io.StringIO()
    writer = csv.writer(buffer, lineterminator="\r\n")
    new = not path.exists() or path.stat().st_size == 0
    if new:
        writer.writerow(RECORD_COLUMNS)
    writer.writerow([str(row.get(col, "") or "").replace("\r", " ").replace("\n", " ") for col in RECORD_COLUMNS])
    text = buffer.getvalue()
    with open(path, "ab") as f:
        f.write((b"\xef\xbb\xbf" if new else b"") + text.encode("utf-8"))


def read_records(data: Path) -> list[dict]:
    path = Path(data) / RECORD_FILE
    if not path.exists():
        return []
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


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
        if status == SUCCESS:
            continue
        if status == CHECK and not _should_retry(data, row, today):
            continue
        found.append(Pending(path, print_, status))
    return found
