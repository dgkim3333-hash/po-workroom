"""PO 아래쪽에 금액만 적힌 운임(설계 24.2).

T&C 이력의 운임은 서비스 코드(예: ○○-TRN-FDS)를 붙인 품목 한 줄이다. PO 가 코드 없이 합계 근처에 금액만 적었으면
사람이 마크업표의 운송 코드 가운데 하나를 고르고(Claude 가 선택 창으로 묻는다), 그 코드로 품목 한 줄을 넣는다.
고른 코드는 고객메모에 「운임 코드: …」 한 줄로 남겨 다음부터 묻지 않는다.
"""
import io
import re
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import openpyxl

from workroom.extraction import FREIGHT_KEY  # noqa: F401  (추출 JSON 칸 이름)
from workroom.markup import CATEGORY_COLUMN, MARKUP_FILE, PART_COLUMN, MarkupError, load_markup, part_key
from workroom.records import memo_path

MEMO_LABEL = "운임 코드:"
TRANSPORT_MARK = "trn"           # 운송 코드는 코드 안에 TRN 이 든다(대소문자 무시)
_MEMO_LINE = re.compile(r"^\s*-?\s*운임 코드:\s*(\S+)")


class FreightError(Exception):
    """운임 코드를 기억할 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass
class TransportCode:
    code: str        # 마크업표에 적힌 글자 그대로
    rate: Decimal
    category: str    # FS Category(없으면 빈 글자)


def transport_codes(markup: Path) -> list[TransportCode]:
    """마크업표에서 코드에 TRN 이 든 줄(운송 코드)을 표에 적힌 순서대로. 같은 코드는 한 번만."""
    table = load_markup(markup)
    wb = openpyxl.load_workbook(io.BytesIO(Path(markup).read_bytes()), data_only=True, read_only=True)
    try:
        rows = list(wb.worksheets[0].iter_rows(values_only=True))
    finally:
        wb.close()
    header = [str(v).strip() if v is not None else "" for v in (rows[0] if rows else [])]
    part_at = header.index(PART_COLUMN)
    cat_at = header.index(CATEGORY_COLUMN) if CATEGORY_COLUMN in header else None
    found: list[TransportCode] = []
    seen: set[str] = set()
    for row in rows[1:]:
        raw = row[part_at] if part_at < len(row) else None
        key = part_key(raw)
        if not key or TRANSPORT_MARK not in key or key in seen or key not in table:
            continue
        seen.add(key)
        category = row[cat_at] if cat_at is not None and cat_at < len(row) else None
        found.append(TransportCode(str(raw).strip(), table[key], str(category).strip() if category else ""))
    return found


def remembered(data: Path, customer: str) -> str | None:
    """고객메모에 남긴 그 고객의 운임 코드(여러 번 남겼으면 마지막 것). 없으면 None."""
    path = memo_path(data, customer)
    if not path.is_file():
        return None
    code = None
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        hit = _MEMO_LINE.match(line)
        if hit:
            code = hit.group(1)
    return code


def remember(data: Path, customer: str, code: str, now: datetime) -> str:
    """그 고객의 운임 코드를 고객메모에 한 줄 덧붙이고, 마크업표에 적힌 글자 그대로의 코드를 돌려준다.

    마크업표에 없는 코드면 아무것도 쓰지 않고 FreightError.
    """
    data = Path(data)
    try:
        table = load_markup(data / MARKUP_FILE)
    except MarkupError as e:
        raise FreightError(str(e)) from None
    key = part_key(code)
    if key not in table:
        raise FreightError(f"'{code}' 가 {MARKUP_FILE} 에 없습니다. 마크업표에 있는 운송 코드를 고르세요")
    exact_code = next((t.code for t in transport_codes(data / MARKUP_FILE) if part_key(t.code) == key), code.strip())
    path = memo_path(data, customer)
    path.parent.mkdir(parents=True, exist_ok=True)
    old = path.read_text(encoding="utf-8-sig") if path.is_file() else f"# {customer}\n"
    if old and not old.endswith("\n"):
        old += "\n"
    line = f"- {MEMO_LABEL} {exact_code} ({now:%Y-%m-%d} 사용자가 고름. PO 아래쪽에 금액만 적힌 운임은 이 코드의 품목 한 줄로 넣는다)\n"
    path.write_text(old + line, encoding="utf-8")
    return exact_code
