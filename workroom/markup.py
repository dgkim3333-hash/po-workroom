"""마크업표.xlsx: 파트넘버 → 마크업%.

차감 값 = 값 × (100 − 마크업%) ÷ 100 (3% 는 × 0.97, ÷ 1.03 이 아니다). 둥글리지 않는다.
읽기 규칙은 옛 프로그램(office-automation-kr app/markup.py)과 같다:
첫 시트 1행 머리글에 '파트넘버' · '마크업%', 율은 0~10, 3 · '3%' · 퍼센트 서식 0.03 은 모두 3%,
서식 없는 0<x<1 은 받지 않음(0.5% 처럼 적기), 같은 파트 두 줄은 오류, 대소문자 · 앞뒤 공백은 같은 파트.
"""
import io
import math
import os
import re
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

import openpyxl
from openpyxl.styles import Font

from workroom.backup import backup_copy
from workroom.numbers import EXCEL_DIGITS, exact

MARKUP_FILE = "마크업표.xlsx"
PART_COLUMN = "파트넘버"
RATE_COLUMN = "마크업%"
CATEGORY_COLUMN = "FS Category"  # 있으면 T&C 묶음의 분류 칸에 쓴다(없어도 됨)
NOTE_COLUMN = "확인"             # 프로그램이 넣은 줄에 남기는 표시(사람이 보고 지운다)
MAX_RATE = Decimal(10)

# 가짜 예시(ACME 시험용 파트). 실제로 쓸 때는 친구가 자기 파트로 바꾼다. [파트넘버, 마크업%]
EXAMPLE_ROWS = [
    ["VTS-CDU-300", 3],
    ["VTS-RDHX-42U", 3],
    ["VTS-MFD-12", 2],
    ["VTS-QD-DN25", 3],
    ["VTS-SENS-LEAK", 0],
    ["VTS-CHL-500RT", 2],
    ["VTS-PMP-CDU-K", 3],
    ["VTS-FLT-50", 2],
]


class MarkupError(Exception):
    """마크업표를 쓸 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


def part_key(value) -> str:
    """파트넘버 비교 열쇠: 앞뒤 공백을 빼고 대소문자를 무시한다. 엑셀 숫자 칸 12345.0 은 12345."""
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip().casefold()


_JOINED = re.compile(r"^([0-9a-z]+)-+([0-9a-z]+)$")
CODE_LENGTH = 8   # 품목코드 길이(예: 01234567 · 0123A45B)


def item_code(value) -> str:
    """같은 품목끼리 묶는 열쇠. 띄어쓰기 없이 두 덩어리를 '-'(하나 또는 여럿)로 이었고 한쪽이 8자면 그쪽이 품목코드
    ('모델-코드' · '코드--설명'. 양쪽 다 8자면 뒤쪽). 그 밖에는 part_key 그대로.
    숫자가 하나도 없는 8글자 낱말(SERVICES 등)은 품목코드로 보지 않는다(11-25 대표 결정: 다른 품목의 마크업이 쓰이지 않게)."""
    key = part_key(value)
    joined = _JOINED.match(key)
    if joined:
        left, right = joined.groups()
        if _looks_like_code(right):
            return right
        if _looks_like_code(left):
            return left
    return key


def item_prefix(value) -> str:
    """품목 글이 「품목-품목코드」(예 ACMEITEM0X-0120A001)일 때 앞의 품목(Item)을 적힌 글자 그대로. 그 모양이 아니면 빈 글자.

    「품목코드--설명」처럼 앞쪽이 품목코드인 글 · 품목코드만 적힌 글에는 품목이 없다."""
    text = str(value).strip() if value is not None and not isinstance(value, bool) else ""
    joined = _JOINED.match(text.casefold())
    if joined and _looks_like_code(joined.group(2)) and _looks_like_item(joined.group(1)):
        return text[:len(joined.group(1))]
    return ""


ITEM_MIN = 6      # 품목(Item)은 이보다 짧지 않다(실제 예: 10~12글자). 짧은 앞머리(M8 · REV2 · 2026 · PCT)를 품목으로 적지 않는다


def _looks_like_item(text: str) -> bool:
    """품목(Item)으로 볼 수 있는 글: 6글자 이상 · 글자와 숫자가 함께 · 품목코드 모양(8글자)은 아님(검토 2026-12-02).

    이 모양이 아니면 Item 칸을 비워 둔다 — 빈 칸은 해가 없고, 엉뚱한 글이 적히는 것보다 낫다."""
    return (len(text) >= ITEM_MIN and any(ch.isdigit() for ch in text) and any(ch.isalpha() for ch in text)
            and not _looks_like_code(text))


def item_from(part, desc) -> str:
    """그 줄의 품목(Item): 품목코드 칸에 「품목-품목코드」로 붙어 왔으면 그 앞부분, 아니면 품명 칸의 첫 낱말에서 찾는다.

    고객 PO 가 품명 칸을 「품목-품목코드 설명」으로 적고 규격 칸에 품목코드만 적는 경우가 있다(2026-12-02 대표 PC 의 실제 PO).
    품명 칸의 첫 낱말이 「품목-품목코드」 모양이고 그 품목코드가 이 줄의 품목코드와 같을 때만 본다(다르면 다른 물건의 이름일 수 있다).
    없으면 빈 글자."""
    found = item_prefix(part)
    if found:
        return found
    words = str(desc).split() if desc is not None and not isinstance(desc, bool) else []
    if words and item_prefix(words[0]) and item_code(words[0]) == item_code(part):
        return item_prefix(words[0])
    return ""


def _looks_like_code(text: str) -> bool:
    return len(text) == CODE_LENGTH and any(ch.isdigit() for ch in text)


def same_item_keys(table, part) -> list[str]:
    """마크업표(열쇠 → 값)에서 part 와 같은 품목으로 보는 줄의 열쇠들. 글자가 똑같은 줄이 맨 앞."""
    exact_key, code = part_key(part), item_code(part)
    return sorted((k for k in table if item_code(k) == code), key=lambda k: (k != exact_key, k))


def _label(value) -> str:
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def _empty(value) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def _cell_decimal(value) -> Decimal | None:
    """엑셀 숫자 칸을 Decimal 로. 실수는 엑셀처럼 유효 15자리로 본다(=3*0.1 → 0.3)."""
    if isinstance(value, Decimal):
        return value
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float) and math.isfinite(value):
        return Decimal(format(value, f".{EXCEL_DIGITS}g"))
    return None


def _plain(number: Decimal) -> Decimal:
    """뒤의 0 을 뺀다(3.00 → 3). 글자로 다루므로 어떤 자리도 둥글리지 않는다."""
    text = format(number, "f")
    return Decimal(text.rstrip("0").rstrip(".") if "." in text else text)


def _show(number: Decimal) -> str:
    return format(number, "f")


show_rate = _show   # 율을 사람에게 보일 글자로(반올림 없음)


_LITERAL = re.compile(r'"[^"]*"|\\.')


def _is_percent_format(number_format) -> bool:
    r"""칸 서식이 백분율인가. '0.00"%"' · '0\%' 처럼 글자로 찍는 % 는 아니다."""
    return "%" in _LITERAL.sub("", str(number_format or ""))


def _rate(cell) -> Decimal:
    value = cell.value if cell is not None else None
    if _empty(value):
        raise ValueError(f"{RATE_COLUMN} 가 비어 있습니다(0% 면 0 을 적으세요)")
    if isinstance(value, bool):
        raise ValueError(f"{RATE_COLUMN} '{value}' 가 숫자가 아닙니다")
    if isinstance(value, (int, float, Decimal)):
        number = _cell_decimal(value)
        explicit = _is_percent_format(cell.number_format)
        if number is not None and explicit:
            number = number * 100  # 백분율 서식 칸: 엑셀은 3% 를 0.03 으로 보관한다
    else:
        text = str(value).strip()
        explicit = text.endswith("%")
        text = text[:-1].strip() if explicit else text
        if "," in text:                   # 율은 0~10 이라 천 단위 콤마일 수 없다. 유럽식 소수(0,5)를 짐작하지 않는다(검증6)
            raise ValueError(f"{RATE_COLUMN} '{value}' 에 콤마(,)가 있습니다. 소수점은 점(.)으로 적으세요(예: 0.5%)")
        try:
            number = Decimal(text)
        except InvalidOperation:
            number = None
    if number is None or not number.is_finite():
        raise ValueError(f"{RATE_COLUMN} '{value}' 가 숫자가 아닙니다")
    number = _plain(number)
    if not (0 <= number <= MAX_RATE):
        raise ValueError(f"{RATE_COLUMN} {_show(number)} 는 0 이상 {MAX_RATE} 이하여야 합니다")
    if 0 < number < 1 and not explicit:
        raise ValueError(f"{_show(number)} 은 {_show(number)}% 로 읽힙니다. 3% 면 3 을, "
                         "1% 미만이면 0.5% 처럼 % 를 붙여 적으세요")
    return number


def load_markup(path: Path) -> dict[str, Decimal]:
    """마크업표를 읽는다. 열쇠는 part_key(파트넘버), 값은 율(3 = 3%). 잘못된 줄이 하나라도 있으면 MarkupError."""
    path = Path(path)
    try:
        data = path.read_bytes()
    except FileNotFoundError:
        raise MarkupError(f"{MARKUP_FILE} 가 없습니다: {path}") from None
    except OSError as e:
        raise MarkupError(f"{MARKUP_FILE} 를 읽지 못했습니다(엑셀에 열려 있으면 닫으세요): {e}") from None
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    except Exception as e:
        raise MarkupError(f"{MARKUP_FILE} 를 열지 못했습니다(엑셀 통합 문서 .xlsx 인지 확인): {e}") from None
    try:
        rows = list(wb.worksheets[0].iter_rows())
    finally:
        wb.close()
    header = [str(c.value).strip() if c.value is not None else "" for c in (rows[0] if rows else [])]
    if PART_COLUMN not in header or RATE_COLUMN not in header:
        raise MarkupError(f"{MARKUP_FILE} 첫 줄(머리글)에 '{PART_COLUMN}' 와 '{RATE_COLUMN}' 열이 있어야 합니다.")
    part_at, rate_at = header.index(PART_COLUMN), header.index(RATE_COLUMN)

    table: dict[str, Decimal] = {}
    first: dict[str, tuple[int, str]] = {}
    errors: list[str] = []
    for cells in rows[1:]:
        line = cells[0].row if cells else 0
        part = cells[part_at] if part_at < len(cells) else None
        rate = cells[rate_at] if rate_at < len(cells) else None
        if all(_empty(c.value) for c in (part, rate) if c is not None):
            continue
        where = f"{MARKUP_FILE} {line}번째 줄"
        key = part_key(part.value if part is not None else None)
        if not key:
            errors.append(f"{where}: 파트넘버가 비어 있습니다")
            continue
        label = _label(part.value)
        try:
            value = _rate(rate)
        except ValueError as e:
            errors.append(f"{where} ({label}): {e}")
            continue
        if key in table:
            errors.append(f"{where}: 파트넘버 '{label}' 가 {first[key][0]}번째 줄('{first[key][1]}')에도 "
                          "있습니다(대소문자 · 앞뒤 공백은 같은 파트로 봄. 한 파트는 한 줄만)")
            continue
        table[key] = value
        first[key] = (line, label)
    if errors:
        shown = "; ".join(errors[:5]) + (f" 외 {len(errors) - 5}건" if len(errors) > 5 else "")
        raise MarkupError(f"{MARKUP_FILE} 를 고쳐야 합니다: {shown}")
    return table


def load_categories(path: Path) -> dict[str, str]:
    """마크업표에 'FS Category' 열이 있으면 파트넘버 → 분류. 열이 없거나 파일을 못 읽으면 빈 표(분류는 선택 사항)."""
    try:
        wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), data_only=True)
    except Exception:
        return {}
    try:
        rows = list(wb.worksheets[0].iter_rows(values_only=True))
    finally:
        wb.close()
    header = [str(v).strip() if v is not None else "" for v in (rows[0] if rows else [])]
    if PART_COLUMN not in header or CATEGORY_COLUMN not in header:
        return {}
    part_at, cat_at = header.index(PART_COLUMN), header.index(CATEGORY_COLUMN)
    table = {}
    for row in rows[1:]:
        key = part_key(row[part_at] if part_at < len(row) else None)
        cat = row[cat_at] if cat_at < len(row) else None
        if key and cat is not None and str(cat).strip():
            table.setdefault(key, str(cat).strip())
    return table


def _rate_text(text: str) -> Decimal:
    """글자로 받은 율(3 · 3% · 0.5%)을 숫자로. 규칙은 마크업표의 율 칸과 같다."""
    text = text.strip()
    explicit = text.endswith("%")
    body = text[:-1].strip() if explicit else text
    if "," in body:
        raise MarkupError(f"마크업 '{text}' 에 콤마(,)가 있습니다. 소수점은 점(.)으로 적으세요(예: 0.5%)")
    try:
        number = Decimal(body)
    except InvalidOperation:
        number = None
    if number is None or not number.is_finite():
        raise MarkupError(f"마크업 '{text}' 가 숫자가 아닙니다(3% 면 3)")
    number = _plain(number)
    if not (0 <= number <= MAX_RATE):
        raise MarkupError(f"마크업 {_show(number)} 는 0 이상 {MAX_RATE} 이하여야 합니다")
    if 0 < number < 1 and not explicit:
        raise MarkupError(f"마크업 {_show(number)} 은 1% 미만으로 읽힙니다. 맞으면 {_show(number)}% 처럼 % 를 붙여 적으세요")
    return number


def parse_entry(text: str) -> tuple[str, Decimal, str | None]:
    """「코드=율」 또는 「코드=율:분류」를 (파트넘버, 율, 분류)로. 예: 01234567=3, 01234567=3:LARGE UPS."""
    code, sep, rest = text.partition("=")
    code = code.strip()
    if not sep or not code or not rest.strip():
        raise MarkupError(f"'{text}' 는 코드=율 모양이 아닙니다(예: 01234567=3)")
    rate_text, _, category = rest.partition(":")
    return code, _rate_text(rate_text), (category.strip() or None)


@dataclass
class AddReport:
    added: list[str] = field(default_factory=list)       # 새로 넣은 파트넘버
    same: list[str] = field(default_factory=list)        # 같은 값으로 이미 있던 것
    different: list[str] = field(default_factory=list)   # 이미 있는데 값이 다른 것(바꾸지 않음). 사람에게 보일 글
    backup: Path | None = None
    no_category: list[str] = field(default_factory=list)    # 새로 넣었는데 분류가 없는 품목
    new_category: list[str] = field(default_factory=list)   # 새로 넣은 분류가 넣기 전 표에 없던 것. 「품목 (분류)」
    filled: list[str] = field(default_factory=list)         # 이미 있던 줄의 빈 칸만 채운 것(공장코드표의 빈 사양 코드)


def _locked(path: Path) -> bool:
    from workroom.excel_out import is_locked
    return is_locked(path)


def add_parts(path: Path, entries: list[tuple[str, Decimal, str | None]], note: str, now: datetime,
              backup_dir: Path) -> AddReport:
    """마크업표에 없는 품목만 새 줄로 넣는다. 이미 있는 품목의 값은 바꾸지 않는다. 넣기 전에 표를 백업한다.

    표가 엑셀에 열려 있거나 고쳐야 할 곳이 있으면 아무것도 쓰지 않고 MarkupError.
    """
    path = Path(path)
    seen: dict[str, str] = {}
    for part, _, _ in entries:
        key = item_code(part)                 # 「모델-코드」와 코드만 쓴 것은 같은 품목
        if key in seen:
            raise MarkupError(f"품목 '{part}' 가 두 번 적혀 있습니다('{seen[key]}'). 한 번만 적으세요")
        seen[key] = part
    table = load_markup(path)                 # 고쳐야 할 표에는 넣지 않는다
    report = AddReport()
    fresh = []
    for part, rate, category in entries:
        keys = same_item_keys(table, part)
        if not keys:
            fresh.append((part, rate, category))
        elif all(table[k] == rate for k in keys):
            report.same.append(part)
        elif keys == [part_key(part)]:
            report.different.append(f"{part} (표 {_show(table[keys[0]])}%, 입력 {_show(rate)}%)")
        else:
            rows = ", ".join(f"{k} {_show(table[k])}%" for k in keys)
            report.different.append(f"{part} (표 {rows}, 입력 {_show(rate)}%)")
    if not fresh:
        return report
    known = {c.casefold() for c in load_categories(path).values()}     # 넣기 전 표의 분류들(대소문자 무시)
    if _locked(path):
        raise MarkupError(f"{MARKUP_FILE} 가 엑셀에 열려 있습니다. 닫고 다시 하세요")
    try:
        wb = openpyxl.load_workbook(path)
    except Exception as e:
        raise MarkupError(f"{MARKUP_FILE} 를 열지 못했습니다(엑셀 통합 문서 .xlsx 인지 확인): {e}") from None
    ws = wb.worksheets[0]
    header = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
    wanted = [NOTE_COLUMN] if not any(c for _, _, c in fresh) else [CATEGORY_COLUMN, NOTE_COLUMN]
    for column in wanted:
        if column not in header:
            header.append(column)
            ws.cell(1, len(header), column).font = Font(bold=True)
    at = {column: header.index(column) + 1 for column in header if column}
    last = max((r for r in range(1, ws.max_row + 1)
                if any(ws.cell(r, c).value not in (None, "") for c in (at[PART_COLUMN], at[RATE_COLUMN]))), default=1)
    for offset, (part, rate, category) in enumerate(fresh, start=1):
        row_no = last + offset
        cell = ws.cell(row_no, at[PART_COLUMN], str(part).strip())
        cell.number_format = "@"              # 글자 칸: 앞자리 0 이 지켜진다
        if 0 < rate < 1:
            ws.cell(row_no, at[RATE_COLUMN], f"{_show(rate)}%")     # 표의 규칙: 1% 미만은 % 를 붙여 적는다
        else:
            ws.cell(row_no, at[RATE_COLUMN], int(rate) if rate == rate.to_integral_value() else float(rate))
        category = str(category).strip() if category else ""
        if category:
            ws.cell(row_no, at[CATEGORY_COLUMN], category)
        ws.cell(row_no, at[NOTE_COLUMN], note)
        report.added.append(str(part).strip())
        if not category:
            report.no_category.append(str(part).strip())
        elif known and category.casefold() not in known:     # 표에 분류가 하나도 없으면 비교할 것이 없어 알리지 않는다
            report.new_category.append(f"{str(part).strip()} ({category})")
    report.backup = backup_copy(path, backup_dir, now)
    temp = path.with_name(path.name + ".tmp")
    try:
        wb.save(temp)
        os.replace(temp, path)
    except OSError as e:
        temp.unlink(missing_ok=True)
        raise MarkupError(f"{MARKUP_FILE} 에 쓰지 못했습니다: {e}") from None
    finally:
        wb.close()
    return report


def deduct(value: Decimal, rate: Decimal) -> Decimal:
    """차감 값 = value × (100 − rate) ÷ 100. 정확한 값 그대로(둥글리지 않음)."""
    return exact(lambda: value * (100 - rate) / 100)


def write_example_markup(path: Path) -> None:
    """가짜 예시 마크업표. 친구가 자기 파트로 덮어쓴다."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "마크업표"
    ws.append([PART_COLUMN, RATE_COLUMN])
    for row in EXAMPLE_ROWS:
        ws.append(row)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for letter, width in zip("AB", (22, 12)):
        ws.column_dimensions[letter].width = width
    ws.freeze_panes = "A2"
    wb.save(path)
