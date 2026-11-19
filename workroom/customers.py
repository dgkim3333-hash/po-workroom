"""고객표.xlsx: PO 에 적힌 고객 이름 → T&C 에 적는 짧은 이름(약칭), 그리고 CI · DN 에 넣는 영문 상호 · 주소.

첫 시트 1행 머리글에 '약칭' 과 '고객명에 들어가는 글자'. PO 고객명 안에 그 글자가 들어 있으면 그 약칭을 쓴다
(대소문자 무시, 여러 줄이 맞으면 글자가 긴 쪽). 영문 글자는 낱말 단위로만 맞춘다(TASK 안의 SK, PACMEX 안의 ACME 는 아님). 표가 없거나 맞는 줄이 없으면 PO 의 고객명을 그대로 쓰고 알린다.
'영문 상호' · '주소 1' · '주소 2' · '확인' 열은 없어도 된다(옛 고객표). 프로그램이 새 고객의 주소를 넣을 때 열을 더한다.
"""
import io
import os
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Font

from workroom.backup import backup_copy
from workroom.juso import has_hangul

CUSTOMER_FILE = "고객표.xlsx"
SHORT_COLUMN = "약칭"
KEYWORD_COLUMN = "고객명에 들어가는 글자"
NAME_COLUMN, LINE1_COLUMN, LINE2_COLUMN, NOTE_COLUMN = "영문 상호", "주소 1", "주소 2", "확인"
ALL_COLUMNS = [SHORT_COLUMN, KEYWORD_COLUMN, NAME_COLUMN, LINE1_COLUMN, LINE2_COLUMN, NOTE_COLUMN]
# 가짜 예시. 친구가 자기 고객으로 바꾼다
EXAMPLE_ROWS = [["ACME", "ACME", "ACME COOLING CO., LTD", "1, Sample-ro, Sample-gu,", "Seoul", None],
                ["ACME", "에이씨엠이", None, None, None, None]]
_COMPANY_MARKS = re.compile(r"\(주\)|㈜|주식회사|\(유\)|유한회사")
_COMPANY_TAIL = re.compile(r"[\s,]*\b(co\.?,?\s*ltd\.?|corporation|corp\.?|inc\.?|limited|ltd\.?|co\.?)\s*$", re.I)


class CustomerError(Exception):
    """고객표를 쓸 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


def link_hint(short: str, customer: str, other: str = "", stopped: bool = False) -> str:
    """다른 회사일 수 있다는 알림 끝에 붙이는 길 안내(검증2 E4). customer-link 의 인자는 <약칭> <고객명>(둘 다 따옴표로 감쌈).

    stopped: PO 정리를 멈춘 경우(결과를 만들지 않음) — 「새 고객으로 둡니다」 대신 영어 약칭을 정해 다시 정리하라고 한다.
    """
    who = customer or "<고객명>"
    other_way = ("아니면 이 회사의 영어 약칭을 새로 정해(추출 JSON 의 고객영문약칭) 다시 정리합니다" if stopped
                 else "아니면 새 고객으로 둡니다")
    return f"같은 회사면 「{who} 는 {other or short} 와 같은 회사야」(customer-link \"{short}\" \"{who}\"), {other_way}"


class ShortTaken(CustomerError):
    """새 줄에 쓰려던 약칭이 고객표에 이미 다른 회사(영문 상호 · 고객명)의 약칭으로 있을 때. 고객표는 그대로다.

    그 약칭으로 줄을 쓰면 다음부터 find_address 가 그 약칭의 다른 회사 주소를 돌려준다. 부르는 쪽은 확인필요로 알린다.
    """

    def __init__(self, short: str, owner: str, customer: str = ""):
        self.short, self.owner, self.customer = short, owner, customer
        super().__init__(f"약칭 {short} 이 다른 회사에 이미 있습니다(고객표의 '{owner}'). 같은 약칭이면 서류에 다른 회사의 "
                         f"상호 · 주소가 들어갈 수 있어 고객표에 저장하지 않았습니다(새 고객이면 다른 약칭을 정해 주세요). "
                         + link_hint(short, customer, owner))


class NoEnglishShort(CustomerError):
    """새 줄의 약칭이 한글뿐일 때(영문 상호 · 영어 약칭이 없음). 공장 · 회사 시스템은 영어만 쓰므로 만들지 않는다(설계 24.14)."""

    def __init__(self, customer: str):
        self.customer = customer
        super().__init__(f"'{customer}' 의 영어 이름(영문 상호)이 없어 고객표에 새 줄을 만들지 않았습니다. 공장 · 회사 시스템은 영어만 "
                         "쓰므로 한글 이름을 약칭으로 쓰지 않습니다. 고객표에 이 고객의 영어 약칭 · 영문 상호 · 주소를 직접 넣어 주세요")


class SimilarName(CustomerError):
    """고객 이름이 고객표의 짧은 글자에만 맞고 그 줄은 다른 회사(영문 상호가 다름)로 보일 때. 고객표는 그대로다(검증2 P10 · E2)."""


def _same_company(a: str, b: str) -> bool:
    """영문 상호 둘이 같은 회사인가(대소문자 · Co., Ltd 꼬리 차이는 무시)."""
    return bool(a and b) and (_norm(a) == _norm(b) or _norm(short_from_english(a)) == _norm(short_from_english(b)))


@dataclass
class Address:
    short: str   # 약칭
    name: str    # 영문 상호
    line1: str
    line2: str
    note: str    # 확인 칸(프로그램이 넣은 주소라 사람이 한 번 봐야 할 때 글자가 있다)
    similar: bool = False   # 고객 이름이 고객표 글자(keyword)에 일부만 맞고 영문 상호가 다른 회사로 보임 — 쓰기 전에 확인
    keyword: str = ""       # 맞은 「고객명에 들어가는 글자」


def _norm(text) -> str:
    return unicodedata.normalize("NFC", str(text)).strip().casefold()


def _read(path: Path) -> tuple[list[str], list[tuple]]:
    """머리글과 그 아래 줄들."""
    try:
        wb = openpyxl.load_workbook(io.BytesIO(Path(path).read_bytes()), data_only=True)
    except Exception as e:
        raise CustomerError(f"{CUSTOMER_FILE} 를 열지 못했습니다(엑셀 통합 문서 .xlsx 인지 확인): {e}") from None
    try:
        rows = list(wb.worksheets[0].iter_rows(values_only=True))
    finally:
        wb.close()
    header = [str(v).strip() if v is not None else "" for v in (rows[0] if rows else [])]
    if SHORT_COLUMN not in header or KEYWORD_COLUMN not in header:
        raise CustomerError(f"{CUSTOMER_FILE} 첫 줄(머리글)에 '{SHORT_COLUMN}' 와 '{KEYWORD_COLUMN}' 열이 있어야 합니다.")
    return header, rows[1:]


def _cell(row, at: int | None) -> str:
    if at is None or at >= len(row) or row[at] is None:
        return ""
    return str(row[at]).strip()


def _table(header: list[str], rows: list[tuple]) -> list[tuple[str, str]]:
    short_at, key_at = header.index(SHORT_COLUMN), header.index(KEYWORD_COLUMN)
    return [(_norm(_cell(row, key_at)), _cell(row, short_at)) for row in rows
            if _cell(row, short_at) and _norm(_cell(row, key_at))]


def load_customers(path: Path) -> list[tuple[str, str]]:
    """[(글자(비교용), 약칭)]. 파일이 없으면 빈 목록."""
    path = Path(path)
    if not path.exists():
        return []
    return _table(*_read(path))


def _contains(name: str, key: str) -> bool:
    """고객명(name)에 글자(key)가 들어 있나. 둘 다 _norm 한 글자.

    영문(ASCII) 글자는 낱말로만 맞춘다: 글자 첫 글자가 영문자 · 숫자면 그 앞에 영문자 · 숫자가 붙으면 안 되고,
    끝 글자가 영문자 · 숫자면 그 뒤에 영문자가 붙으면 안 된다(뒤의 숫자 · 한글은 경계: ACME2공장 · ACME1 은 ACME).
    글자 끝이 「.」 같은 부호면 그쪽은 경계를 보지 않는다(「acme co., ltd.」 는 「ACME Co., Ltd.Korea」 에 맞음).
    2~3자 글자도 같은 규칙이라 영문자 사이에 낀 것은 맞지 않는다(TASK 안의 SK).
    한글이 섞인 글자는 들어 있기만 하면 맞는다(여러 줄이 맞으면 short_name 이 긴 쪽을 고른다).
    """
    if not key.isascii():
        return key in name
    before = r"(?<![a-z0-9])" if key[:1].isalnum() else ""
    after = r"(?![a-z])" if key[-1:].isalnum() else ""
    return re.search(before + re.escape(key) + after, name) is not None


def _best(table: list[tuple[str, str]], customer: str) -> tuple[str, str] | None:
    """고객명에 맞는 (글자, 약칭). 여러 줄이 맞으면 글자가 긴 쪽."""
    name = _norm(customer)
    hits = [(len(key), short, key) for key, short in table if _contains(name, key)]
    if not hits:
        return None
    _, short, key = max(hits)
    return key, short


def short_name(table: list[tuple[str, str]], customer: str) -> str | None:
    """고객명에 맞는 약칭. 없으면 None. 여러 줄이 맞으면 글자가 긴 쪽."""
    best = _best(table, customer)
    return best[1] if best else None


def _core(text: str) -> str:
    """견주기용 회사 이름: (주) · Co., Ltd 꼬리를 떼고, 영문자 · 숫자 · 한글만 남겨 낱말 사이를 빈칸 하나로."""
    return " ".join(re.sub(r"[^0-9a-z가-힣]+", " ", _norm(short_from_english(plain_name(text)))).split())


def _word_in(part: str, whole: str) -> bool:
    return bool(part) and re.search(r"(?<![0-9a-z])" + re.escape(part) + r"(?![0-9a-z])", whole) is not None


def is_similar(customer: str, keyword: str, names: list[str], english: str = "") -> bool:
    """고객 이름이 고객표의 짧은 영문 글자에만 맞고, 그 약칭의 영문 상호와는 다른 회사로 보이나(검증2 P10).

    예: 글자 ACME · 영문 상호 ACME COOLING CO., LTD 인데 PO 고객이 ACME Labs Inc. 이면 참. 고객 이름이 글자 그대로이거나
    (ACME), 영문 상호와 같거나 서로 낱말째 들어 있으면(ACME Cooling Co., Ltd. Korea) 거짓. 한글 고객 이름 · 한글 글자 ·
    영문 상호가 없는 줄은 견줄 수 없어 거짓(사람이 이은 줄로 본다). PO 의 영문 상호(english)가 그 약칭의 영문 상호와 같은
    회사여도 거짓.
    """
    if has_hangul(customer) or not keyword.isascii():
        return False
    if english and any(_same_company(english, n) for n in names):
        return False
    cores = [_core(n) for n in names if n and not has_hangul(n)]
    cores = [c for c in cores if c]
    if not cores:
        return False
    mine = _core(customer)
    if mine == _core(keyword):
        return False
    return not any(mine == c or _word_in(c, mine) or _word_in(mine, c) for c in cores)


def _nameless_other(customer: str, keyword: str, short: str, names: list[str], english: str) -> bool:
    """그 약칭 줄들에 영문 상호가 하나도 없을 때: PO 의 영문 상호(english)가 약칭과 같은 회사로 보이지 않고, 고객 이름이 맞은 글자
    그대로도 아니면 참(검증2 E3 — 영문 상호가 빈 줄을 다른 회사가 빌려 쓰지 않게). english 가 없으면 견줄 수 없어 거짓."""
    if names or not english or has_hangul(english) or has_hangul(customer) or not keyword.isascii():
        return False
    if _core(customer) == _core(keyword):
        return False                                # 고객 이름 그대로 이은 줄(customer-link)
    return not _same_company(short, english)


def similar_name(path: Path, customer: str, english: str = "") -> Address | None:
    """고객표에서 이 고객에 맞은 줄이 「비슷한 이름」(is_similar)이면 그 약칭의 영문 상호 · 주소(주소가 없으면 빈 칸), 아니면 None."""
    path = Path(path)
    if not path.exists():
        return None
    header, rows = _read(path)
    best = _best(_table(header, rows), customer)
    if best is None:
        return None
    keyword, short = best
    at = {column: header.index(column) if column in header else None for column in ALL_COLUMNS}
    mine = [row for row in rows if _cell(row, at[SHORT_COLUMN]) == short]
    names = [_cell(row, at[NAME_COLUMN]) for row in mine if _cell(row, at[NAME_COLUMN])]
    if not is_similar(customer, keyword, names, english) and not _nameless_other(customer, keyword, short, names, english):
        return None
    if not names:
        return Address(short, "", "", "", "", True, keyword)
    with_line = next((row for row in mine if _cell(row, at[NAME_COLUMN]) and _cell(row, at[LINE1_COLUMN])), None)
    if with_line is None:
        return Address(short, names[0], "", "", "", True, keyword)
    return Address(short, _cell(with_line, at[NAME_COLUMN]), _cell(with_line, at[LINE1_COLUMN]), _cell(with_line, at[LINE2_COLUMN]),
                   _cell(with_line, at[NOTE_COLUMN]), True, keyword)


def similar_note(customer: str, found: Address, stopped: bool = False) -> str:
    """「비슷한 이름」 알림. 같은 회사면 잇고, 다른 회사면 영어 약칭을 정하게 한다."""
    return (f"고객 이름 '{customer}' 이 고객표의 글자 '{found.keyword}'(약칭 {found.short} · 영문 상호 {found.name or '없음'})에 일부만 맞습니다. "
            f"다른 회사일 수 있어 그 약칭 · 주소를 쓰지 않았습니다(새 고객이면 추출 JSON 의 고객영문약칭 칸에 이 회사의 영어 이름을 "
            f"적어 다시 실행). " + link_hint(found.short, customer, found.name, stopped))


def short_owner(path: Path, short: str, name: str) -> str | None:
    """새 줄에 약칭 short 를 쓰면 다른 회사와 겹치나. 겹치면 그 회사(영문 상호, 없으면 고객명 글자), 아니면 None.

    고객표에 그 약칭 줄이 있고, 그 줄들의 영문 상호 가운데 name 과 같은 회사가 없으면 겹친다(name 이 비어 같은 회사인지
    알 수 없을 때도). save_address 의 ShortTaken 과 같은 검사로, PO 정리가 결과를 만들기 전에 부른다.
    """
    path = Path(path)
    if not short or not path.exists():
        return None
    header, rows = _read(path)
    at = {column: header.index(column) if column in header else None for column in ALL_COLUMNS}
    return _owner([(_cell(row, at[SHORT_COLUMN]), _cell(row, at[KEYWORD_COLUMN]), _cell(row, at[NAME_COLUMN])) for row in rows],
                  short, name)


def _owner(rows: list[tuple[str, str, str]], short: str, name: str) -> str | None:
    """rows: (약칭, 고객명 글자, 영문 상호). short_owner 의 판단."""
    mine = [r for r in rows if r[0] and _norm(r[0]) == _norm(short)]
    names = [r[2] for r in mine if r[2]]
    if mine and not any(_same_company(have, name) for have in names):   # customers-import 의 owner 검사와 같은 뜻
        return names[0] if names else mine[0][1]
    return None


def find_address(path: Path, customer: str, english: str = "") -> Address | None:
    """그 고객의 영문 상호 · 주소. 같은 약칭의 줄 가운데 주소가 적힌 줄을 쓴다. 없으면 None.

    고객 이름이 짧은 글자에만 맞고 영문 상호가 다른 회사로 보이면 similar 가 참이다(부르는 쪽이 그대로 쓰지 않는다).
    """
    path = Path(path)
    if not path.exists():
        return None
    header, rows = _read(path)
    best = _best(_table(header, rows), customer)
    if best is None:
        return None
    keyword, short = best
    at = {column: header.index(column) if column in header else None for column in ALL_COLUMNS}
    names = [_cell(row, at[NAME_COLUMN]) for row in rows if _cell(row, at[SHORT_COLUMN]) == short and _cell(row, at[NAME_COLUMN])]
    similar = is_similar(customer, keyword, names, english)
    for row in rows:
        if _cell(row, at[SHORT_COLUMN]) == short and _cell(row, at[NAME_COLUMN]) and _cell(row, at[LINE1_COLUMN]):
            return Address(short, _cell(row, at[NAME_COLUMN]), _cell(row, at[LINE1_COLUMN]), _cell(row, at[LINE2_COLUMN]),
                           _cell(row, at[NOTE_COLUMN]), similar, keyword)
    return None


def plain_name(customer: str) -> str:
    """(주) · 주식회사 같은 꾸밈을 뗀 고객 이름."""
    return " ".join(_COMPANY_MARKS.sub(" ", unicodedata.normalize("NFC", customer)).split())


def short_from_english(name: str) -> str:
    """영문 상호에서 Co., Ltd 같은 꼬리를 떼고 대문자로(예: Acme Cooling Co., Ltd. → ACME COOLING)."""
    text = name.strip()
    while True:
        cut = _COMPANY_TAIL.sub("", text).strip(" ,")
        if cut == text or not cut:
            break
        text = cut
    return text.upper()


def save_address(path: Path, customer: str, name: str, line1: str, line2: str, note: str, new_short: str = "",
                 now: datetime | None = None) -> str:
    """고객표에 주소를 적는다. 그 고객의 줄이 있으면 그 줄에, 없으면 새 줄에. 이미 주소가 있으면 건드리지 않는다. 약칭을 돌려준다.

    새 줄의 약칭은 new_short(주면), 아니면 영문 상호에서 만든다. 그 약칭에 한글이 있으면 쓰지 않고 NoEnglishShort(24.14). line1 이 비면 약칭 · 고객명만 적는다(영문 상호 · 주소는 비움).
    그 약칭이 고객표에 이미 다른 회사(영문 상호가 다르거나, 영문 상호를 몰라 같은 회사인지 알 수 없음)의 것이면 쓰지 않고 ShortTaken.
    고치기 전에 고객표를 같은 폴더의 백업 폴더에 복사해 둔다.
    """
    from workroom.excel_out import is_locked
    path = Path(path)
    if is_locked(path):
        raise CustomerError(f"{CUSTOMER_FILE} 가 엑셀에 열려 있습니다. 닫아 두면 다음에 저장합니다")
    if path.exists():
        try:
            wb = openpyxl.load_workbook(path)
        except Exception as e:
            raise CustomerError(f"{CUSTOMER_FILE} 를 열지 못했습니다(엑셀 통합 문서 .xlsx 인지 확인): {e}") from None
        ws = wb.worksheets[0]
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "고객표"
        ws.append([SHORT_COLUMN, KEYWORD_COLUMN])
    header = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
    if SHORT_COLUMN not in header or KEYWORD_COLUMN not in header:
        raise CustomerError(f"{CUSTOMER_FILE} 첫 줄(머리글)에 '{SHORT_COLUMN}' 와 '{KEYWORD_COLUMN}' 열이 있어야 합니다.")
    for column in ALL_COLUMNS:
        if column not in header:
            header.append(column)
            ws.cell(1, len(header), column).font = Font(bold=True)
    at = {column: header.index(column) + 1 for column in ALL_COLUMNS}

    def text(row_no: int, column: str) -> str:
        value = ws.cell(row_no, at[column]).value
        return str(value).strip() if value is not None else ""

    used = [r for r in range(2, ws.max_row + 1) if any(ws.cell(r, c).value not in (None, "") for c in range(1, len(header) + 1))]
    table = [(_norm(text(r, KEYWORD_COLUMN)), text(r, SHORT_COLUMN)) for r in used
             if text(r, SHORT_COLUMN) and _norm(text(r, KEYWORD_COLUMN))]
    best = _best(table, customer)
    short = best[1] if best else None
    if short is not None:
        names = [text(r, NAME_COLUMN) for r in used if text(r, SHORT_COLUMN) == short and text(r, NAME_COLUMN)]
        if is_similar(customer, best[0], names, name) or _nameless_other(customer, best[0], short, names, name):
            if not (new_short or short_from_english(name)):    # 새 줄을 만들 영어 이름이 없으면 그 줄에도 쓰지 않는다(E2)
                wb.close()
                raise SimilarName(f"고객 이름 '{customer}' 이 고객표의 글자 '{best[0]}'(약칭 {short} · 영문 상호 {names[0] if names else '없음'})에 일부만 "
                                  "맞습니다(비슷한 이름). 다른 회사일 수 있어 고객표에 쓰지 않았습니다(새 고객이면 영어 이름(고객영문약칭)을 "
                                  "정해 주세요). " + link_hint(short, customer, names[0] if names else ""))
            short = None          # 다른 회사로 보이는 짧은 글자 줄은 쓰지 않고, 정해 준 영어 이름으로 새 줄(P10)
    if short is not None:
        same = [r for r in used if text(r, SHORT_COLUMN) == short]
        if any(text(r, LINE1_COLUMN) for r in same):
            wb.close()
            return short
        row_no = same[0]
        have = next((text(r, NAME_COLUMN) for r in same if text(r, NAME_COLUMN)), "")
        if have and name and not _same_company(have, name):     # 다른 회사의 영문 상호를 그 줄에 쓰지 않는다
            wb.close()
            raise SimilarName(f"고객표의 약칭 {short} 줄은 영문 상호가 '{have}' 인데 이 PO 는 '{name}' 입니다. 다른 회사일 수 있어 "
                              "고객표에 쓰지 않았습니다(새 고객이면 영어 이름(고객영문약칭)을 정해 주세요). " + link_hint(short, customer, have))
        row_no = next((r for r in same if text(r, NAME_COLUMN)), row_no)   # 영문 상호가 적힌 줄에 주소를 채운다
    else:
        short = new_short or short_from_english(name) or plain_name(customer)
        if has_hangul(short):      # 한글 약칭 줄은 만들지 않는다(24.14) — 다음 PO 가 「약칭에 한글」로 멈추게 된다
            wb.close()
            raise NoEnglishShort(customer)
        owner = _owner([(text(r, SHORT_COLUMN), text(r, KEYWORD_COLUMN), text(r, NAME_COLUMN)) for r in used], short, name)
        if owner is not None:
            wb.close()
            raise ShortTaken(short, owner, customer)
        row_no = (used[-1] if used else 1) + 1
        ws.cell(row_no, at[SHORT_COLUMN], short)
        ws.cell(row_no, at[KEYWORD_COLUMN], plain_name(customer))
    if line1:
        if not text(row_no, NAME_COLUMN):           # 이미 적힌 영문 상호는 바꾸지 않는다
            ws.cell(row_no, at[NAME_COLUMN], name or customer)
    elif name and not text(row_no, NAME_COLUMN):     # 주소가 없어도 영문 상호는 남긴다(다음에 같은 회사인지 가릴 수 있게, E3)
        ws.cell(row_no, at[NAME_COLUMN], name)
    if line1:
        ws.cell(row_no, at[LINE1_COLUMN], line1)
        ws.cell(row_no, at[LINE2_COLUMN], line2 or None)
    ws.cell(row_no, at[NOTE_COLUMN], note or None)
    temp = path.with_name(path.name + ".tmp")
    try:
        if path.exists():
            backup_copy(path, path.parent / "백업", now or datetime.now())
        wb.save(temp)
        os.replace(temp, path)
    except OSError as e:
        temp.unlink(missing_ok=True)
        raise CustomerError(f"{CUSTOMER_FILE} 에 쓰지 못했습니다: {e}") from None
    finally:
        wb.close()
    return short


def write_example_customers(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "고객표"
    ws.append(ALL_COLUMNS)
    for row in EXAMPLE_ROWS:
        ws.append(row)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for letter, width in zip("ABCDEF", (16, 32, 34, 44, 34, 30)):
        ws.column_dimensions[letter].width = width
    ws.freeze_panes = "A2"
    wb.save(path)


PARTNER_SHEET = "Sheet1"
PARTNER_COLUMNS = ("partner name", "address 1", "address 2")
CHECK_NOTE = "약칭 확인 필요"


@dataclass
class ImportReport:
    added: list[str] = field(default_factory=list)       # 새로 넣은(넣을) 영문 상호
    same: list[str] = field(default_factory=list)        # 이미 있고 주소도 같음
    different: list[str] = field(default_factory=list)   # 이미 있는데 주소가 다름(바꾸지 않음)
    kept: list[str] = field(default_factory=list)        # 예시 줄이 아니라 살린 줄(약칭)
    backup: Path | None = None
    rows: list[tuple[str, str, str, str, str]] = field(default_factory=list)   # 넣을 줄: 약칭 · 영문 상호 · 주소 1 · 주소 2 · 확인


def read_partners(cidn_file: Path) -> list[tuple[str, str, str]]:
    """CIDN 엑셀의 숨은 시트 Sheet1(partner name · address 1 · address 2)의 줄. 읽기만 한다."""
    cidn_file = Path(cidn_file)
    try:
        wb = openpyxl.load_workbook(io.BytesIO(cidn_file.read_bytes()), data_only=True)
    except Exception as e:
        raise CustomerError(f"{cidn_file.name} 를 열지 못했습니다(엑셀 통합 문서 .xlsx 인지 확인): {e}") from None
    try:
        if PARTNER_SHEET not in wb.sheetnames:
            raise CustomerError(f"{cidn_file.name} 에 '{PARTNER_SHEET}' 시트가 없습니다(숨겨진 시트). 회사 CIDN 양식 파일이 맞는지 확인하세요")
        rows = list(wb[PARTNER_SHEET].iter_rows(values_only=True))
    finally:
        wb.close()
    head = [_norm(v) if v is not None else "" for v in (rows[0] if rows else [])][:3]
    if head != [column for column in PARTNER_COLUMNS]:
        raise CustomerError(f"{cidn_file.name} 의 '{PARTNER_SHEET}' 시트 첫 줄이 '{' · '.join(PARTNER_COLUMNS)}' 이어야 합니다")
    out, seen = [], set()
    for row in rows[1:]:
        name, line1, line2 = (_cell(row, i) for i in range(3))
        if name and _norm(name) not in seen:
            seen.add(_norm(name))
            out.append((name, line1, line2))
    return out


def _is_example(values: list) -> bool:
    return values in [[v if v else None for v in row] for row in EXAMPLE_ROWS]


def _old_rows(path: Path) -> list[list]:
    """기존 고객표의 줄을 ALL_COLUMNS 순서로. 빈 줄은 뺀다."""
    header, rows = _read(path)
    at = [header.index(c) if c in header else None for c in ALL_COLUMNS]
    out = [[_cell(row, i) or None for i in at] for row in rows]
    return [r for r in out if any(r)]


def import_partners(table: Path, cidn_file: Path, shorts: dict[str, str], now: datetime, backup_dir: Path,
                    dry_run: bool) -> ImportReport:
    """CIDN 숨은 시트의 주소로 고객표를 만들거나 새 영문 상호만 더한다. 이미 있는 주소는 바꾸지 않는다.

    고객표가 없거나 가짜 예시 줄이 들어 있으면 예시 줄을 버리고 새로 만든다(예시가 아닌 줄은 살린다).
    """
    table = Path(table)
    partners = read_partners(cidn_file)
    unknown = [name for name in shorts if _norm(name) not in {_norm(p[0]) for p in partners}]
    if unknown:
        raise CustomerError("--short 의 영문 상호가 CIDN 숨은 시트에 없습니다: " + ", ".join(unknown))
    given = {_norm(name): short for name, short in shorts.items()}
    old = _old_rows(table) if table.exists() else []
    replace = not old or any(_is_example(r) for r in old)
    keep = [r for r in old if not _is_example(r)]
    report = ImportReport()
    if replace:
        report.kept = list(dict.fromkeys(r[0] or r[2] for r in keep if r[0] or r[2]))
    existing = {_norm(r[2]): r for r in keep if r[2]}
    owner: dict[str, str] = {}              # 약칭 → 그 약칭의 영문 상호(같은 약칭에 다른 회사를 잇지 않으려고)
    for r in keep:
        if r[0] and r[2]:
            owner.setdefault(_norm(r[0]), r[2])
    new_rows = []
    for name, line1, line2 in partners:
        have = existing.get(_norm(name))
        if have is not None:
            (report.same if (have[3] or "") == line1 and (have[4] or "") == line2 else report.different).append(name)
            continue
        short = given.get(_norm(name))
        note = None if short else CHECK_NOTE
        short = short or short_from_english(name) or name
        taken = owner.get(_norm(short))
        if taken is not None and _norm(taken) != _norm(name):
            raise CustomerError(f"약칭 '{short}' 은(는) 이미 '{taken}' 의 약칭입니다. 같은 약칭이면 '{name}' 의 서류에 다른 회사의 "
                                f"상호 · 주소가 들어갑니다. --short \"{name}=다른 약칭\" 으로 다른 약칭을 주세요(아무것도 바꾸지 않았습니다)")
        owner[_norm(short)] = name
        keyword = short_from_english(name) or short
        report.added.append(name)
        report.rows.append((short, name, line1, line2, note or ""))
        new_rows.append([short, keyword, name, line1, line2 or None, note])
        if _norm(keyword) != _norm(short):               # short_name 은 「글자가 들어 있으면」 맞추므로 약칭 글자 줄을 하나 더
            new_rows.append([short, short, None, None, None, None])
    if dry_run or (not replace and not new_rows):
        return report
    from workroom.excel_out import is_locked
    if is_locked(table):
        raise CustomerError(f"{CUSTOMER_FILE} 가 엑셀에 열려 있습니다. 닫고 다시 하세요")
    if table.exists():
        report.backup = backup_copy(table, backup_dir, now)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "고객표"
    ws.append(ALL_COLUMNS)
    for row in (keep if replace else old) + new_rows:
        ws.append(row)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for letter, width in zip("ABCDEF", (16, 32, 34, 44, 34, 30)):
        ws.column_dimensions[letter].width = width
    ws.freeze_panes = "A2"
    temp = table.with_name(table.name + ".tmp")
    try:
        wb.save(temp)
        os.replace(temp, table)
    except OSError as e:
        temp.unlink(missing_ok=True)
        raise CustomerError(f"{CUSTOMER_FILE} 에 쓰지 못했습니다: {e}") from None
    finally:
        wb.close()
    return report


def list_customers(table: Path) -> list[Address]:
    """고객표의 약칭마다 주소가 적힌 줄 하나. 표가 없으면 빈 목록."""
    table = Path(table)
    if not table.exists():
        return []
    header, rows = _read(table)
    at = {column: header.index(column) if column in header else None for column in ALL_COLUMNS}
    out, seen = [], set()
    for row in rows:
        short = _cell(row, at[SHORT_COLUMN])
        if short and _norm(short) not in seen and _cell(row, at[NAME_COLUMN]) and _cell(row, at[LINE1_COLUMN]):
            seen.add(_norm(short))
            out.append(Address(short, _cell(row, at[NAME_COLUMN]), _cell(row, at[LINE1_COLUMN]), _cell(row, at[LINE2_COLUMN]),
                               _cell(row, at[NOTE_COLUMN])))
    return out


def link_name(table: Path, short: str, keyword: str, now: datetime, backup_dir: Path) -> None:
    """그 약칭으로 「고객명에 들어가는 글자」 줄을 하나 더한다(이미 있으면 그대로). 없는 약칭이면 CustomerError."""
    from workroom.excel_out import is_locked
    table, keyword = Path(table), keyword.strip()
    if not keyword:
        raise CustomerError("고객명에 들어가는 글자가 비어 있습니다")
    if not table.exists():
        raise CustomerError(f"{CUSTOMER_FILE} 가 없습니다. 먼저 고객표를 만드세요")
    header, rows = _read(table)
    short_at, key_at = header.index(SHORT_COLUMN), header.index(KEYWORD_COLUMN)
    mine = [_cell(row, short_at) for row in rows if _norm(_cell(row, short_at)) == _norm(short)]
    if not mine:
        raise CustomerError(f"고객표에 약칭 '{short}' 이(가) 없습니다")
    if any(_norm(_cell(row, short_at)) == _norm(short) and _norm(_cell(row, key_at)) == _norm(keyword) for row in rows):
        return
    name_at = header.index(NAME_COLUMN) if NAME_COLUMN in header else None
    names = list(dict.fromkeys(_cell(row, name_at) for row in rows
                               if _norm(_cell(row, short_at)) == _norm(short) and _cell(row, name_at)))
    if len({_norm(n) for n in names}) > 1:
        raise CustomerError(f"고객표에서 약칭 '{short}' 에 영문 상호가 둘 이상 있습니다({', '.join(names)}). 어느 회사인지 정할 수 없어 "
                            f"잇지 않았습니다. {CUSTOMER_FILE} 에서 약칭을 회사마다 다르게 고친 뒤 다시 하세요")
    other = next((_cell(row, short_at) for row in rows if _norm(_cell(row, key_at)) == _norm(keyword)
                  and _cell(row, short_at) and _norm(_cell(row, short_at)) != _norm(short)), None)
    if other is not None:
        raise CustomerError(f"'{keyword}' 는 이미 고객표의 약칭 '{other}' 에 이어져 있습니다. 같은 글자를 두 회사에 이으면 서류에 "
                            f"어느 회사 주소가 들어갈지 알 수 없어 잇지 않았습니다. 어느 회사인지 확인해 주세요")
    if is_locked(table):
        raise CustomerError(f"{CUSTOMER_FILE} 가 엑셀에 열려 있습니다. 닫고 다시 하세요")
    try:
        wb = openpyxl.load_workbook(table)
    except Exception as e:
        raise CustomerError(f"{CUSTOMER_FILE} 를 열지 못했습니다(엑셀 통합 문서 .xlsx 인지 확인): {e}") from None
    try:
        ws = wb.worksheets[0]
        row_no = max((r for r in range(2, ws.max_row + 1) if any(c.value not in (None, "") for c in ws[r])), default=1) + 1
        ws.cell(row_no, short_at + 1, mine[0])
        ws.cell(row_no, key_at + 1, keyword)
        backup_copy(table, backup_dir, now)
        temp = table.with_name(table.name + ".tmp")
        try:
            wb.save(temp)
            os.replace(temp, table)
        except OSError as e:
            temp.unlink(missing_ok=True)
            raise CustomerError(f"{CUSTOMER_FILE} 에 쓰지 못했습니다: {e}") from None
    finally:
        wb.close()
