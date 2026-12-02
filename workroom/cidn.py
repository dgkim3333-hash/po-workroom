"""고객용 CI(상업송장) · DN(납품서) 만들기.

회사 CI · DN 양식(엑셀)의 입력 시트 「Customer PO」만 채우면 CI · DN 시트가 수식으로 채워진다. 그래서 이 프로그램은
양식을 새로 그리지 않고, 데이터 폴더에 둔 양식을 복사해 엑셀로 열어 입력 칸만 채우고(로고 · 문구 · 인쇄 설정 그대로)
CI · DN 두 쪽을 PDF 로 낸다. 품목 · 단가는 이미 처리한 PO 의 값이고, 수량은 이번에 출하한 수량이다.
같은 PO 를 여러 번 나눠 출하하면 출하기록.csv 로 남은 수량을 지킨다. 금액 = 출하 수량 × PO 단가(반올림 없음).
"""
import json
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import warnings
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import openpyxl

from workroom.backup import backup_copy
from workroom.config import CIDN_LEGACY, CIDN_OUT, OLD_OUT, data_folder, load_settings, made_path
from workroom.customers import (
    CUSTOMER_FILE, CustomerError, NoEnglishShort, ShortTaken, SimilarName, find_address, load_customers, plain_name, save_address, short_from_english,
    short_name, similar_name, similar_note,
)
from workroom.excel_out import ReadOnlyFileError, is_locked
from workroom.extraction import SHORT_KEY, Extraction, Unreadable, load_extraction
from workroom.juso import has_hangul, two_lines
from workroom.markup import item_code, part_key
from workroom.numbers import EXCEL_DIGITS, exact, significant_digits
from workroom.cidn_accum import FACTORY, AccumError, AccumRow, add_rows, check_writable, remove_above, remove_rows, stray_rows
from workroom.earlier import EarlierError, earlier
from workroom.po_ledger import ACCUM_FILE, ledger_path, resync_po
from workroom.records import append_record_csv, broken_record, read_record_csv, rewrite_record_csv, safe_name, success_by_po

MAX_LINES = 10            # 양식의 품목 줄 수(CI 11줄 · DN 10줄 중 작은 쪽)
SHIP_FILE = "출하기록.csv"
SHIP_COLUMNS = ["일시", "PO번호", "회차", "파트넘버", "수량", "파일", "공장서류"]
SHIP_REQUIRED = ["일시", "PO번호", "회차", "파트넘버", "수량"]   # 옛 출하기록에도 있던 칸(공장서류 칸은 검증2 F1 에서 더함)
PO_SHEET, CI_SHEET, DN_SHEET, PARTNER_SHEET = "Customer PO", "CI", "DN", "Sheet1"
OLD_PO_SHEET = "Customer PO (original)"   # 양식에 든 예전 주문(CI · DN 이 쓰지 않음). 고객에게 가는 엑셀에서 뺀다
OUTSIDE_INPUT = "J1:Z60"                  # Customer PO 시트의 입력 칸(A~I) 밖. 양식에 남은 다른 품목을 지운다
PO_FIRST_ROW, CI_FIRST_ROW, DN_FIRST_ROW = 9, 16, 15
NO_ADDRESS = "(주소 확인 필요)"
COUNTRY = "South Korea"
SCRIPT = Path(__file__).with_name("cidn_fill.ps1")
# 회사 양식에는 openpyxl 이 모르는 확장(데이터 유효성 등)이 있어 경고가 뜬다. 읽기만 하므로 조용히 한다
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
RUN_LOG = "실행기록.txt"
BOM = b"\xef\xbb\xbf"


class CidnError(Exception):
    """CI · DN 을 만들 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass
class CidnLine:
    no: int
    part: str
    desc: str
    qty: Decimal
    price: Decimal
    amount: Decimal


@dataclass
class CidnPlan:
    lines: list[CidnLine]
    subtotal: Decimal
    vat: Decimal
    total: Decimal
    vat_from_po: bool = False                          # PO 에 적힌 부가세 그대로(전부 한 번에 출하할 때)
    notes: list[str] = field(default_factory=list)
    places: dict[str, int] = field(default_factory=dict)   # 합계 칸을 PO 에 적힌 모양대로 보일 소수 자리(PO 전체를 한 번에 낼 때)


@dataclass
class CidnResult:
    xlsx: Path
    pdf: Path
    plan: CidnPlan
    round_no: int
    notes: list[str] = field(default_factory=list)


def _show(value: Decimal) -> str:
    return format(value, "f")


def _whole(value: Decimal) -> bool:
    return value == value.to_integral_value()


def written_places(value: Decimal) -> int:
    """고객이 적은 소수 자리 수(뒤의 0 도 센다). 9,875.00 → 2, 1,234.5 → 1, 41,152 → 0."""
    exponent = value.as_tuple().exponent
    return -exponent if isinstance(exponent, int) and exponent < 0 else 0


def po_vat(ex: Extraction) -> "Decimal | None":
    """PO 에 적힌 부가세(품목이 아닌 금액이 부가세 하나뿐일 때). 없으면 None."""
    from workroom.compute import VAT_NAME
    if len(ex.others) == 1 and VAT_NAME.search(ex.others[0][0]):
        return ex.others[0][1]
    return None


def build_plan(ex: Extraction, shipped: dict[str, Decimal], quantities: dict[str, Decimal] | None,
               vat_rate: Decimal) -> CidnPlan:
    """이번 출하분의 줄과 합계. quantities 가 없으면 남은 수량 전부."""
    by_key = {}
    for line in ex.lines:
        key = part_key(line.part)
        if key in by_key:
            raise CidnError(f"PO 에 품목코드 {line.part} 가 두 줄 있어 자동으로 나눌 수 없습니다. 대표에게 알려 주세요")
        by_key[key] = line
    wanted: dict[str, Decimal] = {}
    if quantities is not None and not quantities:
        raise CidnError("--qty 뒤에 「품목코드=수량」을 적어 주세요(남은 수량 전부를 내보내려면 --qty 를 빼세요)")
    if quantities is not None:
        for code, qty in quantities.items():
            key = part_key(code)
            if key not in by_key:      # 글자가 달라도 같은 품목(「모델-코드」와 코드만)이면 그 줄(item_code 규칙)
                same = [k for k in by_key if item_code(k) == item_code(code)]
                if len(same) > 1:
                    raise CidnError(f"PO {ex.po_no} 에 품목코드 {code} 와 같은 품목이 두 줄 이상 있어 "
                                    f"({', '.join(by_key[k].part for k in same)}) 어느 줄인지 정할 수 없습니다. PO 에 적힌 글자 그대로 적어 주세요")
                if not same:
                    raise CidnError(f"PO {ex.po_no} 에 품목코드 {code} 가 없습니다")
                key = same[0]
            if qty <= 0:
                raise CidnError(f"품목 {code} 의 출하 수량이 0 이하입니다")
            if key in wanted:
                raise CidnError(f"품목 {by_key[key].part} 의 출하 수량이 두 번 적혀 있습니다({code}). 한 번만 적어 주세요")
            if _whole(by_key[key].qty) and not _whole(qty):
                raise CidnError(f"품목 {by_key[key].part} 의 PO 수량은 {_show(by_key[key].qty)} 개(정수)인데 이번 출하 수량이 {_show(qty)} 입니다. "
                                "수량을 다시 확인해 주세요(소수 수량이 맞으면 대표에게 알려 주세요)")
            wanted[key] = qty
    lines = []
    for key, line in by_key.items():
        remaining = exact(lambda: line.qty - shipped.get(key, Decimal(0)))
        if quantities is None:
            qty = remaining
            if qty <= 0:
                continue
        else:
            if key not in wanted:
                continue
            qty = wanted[key]
            if qty > remaining:
                raise CidnError(f"품목 {line.part}: 이번 출하 {_show(qty)} 가 남은 수량 {_show(remaining)} 보다 많습니다"
                                f"(PO 수량 {_show(line.qty)}, 이미 출하 {_show(shipped.get(key, Decimal(0)))})")
        lines.append(CidnLine(len(lines) + 1, line.part, line.desc, qty, line.price, exact(lambda: qty * line.price)))
    if not lines:
        raise CidnError(f"PO {ex.po_no} 는 이미 모두 출하했습니다(출하기록과 보관 서류로 넣은 예전 출하 기준)")
    if len(lines) > MAX_LINES:
        raise CidnError(f"품목이 {len(lines)}줄인데 CI · DN 양식은 {MAX_LINES}줄까지입니다. 나눠서 만들거나 대표에게 알려 주세요")
    subtotal = exact(lambda: sum((l.amount for l in lines), Decimal(0)))
    vat = exact(lambda: subtotal * vat_rate / 100)
    # 고객 PO 에 적힌 그대로(11-24 대표 결정): PO 전체를 처음 한 번에 내보내면 PO 의 부가세(원 단위 절사 등)를 그대로 쓴다
    written_vat = po_vat(ex)
    whole_po = (not any(v > 0 for v in shipped.values()) and len(lines) == len(by_key)
                and all(l.qty == by_key[part_key(l.part)].qty for l in lines))
    from_po, notes = False, []
    if written_vat is not None and whole_po:
        vat, from_po = written_vat, True
    elif written_vat is not None:
        notes.append(f"일부 출하라 PO 의 부가세({_show(written_vat)})를 그대로 쓸 수 없어 양식 계산(공급가액 × {_show(vat_rate)}%)으로 "
                     f"부가세 {_show(vat)} 를 넣었습니다. 고객이 쓰는 방식(원 단위 절사 등)과 다르면 고객에게 보내기 전에 확인하세요")
    total = exact(lambda: subtotal + vat)
    places = {}
    if whole_po and from_po and total == ex.total:
        places["I31"] = written_places(ex.total)
    elif whole_po and written_vat is None and not ex.others and subtotal == ex.total:
        places["I29"] = written_places(ex.total)
    for value, where in [(subtotal, "공급가액"), (vat, "부가세"), (total, "합계")] + [(l.amount, f"{l.part} 금액") for l in lines]:
        if significant_digits(value) > EXCEL_DIGITS:
            raise CidnError(f"{where} 가 유효 {EXCEL_DIGITS}자리를 넘어 엑셀에 정확히 담을 수 없습니다")
    return CidnPlan(lines, subtotal, vat, total, from_po, notes, places)


def fill_operations(plan: CidnPlan, po_no: str, address: str | None) -> list[dict]:
    """엑셀에 시킬 일(지우기 → 칸 채우기 → 품목 줄 복사). 칸 위치는 회사 CI · DN 양식과 같다."""
    n = len(plan.lines)
    ops: list[dict] = [
        {"op": "clear", "sheet": PO_SHEET, "range": "A9:I24"},
        {"op": "clear", "sheet": CI_SHEET, "range": "B17:J26"},
        {"op": "clear", "sheet": DN_SHEET, "range": "B16:J24"},
    ]

    def put(sheet, addr, kind, value):
        ops.append({"op": "set", "sheet": sheet, "addr": addr, "kind": kind, "value": value})

    put(PO_SHEET, "C2", "text", po_no)
    for i, line in enumerate(plan.lines):
        r = PO_FIRST_ROW + i
        put(PO_SHEET, f"A{r}", "number", str(line.no))
        put(PO_SHEET, f"B{r}", "text", line.part)
        put(PO_SHEET, f"C{r}", "text", line.desc or "")
        put(PO_SHEET, f"G{r}", "number", _show(line.qty))
        put(PO_SHEET, f"H{r}", "number", _show(line.price))
        put(PO_SHEET, f"I{r}", "formula", f"=G{r}*H{r}")
    for addr, col in (("B16", "B"), ("D16", "C"), ("H16", "G"), ("I16", "H"), ("J16", "I")):
        put(CI_SHEET, addr, "formula", f"='{PO_SHEET}'!{col}{PO_FIRST_ROW}")
    for addr, col in (("B15", "B"), ("E15", "C"), ("J15", "G")):
        put(DN_SHEET, addr, "formula", f"='{PO_SHEET}'!{col}{PO_FIRST_ROW}")
    block = address or NO_ADDRESS
    put(CI_SHEET, "G7", "plain", "\n" + block)
    put(CI_SHEET, "G10", "plain", block)
    put(DN_SHEET, "B6", "plain", block)
    put(DN_SHEET, "G6", "plain", "\n\n\n" + block)
    if n > 1:
        ops.append({"op": "copy", "sheet": CI_SHEET, "from": "B16:J16", "to": f"B17:J{CI_FIRST_ROW + n - 1}"})
        ops.append({"op": "copy", "sheet": DN_SHEET, "from": "B15:J15", "to": f"B16:J{DN_FIRST_ROW + n - 1}"})
    # 고객 PO 에 적힌 그대로 보이게(11-24 대표 결정): 단가는 PO 에 적힌 소수 자리, 금액 · 합계는 그 값의 자리만큼.
    # 양식의 서식 모양(회계 서식 등)은 두고 소수 자리만 바꾼다. 줄 복사 뒤에 해야 복사가 덮지 않는다
    for i, line in enumerate(plan.lines):
        r = CI_FIRST_ROW + i
        ops.append({"op": "decimals", "sheet": CI_SHEET, "addr": f"I{r}", "digits": written_places(line.price)})
        ops.append({"op": "decimals", "sheet": CI_SHEET, "addr": f"J{r}", "digits": written_places(line.amount)})
    if plan.vat_from_po:
        put(CI_SHEET, "I30", "number", _show(plan.vat))
    for addr, value in (("I29", plan.subtotal), ("I30", plan.vat), ("I31", plan.total)):
        ops.append({"op": "decimals", "sheet": CI_SHEET, "addr": addr, "digits": plan.places.get(addr, written_places(value))})
    # 양식에 남은 것이 고객에게 가지 않게(24.12): 입력 칸 밖의 다른 품목 · 다른 고객 이름 · 숨은 시트를 찾던 깨진 수식
    ops.insert(3, {"op": "clear", "sheet": PO_SHEET, "range": OUTSIDE_INPUT})
    parts = block.split("\n")
    name = parts[0] if address else NO_ADDRESS
    lines = [p for p in parts[1:] if p != COUNTRY] if address else []
    put(PO_SHEET, "E2", "text", name)
    put(PO_SHEET, "E3", "text", lines[0] if len(lines) > 0 else "")
    put(PO_SHEET, "E4", "text", lines[1] if len(lines) > 1 else "")
    # 고객에게 보내는 엑셀에서 고객 주소표(숨은 시트) · 예전 주문 시트와 끊어진 외부 링크를 뺀다
    ops.append({"op": "delete_sheet", "sheet": PARTNER_SHEET})
    ops.append({"op": "delete_sheet", "sheet": OLD_PO_SHEET})
    ops.append({"op": "break_links"})
    return ops


def _block(name: str, line1: str, line2: str) -> str:
    return "\n".join([part for part in (name, line1, line2) if part] + [COUNTRY])


_COUNTRY_TAIL = re.compile(r"[,\s]*(republic of korea|south korea|korea)\.?\s*$", re.I)


def _english_address(ex: Extraction) -> tuple[str, str, str, str, list[str]] | None:
    """추출 JSON 의 영문 주소 → (영문 상호, 주소 1, 주소 2, 출처, 알림). 쓸 수 있는 영문 주소가 없으면 None(한글이면 알림만)."""
    line1 = ex.extra.get("고객영문주소1", "").strip()
    line2 = ex.extra.get("고객영문주소2", "").strip()
    source = ex.extra.get("주소출처", "").strip() or "PO"
    if not line1:
        return None
    if has_hangul(line1) or has_hangul(line2):
        return "", "", "", source, ["추출한 영문 주소 칸에 한글이 들어 있어 쓰지 않았습니다"]
    if line2:
        line2 = _COUNTRY_TAIL.sub("", line2)
    else:
        line1, line2 = two_lines(_COUNTRY_TAIL.sub("", line1))
    return ex.extra.get("고객영문명", "").strip(), line1, line2, source, []


def planned_short(ex: Extraction) -> str | None:
    """고객표에 맞는 줄이 없을 때 remember_address 가 새로 만들 줄의 약칭(설계 24.3). 영어 이름이 없으면 None.

    T&C 묶음 · PO누적에 고객표와 같은 약칭이 들어가도록, 고객표에 저장하기 전에(PO 정리 앞부분에서) 부른다.
    영문 주소가 없거나 쓸 수 없어도 영문 상호가 있으면 그것으로 만든다(주소는 비워 두고 따로 알린다).
    """
    given = english_short(ex)
    if given:
        return given
    name = " ".join(ex.extra.get("고객영문명", "").split())
    if not name or has_hangul(name):
        return None                                  # 영문 상호가 없으면 한글 이름으로 만들지 않는다(24.14)
    return short_from_english(name) or None


def english_short(ex: Extraction) -> str:
    """추출 JSON 의 고객영문약칭(사용자가 T&C 이력에서 고른 영어 이름). 비었거나 한글이 섞이면 빈 글자."""
    text = " ".join(ex.extra.get(SHORT_KEY, "").split())
    return "" if not text or has_hangul(text) else text


def short_taken_note(ex: Extraction, e: ShortTaken) -> str:
    """새 고객의 약칭이 고객표에서 다른 회사 것일 때의 알림. 「확인필요:」로 시작한다(고객표는 고치지 않았다)."""
    return f"확인필요: '{ex.customer}' — {e}"


def remember_address(data: Path, ex: Extraction) -> list[str]:
    """고객표에 그 고객 주소가 없고 추출 JSON 에 영문 주소가 있으면 고객표에 저장하고 알림 글을 돌려준다(PO 정리 때 부른다).

    저장하지 못해도(엑셀에 열려 있음 등) 실패로 하지 않고 알림만 돌려준다. 약칭이 고객표에서 다른 회사 것이면 저장하지 않고
    「확인필요:」 알림을 돌려준다(그 약칭으로 저장하면 다음부터 다른 회사 주소를 쓰게 된다).
    """
    table = Path(data) / CUSTOMER_FILE
    english_name = " ".join(ex.extra.get("고객영문명", "").split())
    if similar_name(table, ex.customer, english_name) is not None:
        if not planned_short(ex):
            return []      # 비슷한 이름인데 영어 이름을 정하지 않았으면 고객표를 고치지 않는다(알림은 부르는 쪽이 낸다)
    elif find_address(table, ex.customer, english_name) is not None:
        return []
    found = _english_address(ex)
    given = english_short(ex)
    if found is None or found[4]:
        short = given or planned_short(ex)       # 고른 영어 이름, 없으면 영문 상호로 만든 약칭(T&C 에 넣은 이름과 같게)
        if not short or (short_name(load_customers(table), ex.customer) is not None
                         and similar_name(table, ex.customer, english_name) is None):
            return found[4] if found else []
        try:     # 주소는 없지만 영어 이름은 기억해 다음 PO 부터 묻지 않게(24.14)
            saved = save_address(table, ex.customer, english_name if not has_hangul(english_name) else "", "", "",
                                 "영어 이름만 입력, 주소 확인 필요", short)
        except ShortTaken as e:
            return (found[4] if found else []) + [short_taken_note(ex, e)]
        except (NoEnglishShort, SimilarName) as e:
            return (found[4] if found else []) + [str(e)]
        except (CustomerError, ReadOnlyFileError) as e:       # 읽기 전용 고객표도 알림만(CI · DN 은 계속)
            return (found[4] if found else []) + [f"고객표에 영어 이름을 저장하지 못했습니다: {e}. 고객표를 닫아 두면 다음에 저장합니다"]
        return (found[4] if found else []) + [f"고객표에 '{ex.customer}' 의 영어 이름 '{saved}' 를 저장했습니다(주소는 아직 없음). "
                                              "고객 CI · DN 을 만들기 전에 고객표에 영문 주소를 넣어 주세요. "
                                              "다음 PO 부터는 묻지 않고 이 이름을 씁니다"]
    name, line1, line2, source, warn = found
    try:
        saved = save_address(table, ex.customer, name, line1, line2, f"자동 입력({source}), 확인 필요", given)
    except ShortTaken as e:
        return [short_taken_note(ex, e)]
    except (NoEnglishShort, SimilarName) as e:
        return [str(e)]
    except (CustomerError, ReadOnlyFileError) as e:
        return [f"고객표에 주소를 저장하지 못했습니다: {e}. 고객표를 닫아 두면 다음에 저장합니다"]
    return [f"고객표에 '{saved}' 의 주소를 저장했습니다(출처: {source}). "
            "고객표의 주소를 확인하고, 맞으면 확인 칸을 지우세요"]


def resolve_address(data: Path, template: Path, ex: Extraction) -> tuple[str | None, list[str]]:
    """CI · DN 주소 칸에 넣을 글(상호 · 주소 두 줄 · 나라)과 알림.

    순서: ① 고객표 ② PO 에서 읽은 영문 주소(추출 JSON, 주소변환 결과) → 고객표에 저장 ③ 없음.
    양식의 숨은 주소표는 보지 않는다(고객표가 정본이고, 그 시트는 보내는 엑셀에서 빠진다). template 은 부르는 쪽 모양을 지키려고 받는다.
    """
    data = Path(data)
    table = data / CUSTOMER_FILE
    notes: list[str] = []
    english_name = " ".join(ex.extra.get("고객영문명", "").split())
    similar = similar_name(table, ex.customer, english_name)     # 주소가 없는 줄이어도 가린다(E2)
    found = None if similar is not None else find_address(table, ex.customer, english_name)
    if similar is not None:      # 짧은 글자에만 맞은 다른 회사일 수 있어 그 줄을 쓰지 않는다(검증2 P10)
        notes.append(similar_note(ex.customer, similar))
    if found is not None:
        if found.note:
            notes.append(f"고객표의 '{found.short}' 줄 확인 칸에 「{found.note}」가 적혀 있습니다. "
                         "CI · DN 의 주소가 맞는지 보고, 맞으면 고객표의 그 칸을 지우세요")
        return _block(found.name, found.line1, found.line2), notes

    english = _english_address(ex)
    if english is not None:
        name, line1, line2, source, warn = english
        notes.extend(remember_address(data, ex))
        if not warn:
            if not name and has_hangul(ex.customer):
                notes.append("PO 에 영문 상호가 없어 상호 칸에 PO 의 고객 이름을 그대로 넣었습니다. 고객표의 영문 상호 칸을 고치세요")
            return _block(name or ex.customer, line1, line2), notes
        return None, notes

    short = None if similar is not None else short_name(load_customers(table), ex.customer)   # 비슷한 이름이면 PO 의 고객 이름으로 말한다
    written = ex.extra.get("고객주소", "").strip()
    notes.append(f"고객표에 '{short or ex.customer}' 의 주소가 없어 주소 칸에 「{NO_ADDRESS}」를 넣었습니다."
                 + (f" PO 에 적힌 주소: {written}." if written else "")
                 + " 고객표에 영문 상호와 주소를 적으면 다음부터 들어갑니다")
    return None, notes


def ship_mismatch(rows: list[dict], po_no: str, part_keys: set[str]) -> str:
    """출하기록에서 이 PO 와 어긋난 줄(엑셀로 열어 저장해 앞 0 이 빠지거나 날짜로 바뀐 품목 · PO번호, 검증6). 없으면 빈 글.

    그런 줄을 모르는 품목 · 다른 PO 로 보면 이미 나간 수량을 빼지 않고 다시 출하하거나 PO누적 출하를 0 으로 되돌린다.
    """
    for row in rows:
        other = str(row.get("PO번호", "") or "").strip()
        if other != po_no and other and (other.isdigit() or po_no.isdigit()) and other.lstrip("0") == po_no.lstrip("0"):
            return (f"{SHIP_FILE} 에 PO번호가 「{other}」로 적힌 줄이 있습니다(PO {po_no} 의 앞 0 이 빠진 것 같습니다)")
        if other == po_no and part_keys and part_key(row.get("파트넘버", "")) not in part_keys:
            return (f"{SHIP_FILE} 의 PO {po_no} 줄에 PO 에 없는 품목 「{row.get('파트넘버', '')}」가 있습니다"
                    "(앞 0 이 빠졌거나 날짜로 바뀐 것 같습니다)")
    return ""


def ship_mismatch_text(what: str) -> str:
    return (f"{what}. {SHIP_FILE} 를 엑셀로 열었다가 저장하면 이렇게 바뀔 수 있습니다. 이미 나간 수량을 잘못 셀 수 있어 "
            "아무것도 만들거나 고치지 않았습니다. 대표에게 알려 주세요(백업 폴더에 출하기록 사본이 있으면 그것으로 되돌릴 수 있습니다)")


def shipped_so_far(data: Path, po_no: str) -> tuple[dict[str, Decimal], int]:
    """출하기록에서 그 PO 의 품목별 출하 수량 합과 마지막 회차."""
    shipped: dict[str, Decimal] = {}
    rounds = 0
    for row in _ship_rows(data):
        if row.get("PO번호") != po_no:
            continue
        key = part_key(row.get("파트넘버", ""))
        shipped[key] = exact(lambda: shipped.get(key, Decimal(0)) + Decimal(row.get("수량", "0") or "0"))
        rounds = max(rounds, _round(row))
    return shipped, rounds


def _round(row: dict) -> int:
    text = str(row.get("회차", "") or "0").strip()
    return int(text) if text.isdigit() else 0


def _append_shipments(data: Path, now: datetime, po_no: str, round_no: int, plan: CidnPlan, file_name: str,
                      factory_prints: "list[str] | tuple" = ()) -> None:
    """출하기록에 이번 회차 줄을 더한다. 공장서류 칸: 이 회차를 만든 공장 서류 지문들(factory-apply 가 중간에 꺼졌을 때 알아보려고)."""
    tag = " ".join(dict.fromkeys(factory_prints))
    rows = [{"일시": now.strftime("%Y-%m-%d %H:%M:%S"), "PO번호": po_no, "회차": round_no, "파트넘버": line.part,
             "수량": _show(line.qty), "파일": file_name, "공장서류": tag} for line in plan.lines]
    append_record_csv(Path(data) / SHIP_FILE, SHIP_COLUMNS, SHIP_REQUIRED, rows)


def excel_available() -> bool:
    """이 PC 에 엑셀(데스크톱 앱)과 PowerShell 이 있는가."""
    if sys.platform != "win32" or shutil.which("powershell") is None:
        return False
    import winreg
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Excel.Application\CLSID"))
        return True
    except OSError:
        return False


def _find_extraction(data: Path, source: str, print_: str = "") -> Path | None:
    """그 PDF 의 추출 JSON. 파일 이름이 아니라 안에 적힌 원본지문으로 찾는다(여럿이면 가장 나중 것).

    지문으로 못 찾으면 옛 이름(<PDF 이름>.json)을 본다.
    """
    folder = Path(data) / "추출"
    files = [path for path in folder.iterdir() if path.is_file() and path.suffix.lower() == ".json"]
    if print_:
        same = []
        for path in files:
            try:
                raw = json.loads(path.read_text(encoding="utf-8-sig"))
            except (OSError, ValueError):
                continue
            if isinstance(raw, dict) and raw.get("원본지문") == print_:
                same.append(path)
        if same:
            return max(same, key=lambda path: path.stat().st_mtime)
        return None
    wanted = unicodedata.normalize("NFC", f"{source}.json")
    for path in files:
        if unicodedata.normalize("NFC", path.name) == wanted:
            return path
    return None


def _close_enough(cell_value, expected: Decimal) -> bool:
    if isinstance(cell_value, bool) or not isinstance(cell_value, (int, float)):
        return False
    got = Decimal(repr(cell_value)) if isinstance(cell_value, float) else Decimal(cell_value)
    return abs(got - expected) <= abs(expected) * Decimal("1e-12")


def _verify(xlsx: Path, po_no: str, plan: CidnPlan) -> list[str]:
    """엑셀이 계산한 CI · DN 값이 프로그램이 계산한 값과 같은지."""
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    try:
        ci, dn = wb[CI_SHEET], wb[DN_SHEET]
        problems = []
        if ci["H3"].value != po_no:
            problems.append("CI 의 PO번호")
        for i, line in enumerate(plan.lines):
            r, d = CI_FIRST_ROW + i, DN_FIRST_ROW + i
            if str(ci.cell(r, 2).value) != line.part or str(dn.cell(d, 2).value) != line.part:
                problems.append(f"{line.no}번째 줄 품목코드")
            if not _close_enough(ci.cell(r, 8).value, line.qty) or not _close_enough(dn.cell(d, 10).value, line.qty):
                problems.append(f"{line.no}번째 줄 수량")
            if not _close_enough(ci.cell(r, 9).value, line.price) or not _close_enough(ci.cell(r, 10).value, line.amount):
                problems.append(f"{line.no}번째 줄 단가 · 금액")
        for addr, value, name in (("I29", plan.subtotal, "SubTotal"), ("I30", plan.vat, "VAT"), ("I31", plan.total, "Total")):
            if not _close_enough(ci[addr].value, value):
                problems.append(name)
        return problems
    finally:
        wb.close()


def load_po_extraction(data: Path, po_no: str, extraction: Path | None = None) -> Extraction:
    """처리한 PO 의 추출 JSON 을 읽는다(처리기록 → 추출 파일). extraction 을 알고 있으면 그것을 쓴다."""
    rows = success_by_po(data, po_no)
    if not rows:
        from workroom.records import similar_po_hint
        hint = similar_po_hint(data, po_no)
        raise CidnError(f"PO번호 {po_no} 로 처리된 기록이 없습니다. " + (hint or "먼저 PO 정리를 하세요"))
    if extraction is None or not Path(extraction).is_file():
        extraction = _find_extraction(data, rows[-1].get("원본파일", ""), rows[-1].get("원본지문", ""))
    if extraction is None:
        raise CidnError(f"PO {po_no} 의 추출 파일이 추출 폴더에 없습니다. 「PO번호 {po_no} 다시 처리해 줘」 뒤에 다시 하세요")
    ex = load_extraction(extraction)
    if isinstance(ex, Unreadable):
        raise CidnError(f"PO {po_no} 의 추출 파일을 쓸 수 없습니다")
    return ex


def run_excel_job(job: dict) -> tuple[bool, str]:
    """엑셀(PowerShell 스크립트)에 일을 시킨다. (성공 여부, 스크립트가 낸 글). 5분 안에 안 끝나면 (False, 안내 글)."""
    with tempfile.TemporaryDirectory() as tmp:
        job_file = Path(tmp) / "job.json"
        job_file.write_text(json.dumps(job, ensure_ascii=False), encoding="utf-8")
        try:
            done = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(SCRIPT),
                                   "-Job", str(job_file)], capture_output=True, timeout=300)
        except subprocess.TimeoutExpired:
            return False, ("엑셀이 5분 안에 끝나지 않았습니다. 엑셀에 정품 인증 · 처음 실행 · 보안 경고 같은 창이 떠 있는지 보고 "
                           "닫은 뒤 다시 하세요")
    text = (done.stdout or b"").decode("mbcs", "replace")
    if done.returncode != 0 and done.stderr:     # 스크립트가 엑셀을 켜기도 전에 멈추면(보안 정책 · 엑셀 등록 문제) 이유는 stderr 에만 있다
        text += " " + done.stderr.decode("mbcs", "replace")
    return done.returncode == 0, text


def sync_hint(po_no: str) -> str:
    return (f"{ACCUM_FILE} 를 닫은 뒤 `ledger-sync {po_no}` 를 실행하면 출하기록대로 다시 맞춥니다"
            "(다음에 이 PO 의 CI · DN 을 만들거나 취소할 때도 저절로 맞춰집니다)")


def round_stem(file_name: str, po_no: str, round_no: int) -> str:
    """그 회차 고객 CI · DN 파일 이름(확장자 없이). 1회차는 CIDN_<PO>, 2회차부터 CIDN_<PO>_<회차>."""
    base = file_name.format(PO번호=safe_name(po_no))
    return Path(base).stem + ("" if round_no == 1 else f"_{round_no}")


def _unfinished_plan(data: Path, ex: Extraction, shipped: dict[str, Decimal], last: int,
                     quantities: "dict[str, Decimal] | None", vat: Decimal, now: datetime) -> "CidnPlan | None":
    """사용자가 같은 cidn 을 다시 말했을 때: 마지막 회차가 출하기록에는 있는데 PO누적에는 아직 안 들어갔고(앞 실행이 중간에 꺼짐)
    그 회차의 품목 · 수량이 이번에 만들려는 것과 같으면 그 회차의 계획. 아니면 None(새 회차를 만든다).

    공장 서류로 만든 회차(factory-apply 가 마무리), PO누적을 읽을 수 없거나 이미 그 회차를 담고 있으면 None.
    """
    from workroom.po_ledger import read_ledger
    last_rows = [r for r in _ship_rows(data) if r.get("PO번호") == ex.po_no and _round(r) == last]
    if not last_rows or any(r.get("공장서류") for r in last_rows):
        return None
    last_qty: dict[str, Decimal] = {}
    for r in last_rows:
        key = part_key(r.get("파트넘버", ""))
        last_qty[key] = exact(lambda: last_qty.get(key, Decimal(0)) + Decimal(r.get("수량", "0") or "0"))
    before = dict(shipped)                               # 그 회차 전의 출하
    for key, qty in last_qty.items():
        before[key] = exact(lambda: before.get(key, Decimal(0)) - qty)
    try:
        ledger = {part_key(row.part): row.shipped for row in read_ledger(data) if row.po_no == ex.po_no}
        again = build_plan(ex, before, quantities, vat)
    except Exception:
        return None
    if not ledger or any(ledger.get(key) != before.get(key, Decimal(0)) for key in last_qty):
        return None                                      # PO누적이 이미 그 회차를 담고 있다 = 앞 실행은 끝났다
    want = {part_key(line.part): line.qty for line in again.lines}
    if want == last_qty:
        return again
    # PO누적만 낡은 것(앞 회차는 끝났는데 PO누적을 못 고침)인지, 회차를 기록하다 끊긴 것인지는 그 회차의 CI 파일로 가린다(H1-4)
    state = round_file_state(data, last_rows)
    if state == HALF:
        raise CidnError(half_round_text(ex.po_no, last))
    if state == UNKNOWN and last_qty.items() <= want.items():
        raise CidnError(unsure_round_text(ex.po_no, last))
    if state == SAME:
        try:
            resync_po(data, now, ex.po_no)    # 끝난 회차다. 낡은 PO누적만 출하기록대로 맞추고 이번 요청은 새 회차로
        except Exception:
            pass                                         # 새 회차를 만든 뒤 다시 맞춘다(실패하면 그때 알린다)
    return None


SAME, HALF, UNKNOWN = "같음", "반쪽", "모름"
_TAIL = "이번 출하 전체를 다시 말해 주세요"


def round_lines_in_file(xlsx: Path) -> "dict[str, Decimal] | None":
    """만든 고객 CI · DN 엑셀의 입력 시트(Customer PO) 9행부터의 품목코드 → 수량. 읽을 수 없으면 None."""
    try:
        wb = openpyxl.load_workbook(xlsx, read_only=True)
    except Exception:
        return None
    try:
        if PO_SHEET not in wb.sheetnames:
            return None
        ws = wb[PO_SHEET]
        found: dict[str, Decimal] = {}
        for row in ws.iter_rows(min_row=PO_FIRST_ROW, max_row=PO_FIRST_ROW + 15, min_col=2, max_col=7, values_only=True):
            part, qty = row[0], row[5]
            if part in (None, ""):
                break
            key = part_key(part)
            found[key] = exact(lambda: found.get(key, Decimal(0)) + Decimal(str(qty)))
        return found
    except Exception:
        return None
    finally:
        wb.close()


def round_file_state(data: Path, rows: list[dict]) -> str:
    """한 회차의 출하기록 줄들과 그 회차 CI 파일의 품목 · 수량을 견준다. SAME(끝난 회차) · HALF(파일에만 있는 품목 · 수량이 있음,
    기록하다 끊김) · UNKNOWN(파일이 없거나 읽을 수 없음, 또는 기록에만 있는 품목)."""
    names = {r.get("파일", "") for r in rows}
    if len(names) != 1 or not next(iter(names)):
        return UNKNOWN
    recorded: dict[str, Decimal] = {}
    for r in rows:
        key = part_key(r.get("파트넘버", ""))
        recorded[key] = exact(lambda: recorded.get(key, Decimal(0)) + Decimal(r.get("수량", "0") or "0"))
    in_file = round_lines_in_file(made_path(Path(data), next(iter(names))))
    if not in_file:
        return UNKNOWN
    if in_file == recorded:
        return SAME
    if recorded.items() <= in_file.items():
        return HALF
    return UNKNOWN


def half_round_text(po_no: str, round_no: int, tail: str = _TAIL) -> str:
    """서류는 만들었는데 출하기록에는 그 회차의 일부 품목만 남은 회차(기록하다 꺼짐) 안내. 남은 품목만 다시 내면 서류와 이중이 된다."""
    return (f"PO {po_no} 의 {round_no}회차는 서류와 기록이 맞지 않습니다(CI · DN 을 만든 뒤 출하기록에 일부 품목만 남고 멈춤). "
            f"새로 만들지 않았습니다. 「PO {po_no} CI DN 취소해 줘」(cidn-cancel {po_no})로 이 회차를 지운 뒤, {tail}")


def unreadable_round_text(po_no: str, round_no: int, xlsx: Path) -> str:
    """factory-apply: 공장 서류로 만든 회차의 기록이 이번 계획의 일부뿐인데 그 회차 CI 파일을 읽지 못할 때(PO누적과는 상관없다)."""
    return (f"PO {po_no} 의 {round_no}회차 CI 파일({xlsx})을 읽지 못해, 그 회차가 끝까지 만들어졌는지 알 수 없습니다. "
            f"파일이 지워졌거나 열 수 없으면 「PO {po_no} CI DN 취소해 줘」(cidn-cancel {po_no})로 그 회차를 지운 뒤 "
            "이 공장 서류를 다시 넣어 주세요")


def unsure_round_text(po_no: str, round_no: int, tail: str = _TAIL) -> str:
    """마지막 회차가 PO누적에 안 들어갔는데 그 회차 파일을 읽지 못해 끝난 회차인지 알 수 없을 때의 안내."""
    return (f"PO {po_no} 의 {round_no}회차가 {ACCUM_FILE} 에 아직 들어가지 않았는데, 그 회차 CI 파일을 읽지 못해 끝난 회차인지 알 수 없어 "
            f"새로 만들지 않았습니다. 방금 끝난 회차가 맞다면 `ledger-sync {po_no}` 뒤 다시 말해 주세요. 중간에 꺼졌던 회차면 "
            f"「PO {po_no} CI DN 취소해 줘」(cidn-cancel {po_no})로 이 회차를 지운 뒤, {tail}")


def _set_aside_orphans(data: Path, now: datetime, paths: list[Path]) -> list[str]:
    """출하기록에 없는 회차 이름의 파일(앞 실행이 엑셀 작업 뒤 기록 전에 꺼져 남은 것)을 백업 폴더로 옮긴다. 옮긴 이름들."""
    taken: dict[str, dict] = {}
    for r in _ship_rows(data):
        if r.get("파일"):
            taken.setdefault(Path(r["파일"]).stem, r)
    moved = []
    for path in paths:
        owner = taken.get(path.stem) if path.exists() else None
        if owner is not None:     # 다른 PO(이름이 같게 바뀌는 PO번호)의 출하기록이 가리키는 파일이다
            raise CidnError(f"같은 이름의 파일이 이미 있습니다: {path} — 출하기록의 PO {owner.get('PO번호', '')} "
                            f"{owner.get('회차', '')}회차 파일({owner.get('파일', '')})입니다. 다른 PO 의 서류이므로 옮기지 않았습니다. "
                            "PO번호를 확인하고, 이 PO 의 것이 아니면 대표에게 알려 주세요")
        if path.exists():
            if is_locked(path):
                raise CidnError(f"{path.name} 가 열려 있습니다. 닫고 다시 하세요")
            backup_copy(path, data / "백업", now)
            path.unlink()
            moved.append(path.name)
    return moved


def _finish_round(data: Path, now: datetime, ex: Extraction, plan: CidnPlan, round_no: int, file_name: str) -> CidnResult:
    """앞 실행이 출하기록까지 쓰고 꺼진 회차를 마무리한다(PO누적만 다시 맞춤). 새 회차는 만들지 않는다."""
    stem = round_stem(file_name, ex.po_no, round_no)
    xlsx, pdf = made_path(data, f"{stem}.xlsx"), made_path(data, f"{stem}.pdf")
    notes = [f"앞서 같은 출하로 만들다 중간에 멈춘 {round_no}회차가 있어 새로 만들지 않고 그 회차를 마무리했습니다"
             f"({ACCUM_FILE} 출하 · 남은 수량을 출하기록대로 맞춤). 정말 한 번 더 출하했으면 다시 말해 주세요"]
    missing = [p.name for p in (xlsx, pdf) if not p.exists()]
    if missing:
        notes.append(f"그 회차 파일 {', '.join(missing)} 이 Factory CIDN출력 폴더에 없습니다. 「CI DN 취소해 줘」 뒤 다시 만드세요")
    try:
        resync_po(data, now, ex.po_no, refresh={part_key(line.part) for line in plan.lines})
    except Exception as e:
        notes.append(f"{ACCUM_FILE} 의 출하 · 남은 수량을 고치지 못했습니다({e}). {sync_hint(ex.po_no)}")
    return CidnResult(xlsx, pdf, plan, round_no, notes)


def _need_ledger_rows(data: Path, po_no: str) -> None:
    """첫 회차를 만들기 전: PO누적이 있는데 그 PO 의 줄이 없으면 만들지 않는다(검증5).

    「다시 처리」가 PO누적 줄을 뺀 뒤 꺼졌는데 CI · DN 을 먼저 만들면, 출하가 어디에도 맞춰지지 않은 채 남는다.
    PO누적 파일 자체가 없으면(PO누적 이전에 쓰던 자료 폴더) 막지 않는다.
    """
    from workroom.po_ledger import LedgerError, read_ledger
    if not ledger_path(data).exists():
        return
    try:
        rows = read_ledger(data)
    except LedgerError as e:
        raise CidnError(f"{e}(아무것도 만들지 않았습니다)") from None
    if not any(row.po_no == po_no for row in rows):
        raise CidnError(f"{ACCUM_FILE} 에 PO {po_no} 의 줄이 없어 CI · DN 을 만들지 않았습니다. 「다시 처리」가 중간에 멈췄을 수 있습니다. "
                        f"「PO번호 {po_no} 다시 처리해 줘」 다음에 「PO 정리해 줘」를 한 뒤 다시 말씀해 주세요")


def make_cidn(repo: Path, po_no: str, quantities: dict[str, Decimal] | None, now: datetime,
              extraction: Path | None = None, sync_ledger: bool = True, factory_prints: "list[str] | tuple" = ()) -> CidnResult:
    """extraction: 방금 처리한 추출 JSON 을 알고 있으면 그것을 쓴다(없으면 추출 폴더에서 찾는다).

    sync_ledger: 만든 뒤 PO누적의 출하 · 남은 수량을 출하기록대로 다시 맞춘다(factory-apply 는 스스로 맞추므로 끈다).
    factory_prints: 이 회차를 만든 공장 서류 지문들(출하기록 「공장서류」 칸에 남긴다. factory-apply 만 준다).
    """
    data = data_folder(repo)
    if sync_ledger and is_locked(ledger_path(data)):
        raise CidnError(f"{ACCUM_FILE} 가 엑셀에 열려 있습니다. 닫고 다시 하세요(아무것도 만들지 않았습니다)")
    try:                                # 누적 파일이 열려 있으면 서류도 만들지 않는다(누적과 서류가 늘 맞게 — 대표 결정 2026-12-02)
        check_writable(data, FACTORY)
    except AccumError as e:
        raise CidnError(f"{e}(아무것도 만들지 않았습니다)") from None
    settings = load_settings(data)
    ex = load_po_extraction(data, po_no, extraction)
    template = data / settings.cidn.template
    if not template.is_file():
        raise CidnError(f"CI · DN 양식이 없습니다: {template}. 회사 양식 엑셀을 이 이름으로 넣어 주세요")
    if not excel_available():
        raise CidnError("이 PC 에 엑셀이 없어 CI · DN 을 만들 수 없습니다")

    bad = ship_mismatch(_ship_rows(data), po_no, {part_key(line.part) for line in ex.lines})
    if bad:
        raise CidnError(ship_mismatch_text(bad))
    shipped, rounds = shipped_so_far(data, po_no)
    before = earlier(data, po_no)          # 보관 서류 읽기가 넣은 PO: 출하기록에 없는 예전 출하분도 이미 나간 것이다(설계 26.3)
    try:
        before.check(po_no, [line.part for line in ex.lines])
    except EarlierError as e:
        raise CidnError(str(e)) from None
    for key, part in {part_key(line.part): line.part for line in ex.lines}.items():
        if before.qty(part) > 0:
            shipped[key] = exact(lambda: shipped.get(key, Decimal(0)) + before.qty(part))
    if sync_ledger and not rounds:
        _need_ledger_rows(data, ex.po_no)
    if sync_ledger and rounds:                          # 같은 말을 다시 했는데 앞 실행이 중간에 꺼졌으면 새로 만들지 않고 마무리
        again = _unfinished_plan(data, ex, shipped, rounds, quantities, settings.cidn.vat, now)
        if again is not None:
            return _finish_round(data, now, ex, again, rounds, settings.cidn.file_name)
    plan = build_plan(ex, shipped, quantities, settings.cidn.vat)
    round_no = rounds + 1
    try:                                # 출하기록에 없는 회차의 누적 줄(앞 실행이 누적까지 쓰고 꺼짐)은 남기지 않는다(검토 12-02)
        remove_above(data, FACTORY, now, po_no, rounds)
    except AccumError as e:
        raise CidnError(f"{e}(아무것도 만들지 않았습니다)") from None
    stem = round_stem(settings.cidn.file_name, po_no, round_no)
    xlsx, pdf = data / CIDN_OUT / f"{stem}.xlsx", data / CIDN_OUT / f"{stem}.pdf"
    if is_locked(data / SHIP_FILE):
        raise CidnError(f"{SHIP_FILE} 가 엑셀에 열려 있습니다. 닫고 다시 하세요")
    # 이 회차는 출하기록에 없다. 같은 이름 파일은 앞 실행이 엑셀 작업 뒤 기록 전에 꺼져 남은 것이므로 백업으로 옮기고 다시 만든다
    moved = _set_aside_orphans(data, now, [xlsx, pdf])

    address, notes = resolve_address(data, template, ex)
    notes = list(plan.notes) + notes
    if moved:
        notes.append(f"앞서 중간에 멈춰 출하기록 없이 남은 파일({', '.join(moved)})을 백업 폴더로 옮기고 다시 만들었습니다")

    render(template, xlsx, pdf, plan, ex, address, notes)
    try:                                # 누적 → 출하기록 순서: 사이에 꺼져도 다시 만들면 같은 회차의 줄을 바꿔 쓴다
        rows = accum_rows(data, ex, plan, round_no, xlsx.name, now)
        add_rows(data, FACTORY, now, rows)
    except AccumError as e:
        for path in (xlsx, pdf):
            path.unlink(missing_ok=True)
        raise CidnError(f"{e}(만든 CI · DN 파일을 지웠습니다. 아무것도 남기지 않았습니다)") from None
    notes.append(f"{FACTORY.file} 에 {len(rows)}줄을 더했습니다")
    if (money := currency_note(ex)):
        notes.append(money)
    _append_shipments(data, now, ex.po_no, round_no, plan, xlsx.name, factory_prints)
    try:     # 서류와 출하기록은 이미 남았다. 실행기록을 못 써도 실패로 하지 않는다(실패로 알리면 다시 만들어 회차가 겹친다)
        with open(data / RUN_LOG, "ab") as f:
            new = f.tell() == 0
            f.write((b"\xef\xbb\xbf" if new else b"")
                    + f"{now:%Y-%m-%d %H:%M:%S} CIDN {ex.po_no} {round_no}회차 {xlsx.name}\r\n".encode("utf-8"))
    except OSError as e:
        notes.append(f"CI · DN 은 만들고 출하기록에도 남겼지만 {RUN_LOG} 에 적지 못했습니다({e}). 이 회차를 다시 만들지 마세요")
    if sync_ledger:
        try:
            resync_po(data, now, ex.po_no, refresh={part_key(line.part) for line in plan.lines})
        except Exception as e:      # 서류와 출하기록은 이미 남았다. PO누적만 나중에 다시 맞추면 된다
            notes.append(f"CI · DN 은 만들었지만 {ACCUM_FILE} 의 출하 · 남은 수량을 고치지 못했습니다({e}). {sync_hint(ex.po_no)}")
    return CidnResult(xlsx, pdf, plan, round_no, notes)


def render(template: Path, xlsx: Path, pdf: Path, plan: CidnPlan, ex: Extraction, address: "str | None", notes: list[str]) -> None:
    """회사 양식을 복사해 엑셀로 채우고 PDF 를 만든다. 계산이 맞지 않거나 실패하면 만든 파일을 지우고 CidnError. 알림은 notes 에 더한다."""
    xlsx.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template, xlsx)
    job = {"xlsx": str(xlsx), "pdf": str(pdf), "pdf_sheets": [CI_SHEET, DN_SHEET],
           "ops": fill_operations(plan, ex.po_no, address)}
    ok, output = run_excel_job(job)
    failed = not ok
    detail = output.strip()[-300:]
    cleared = [line.split(":", 1)[1].strip() for line in output.splitlines() if line.startswith("CLEARED:")]
    circular = [line.split(":", 1)[1].strip() for line in output.splitlines() if line.startswith("CIRCULAR:")]
    if cleared:
        notes.append(f"양식의 인쇄 영역 밖에 남아 있던 순환 참조 칸({', '.join(cleared)})을 이 파일에서 지웠습니다"
                     "(엑셀을 열 때 경고가 뜨던 원인). 양식 원본에서도 그 칸을 지우면 이 알림이 사라집니다")
    if circular:
        notes.append(f"양식의 문서 안에 순환 참조 칸({', '.join(circular)})이 있어 엑셀을 열 때 경고가 뜹니다. "
                     "프로그램이 지우지 않았으니 양식에서 직접 고치세요")
    problems = [] if failed else _verify(xlsx, ex.po_no, plan)
    if failed or problems or not pdf.exists():
        held = []
        for path in (xlsx, pdf):
            try:
                path.unlink(missing_ok=True)
            except PermissionError:                  # 멈춘 엑셀이 파일을 잡고 있다(다음에 같은 말을 하면 백업으로 옮기고 다시 만든다)
                held.append(path.name)
        if held:
            raise CidnError(f"엑셀로 양식을 채우지 못했습니다: {detail}. 반쯤 만든 파일({', '.join(held)})을 엑셀이 잡고 있어 지우지 "
                            "못했습니다. 엑셀을 모두 닫은 뒤(안 닫히면 PC 를 다시 시작) 같은 말을 다시 하면 그 파일은 백업 폴더로 "
                            "옮기고 다시 만듭니다")
        if failed:
            raise CidnError(f"엑셀로 양식을 채우지 못했습니다: {detail}")
        raise CidnError("엑셀이 계산한 값이 프로그램 계산과 달라 파일을 지웠습니다(양식이 바뀌었을 수 있음): "
                        + (", ".join(problems) or "PDF 가 만들어지지 않음"))


def accum_rows(data: Path, ex: Extraction, plan: CidnPlan, round_no: "int | None", file_name: str, now: datetime) -> list[AccumRow]:
    """만든 서류의 품목마다 누적 파일 한 줄. 고객은 고객표의 약칭(없으면 PO 의 고객 이름), 날짜는 만든 날."""
    from workroom.customers import CUSTOMER_FILE, load_customers, short_name, similar_name
    try:
        table = Path(data) / CUSTOMER_FILE
        short = short_name(load_customers(table), ex.customer)
        english = " ".join(ex.extra.get("고객영문명", "").split())
        if short and similar_name(table, ex.customer, english) is not None:
            short = None                # 짧은 글자에만 맞은 다른 회사일 수 있다 — 그 약칭을 쓰지 않는다(CI · DN 주소와 같은 판단)
    except Exception:
        short = None
    short = short or planned_short(ex)
    return [AccumRow(now.date(), short or ex.customer, ex.po_no, round_no, line.part, line.desc, line.qty, line.price, line.amount, file_name)
            for line in plan.lines]


def currency_note(ex: Extraction) -> "str | None":
    """고객 통화는 원화가 기본이다. 다른 통화의 PO 면 누적 파일의 금액을 원화와 섞어 더하지 않게 알린다."""
    code = (ex.currency or "").strip().upper()
    if code and code not in ("KRW", "WON", "원", "₩"):
        return f"이 PO 의 통화는 {ex.currency} 입니다(원화가 아님). 누적 파일의 금액을 원화 금액과 섞어 더하지 마세요"
    return None


def _ship_rows(data: Path) -> list[dict]:
    """출하기록의 줄들. 없으면 빈 목록, 망가졌으면(0바이트 · 머리글 없음 · 잘림) RecordFileError.

    공장서류 칸의 지문이 64자리가 아니면(마지막 칸이 쓰다 잘림) 그 지문으로 앞 실행을 알아볼 수 없으므로 역시 멈춘다.
    """
    path = Path(data) / SHIP_FILE
    rows = read_record_csv(path, SHIP_REQUIRED)
    for row in rows:
        for token in (row.get("공장서류") or "").split():
            if len(token) != 64 or any(c not in "0123456789abcdef" for c in token):
                raise broken_record(path, "공장서류 칸의 지문이 잘렸습니다")
    return rows


def _files_of(data: Path, rows: list[dict]) -> list[Path]:
    """출하기록 줄에 적힌 CI · DN 엑셀과 그 PDF."""
    files: list[Path] = []
    for row in rows:
        name = row.get("파일", "")
        if not name:
            continue
        for folder in (CIDN_OUT, CIDN_LEGACY, OLD_OUT):   # 새 폴더 먼저, 예전 CIDN출력 · 옛 출력 폴더에 만든 옛 결과도 찾는다
            for path in (Path(data) / folder / name, Path(data) / folder / (Path(name).stem + ".pdf")):
                if path not in files and (folder == CIDN_OUT or path.exists()):
                    files.append(path)
        if name.startswith("CIDN_"):                  # 같은 회차의 고객 PL(PL_… 엑셀과 PDF)이 있으면 함께
            for suffix in (".xlsx", ".pdf"):
                for folder in (CIDN_OUT, CIDN_LEGACY):
                    pl = Path(data) / folder / ("PL_" + Path(name).stem[len("CIDN_"):] + suffix)
                    if pl.exists() and pl not in files:
                        files.append(pl)
    return files


def has_shipments(data: Path, po_no: str) -> bool:
    """출하기록에 그 PO 의 줄이 있는가(CI · DN 을 한 번이라도 만들고 취소하지 않았나)."""
    return any(r.get("PO번호") == po_no for r in _ship_rows(data))


def shipment_files(data: Path, po_no: str) -> list[Path]:
    """그 PO 로 만든 CI · DN 파일들(출하기록 기준)."""
    return _files_of(data, [r for r in _ship_rows(data) if r.get("PO번호") == po_no])


def _cancel_logged(data: Path, po_no: str, round_no: int) -> bool:
    """실행기록에서 그 회차를 마지막으로 만든 뒤에 이미 「CIDN취소」 줄이 있는가(취소하다 꺼진 뒤 다시 할 때)."""
    try:
        text = (Path(data) / RUN_LOG).read_bytes().decode("utf-8-sig", "replace")
    except OSError:
        return False
    made, cancel = f"CIDN {po_no} {round_no}회차 ", f"CIDN취소 {po_no} {round_no}회차"
    logged = False
    for line in text.splitlines():
        rest = line.split(" ", 2)[2] if line.count(" ") >= 2 else ""
        if rest.startswith(made):
            logged = False
        elif rest.strip() == cancel:
            logged = True
    return logged


def cancel_last_cidn(repo: Path, po_no: str, now: datetime) -> str:
    """그 PO 의 마지막 회차 CI · DN 을 없던 일로 한다(파일을 지우고 출하기록에서 그 회차를 뺌). 주소를 고쳐 다시 만들 때 쓴다.

    순서(검증2 F4): 파일 지우기 → PO누적 → 공장서류기록 「다시 처리」 → 맨 마지막에 출하기록(임시 파일 + 교체).
    중간에 꺼져도 출하기록에는 그 회차가 남아 있으므로, 같은 명령을 다시 하면 같은 회차의 취소를 마저 끝낸다.
    """
    data = data_folder(repo)
    path = data / SHIP_FILE
    rows = _ship_rows(data)
    mine = [r for r in rows if r.get("PO번호") == po_no]
    if not mine:
        raise CidnError(f"PO번호 {po_no} 의 출하 기록이 없습니다")
    last = max(_round(r) for r in mine)
    gone = [r for r in mine if _round(r) == last]
    kept_rows = [r for r in rows if not (r.get("PO번호") == po_no and _round(r) == last)]
    files = set(_files_of(data, gone))
    from workroom.factory_docs import FACTORY_RECORD, read_records, reopen_round     # factory_docs 가 이 모듈을 부르므로 여기서
    tag = f"{po_no}:{last}"
    for rec in read_records(data):                 # 이 회차를 만든 공장 PL 마다의 고객 PL(PL_<PO>_<번호>, 24.11)
        if rec.get("종류") == "PL" and rec.get("번호") and tag in [t.strip() for t in rec.get("회차", "").split(",")]:
            for suffix in (".xlsx", ".pdf"):
                for folder in (CIDN_OUT, CIDN_LEGACY):
                    pl = data / folder / f"PL_{safe_name(po_no)}_{safe_name(rec['번호'])}{suffix}"
                    if pl.exists():
                        files.add(pl)
    locked = [p.name for p in list(files) + [path, ledger_path(data), data / FACTORY_RECORD] if is_locked(p)]
    if locked:
        raise CidnError(f"열려 있는 파일이 있어 취소하지 못했습니다: {', '.join(sorted(locked))}. 닫고 다시 하세요")
    try:                                # 누적을 먼저 고친다 — 못 고치면 아무것도 지우지 않은 채 멈춘다(검토 12-02)
        check_writable(data, FACTORY)
        stray = stray_rows(data, FACTORY, po_no, last)       # 출하기록에 없는 회차(만들다 멈춤)의 줄
        orphans = [p for name in dict.fromkeys(r.file for r in stray) if name
                   for p in (made_path(data, name), made_path(data, name).with_suffix(".pdf")) if p.exists()]
        held = [p.name for p in orphans if is_locked(p)]
        if held:
            raise CidnError(f"열려 있는 파일이 있어 취소하지 못했습니다: {', '.join(sorted(held))}. 닫고 다시 하세요")
        taken = remove_rows(data, FACTORY, now, po_no, last)  # 예전에 만든 회차는 누적에 없다(뺄 것이 없으면 0)
        taken += remove_above(data, FACTORY, now, po_no, last)
    except AccumError as e:
        raise CidnError(f"{e}(취소하지 않았습니다)") from None
    backup_copy(path, data / "백업", now)
    for file in sorted(files):
        file.unlink(missing_ok=True)
    for file in orphans:                # 만들다 멈춘 회차가 남긴 파일은 백업 폴더로
        backup_copy(file, data / "백업", now)
        file.unlink(missing_ok=True)
    lines = [f"PO {po_no} 의 {last}회차 CI · DN 을 취소했습니다(파일을 지우고 출하기록에서 뺌, 출하기록 백업: 백업 폴더). "
             "이제 다시 만들 수 있습니다"]
    if taken:
        lines.append(f"{FACTORY.file} 에서 {taken}줄을 뺐습니다")
    try:     # 출하기록은 아직 그대로이므로 이 회차를 뺀 출하로 맞춘다
        if resync_po(data, now, po_no, refresh={part_key(r.get("파트넘버", "")) for r in gone}, ship_rows=kept_rows):
            lines.append(f"{ACCUM_FILE} 의 출하 · 남은 수량도 출하기록대로 고쳤습니다")
    except Exception as e:
        lines.append(f"{ACCUM_FILE} 의 출하 · 남은 수량은 고치지 못했습니다({e}). {sync_hint(po_no)}")
    remaining = {(r.get("PO번호", ""), _round(r)) for r in kept_rows}
    reopened, kept = reopen_round(data, now, po_no, last, remaining)
    if reopened:
        lines.append(f"이 회차를 만든 공장 서류 {len(reopened)}개({', '.join(reopened)})를 다시 처리할 수 있게 되돌렸습니다. "
                     "「공장 CI 왔어」로 다시 넣으면 고객 CI · DN(과 PL)을 다시 만듭니다")
    lines.extend(kept)
    try:
        if not _cancel_logged(data, po_no, last):       # 앞 실행이 실행기록까지 쓰고 꺼졌으면 다시 쓰지 않는다
            with open(data / RUN_LOG, "ab") as f:
                new = f.tell() == 0
                f.write((BOM if new else b"") + f"{now:%Y-%m-%d %H:%M:%S} CIDN취소 {po_no} {last}회차\r\n".encode("utf-8"))
    except OSError:
        pass                                         # 실행기록은 덤이다. 못 써도 취소는 마저 한다
    rewrite_record_csv(path, SHIP_COLUMNS, kept_rows)  # 마지막: 이것이 끝나야 「취소함」. 그 전에 꺼지면 다시 하면 이어서 한다
    return ". ".join(line.rstrip(".") for line in lines) + "."
