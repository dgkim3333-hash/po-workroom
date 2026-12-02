"""keyin-paste: 키인 파일의 품목마다 품목코드 · 공장코드 · 사양 코드를 한 줄씩 적어 낸다.

회사 주문 화면에 사용자가 손으로 붙여 넣을 값이다. Claude 는 이 출력의 값을 글자 그대로 복사 상자에 옮긴다(스킬 keyin-paste).
키인 파일은 읽기만 한다(고치지 않고, 잠금 · 사본도 만들지 않는다).
"""
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path

from workroom.excel_out import FEE_DESC
from workroom.keyin import (DESC, FACTORY, FIRST_ROW, KEYIN_SHEET, MISSING, PART, QTY, SPEC, TOTAL_LABEL, KeyinError,
                            _columns, _load)

NONE = "없음"
HOW_TO_FIND = "「공장코드 사이트에서 찾아 줘」 · 「공장코드 캡처로 찾을게」"


@dataclass
class PasteLine:
    no: str
    part: str
    factory: str   # 공장코드 없음이면 빈 글자
    spec: str
    desc: str
    qty: str


@dataclass
class PasteFile:
    name: str
    po_no: str
    customer: str
    lines: list[PasteLine]
    mtime: int = 0


def _text(value) -> str:
    return "" if value is None else str(value).strip()


def _qty(value) -> str:
    try:
        return format(Decimal(str(value)).normalize(), "f")
    except Exception:
        return _text(value)


def read_paste(path: Path) -> PasteFile:
    """키인 파일에서 PO번호 · 고객 · 품목 줄(줄 번호 · 세 코드 · 품명 · 수량)을 읽는다."""
    wb = _load(path, KeyinError, data_only=True)
    try:
        ws = wb[KEYIN_SHEET]
        at = _columns(ws, path)
        lines: list[PasteLine] = []
        r = FIRST_ROW
        while ws.cell(r, 1).value not in (FEE_DESC, TOTAL_LABEL, None):
            factory = _text(ws.cell(r, at[FACTORY]).value)
            lines.append(PasteLine(_text(ws.cell(r, 1).value), _text(ws.cell(r, at[PART]).value),
                                   "" if factory == MISSING else factory, _text(ws.cell(r, at[SPEC]).value),
                                   _text(ws.cell(r, at[DESC]).value) if DESC in at else "",
                                   _qty(ws.cell(r, at[QTY]).value)))
            r += 1
        return PasteFile(Path(path).name, _text(ws["B2"].value), _text(ws["B3"].value), lines)
    finally:
        wb.close()


SHOW = 5   # 「다른 키인 파일」 · 「있는 PO」 에 보여 줄 수(나머지는 「외 n개」)


def short_list(names: list[str]) -> str:
    return ", ".join(names[:SHOW]) + (f" 외 {len(names) - SHOW}개" if len(names) > SHOW else "")


def keyin_files(folder: Path, done: "dict[str, str] | None" = None) -> tuple[list[PasteFile], list[str]]:
    """(읽은 키인 파일들 · 읽지 못한 파일 이름들). 가장 최근에 정리한 PO 가 맨 앞.

    done 은 po_key(PO번호) → 마지막으로 정리한 때(처리기록의 「처리일시」 글자). 「새 TP 왔어」 · 공장코드 넣기가 옛 PO 의
    키인 파일을 다시 저장하므로 파일을 고친 시각만으로는 「방금 정리한 PO」를 알 수 없다. 기록이 없는 파일은 고친 시각으로 견준다.
    """
    from workroom.records import po_key
    done = done or {}
    found: list[PasteFile] = []
    unreadable: list[str] = []
    for path in (sorted(folder.glob("키인_*.xlsx")) if folder.is_dir() else []):
        try:
            one = read_paste(path)
            one.mtime = path.stat().st_mtime_ns
            found.append(one)
        except Exception:
            unreadable.append(path.name)
    found.sort(key=lambda f: (done.get(po_key(f.po_no), ""), f.mtime, f.name), reverse=True)
    return found, unreadable


def unreadable_note(unreadable: list[str]) -> str:
    return (f"읽지 못한 키인 파일 {len(unreadable)}개: {short_list(unreadable)} — 엑셀에 열려 있거나 망가졌을 수 있습니다")


def paste_lines(shown: PasteFile, others: list[str], unreadable: "list[str] | None" = None, table: "dict | None" = None) -> list[str]:
    """사용자에게 보일 줄들. 품목마다 머리 한 줄 + 값 세 줄(값이 없으면 「없음」)."""
    out = [f"키인 파일: {shown.name} | PO번호 {shown.po_no} | 고객 {shown.customer} | 품목 {len(shown.lines)}줄"]
    missing: list[str] = []
    for line in shown.lines:
        out.append(f"{line.no}번 | 수량 {line.qty} | {line.desc}")
        out.append(f"품목코드: {line.part or NONE}")          # 글 속에서는 한국어 짧은 이름(표의 칸 이름은 Item Code …)
        out.append(f"공장코드: {line.factory or NONE}")
        out.append(f"사양 코드: {line.spec or NONE}")
        if not line.factory:
            missing.append(f"{line.no}번 {line.part}")
    if missing:
        out.append(f"알림: 공장코드가 없는 품목 {len(missing)}줄({' · '.join(missing)}). 주문은 공장코드로 넣습니다 — "
                   f"먼저 공장코드를 찾아 넣으세요({HOW_TO_FIND}).")
    if table is not None:       # 키인 파일에 적힌 공장코드가 지금 공장코드표와 다르면 알린다(표에서 지운 가짜 코드가 주문 화면에 붙지 않게)
        from workroom.factory_codes import FACTORY_FILE, factory_for
        flat = lambda text: "".join(str(text or "").split()).upper()     # noqa: E731
        stray = []
        for line in shown.lines:
            entry = factory_for(table, line.part) if line.factory else None
            if line.factory and (entry is None or flat(entry.factory) != flat(line.factory)):
                stray.append(f"{line.no}번 {line.factory}" + (f"(표에는 {entry.factory})" if entry is not None else "(표에 없음)"))
        if stray:
            out.append(f"알림: 키인 파일의 공장코드가 지금 {FACTORY_FILE} 와 다릅니다 — {' · '.join(stray)}. 표에서 지운 코드일 수 있습니다. "
                       "붙여 넣기 전에 확인하고, 틀렸으면 「PO번호 ○○ 다시 처리해 줘」 뒤 「PO 정리해 줘」로 다시 만드세요.")
    if unreadable:
        out.append(f"알림: {unreadable_note(unreadable)}. 보여 드린 PO 가 맞는지 첫 줄의 PO번호를 확인하세요.")
    if others:
        out.append(f"다른 키인 파일: {short_list(others)} (보려면 keyin-paste <PO번호>)")
    return out
