"""고객 PO 만으로 만드는 고객 CI · DN(설계 「두 폴더」 2026-12-02 대표 결정).

회사 안에서 다른 계산에 쓰려는 서류다. 고객에게 나가는 공식 서류(cidn · factory-apply)와는 **서로 모르는 사이**:
- PO 전체 수량으로 한 장. `고객PO기반 CIDN출력` 에 만들고 `고객PO기반 CIDN누적.xlsx` 에 품목마다 한 줄을 더한다.
- PO누적 · 출하기록 · 처리기록을 읽지도 쓰지도 않는다. 마크업표도 보지 않는다(고객 PO 의 품목 · 수량 · 단가를 그대로 옮긴다).
- 같은 PO 파일로는 한 번만 만든다(`고객PO기반기록.csv`). 다시 만들 때는 again.
"""
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from workroom import cidn
from workroom.backup import backup_copy
from workroom.cidn_accum import PO_BASED, AccumError, add_rows, check_writable, remove_rows
from workroom.config import PO_CIDN_OUT, PO_IN, data_folder, load_settings
from workroom.excel_out import is_locked
from workroom.extraction import ExtractionError, Unreadable, load_extraction
from workroom.numbers import exact
from workroom.records import _inbox_file, append_record_csv, fingerprint, prepare_reading, read_record_csv, safe_name

RECORD_FILE = "고객PO기반기록.csv"
RECORD_COLUMNS = ["일시", "원본파일", "원본지문", "PO번호", "파일", "상태"]
REQUIRED = ["일시", "원본지문", "PO번호", "상태"]
MADE, CANCELLED, REPLACED = "만듦", "취소", "바뀜"
DONE, SKIP, CHECK, HOLD = "만듦", "건너뜀", "확인필요", "보류"


@dataclass
class Outcome:
    status: str
    po_no: str = ""
    lines: list[str] = field(default_factory=list)     # 화면에 보일 줄(사유 · 만든 파일 · 알림)


def _records(data: Path) -> list[dict]:
    return read_record_csv(Path(data) / RECORD_FILE, REQUIRED)


def _latest(data: Path) -> dict[str, dict]:
    latest: dict[str, dict] = {}
    for row in _records(data):
        latest[row.get("원본지문", "")] = row
    return latest


def _record(data: Path, now: datetime, source: str, print_: str, po_no: str, file: str, state: str) -> None:
    append_record_csv(Path(data) / RECORD_FILE, RECORD_COLUMNS, REQUIRED,
                      [{"일시": now.strftime("%Y-%m-%d %H:%M:%S"), "원본파일": source, "원본지문": print_, "PO번호": po_no, "파일": file,
                        "상태": state}])


def _paths(data: Path, po_no: str) -> tuple[Path, Path]:
    stem = f"CIDN_{safe_name(po_no)}"
    return Path(data) / PO_CIDN_OUT / f"{stem}.xlsx", Path(data) / PO_CIDN_OUT / f"{stem}.pdf"


def pending(data: Path) -> list[dict]:
    """PO입력 의 PDF 가운데 아직 고객PO기반 CI · DN 을 만들지 않은 것. 이미 읽어 둔 추출 JSON 이 있으면 그 자리를 알려 준다."""
    inbox = Path(data) / PO_IN
    if not inbox.is_dir():
        return []
    latest = _latest(data)
    rows, seen = [], set()
    for path in sorted(p for p in inbox.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"):
        print_ = fingerprint(path)
        if print_ in seen or latest.get(print_, {}).get("상태") in (MADE, REPLACED):
            continue
        seen.add(print_)
        copy, target = prepare_reading(data, path, print_)
        found = cidn._find_extraction(data, path.name, print_)
        ready = False
        if found is not None:
            try:
                ready = not isinstance(load_extraction(found), Unreadable)
            except ExtractionError:
                ready = False
        rows.append({"파일": str(path), "원본파일": path.name, "지문": print_, "읽을파일": str(copy),
                     "추출파일": str(found if ready else target), "읽은내용있음": ready})
    return rows


def _put_aside(data: Path, now: datetime, po_no: str) -> list[tuple[Path, Path]]:
    """그 PO 의 예전 고객PO기반 CI · DN 파일을 백업 폴더로 옮긴다. (백업 사본, 원래 자리)들.
    하나라도 열려 있으면 아무것도 옮기지 않고 CidnError."""
    files = [path for path in _paths(data, po_no) if path.exists()]
    held = [path.name for path in files if is_locked(path)]
    if held:
        raise cidn.CidnError(f"{', '.join(held)} 가 열려 있습니다. 닫고 다시 말씀해 주세요(아무것도 바꾸지 않았습니다)")
    moved = []
    for path in files:
        copy = backup_copy(path, Path(data) / "백업", now)
        path.unlink()
        moved.append((copy, path))
    return moved


def _put_back(moved: list[tuple[Path, Path]]) -> None:
    """옮겼던 예전 파일을 제자리에 되돌린다(다시 만들다 실패했을 때)."""
    import shutil
    for copy, path in moved:
        path.unlink(missing_ok=True)
        shutil.copy2(copy, path)
        copy.unlink(missing_ok=True)


def _names(moved: list[tuple[Path, Path]]) -> str:
    return ", ".join(path.name for _, path in moved)


def make(repo: Path, extraction: Path, now: datetime, again: bool = False) -> Outcome:
    """추출 JSON 하나로 고객PO기반 CI · DN 을 만든다."""
    data = data_folder(repo)
    try:
        ex = load_extraction(extraction)
    except ExtractionError as e:
        return Outcome(CHECK, lines=[f"사유: {e}"])
    if isinstance(ex, Unreadable):
        return Outcome(CHECK, lines=[f"사유: PO 를 읽지 못했습니다 — {ex.reason}"])
    if _inbox_file(data, ex.source, ex.fingerprint) is None:
        return Outcome(CHECK, ex.po_no, [f"사유: 이 읽은 내용의 원본({ex.source})이 {PO_IN} 폴더에 없거나 내용이 달라졌습니다. "
                                         "대기목록을 다시 보고 그 PDF 를 다시 읽어 주세요"])
    latest = _latest(data)
    xlsx, pdf = _paths(data, ex.po_no)
    mine = latest.get(ex.fingerprint, {})
    if mine.get("상태") == MADE and not again:
        return Outcome(SKIP, ex.po_no, [f"이미 만들었습니다: {mine.get('파일', xlsx.name)} ({mine.get('일시', '')[:10]}). "
                                        f"다시 만들려면 「PO번호 {ex.po_no} 고객PO기반 CIDN 다시 만들어 줘」라고 하세요"])
    others = [r for fp, r in latest.items() if fp != ex.fingerprint and r.get("상태") == MADE and r.get("PO번호") == ex.po_no]
    clash = [r for r in latest.values() if r.get("상태") == MADE and r.get("PO번호") != ex.po_no and r.get("파일") == xlsx.name
             and r.get("원본지문") != ex.fingerprint]
    if clash:      # 파일 이름에 못 쓰는 글자를 바꾸면 이름이 같아지는 다른 PO번호(A/1 · A:1): 서로의 서류를 밀어내지 않는다
        return Outcome(CHECK, ex.po_no, [f"사유: 다른 PO번호 {clash[-1].get('PO번호', '')} 의 서류와 파일 이름({xlsx.name})이 같아 만들지 않았습니다. "
                                         "두 PO번호를 확인하고 대표에게 알려 주세요"])
    was = mine.get("PO번호", "") if mine.get("상태") == MADE and mine.get("PO번호", "") != ex.po_no else ""   # 다시 읽어 PO번호가 바뀜
    if others and not again:
        return Outcome(CHECK, ex.po_no, [f"사유: 같은 PO번호 {ex.po_no} 로 다른 파일({others[-1].get('원본파일', '')})에서 이미 만들었습니다. "
                                         f"이 파일(수정본 등)로 바꾸려면 「PO번호 {ex.po_no} 고객PO기반 CIDN 다시 만들어 줘」라고 하세요"])
    try:
        check_writable(data, PO_BASED)
    except AccumError as e:
        return Outcome(HOLD, ex.po_no, [f"사유: {e}(아무것도 만들지 않았습니다)"])
    if is_locked(Path(data) / RECORD_FILE):
        return Outcome(HOLD, ex.po_no, [f"사유: {RECORD_FILE} 가 엑셀에 열려 있습니다. 닫고 다시 말씀해 주세요(아무것도 만들지 않았습니다)"])
    settings = load_settings(data)
    template = data / settings.cidn.template
    if not template.is_file():
        return Outcome(CHECK, ex.po_no, [f"사유: CI · DN 양식이 없습니다: {template}. 회사 양식 엑셀을 이 이름으로 넣어 주세요"])
    if not cidn.excel_available():
        return Outcome(CHECK, ex.po_no, ["사유: 이 PC 에 엑셀이 없어 CI · DN 을 만들 수 없습니다"])
    notes: list[str] = []
    moved: list[tuple[Path, Path]] = []
    kept = "예전 파일은 그대로 두었습니다"
    try:
        try:
            plan = cidn.build_plan(ex, {}, None, settings.cidn.vat)
        except cidn.CidnError as e:
            if "나눠서" in str(e):       # 고객PO기반은 PO 전체로 한 장이라 나눠 만들 수 없다
                raise cidn.CidnError(f"품목이 {len(ex.lines)}줄인데 CI · DN 양식은 {cidn.MAX_LINES}줄까지라 고객PO기반 CI · DN 을 "
                                     "만들 수 없습니다(PO 전체로 한 장만 만듭니다). 대표에게 알려 주세요") from None
            raise
        address, more = cidn.resolve_address(data, template, ex)
        moved = _put_aside(data, now, ex.po_no)
        if was:
            moved += _put_aside(data, now, was)
        if moved and not again and mine.get("상태") != MADE:
            notes.append(f"기록 없이 남아 있던 파일({_names(moved)})을 백업 폴더로 옮기고 만들었습니다")
        notes = list(plan.notes) + more + notes
        cidn.render(template, xlsx, pdf, plan, ex, address, notes)
    except cidn.CidnError as e:
        if moved:                        # 다시 만들다 실패: 예전 서류를 제자리에 되돌린다(누적 · 기록은 아직 바꾸지 않았다)
            for path in (xlsx, pdf):
                path.unlink(missing_ok=True)
            _put_back(moved)
            return Outcome(CHECK, ex.po_no, [f"사유: {e}", f"알림: {kept}({_names(moved)})"])
        return Outcome(CHECK, ex.po_no, [f"사유: {e}"])
    try:
        rows = cidn.accum_rows(data, ex, plan, None, xlsx.name, now)
        if was:
            remove_rows(data, PO_BASED, now, was)      # 다시 읽어 PO번호가 바뀌었다: 예전 번호의 줄을 뺀다
        add_rows(data, PO_BASED, now, rows)            # 같은 PO번호의 예전 줄은 바뀐다
    except AccumError as e:
        for path in (xlsx, pdf):
            path.unlink(missing_ok=True)
        _put_back(moved)
        return Outcome(HOLD, ex.po_no, [f"사유: {e}(만든 파일을 지웠습니다. {kept})" if moved
                                        else f"사유: {e}(만든 파일을 지웠습니다. 아무것도 남기지 않았습니다)"])
    if was:
        notes.append(f"전에는 PO번호 {was} 로 만들었습니다. 그 서류는 백업 폴더로 옮기고 누적 파일의 그 줄을 뺐습니다")
    for other in others:                               # 같은 PO번호의 먼저 파일은 이 파일로 바뀌었다
        _record(data, now, other.get("원본파일", ""), other.get("원본지문", ""), ex.po_no, xlsx.name, REPLACED)
    _record(data, now, ex.source, ex.fingerprint, ex.po_no, xlsx.name, MADE)
    lines = [f"만든 파일: {xlsx.name}, {pdf.name} ({PO_CIDN_OUT})",
             f"품목 {len(plan.lines)}줄 · 공급가액 {_money(plan.subtotal)} · 부가세 {_money(plan.vat)} · 합계 {_money(plan.total)}"]
    lines += [f"  {line.part} × {format(line.qty, 'f')}" for line in plan.lines]
    lines.append(f"알림: {PO_BASED.file} 에 {len(rows)}줄을 더했습니다")
    if again and (mine.get("상태") == MADE or others):
        lines.append("알림: 예전 파일을 백업 폴더로 옮기고 다시 만들었습니다(누적 파일의 예전 줄도 바꿨습니다)")
    written = exact(lambda: sum((line.amount for line in ex.lines), plan.subtotal * 0))
    if written != plan.subtotal:
        lines.append(f"알림: PO 에 적힌 품목 금액의 합({_money(written)})과 수량 × 단가의 합({_money(plan.subtotal)})이 다릅니다. "
                     "PO 를 다시 확인하세요")
    if (money := cidn.currency_note(ex)):
        notes.append(money)
    lines += [f"알림: {note}" for note in notes]
    lines.append("알림: 회사 안에서 쓰는 서류입니다. PO누적의 출하 수량은 바뀌지 않았습니다")
    return Outcome(DONE, ex.po_no, lines)


def cancel(repo: Path, po_no: str, now: datetime) -> str:
    """그 PO 의 고객PO기반 CI · DN 을 없던 일로 한다(파일은 백업 폴더로, 누적의 줄을 뺌). 다시 대기목록에 나온다."""
    data = data_folder(repo)
    made = [r for r in _latest(data).values() if r.get("상태") == MADE and r.get("PO번호") == po_no]
    if not made:
        raise cidn.CidnError(f"PO번호 {po_no} 로 고객PO기반 CI · DN 을 만든 기록이 없습니다")
    held = [path.name for path in _paths(data, po_no) if path.exists() and is_locked(path)]
    if held or is_locked(Path(data) / RECORD_FILE):
        raise cidn.CidnError(f"{', '.join(held) or RECORD_FILE} 가 열려 있습니다. 닫고 다시 말씀해 주세요(취소하지 않았습니다)")
    try:                                 # 누적을 먼저 고친다 — 못 고치면 파일을 옮기지 않은 채 멈춘다
        check_writable(data, PO_BASED)
        taken = remove_rows(data, PO_BASED, now, po_no)
    except AccumError as e:
        raise cidn.CidnError(f"{e}(취소하지 않았습니다)") from None
    moved = _put_aside(data, now, po_no)
    for row in made:
        _record(data, now, row.get("원본파일", ""), row.get("원본지문", ""), po_no, row.get("파일", ""), CANCELLED)
    return (f"PO {po_no} 의 고객PO기반 CI · DN 을 취소했습니다(파일 {_names(moved) or '없음'} → 백업 폴더 · "
            f"{PO_BASED.file} 에서 {taken}줄을 뺌). 다시 만들 수 있습니다")


def _money(value) -> str:
    from workroom.numbers import show_money
    return show_money(value)
