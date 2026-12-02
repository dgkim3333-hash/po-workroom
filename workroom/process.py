"""PO 한 건 처리와 다시처리. 계산 · 쓰기 · 판정은 모두 여기서 한다(Claude 는 추출 JSON 만 쓴다)."""
import json
import os
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from workroom.backup import backup_copy
from workroom.cidn import english_short, has_shipments, planned_short, remember_address
from workroom.compute import TOO_MANY_DIGITS, check, compute, digit_problems, settle_vat
from workroom.config import KEYIN_OUT, PO_IN, TC_OUT, ConfigError, Settings, data_folder, load_settings, with_old_copy
from workroom.customers import (
    CUSTOMER_FILE, CustomerError, link_hint, load_customers, short_name, short_owner, similar_name, similar_note,
)
from workroom.factory_codes import FACTORY_FILE, FactoryError, load_factory
from workroom.excel_out import (
    LedgerError, append_ledger, check_ledger, check_removable, file1_rows, file2_rows, headers, is_locked, ledger_markup_rows,
    ledger_po_rows, money_headers, remove_ledger_rows, write_table,
)
from workroom.extraction import FREIGHT_KEY, SHORT_KEY, SITE_KEY, ExtractionError, Unreadable, load_extraction
from workroom.juso import has_hangul
from workroom.markup import MARKUP_FILE, MarkupError, load_categories, load_markup, part_key
from workroom.numbers import show_money
from workroom.records import (
    CANCEL, CHECK, EXTRACT_FOLDER, HOLD, RECORD_FILE, SHORT_PRINT, SUCCESS, append_record, release_set_aside, context_prints, drop_reading,
    fingerprint, latest_by_fingerprint, po_key, safe_name, success_by_po, success_like_po,
)
from workroom.keyin import KEYIN_NAME, write_keyin
from workroom.earlier import EarlierError, earlier
from workroom.po_ledger import (ACCUM_FILE, LedgerError as AccumError, carry_earlier, ledger_path, read_ledger, rows_for_po,
                                update_ledger)
from workroom.tc_block import write_tc_block
from workroom.tp import TP_RECORD, USED, record as record_tp, reset_used_tps, use_waiting_tp

RUN_LOG = "실행기록.txt"
WORKING_FOLDER = "처리중"   # 추출 폴더 안. PO 정리가 결과를 쓰기 시작했다는 표시(처리기록에 남긴 뒤 지운다, 검증2 F2)
SKIPPED = "건너뜀"
LOCKED_PREFIX = "엑셀에 열려 있어 다음에 다시 합니다:"
SHIPPED_REFUSAL = ("이 PO 는 이미 출하 서류(CI · DN)가 있습니다. 먼저 「CI DN 취소해 줘」(cidn-cancel)로 회차를 모두 취소한 뒤 "
                   "다시 처리하세요")


@dataclass
class Outcome:
    status: str
    po_no: str = ""
    reasons: list[str] = field(default_factory=list)
    zero_parts: list[str] = field(default_factory=list)
    files: list[Path] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)   # 성공했지만 알려 둘 것


def _stamp(now: datetime) -> str:
    return now.strftime("%Y-%m-%d %H:%M:%S")


def _append_text(path: Path, line: str) -> None:
    new = not path.exists() or path.stat().st_size == 0
    with open(path, "ab") as f:
        f.write((b"\xef\xbb\xbf" if new else b"") + (line.replace("\n", " ") + "\r\n").encode("utf-8"))


def output_paths(data: Path, settings: Settings, po_no: str) -> tuple[Path, Path, Path, Path, Path]:
    """파일 1 · 파일 2 · PO 값 장부 · 마크업 값 장부 · T&C 묶음."""
    out = data / TC_OUT
    name = safe_name(po_no)
    return (out / settings.file1.file_name.format(PO번호=name), out / settings.file2.file_name.format(PO번호=name),
            out / settings.ledger_po.file_name, out / settings.ledger_markup.file_name,
            out / settings.tc.file_name.format(PO번호=name))


def keyin_path(data: Path, po_no: str) -> Path:
    return data / KEYIN_OUT / KEYIN_NAME.format(PO번호=safe_name(po_no))


# ---- 중간에 멈춘 PO 정리 이어 하기(검증2 F2) ----
# 결과(T&C · 키인 · PO누적)를 쓰기 전에 「처리중」 표시를 남기고, 처리기록에 남긴 뒤 지운다. 표시가 남아 있으면 지난 정리가
# 중간에 꺼진 것이므로, 다음 실행이 그 PO 의 반쯤 만든 결과를 백업 폴더로 옮기고 PO누적 줄을 뺀 뒤 처음부터 다시 만든다.
def _working_dir(data: Path) -> Path:
    return Path(data) / EXTRACT_FOLDER / WORKING_FOLDER


def _mark_working(data: Path, print_: str, po_no: str, source: str, files: list[Path], now: datetime) -> Path:
    folder = _working_dir(data)
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / f"{print_[:SHORT_PRINT]}.json"
    body = {"원본지문": print_, "PO번호": po_no, "원본파일": source, "시작": _stamp(now),
            "파일": [str(Path(f).relative_to(data)) for f in files]}
    tmp = path.with_name("~" + path.name + ".tmp")
    tmp.write_text(json.dumps(body, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, path)
    return path


def _working_marks(data: Path) -> list[tuple[Path, dict]]:
    folder = _working_dir(data)
    if not folder.is_dir():
        return []
    marks = []
    for path in sorted(folder.glob("*.json")):
        try:
            body = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            body = None
        if isinstance(body, dict) and body.get("원본지문") and body.get("PO번호"):
            marks.append((path, body))
        else:      # 표시를 쓰다 꺼진 것(임시 파일에 쓰고 바꾸므로 드묾): 아직 아무 결과도 쓰지 않았다
            path.unlink(missing_ok=True)
    return marks


def _drop_marks(data: Path, print_: str = "", po_no: str = "") -> None:
    for path, body in _working_marks(data):
        if (print_ and body["원본지문"] == print_) or (po_no and po_key(body["PO번호"]) == po_key(po_no)):
            path.unlink(missing_ok=True)


def _clean_po_leftovers(data: Path, settings: Settings, po_no: str, print_: str, names: list[str],
                        now: datetime) -> tuple[list[str], str | None]:
    """성공 기록 없이 남은 그 PO 의 결과 파일(백업 폴더로 옮김) · PO누적 줄 · 장부 줄 · TP 「넣음」을 치운다.

    (치운 것 목록, 못 치운 까닭). 출하 서류가 있는 PO 는 손대지 않는다. 몇 번 해도 같다.
    """
    if has_shipments(data, po_no):
        return [], SHIPPED_REFUSAL
    file1, file2, ledger_po, ledger_markup, tc_file = output_paths(data, settings, po_no)
    files = [data / n for n in names] + [tc_file, keyin_path(data, po_no)] + ([file1, file2] if settings.extras else [])
    kept_pos, kept_files = _success_outputs(data, settings)   # 성공한 PO 의 결과 · 줄은 어떤 경우에도 건드리지 않는다
    files = list(dict.fromkeys(f for f in files if f.is_file() and _path_key(f) not in kept_files))
    if po_no in kept_pos:
        return [], f"PO번호 {po_no} 는 처리가 끝난(성공) PO 입니다. 다시 만들려면 「PO번호 {po_no} 다시 처리해 줘」라고 하세요"
    accum = ledger_path(data)
    locked = [p.name for p in files + [accum, ledger_po, ledger_markup, data / TP_RECORD] if is_locked(p)]
    if locked:
        return [], f"{LOCKED_PREFIX} {', '.join(locked)}"
    accum_rows = 0
    if accum.exists():
        def drop(rows):
            nonlocal accum_rows
            kept = [r for r in rows if r.po_no != po_no]
            accum_rows = len(rows) - len(kept)
            return kept
        try:
            if any(r.po_no == po_no for r in read_ledger(data)):
                update_ledger(data, now, drop)
        except AccumError as e:
            return [], str(e)
    ledger_rows = 0
    if print_:
        for ledger, sheet in ((ledger_po, settings.ledger_po.sheet), (ledger_markup, settings.ledger_markup.sheet)):
            try:
                if ledger.exists():
                    check_removable(ledger, sheet)
                    backup_copy(ledger, data / "백업", now)
                    ledger_rows += remove_ledger_rows(ledger, sheet, print_)
            except LedgerError as e:
                return [], str(e)
    done = []
    for path in files:
        backup_copy(path, data / "백업", now)
        path.unlink()
        done.append(path.name)
    if accum_rows:
        done.append(f"{ACCUM_FILE} {accum_rows}줄")
    if ledger_rows:
        done.append(f"장부 {ledger_rows}줄")
    tp_back = reset_used_tps(data, now, po_no)
    if tp_back:
        done.append(f"TP {tp_back}건(「아직 쓰지 않음」으로)")
    return done, None


def _path_key(path: Path) -> str:
    """같은 파일인지 볼 때 쓰는 열쇠. Windows 는 파일 이름의 대소문자를 가리지 않는다."""
    return str(Path(path)).casefold()


def _success_outputs(data: Path, settings: Settings) -> tuple[set[str], set[str]]:
    """지금 성공 상태인 PO번호들(적힌 그대로)과 그 결과 파일 자리들(_path_key)."""
    pos = {row.get("PO번호", "") for row in latest_by_fingerprint(data).values() if row.get("상태") == SUCCESS}
    pos.discard("")
    files = set()
    for po in pos:
        file1, file2, _, _, tc_file = output_paths(data, settings, po)
        for path in (file1, file2, tc_file):
            files.update(_path_key(q) for q in with_old_copy(path, data))
        files.add(_path_key(keyin_path(data, po)))
    return pos, files


def _resume_unfinished(data: Path, settings: Settings, print_: str, po_no: str, now: datetime) -> tuple[list[str], str | None]:
    """이 PDF(또는 같은 PO번호)의 「처리중」 표시가 남아 있으면 반쯤 만든 결과를 치운다. (알림, 못 치운 까닭)."""
    notes = []
    for path, body in _working_marks(data):
        mark_po, mark_print = body["PO번호"], body["원본지문"]
        if mark_print != print_ and po_key(mark_po) != po_key(po_no):
            continue
        if success_like_po(data, mark_po):   # 끝난 정리의 표시만 남았다(처리기록 뒤에 꺼짐). 결과는 그대로 둔다
            path.unlink(missing_ok=True)
            continue
        done, problem = _clean_po_leftovers(data, settings, mark_po, mark_print, list(body.get("파일") or []), now)
        if problem:
            return notes, problem
        path.unlink(missing_ok=True)
        if done:
            notes.append(f"지난번 PO {mark_po} 정리가 중간에 멈춰 남은 것을 치우고 처음부터 다시 만들었습니다"
                         f"({', '.join(done)} — 파일은 백업 폴더에 사본)")
    return notes, None


def _finish(data: Path, now: datetime, outcome: Outcome, source: str, print_: str, customer: str) -> Outcome:
    """처리기록 · 확인필요 메모 · 실행기록을 남긴다."""
    if print_:
        row = {"처리일시": _stamp(now), "원본파일": source, "원본지문": print_, "상태": outcome.status,
               "PO번호": outcome.po_no, "고객명": customer, "사유": " / ".join(outcome.reasons)}
        row.update(context_prints(data, customer))
        try:
            append_record(data, row)
        except OSError:
            outcome.reasons.append(f"{RECORD_FILE} 에 기록하지 못했습니다(엑셀에 열려 있으면 닫으세요)")
    note = data / "확인필요" / f"{safe_name(source or 'unknown')}.txt"
    if outcome.status == CHECK:
        body = [f"원본: {data / PO_IN / source}", f"시각: {_stamp(now)}", "사유:"] + [f"- {r}" for r in outcome.reasons]
        note.write_text("\r\n".join(body) + "\r\n", encoding="utf-8-sig")
    elif outcome.status == SUCCESS and note.exists():
        note.unlink()
    if outcome.status == SUCCESS:
        drop_reading(data, print_)      # 읽기용 PDF 사본은 다 썼다
    first = outcome.reasons[0] if outcome.reasons else ""
    _append_text(data / RUN_LOG, f"{_stamp(now)} {outcome.status} {source} {outcome.po_no} {first}".rstrip())
    return outcome


def _peek(path: Path) -> tuple[str, str]:
    """깨진 추출 JSON 에서도 원본파일 · 원본지문을 가능하면 꺼낸다."""
    try:
        raw = json.loads(Path(path).read_text(encoding="utf-8-sig"))
        return str(raw.get("원본파일") or ""), str(raw.get("원본지문") or "")
    except (OSError, ValueError, AttributeError):
        return "", ""


def _find_source(inbox: Path, name: str, print_: str = "") -> Path | None:
    """입력 폴더에서 원본을 찾는다. 한글 이름이 자모로 풀려 저장된 파일(NFD)도 같은 이름으로 본다.

    이름으로 못 찾으면 내용(지문)이 같은 PDF 를 찾는다. 추출 JSON 에 이름을 옮겨 적다가 달라져도 원본을 놓치지 않는다.
    """
    direct = inbox / name
    if direct.is_file():
        return direct
    if not inbox.is_dir():
        return None
    wanted = unicodedata.normalize("NFC", name)
    files = [path for path in inbox.iterdir() if path.is_file()]
    for path in files:
        if unicodedata.normalize("NFC", path.name) == wanted:
            return path
    for path in files:
        if print_ and path.suffix.lower() == ".pdf" and fingerprint(path) == print_:
            return path
    return None


def process_one(repo: Path, extraction_path: Path, now: datetime) -> Outcome:
    data = data_folder(repo)
    try:
        ex = load_extraction(extraction_path)
    except ExtractionError as e:
        source, print_ = _peek(extraction_path)
        return _finish(data, now, Outcome(CHECK, reasons=[str(e)]), source or Path(extraction_path).name, print_, "")
    if is_locked(data / RECORD_FILE):
        outcome = Outcome(HOLD, getattr(ex, "po_no", ""), [f"{RECORD_FILE} 가 엑셀에 열려 있어 다음에 다시 합니다. 닫아 주세요"])
        _append_text(data / RUN_LOG, f"{_stamp(now)} {HOLD} {ex.source} {outcome.reasons[0]}")
        return outcome
    if isinstance(ex, Unreadable):
        return _finish(data, now, Outcome(CHECK, reasons=[f"PDF 를 읽지 못했습니다: {ex.reason}"]),
                       ex.source, ex.fingerprint, "")

    source_path = _find_source(data / PO_IN, ex.source, ex.fingerprint)
    if source_path is not None and unicodedata.normalize("NFC", source_path.name) != unicodedata.normalize("NFC", ex.source):
        ex.source = source_path.name    # 내용으로 찾았다. 기록에는 실제 파일 이름을 남긴다
    if source_path is None:
        missing = (f"{PO_IN} 폴더가 없습니다. 데이터 폴더에 {PO_IN} 폴더를 만들고(또는 init 을 다시 실행하고) 원본 PDF 를 넣은 뒤 다시 하세요"
                   if not (data / PO_IN).is_dir() else f"{PO_IN} 폴더에 원본 '{ex.source}' 가 없습니다")
        return _finish(data, now, Outcome(CHECK, ex.po_no, [missing]),
                       ex.source, ex.fingerprint, ex.customer)
    if fingerprint(source_path) != ex.fingerprint:
        return _finish(data, now, Outcome(CHECK, ex.po_no, ["읽는 사이 원본 파일이 바뀌었습니다. 다음 실행에 다시 읽습니다"]),
                       ex.source, ex.fingerprint, ex.customer)
    previous = latest_by_fingerprint(data).get(ex.fingerprint)
    if previous and previous.get("상태") == SUCCESS:
        _drop_marks(data, print_=ex.fingerprint)   # 처리기록을 남긴 뒤 꺼져 남은 표시
        return Outcome(SKIPPED, ex.po_no, ["이미 처리한 PDF 입니다"])

    try:
        settings = load_settings(data)
        table = load_markup(data / MARKUP_FILE)
        customers = load_customers(data / CUSTOMER_FILE)
        factory = load_factory(data / FACTORY_FILE)
    except (ConfigError, MarkupError, CustomerError, FactoryError) as e:
        return _finish(data, now, Outcome(HOLD, ex.po_no, [str(e)]), ex.source, ex.fingerprint, ex.customer)

    resumed, problem = _resume_unfinished(data, settings, ex.fingerprint, ex.po_no, now)
    if problem:
        return _finish(data, now, Outcome(HOLD if problem.startswith(LOCKED_PREFIX) else CHECK, ex.po_no, [problem]),
                       ex.source, ex.fingerprint, ex.customer)
    try:
        vat = settle_vat(ex, settings.cidn.vat)   # 부가세 하나뿐이고 맞으면 공급가액으로(설계 24.1)
        ex = vat.ex
        reasons = check(ex)
    except ArithmeticError:        # 자리가 너무 많아 정확히 계산할 수 없다(검증2 D6). 반올림하지 않고 멈춘다
        return _finish(data, now, Outcome(CHECK, ex.po_no, [TOO_MANY_DIGITS]), ex.source, ex.fingerprint, ex.customer)
    if vat.problem:
        reasons.insert(0, vat.problem)
    freight_code = ex.extra.get(FREIGHT_KEY, "")
    freight_lines = [line for line in ex.lines if part_key(line.part) == part_key(freight_code)] if freight_code else []
    if freight_code and not freight_lines:
        reasons.append(f"추출 파일의 운임코드 '{freight_code}' 의 품목 줄이 없습니다. PO 아래쪽 운임을 그 코드의 품목 한 줄로 넣었는지 "
                       "확인하세요")
    for row in success_like_po(data, ex.po_no):
        if row.get("원본지문") != ex.fingerprint:
            done = row.get("PO번호", "")
            reasons.append(f"같은 PO번호 {done} 가 이미 처리됐습니다(원본 {row.get('원본파일')}). "
                           f"다시 만들려면 「PO번호 {done} 다시 처리해 줘」라고 하세요")
            break
    if any(TOO_MANY_DIGITS in r for r in reasons):
        return _finish(data, now, Outcome(CHECK, ex.po_no, reasons), ex.source, ex.fingerprint, ex.customer)
    try:
        result = compute(ex, table)
    except ArithmeticError:
        return _finish(data, now, Outcome(CHECK, ex.po_no, reasons + [TOO_MANY_DIGITS]), ex.source, ex.fingerprint, ex.customer)
    if result.zero_parts:   # 마크업표에 없는 품목을 0% 로 계산한 서류가 나가지 않게 여기서 멈춘다
        missing = result.zero_parts
        text = (f"마크업표에 없는 품목이 있습니다: {', '.join(missing)} ({len(missing)}개). "
                f"{MARKUP_FILE} 에 이 품목을 넣은 뒤 다시 실행하세요(마크업이 없는 품목은 0 으로 적습니다)")
        if len(missing) == len({part_key(line.part) for line in ex.lines}):
            text += ". 품목이 모두 없습니다. 추출할 때 파트넘버 칸에 품목코드 대신 모델명이 들어갔는지 확인하세요"
        reasons.append(text)
    if result.conflicts:    # 같은 품목이 다른 율로 여러 줄이면 어느 율인지 짐작하지 않는다
        reasons.append(f"{MARKUP_FILE} 에 같은 품목이 다른 율로 여러 줄 있습니다: {'; '.join(result.conflicts)}. "
                       "한 가지 율로 맞춘 뒤 다시 실행하세요")
    reasons += digit_problems(result)
    known = short_name(customers, ex.customer)
    english_name = " ".join(ex.extra.get("고객영문명", "").split())
    similar = similar_name(data / CUSTOMER_FILE, ex.customer, english_name) if known else None
    if similar is not None:      # 짧은 글자에만 맞은 다른 회사일 수 있다(검증2 P10)
        if planned_short(ex):
            known = None         # 사용자가 정한 영어 이름(고객영문약칭 · 고객영문명)으로 새 고객
        else:
            reasons.append(similar_note(ex.customer, similar, stopped=True) + ". T&C · 키인 파일 · PO누적은 만들지 않았습니다")
    short = known or planned_short(ex) or (ex.customer.strip() if not has_hangul(ex.customer) else None)
    if short is None:     # 공장 · 회사 시스템은 영어만 쓰므로 한글 고객 이름으로 만들지 않는다(설계 24.14)
        reasons.append(f"T&C · 키인 파일 · {ACCUM_FILE} 에 넣을 고객 영어 이름이 없습니다('{ex.customer}'). 공장 · 회사 시스템은 영어만 "
                       f"쓰므로 한글로 만들지 않았습니다. T&C 이력에서 이 고객을 부르던 영어 이름을 추출 JSON 의 {SHORT_KEY} 칸에 "
                       f"적어 다시 실행하세요(고객표에 기억되어 다음부터는 묻지 않습니다)")
    elif has_hangul(short):
        reasons.append(f"{CUSTOMER_FILE} 의 약칭 '{short}' 에 한글이 있습니다. 공장 · 회사 시스템은 영어만 쓰므로 그 약칭을 영어로 고친 뒤 "
                       "다시 실행하세요")
    elif known is None and planned_short(ex):    # 새 고객의 약칭이 고객표에서 다른 회사 것이면 그 이름으로 만들지 않는다
        owner = short_owner(data / CUSTOMER_FILE, short, " ".join(ex.extra.get("고객영문명", "").split()))
        if owner is not None:
            reasons.append(f"약칭 {short} 이 다른 회사({owner})에 이미 있습니다. 새 고객이면 고객영문약칭 으로 다른 약칭을 정해 다시 "
                           "실행하세요. T&C · 키인 파일 · PO누적 · 고객표는 만들거나 고치지 않았습니다. " + link_hint(short, ex.customer, owner, stopped=True))
    if reasons:
        return _finish(data, now, Outcome(CHECK, ex.po_no, reasons, result.zero_parts), ex.source, ex.fingerprint, ex.customer)

    file1, file2, ledger_po, ledger_markup, tc_file = output_paths(data, settings, ex.po_no)
    extras = settings.extras   # 파일 1 · 파일 2 · 누적장부 두 개는 설정에서 켰을 때만 만든다
    keyin_file = keyin_path(data, ex.po_no)
    existing = [p.name for p in ((file1, file2, tc_file) if extras else (tc_file,)) + (keyin_file,) if p.exists()]
    if existing:
        return _finish(data, now, Outcome(CHECK, ex.po_no, [f"같은 이름의 결과 파일이 이미 있습니다: {', '.join(existing)}. "
                                                         f"지난 정리가 중간에 멈춰 남은 파일이면 「PO번호 {ex.po_no} 다시 처리해 줘」라고 "
                                                         "하세요(남은 파일을 백업 폴더로 옮기고 다시 만듭니다)"]),
                       ex.source, ex.fingerprint, ex.customer)
    if has_shipments(data, ex.po_no):   # 성공 기록 없이 출하 기록만 있는 PO 는 PO누적 줄을 바꾸지 않는다
        return _finish(data, now, Outcome(CHECK, ex.po_no, [SHIPPED_REFUSAL]), ex.source, ex.fingerprint, ex.customer)
    before = earlier(data, ex.po_no)    # 보관 서류 읽기가 넣은 PO 면 예전 출하분을 새 줄에 이어 적는다(설계 26.3)
    try:
        before.check(ex.po_no, [d.line.part for d in result.deducted])
    except EarlierError as e:
        return _finish(data, now, Outcome(CHECK, ex.po_no, [str(e)]), ex.source, ex.fingerprint, ex.customer)
    if extras:
        locked = [p.name for p in (ledger_po, ledger_markup) if is_locked(p)]
        if locked:
            return _finish(data, now, Outcome(HOLD, ex.po_no, [f"엑셀에 열려 있어 다음에 다시 합니다: {', '.join(locked)}"]),
                           ex.source, ex.fingerprint, ex.customer)
        try:
            check_ledger(ledger_po, settings.ledger_po.sheet, headers(settings.ledger_po, True))
            check_ledger(ledger_markup, settings.ledger_markup.sheet, headers(settings.ledger_markup, True))
        except LedgerError as e:
            return _finish(data, now, Outcome(CHECK, ex.po_no, [str(e)]), ex.source, ex.fingerprint, ex.customer)

    written: list[Path] = []
    appended: list[tuple[Path, str]] = []
    notes: list[str] = resumed + ([vat.note] if vat.note else [])
    if freight_lines:
        amounts = " · ".join(show_money(line.amount) for line in freight_lines)
        notes.append(f"PO 아래쪽에 금액만 적힌 운임 {amounts} 을 품목 {freight_code} 한 줄로 넣었습니다(고른 운임 코드). "
                     "코드가 틀렸으면 「운임 코드 바꿔 줘」라고 한 뒤 「PO번호 다시 처리해 줘」라고 하세요")
    (data / KEYIN_OUT).mkdir(exist_ok=True)
    (data / TC_OUT).mkdir(exist_ok=True)   # 새 폴더 이름이 생기기 전에 만든 데이터 폴더에도 쓸 수 있게
    _mark_working(data, ex.fingerprint, ex.po_no, ex.source,
                  [file1, file2, tc_file, keyin_file] if extras else [tc_file, keyin_file], now)
    try:
        if extras:
            write_table(file1, settings.file1.sheet, headers(settings.file1, False), file1_rows(result, settings.file1, now),
                        money_headers(settings.file1))
            written.append(file1)
            write_table(file2, settings.file2.sheet, headers(settings.file2, False), file2_rows(result, settings.file2, now),
                        money_headers(settings.file2))
            written.append(file2)
        if known is None and english_short(ex):
            notes.append(f"새 고객이라 T&C 묶음 · 키인 파일 · {ACCUM_FILE} 의 고객 이름을 고른 영어 이름 '{short}' 로 넣었습니다")
        elif known is None and planned_short(ex):    # 새 고객은 고객표에 저장할 약칭으로(24.3)
            notes.append(f"새 고객이라 T&C 묶음 · 키인 파일 · {ACCUM_FILE} 의 고객 이름을 '{short}'(영문 상호에서 만든 약칭, 고객표에도 "
                         f"같은 약칭으로 저장)로 넣었습니다. T&C 이력에서 다른 이름을 써 왔으면 {CUSTOMER_FILE} 의 약칭을 고친 뒤 "
                         "「PO번호 다시 처리해 줘」라고 하세요")
        elif known is None:
            notes.append(f"{CUSTOMER_FILE} 에 '{ex.customer}' 에 맞는 줄이 없어 고객 이름을 PO 에 적힌 영어 이름 그대로 넣었습니다. "
                         f"{CUSTOMER_FILE} 에 약칭을 더하면 다음부터 약칭으로 들어갑니다")
        write_tc_block(tc_file, settings.tc.sheet, result, now, short,
                       load_categories(data / MARKUP_FILE), settings.tc.rate)
        written.append(tc_file)
        keyin_label = KEYIN_NAME.format(PO번호=safe_name(ex.po_no))
        new_rows = rows_for_po(result, factory, keyin_label, short)
        tp_use, tp_notes = use_waiting_tp(data, new_rows, now.date())   # 아직 쓰지 않은 TP 가운데 이 PO 에 맞는 것
        notes.extend(tp_notes)
        if tp_use:
            for row in new_rows:
                row.tp = tp_use.doc.q_no
        missing_codes = write_keyin(keyin_file, result, factory, tp_use.fill if tp_use else None, now,
                                    short)
        written.append(keyin_file)
        if missing_codes:
            notes.append(f"공장코드 없음: {', '.join(missing_codes)} ({len(missing_codes)}개). 키인 파일의 그 칸에 「공장코드 없음」이라고 "
                         f"적었습니다. 「공장코드 사이트에서 찾아 줘」로 찾거나 회사 시스템 화면을 캡처해 주세요(금액과는 상관없어 T&C 묶음 · 키인 파일은 그대로 만들었습니다)")
        if ex.extra.get(SITE_KEY):
            notes.append(f"T&C 묶음 PJT/USD 칸에 현장 '{ex.extra[SITE_KEY]}' 를 넣었습니다(PO 파일 이름에서). "
                         "틀렸으면 T&C 파일에서 그 칸만 고치세요")
        if extras:
            append_ledger(ledger_po, settings.ledger_po.sheet, headers(settings.ledger_po, True),
                          ledger_po_rows(result, settings.ledger_po, now), money_headers(settings.ledger_po))
            appended.append((ledger_po, settings.ledger_po.sheet))
            append_ledger(ledger_markup, settings.ledger_markup.sheet, headers(settings.ledger_markup, True),
                          ledger_markup_rows(result, settings.ledger_markup, now), money_headers(settings.ledger_markup))
            appended.append((ledger_markup, settings.ledger_markup.sheet))
        stale = 0

        def add(old):   # 성공 기록 없는 같은 PO번호 줄(멈춘 정리가 남긴 것)은 새 줄로 바꾼다 — 같은 품목이 두 벌이 되지 않게
            nonlocal stale
            mine = [r for r in old if r.po_no == ex.po_no or (before.known and po_key(r.po_no) == po_key(ex.po_no))]
            kept = [r for r in old if not any(r is m for m in mine)]
            if before.known:
                moved[:] = carry_earlier(new_rows, mine, before)
            else:
                stale = len(mine)
            return kept + new_rows
        moved: list[str] = []
        update_ledger(data, now, add)   # PO누적은 맨 마지막 쓰기: 앞에서 실패하면 쓰지 않는다
        notes.append(f"{ACCUM_FILE} 에 이 PO 의 품목 {len(new_rows)}줄을 더했습니다")
        try:        # PO 에 「품목-품목코드」로 적혀 온 품목(Item)을 공장코드표의 Item 칸에 적어 둔다(빈 칸일 때만 · 설계 「코드 이름」)
            from workroom.factory_codes import note_items
            from workroom.markup import item_from       # 품목코드 칸에 붙어 온 것, 없으면 품명 칸의 첫 낱말에서
            pairs = [(item_from(d.line.part, d.line.desc), d.line.part) for d in result.deducted if item_from(d.line.part, d.line.desc)]
            written: list[str] = []
            notes.extend(note_items(data / FACTORY_FILE, pairs, now, data / "백업", written))
            if written:
                notes.append(f"{FACTORY_FILE} 의 Item 칸에 이 PO 의 품목을 적었습니다: {', '.join(written)}")
        except Exception as e:      # 표에 못 적어도 PO 정리는 끝난 것이다
            notes.append(f"{FACTORY_FILE} 의 Item 칸에 품목을 적지 못했습니다({e}). PO 정리는 끝났습니다")
        if before.known:
            notes.append(f"보관 서류로 {ACCUM_FILE} 에 넣었던 PO 입니다. 그 줄을 이 PO 의 줄로 바꾸고 공장 PO 번호 · 공장 코드를 지켰습니다"
                         + (f". 예전 출하({', '.join(moved)})를 이어 적었습니다 — 이미 나간 수량은 CI · DN 에 다시 넣지 않습니다" if moved else ""))
        if stale:
            notes.append(f"{ACCUM_FILE} 에 남아 있던 이 PO 의 옛 줄 {stale}줄은 빼고 넣었습니다(백업: 백업 폴더)")
    except Exception as e:  # 어떤 실패든 반쯤 쓴 것을 되돌린다
        for path in written:
            path.unlink(missing_ok=True)
        left = []
        for path, sheet in appended:
            try:
                remove_ledger_rows(path, sheet, ex.fingerprint)
            except Exception:
                left.append(path.name)
        reasons = [f"결과를 쓰지 못했습니다: {e}"]
        if isinstance(e, AccumError):
            reasons = [f"결과를 만들지 않았습니다: {e}"]
        if left:
            reasons.append(f"장부 {', '.join(left)} 에 이 PO 줄이 남았을 수 있습니다. 대표에게 알려 주세요")
        status = CHECK if left or isinstance(e, LedgerError) else HOLD
        if not left:
            _drop_marks(data, print_=ex.fingerprint)   # 되돌리기를 마쳤다
        return _finish(data, now, Outcome(status, ex.po_no, reasons), ex.source, ex.fingerprint, ex.customer)

    if tp_use:   # PO 의 쓰기가 모두 끝난 뒤에만 TP기록에 남긴다(PO 가 실패하면 TP 는 그대로 「아직 쓰지 않음」)
        try:
            record_tp(data, now, tp_use.doc.source, tp_use.doc.fingerprint, USED, ex.po_no,
                      f"{tp_use.doc.q_no} · PO 정리 때 넣음")
            notes.append(f"아직 쓰지 않은 TP {tp_use.doc.q_no}(SPR {tp_use.doc.spr})를 키인 파일 · {ACCUM_FILE} 에 넣었습니다")
        except OSError as e:
            notes.append(f"TP {tp_use.doc.q_no} 는 넣었지만 {TP_RECORD} 에 기록하지 못했습니다({e}). 대표에게 알려 주세요")
    try:   # 새 고객의 영문 주소는 PO 정리 때 고객표에 남긴다(CI · DN 은 고객표만 본다). 저장 실패는 PO 를 막지 않는다
        notes.extend(remember_address(data, ex))
    except Exception as e:
        notes.append(f"고객표에 주소를 저장하지 못했습니다: {e}")
    made = [file1, file2, tc_file, keyin_file, ledger_po, ledger_markup] if extras else [tc_file, keyin_file]
    outcome = Outcome(SUCCESS, ex.po_no, [], result.zero_parts, made, notes)
    _finish(data, now, outcome, ex.source, ex.fingerprint, ex.customer)
    if not any(RECORD_FILE in r for r in outcome.reasons):
        _drop_marks(data, print_=ex.fingerprint)   # 처리기록에 「성공」을 남긴 뒤에만 지운다
    return outcome


def _clean_unfinished_po(data: Path, po_no: str, now: datetime) -> str | None:
    """성공 기록이 없는데 결과 파일 · PO누적 줄이 남은 PO(정리가 중간에 멈춤)를 치운다. 치울 것이 없으면 None.

    사용자가 적은 표기(po-1001 · PO1001 …)가 성공한 PO 와 같은 PO 면 아무것도 치우지 않고 기록된 표기를 알려 준다.
    치울 때는 표시 · 처리기록 · PO누적에 적힌 PO번호 그대로 치운다.
    """
    done_pos = sorted({row.get("PO번호", "") for row in success_like_po(data, po_no)})
    if done_pos:
        shown = " · ".join(f"「PO번호 {p} 다시 처리해 줘」" for p in done_pos)
        return (f"PO번호 {po_no} 는 처리 기록에 {', '.join(done_pos)} 로 적혀 있습니다. 다시 만들려면 {shown}라고 하세요. "
                "아무것도 바꾸지 않았습니다")
    try:
        settings = load_settings(data)
    except ConfigError as e:
        return f"{e}. 아무것도 바꾸지 않았습니다"
    key = po_key(po_no)
    marks = [body for _, body in _working_marks(data) if po_key(body["PO번호"]) == key]
    try:
        rows = [r for r in read_ledger(data) if po_key(r.po_no) == key]
    except AccumError as e:
        return f"{e}. 아무것도 바꾸지 않았습니다"
    checks = [r for r in latest_by_fingerprint(data).values() if r.get("상태") == CHECK and po_key(r.get("PO번호", "")) == key]
    spellings = list(dict.fromkeys([b["PO번호"] for b in marks] + [r.get("PO번호", "") for r in checks]
                                   + [r.po_no for r in rows] + [po_no]))
    spellings = [s for s in spellings if s]
    _, kept_files = _success_outputs(data, settings)
    files: dict[str, list[Path]] = {}
    for spelling in spellings:
        file1, file2, _, _, tc_file = output_paths(data, settings, spelling)
        found = [q for p in ((file1, file2, tc_file) if settings.extras else (tc_file,)) for q in with_old_copy(p, data)]
        files[spelling] = [p for p in found + [keyin_path(data, spelling)] if p.is_file() and _path_key(p) not in kept_files]
    if not any(files.values()) and not rows and not marks:
        return None
    if is_locked(data / RECORD_FILE):
        return f"{RECORD_FILE} 가 엑셀에 열려 있습니다. 닫고 다시 말해 주세요"
    done: list[str] = []
    jobs = [(b["PO번호"], b["원본지문"], list(b.get("파일") or [])) for b in marks]
    jobs += [(s, "", []) for s in spellings if s not in {b["PO번호"] for b in marks}]
    for spelling, print_, names in jobs:
        names = names + [str(p.relative_to(data)) for p in files.get(spelling, [])]
        part, problem = _clean_po_leftovers(data, settings, spelling, print_, names, now)
        if problem:
            return f"{problem}. 다 치우지 못했습니다" if done else f"{problem}. 아무것도 바꾸지 않았습니다"
        done += [d for d in part if d not in done]
    _drop_marks(data, po_no=po_no)
    for other in checks:   # 「같은 이름의 결과 파일」 확인필요는 바로 다시 읽히게 취소로
        new = {"처리일시": _stamp(now), "원본파일": other.get("원본파일", ""), "원본지문": other.get("원본지문", ""),
               "상태": CANCEL, "PO번호": other.get("PO번호", ""), "고객명": other.get("고객명", ""),
               "사유": "다시 처리 요청(멈춘 정리 치움)"}
        new.update(context_prints(data, other.get("고객명", "")))
        append_record(data, new)
    _append_text(data / RUN_LOG, f"{_stamp(now)} 다시처리 {po_no} 멈춘 정리 치움 {', '.join(done)}")
    return (f"PO번호 {po_no} 는 처리된 기록이 없지만 중간에 멈춘 정리가 남긴 것이 있어 치웠습니다({', '.join(done) or '없음'} — "
            "파일은 백업 폴더에 사본). 이제 PO 정리를 하면 다시 만듭니다")


def reprocess(repo: Path, po_no: str, now: datetime) -> str:
    """그 PO번호의 결과 파일 · 장부 줄 · 처리기록을 정리해 다음 실행에 다시 처리되게 한다."""
    data = data_folder(repo)
    rows = success_by_po(data, po_no)
    if not rows:
        if is_locked(data / RECORD_FILE):
            return f"{RECORD_FILE} 가 엑셀에 열려 있습니다. 닫고 다시 말해 주세요"
        back = release_set_aside(data, po_no, now)   # 따로 둔(po-hold) PO 는 대기목록에 되돌린다
        if back:
            return (f"따로 둔 PO {po_no} 를 대기목록에 되돌렸습니다({', '.join(back)}). 이제 PO 정리를 하면 다시 읽습니다")
        left = _clean_unfinished_po(data, po_no, now)   # 중간에 멈춘 정리가 남긴 파일 · PO누적 줄(검증2 F2)
        tp_back = 0
        if not success_like_po(data, po_no):          # 다시 처리가 처리기록 「취소」 뒤에 꺼졌으면 TP 가 「넣음」으로 남는다(검증5)
            if is_locked(data / TP_RECORD):
                return f"{TP_RECORD} 가 엑셀에 열려 있습니다. 닫고 다시 말해 주세요" + (f". {left}" if left else "")
            tp_back = reset_used_tps(data, now, po_no)
        tp_note = (f"이 PO 에 넣었던 TP {tp_back}건이 「넣음」으로 남아 있어 「아직 쓰지 않음」으로 되돌렸습니다"
                   "(다시 정리하면 맞는 TP 를 다시 넣습니다)") if tp_back else ""
        if left is not None:
            return left + (f". {tp_note}" if tp_note else "")
        if tp_note:
            return f"PO번호 {po_no} 는 처리된 기록이 없습니다. {tp_note}. 이제 PO 정리를 하면 다시 만듭니다"
        from workroom.records import similar_po_hint
        hint = similar_po_hint(data, po_no)
        return f"PO번호 {po_no} 로 처리된 기록이 없습니다" + (f". {hint}" if hint else "")
    if has_shipments(data, po_no):   # 출하 서류가 있는 PO 는 막는다(설계 23.8). 고객에게 나간 서류를 몰래 지우지 않는다
        return SHIPPED_REFUSAL
    row = rows[-1]
    print_ = row["원본지문"]
    settings = load_settings(data)
    file1, file2, ledger_po, ledger_markup, tc_file = output_paths(data, settings, po_no)
    keyin_file = keyin_path(data, po_no)
    results = [q for p in (file1, file2, tc_file) for q in with_old_copy(p, data)]   # 새 폴더 · 옛 출력 폴더의 결과 모두
    accum = ledger_path(data)
    watch = results + [keyin_file, accum, ledger_po, ledger_markup, data / RECORD_FILE, data / TP_RECORD]
    locked = [p.name for p in watch if is_locked(p)]
    if locked:
        return f"열려 있는 파일이 있어 다시 처리를 준비하지 못했습니다: {', '.join(locked)}. 닫고 다시 말해 주세요"
    for ledger, sheet in ((ledger_po, settings.ledger_po.sheet), (ledger_markup, settings.ledger_markup.sheet)):
        try:       # PO누적 줄을 빼기 전에, 뒤에서 줄을 지울 장부(파일 1 · 2 쪽)를 지울 수 있는지 먼저 본다
            check_removable(ledger, sheet)
        except LedgerError as e:
            return f"{e}. 아무것도 바꾸지 않았습니다"
    accum_removed = 0
    orders: list[str] = []          # 그 PO 에 적혀 있던 공장 PO 번호: 줄과 함께 지워지므로 알려 준다
    if accum.exists():
        def drop(rows):
            kept = [r for r in rows if r.po_no != po_no]
            nonlocal accum_removed
            accum_removed = len(rows) - len(kept)
            orders.extend(dict.fromkeys(r.factory_order for r in rows if r.po_no == po_no and r.factory_order))
            return kept
        try:
            update_ledger(data, now, drop)
        except AccumError as e:
            return f"{e}. 아무것도 바꾸지 않았습니다"
    for ledger in (ledger_po, ledger_markup):
        if ledger.exists():
            backup_copy(ledger, data / "백업", now)
    removed = remove_ledger_rows(ledger_po, settings.ledger_po.sheet, print_)
    removed += remove_ledger_rows(ledger_markup, settings.ledger_markup.sheet, print_)
    if keyin_file.exists():
        backup_copy(keyin_file, data / "백업", now)
    for path in with_old_copy(tc_file, data):    # T&C 묶음은 eOPF · OSC · SALES 를 채웠을 수 있어 지우기 전에 백업한다
        if path.exists():
            backup_copy(path, data / "백업", now)
    for path in results + [keyin_file]:
        path.unlink(missing_ok=True)
    tp_back = reset_used_tps(data, now, po_no)   # 그 PO 에 넣었던 TP 는 다시 쓸 수 있게 되돌린다(처리기록 「취소」보다 먼저 — 검증5)
    cancel = {print_: row}
    for other in latest_by_fingerprint(data).values():
        if other.get("상태") == CHECK and other.get("PO번호") == po_no:
            cancel[other["원본지문"]] = other
    for fp, old in cancel.items():
        new = {"처리일시": _stamp(now), "원본파일": old.get("원본파일", ""), "원본지문": fp, "상태": CANCEL,
               "PO번호": po_no, "고객명": old.get("고객명", ""), "사유": "다시 처리 요청"}
        new.update(context_prints(data, old.get("고객명", "")))
        append_record(data, new)
    _drop_marks(data, po_no=po_no)
    _append_text(data / RUN_LOG, f"{_stamp(now)} 다시처리 {po_no} 장부 {removed}줄 지움")
    done = [f"PO번호 {po_no} 를 다시 처리할 준비를 했습니다. 그 PO 의 결과 파일(T&C 묶음 등)을 지웠습니다"]
    if accum_removed:
        done.append(f"{ACCUM_FILE} 에서 {accum_removed}줄을 뺐습니다(백업: 백업 폴더)")
    if tp_back:
        done.append(f"이 PO 에 넣었던 TP {tp_back}건을 「아직 쓰지 않음」으로 되돌렸습니다(다시 정리하면 맞는 TP 를 다시 넣습니다)")
    if removed:
        done.append(f"장부에서 {removed}줄을 뺐습니다(장부 백업: 백업 폴더)")
    if orders:
        done.append(f"이 PO 에 적혀 있던 공장 PO 번호({', '.join(orders)})도 함께 지워졌습니다. 다시 정리한 뒤 "
                    "「공장 PO넘버 입력해 줘」로 다시 넣으세요")
    return ". ".join(done) + ". 이제 PO 정리를 하면 다시 만듭니다"
