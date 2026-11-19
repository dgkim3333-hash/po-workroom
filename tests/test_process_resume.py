"""PO 정리가 중간에 꺼진 뒤 다시 실행하면 이어서 마무리된다(검증2 F2).

꺼짐은 except Exception 이 잡지 못하는 KeyboardInterrupt 로 흉내 낸다(되돌리기 코드가 돌지 않음 = 전원 꺼짐과 같음).
"""
from datetime import datetime

import openpyxl
import pytest

import workroom.process as process_mod
from tests.test_process import NOW, put_po, work  # noqa: F401  (work 는 시험 도구)
from tests.test_tp import put_codes, put_tp, tp_records
from tests.test_cli import run
from workroom.keyin import KEYIN_SHEET
from workroom.po_ledger import read_ledger
from workroom.process import process_one, reprocess
from workroom.records import RECORD_FILE, fingerprint, latest_by_fingerprint, pending
from workroom.tp import USED, WAIT

LATER = datetime(2026, 11, 9, 16, 5, 0)


class Crash(KeyboardInterrupt):
    pass


def crash_after(monkeypatch, name):
    """process 모듈의 name 함수가 일을 마친 직후 꺼진다."""
    real = getattr(process_mod, name)

    def wrapped(*a, **k):
        real(*a, **k)
        raise Crash()
    monkeypatch.setattr(process_mod, name, wrapped)


def crash_before(monkeypatch, name):
    def wrapped(*a, **k):
        raise Crash()
    monkeypatch.setattr(process_mod, name, wrapped)


def marks(data):
    folder = data / "추출" / "처리중"
    return sorted(p.name for p in folder.glob("*.json")) if folder.is_dir() else []


def po_rows(data, po="PO-1001"):
    return [r for r in read_ledger(data) if r.po_no == po]


def ledger_rows(data, name):
    return list(openpyxl.load_workbook(data / "T&C출력" / name).active.iter_rows(values_only=True))[1:]


@pytest.mark.parametrize("point,how", [
    ("write_tc_block", "after"),      # T&C 만 남음
    ("write_keyin", "after"),         # T&C · 키인 남음
    ("append_ledger", "after"),       # 장부 줄 하나 남음
    ("update_ledger", "after"),       # PO누적 줄까지 남음(처리기록 전)
    ("update_ledger", "before"),
    ("remember_address", "before"),   # 모든 결과를 쓰고 처리기록 직전
])
def test_rerun_after_crash_finishes_without_duplicates(work, monkeypatch, point, how):
    repo, data = work
    pdf, js = put_po(data)
    with monkeypatch.context() as m:
        (crash_after if how == "after" else crash_before)(m, point)
        with pytest.raises(Crash):
            process_one(repo, js, NOW)
    assert marks(data), "결과를 쓰기 시작했다는 표시가 남아야 한다"
    assert [p.path.name for p in pending(data, NOW.date())] == ["ACME_PO_1001.pdf"]   # 대기목록에 다시 나온다

    outcome = process_one(repo, js, LATER)
    assert outcome.status == "성공", outcome.reasons
    assert len(po_rows(data)) == 4                                     # 두 벌이 아님
    assert len(ledger_rows(data, "누적장부_PO값.xlsx")) == 4
    assert len(ledger_rows(data, "누적장부_마크업값.xlsx")) == 5
    assert (data / "T&C출력" / "T&C_PO-1001.xlsx").exists() and (data / "키인파일출력" / "키인_PO-1001.xlsx").exists()
    assert latest_by_fingerprint(data)[fingerprint(pdf)]["상태"] == "성공"
    assert marks(data) == []
    if point in ("write_tc_block", "write_keyin", "update_ledger", "remember_address"):
        assert any("중간에 멈춰" in n for n in outcome.notes), outcome.notes
        assert list((data / "백업").glob("T&C_PO-1001_*.xlsx"))           # 반쯤 만든 파일은 지우지 않고 백업으로


def test_crash_after_success_record_leaves_only_a_stale_mark(work, monkeypatch):
    repo, data = work
    pdf, js = put_po(data)
    with monkeypatch.context() as m:
        crash_before(m, "_drop_marks")
        with pytest.raises(Crash):
            process_one(repo, js, NOW)
    assert latest_by_fingerprint(data)[fingerprint(pdf)]["상태"] == "성공" and marks(data)
    assert process_one(repo, js, LATER).status == "건너뜀"
    assert marks(data) == [] and len(po_rows(data)) == 4
    assert (data / "T&C출력" / "T&C_PO-1001.xlsx").exists()             # 끝난 결과는 그대로


def test_crash_after_tp_record_puts_tp_back_in(work, monkeypatch, capsys):
    repo, data = work
    put_codes(data)
    _, tpjs = put_tp(data)
    run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    _, js = put_po(data)
    when = datetime(2026, 11, 16, 11, 0, 0)
    with monkeypatch.context() as m:
        crash_after(m, "record_tp")
        with pytest.raises(Crash):
            process_one(repo, js, when)
    outcome = process_one(repo, js, datetime(2026, 11, 16, 11, 5, 0))
    assert outcome.status == "성공", outcome.reasons
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx")[KEYIN_SHEET]
    assert ws["B5"].value and ws["B5"].value.startswith("Q000001")     # TP 가 빠지지 않음
    assert {r.tp for r in po_rows(data)} == {"Q000001"} and len(po_rows(data)) == 4
    assert tp_records(data)[-1]["상태"] == USED and tp_records(data)[-1]["PO번호"] == "PO-1001"
    assert WAIT in [r["상태"] for r in tp_records(data)]


def test_new_pdf_of_same_po_cleans_unfinished_run(work, monkeypatch):
    """멈춘 정리의 PDF 대신 수정본(다른 PDF · 같은 PO번호)을 넣어도 남은 것을 치우고 만든다."""
    repo, data = work
    _, js = put_po(data)
    with monkeypatch.context() as m:
        crash_after(m, "update_ledger")
        with pytest.raises(Crash):
            process_one(repo, js, NOW)
    (data / "PO입력" / "ACME_PO_1001.pdf").unlink()
    _, js2 = put_po(data, name="ACME_PO_1001_rev.pdf", content=b"%PDF fake 1001 rev")
    outcome = process_one(repo, js2, LATER)
    assert outcome.status == "성공", outcome.reasons
    assert len(po_rows(data)) == 4 and marks(data) == []


def test_leftover_without_mark_reprocess_cleans_it(work):
    """표시가 없는 옛 흔적(이 고침 전에 멈춘 정리): 「같은 이름의 결과 파일」 안내대로 다시 처리하면 치워진다."""
    repo, data = work
    pdf, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"
    # 처리기록 「성공」 줄만 없는 상태(옛 프로그램이 처리기록 직전에 꺼짐)를 만든다
    record = data / RECORD_FILE
    lines = record.read_bytes().split(b"\r\n")
    record.write_bytes(b"\r\n".join(lines[:1]) + b"\r\n")
    again = process_one(repo, js, LATER)
    assert again.status == "확인필요" and "다시 처리해 줘" in again.reasons[0]
    message = reprocess(repo, "PO-1001", LATER)
    assert "치웠습니다" in message, message
    assert not (data / "T&C출력" / "T&C_PO-1001.xlsx").exists() and po_rows(data) == []
    assert [p.path.name for p in pending(data, LATER.date())] == ["ACME_PO_1001.pdf"]   # 바로 다시 읽힌다
    outcome = process_one(repo, js, datetime(2026, 11, 9, 16, 10, 0))
    assert outcome.status == "성공", outcome.reasons
    assert len(po_rows(data)) == 4


def test_ledger_rows_of_po_without_success_are_replaced_not_doubled(work):
    """손으로 결과 파일만 지우고 다시 하면(F2 의 더 나쁜 경우) PO누적 줄이 두 벌이 되지 않는다."""
    repo, data = work
    pdf, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"
    record = data / RECORD_FILE
    record.write_bytes(b"\r\n".join(record.read_bytes().split(b"\r\n")[:1]) + b"\r\n")
    for p in list((data / "T&C출력").glob("*PO-1001*")) + list((data / "키인파일출력").glob("*")):
        p.unlink()
    outcome = process_one(repo, js, LATER)
    assert outcome.status == "성공", outcome.reasons
    assert len(po_rows(data)) == 4
    assert any("옛 줄 4줄" in n for n in outcome.notes), outcome.notes


def test_reprocess_without_anything_left_still_says_no_record(work):
    repo, data = work
    assert reprocess(repo, "PO-9999", NOW) == "PO번호 PO-9999 로 처리된 기록이 없습니다"


# ---- 표기가 다른 PO번호로 다시 처리(검증2 H2 검토): 성공한 결과를 치우지 않는다 ----
@pytest.mark.parametrize("spelling", ["po-1001", "PO1001", "po 1001"])
def test_reprocess_other_spelling_of_successful_po_changes_nothing(work, spelling):
    repo, data = work
    pdf, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"
    tc, ki = data / "T&C출력" / "T&C_PO-1001.xlsx", data / "키인파일출력" / "키인_PO-1001.xlsx"
    before = {p: p.read_bytes() for p in (tc, ki, data / "T&C출력" / "누적장부_PO값.xlsx", data / "PO누적" / "PO누적.xlsx")}
    message = reprocess(repo, spelling, LATER)
    assert "PO번호 PO-1001 다시 처리해 줘" in message, message
    assert {p: p.read_bytes() for p in before} == before
    assert latest_by_fingerprint(data)[fingerprint(pdf)]["상태"] == "성공"
    assert pending(data, LATER.date()) == [] and not list((data / "백업").glob("T&C_*"))


def test_reprocess_other_spelling_with_stale_mark_keeps_success(work, monkeypatch):
    repo, data = work
    pdf, js = put_po(data)
    with monkeypatch.context() as m:
        crash_before(m, "_drop_marks")
        with pytest.raises(Crash):
            process_one(repo, js, NOW)
    assert latest_by_fingerprint(data)[fingerprint(pdf)]["상태"] == "성공" and marks(data)
    message = reprocess(repo, "PO1001", LATER)
    assert "PO번호 PO-1001 다시 처리해 줘" in message, message
    assert (data / "T&C출력" / "T&C_PO-1001.xlsx").exists() and (data / "키인파일출력" / "키인_PO-1001.xlsx").exists()
    assert len(ledger_rows(data, "누적장부_PO값.xlsx")) == 4 and len(po_rows(data)) == 4
    assert latest_by_fingerprint(data)[fingerprint(pdf)]["상태"] == "성공"


def test_unfinished_leftover_under_other_spelling_is_cleaned_with_recorded_number(work, monkeypatch):
    """성공 기록이 없을 때는 사용자가 다르게 적어도(po1001) 표시 · 기록에 적힌 PO번호로 치운다."""
    repo, data = work
    _, js = put_po(data)
    with monkeypatch.context() as m:
        crash_after(m, "update_ledger")
        with pytest.raises(Crash):
            process_one(repo, js, NOW)
    message = reprocess(repo, "po1001", LATER)
    assert "치웠습니다" in message, message
    assert po_rows(data) == [] and marks(data) == []
    assert not (data / "T&C출력" / "T&C_PO-1001.xlsx").exists()
    outcome = process_one(repo, js, datetime(2026, 11, 9, 16, 10, 0))
    assert outcome.status == "성공", outcome.reasons
    assert len(po_rows(data)) == 4
