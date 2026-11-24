import json
from datetime import date, datetime
from decimal import Decimal

import openpyxl
import pytest

from tests.helpers import ex_four_lines, table_four
from tests.test_cli import run, setup
from tests.test_process import NOW as PO_NOW, put_po, work  # noqa: F401  (work 는 시험 도구)
from workroom.compute import compute
from workroom.factory_codes import FACTORY_FILE, FactoryCode, add_codes
from workroom.keyin import KEYIN_SHEET, ROUNDED_MEMO, TpFill, fill_tp, write_keyin
from workroom.markup import item_code
from workroom.po_ledger import LedgerRow, read_ledger, update_ledger
from workroom.process import process_one, reprocess
from workroom.records import fingerprint, work_names
from workroom.tp import (
    APPLYING, CHECK, TP_COLUMNS, TP_RECORD, TP_SCHEMA_EXAMPLE, USED, WAIT, TpDoc, TpError, TpLine, TpUnreadable, load_tp, match_tp,
    tp_fill, unit_price,
)

NOW = datetime(2026, 11, 16, 10, 0, 0)
TODAY = NOW.date()

CODES = [("VTS-CDU-300", "ACMEMODEL1-00000001", "ACMEMODEL1/A"), ("VTS-MFD-12", "ACMEMODEL2-00000002", "ACMEMODEL2/B"),
         ("VTS-QD-DN25", "ACMEMODEL3-00000003", "ACMEMODEL3/C"), ("VTS-SENS-LEAK", "ACMEMODEL4-00000004", "ACMEMODEL4/D")]
TP_LINES = [
    {"공장사양코드": "ACMEMODEL1/A", "수량": "10", "정가": "12,000.00", "승인계수": "0.80", "승인TP": "96,190"},
    {"공장사양코드": "ACMEMODEL2/B", "수량": "4", "정가": "9,000.00", "승인계수": "0.82", "승인TP": "29,533"},
    {"공장사양코드": "ACMEMODEL3/C", "수량": "6", "정가": "3,000.00", "승인계수": "0.80", "승인TP": "14,767"},
    {"공장사양코드": "ACMEMODEL4/D", "수량": "1", "정가": "1,000.00", "승인계수": "0.95", "승인TP": "950"},
]


def doc(lines=None, q="Q000001", requested=date(2026, 11, 10), valid=date(2026, 12, 10)):
    lines = lines or [("ACMEMODEL1/A", "10", "96190")]
    return TpDoc("tp.pdf", "b" * 64, "SPR000001", q, requested, valid, [TpLine(s, Decimal(n), Decimal(t)) for s, n, t in lines])


def lrow(po="PO-1", line=1, spec="ACMEMODEL1/A", qty="10", tp="", po_date=date(2026, 11, 3), part="P-1"):
    return LedgerRow(po, "ACME", po_date, line, part, "F-1", spec, Decimal(qty), Decimal(0), Decimal(qty), tp, "", "키인_x.xlsx",
                     "", "진행 중")


# ---- 단가 ----
def test_unit_price_rounds_half_up_3():
    assert unit_price(Decimal("29533"), Decimal("12")) == (Decimal("2461.083"), True)
    assert unit_price(Decimal("96192"), Decimal("12")) == (Decimal("8016"), False)
    assert unit_price(Decimal("1.2345"), Decimal("1")) == (Decimal("1.235"), True)      # 넷째 자리 5 → 올림
    assert unit_price(Decimal("1.2344"), Decimal("1")) == (Decimal("1.234"), True)      # 넷째 자리 4 → 버림


def test_rounded_memo_wording():
    assert ROUNDED_MEMO == "합계 ÷ 수량, 소수 3자리 반올림"


# ---- 읽기 ----
def tp_body(**over):
    body = {"원본파일": "tp.pdf", "원본지문": "b" * 64, "읽기상태": "읽음", "읽지못한이유": "", "SPR번호": "SPR000001",
            "Q번호": "Q000001", "요청일": "2026-11-10", "유효기간": "2026-12-10", "통화": "EUR", "숫자표기": "1,234.56",
            "품목": TP_LINES, "메모": ""}
    body.update(over)
    return body


def write_json(path, body):
    path.write_text(json.dumps(body, ensure_ascii=False), encoding="utf-8")
    return path


def test_load_tp_reads_exact_values(tmp_path):
    tp = load_tp(write_json(tmp_path / "t.json", tp_body(숫자표기="1.234,56", 품목=[
        {"공장사양코드": "ACMEMODEL1/A", "수량": "10", "정가": "1", "승인계수": "1", "승인TP": "1.234,50"}])))
    assert tp.q_no == "Q000001" and tp.spr == "SPR000001" and tp.requested == date(2026, 11, 10)
    assert tp.valid_until == date(2026, 12, 10)
    assert tp.lines == [TpLine("ACMEMODEL1/A", Decimal("10"), Decimal("1234.50"))]


@pytest.mark.parametrize("over, word", [
    ({"Q번호": ""}, "Q번호"), ({"요청일": "11/10"}, "요청일"), ({"유효기간": ""}, "유효기간"), ({"품목": []}, "품목"),
    ({"숫자표기": "x"}, "숫자표기"), ({"원본지문": "short"}, "원본지문"),
    ({"품목": [{"공장사양코드": "", "수량": "1", "승인TP": "1"}]}, "공장사양코드"),
    ({"품목": [{"공장사양코드": "A", "수량": "0", "승인TP": "1"}]}, "수량"),
    ({"품목": [{"공장사양코드": "A", "수량": "1", "승인TP": "abc"}]}, "승인TP"),
])
def test_load_tp_bad_shape(tmp_path, over, word):
    with pytest.raises(TpError, match=word):
        load_tp(write_json(tmp_path / "t.json", tp_body(**over)))


def test_load_tp_unreadable(tmp_path):
    with pytest.raises(TpUnreadable) as e:
        load_tp(write_json(tmp_path / "t.json", {"원본파일": "tp.pdf", "원본지문": "b" * 64, "읽기상태": "읽지 못함", "읽지못한이유": "흐림"}))
    assert e.value.reason == "흐림" and e.value.fingerprint == "b" * 64


def test_schema_example_loads(tmp_path):
    assert set(TP_SCHEMA_EXAMPLE) >= {"SPR번호", "Q번호", "요청일", "유효기간", "품목", "숫자표기"}
    assert set(TP_SCHEMA_EXAMPLE["품목"][0]) == {"공장사양코드", "수량", "정가", "승인계수", "승인TP"}
    body = dict(TP_SCHEMA_EXAMPLE)
    body["원본지문"] = "c" * 64
    assert load_tp(write_json(tmp_path / "t.json", body)).q_no


# ---- 맞추기 ----
def test_match_tp_single_po():
    ledger = [lrow("PO-1", 1, "ACMEMODEL1/A", "10"), lrow("PO-1", 2, "ACMEMODEL2/B", "4"), lrow("PO-2", 1, "ACMEMODEL9/Z", "3")]
    m = match_tp(doc([("acmemodel1/a", "10", "1"), ("\\ACMEMODEL2/B", "4", "2")]), ledger, TODAY)   # 대소문자 · 앞 역슬래시 무시
    assert m.po_no == "PO-1" and m.state == USED


def test_match_tp_two_pos_no_update():
    ledger = [lrow("PO-1"), lrow("PO-2")]
    m = match_tp(doc(), ledger, TODAY)
    assert m.po_no is None and m.state == CHECK and "PO-1" in m.reason and "PO-2" in m.reason and "둘 이상" in m.reason


def test_match_tp_partial_lines_no_update():
    ledger = [lrow("PO-1", 1, "ACMEMODEL1/A", "10"), lrow("PO-1", 2, "ACMEMODEL2/B", "4")]
    m = match_tp(doc(), ledger, TODAY)            # TP 는 한 줄뿐 → PO 에 남는 줄
    assert m.po_no is None and m.state == WAIT and "일부" in m.reason
    m2 = match_tp(doc([("ACMEMODEL1/A", "10", "1"), ("ACMEMODEL2/B", "4", "1"), ("ACMEMODEL3/C", "6", "1")]), ledger, TODAY)
    assert m2.po_no is None and m2.state == WAIT and "일부" in m2.reason       # TP 에 남는 줄


def test_match_tp_quantity_differs_is_partial():
    m = match_tp(doc([("ACMEMODEL1/A", "9", "1")]), [lrow("PO-1", qty="10")], TODAY)
    assert m.po_no is None and m.state == WAIT and "일부" in m.reason


def test_match_tp_no_po_waits():
    m = match_tp(doc(), [lrow("PO-1", spec="ACMEMODEL9/Z")], TODAY)
    assert m.po_no is None and m.state == WAIT
    assert match_tp(doc(), [], TODAY).state == WAIT


def test_match_tp_expired():
    m = match_tp(doc(valid=date(2026, 11, 15)), [lrow("PO-1")], TODAY)
    assert m.po_no is None and m.state == CHECK and "유효기간" in m.reason
    assert match_tp(doc(valid=TODAY), [lrow("PO-1")], TODAY).po_no == "PO-1"        # 오늘까지는 유효


def test_match_tp_requested_before_po_date():
    m = match_tp(doc(requested=date(2026, 11, 2)), [lrow("PO-1", po_date=date(2026, 11, 3))], TODAY)
    assert m.po_no is None and m.state == WAIT and "발주일" in m.reason
    assert match_tp(doc(requested=date(2026, 11, 3)), [lrow("PO-1", po_date=date(2026, 11, 3))], TODAY).po_no == "PO-1"


def test_match_tp_skips_pos_that_already_have_tp():
    m = match_tp(doc(), [lrow("PO-1", tp="Q9"), lrow("PO-2")], TODAY)
    assert m.po_no == "PO-2"


def test_match_tp_po_with_blank_spec_is_not_a_candidate():
    ledger = [lrow("PO-1", 1, "ACMEMODEL1/A", "10"), lrow("PO-1", 2, "", "4")]
    m = match_tp(doc(), ledger, TODAY)
    assert m.po_no is None and m.state == WAIT and "공장 사양 코드가 없는 품목" in m.reason and "PO-1" in m.reason


def test_match_tp_repeated_lines_count_quantity_pairs():
    ledger = [lrow("PO-1", 1, "ACMEMODEL1/A", "5"), lrow("PO-1", 2, "ACMEMODEL1/A", "5")]
    assert match_tp(doc([("ACMEMODEL1/A", "5", "1"), ("ACMEMODEL1/A", "5", "1")]), ledger, TODAY).po_no == "PO-1"
    assert match_tp(doc([("ACMEMODEL1/A", "5", "1")]), ledger, TODAY).po_no is None


# ---- TpFill ----
def test_tp_fill_values_and_label():
    rows = [lrow("PO-1", 1, "ACMEMODEL1/A", "10", part="VTS-CDU-300"), lrow("PO-1", 2, "ACMEMODEL2/B", "6", part="VTS-MFD-12")]
    fill = tp_fill(doc([("ACMEMODEL1/A", "10", "96190"), ("ACMEMODEL2/B", "6", "14767")], q="Q000123"), rows)
    assert fill.label == "Q000123 · 요청 2026-11-10 · 유효 2026-12-10"
    assert fill.lines[item_code("VTS-CDU-300")] == (Decimal("9619"), Decimal("96190"), False)
    assert fill.lines[item_code("VTS-MFD-12")] == (Decimal("2461.167"), Decimal("14767"), True)


def test_tp_fill_same_item_code_twice_is_error():
    rows = [lrow("PO-1", 1, "ACMEMODEL1/A", "10", part="P-1"), lrow("PO-1", 2, "ACMEMODEL1/A", "5", part="P-1")]
    with pytest.raises(TpError, match="같은 품목코드"):
        tp_fill(doc([("ACMEMODEL1/A", "10", "1"), ("ACMEMODEL1/A", "5", "1")]), rows)


# ---- fill_tp ----
CDU = {item_code(p): FactoryCode(p, f, s) for p, f, s in CODES}


def make_keyin(tmp_path):
    path = tmp_path / "키인_PO-1001.xlsx"
    write_keyin(path, compute(ex_four_lines(), table_four()), CDU, None, PO_NOW)
    return path


def full_fill():
    return TpFill("Q000001 · 요청 2026-11-10 · 유효 2026-12-10", {
        item_code("VTS-CDU-300"): (Decimal("9619"), Decimal("96190"), False),
        item_code("VTS-QD-DN25"): (Decimal("2461.167"), Decimal("14767"), True)})


def test_fill_tp_writes_l_m_n_b5_total_and_backup(tmp_path):
    path = make_keyin(tmp_path)
    fill_tp(path, full_fill(), tmp_path / "백업", NOW)
    ws = openpyxl.load_workbook(path)[KEYIN_SHEET]
    assert ws["B5"].value == "Q000001 · 요청 2026-11-10 · 유효 2026-12-10"
    assert Decimal(str(ws["L8"].value)) == Decimal("9619") and Decimal(str(ws["M8"].value)) == Decimal("96190")
    assert ws["N8"].value is None
    assert Decimal(str(ws["L10"].value)) == Decimal("2461.167") and ws["N10"].value == ROUNDED_MEMO
    assert ws["L9"].value is None and ws["L11"].value is None
    assert Decimal(str(ws["M13"].value)) == Decimal("110957")            # 유로 합계 = TP 합계 그대로
    assert list((tmp_path / "백업").glob("키인_PO-1001_*.xlsx"))


def test_fill_tp_locked_or_missing_line_or_already_filled(tmp_path, monkeypatch):
    path = make_keyin(tmp_path)
    before = path.read_bytes()
    bad = TpFill("L", {item_code("NOPE-0001"): (Decimal(1), Decimal(1), False)})
    with pytest.raises(Exception, match="(?i)nope"):
        fill_tp(path, bad, tmp_path / "백업", NOW)
    monkeypatch.setattr("workroom.excel_out.is_locked", lambda p: True)
    with pytest.raises(Exception, match="열려 있습니다"):
        fill_tp(path, full_fill(), tmp_path / "백업", NOW)
    assert path.read_bytes() == before
    monkeypatch.undo()
    fill_tp(path, full_fill(), tmp_path / "백업", NOW)
    with pytest.raises(Exception, match="이미"):
        fill_tp(path, full_fill(), tmp_path / "백업", NOW)


# ---- 명령 · 흐름 ----
def put_codes(data):
    add_codes(data / FACTORY_FILE, CODES, "시험", PO_NOW, data / "백업")


def put_tp(data, name="tp_Q000001.pdf", **over):
    pdf = data / "Approved TP" / name
    pdf.write_bytes(b"%PDF fake tp " + name.encode())
    print_ = fingerprint(pdf)
    body = tp_body(원본파일=name, 원본지문=print_, **over)
    js = work_names(data, print_)[1]
    js.parent.mkdir(parents=True, exist_ok=True)
    write_json(js, body)
    return pdf, js


def tp_records(data):
    import csv
    path = data / TP_RECORD
    return list(csv.DictReader(open(path, encoding="utf-8-sig", newline=""))) if path.exists() else []


def test_constants():
    assert TP_RECORD == "TP기록.csv" and (USED, WAIT, CHECK) == ("넣음", "아직 쓰지 않음", "확인필요")
    assert TP_COLUMNS == ["처리일시", "원본파일", "원본지문", "상태", "PO번호", "사유"]


def test_tp_apply_updates_keyin_ledger_record(work, capsys):
    repo, data = work
    put_codes(data)
    _, js = put_po(data)
    assert process_one(repo, js, PO_NOW).status == "성공"
    _, tpjs = put_tp(data)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    lines = out.splitlines()
    assert code == 0 and lines[0] == "결과: 넣음", out
    assert any(l.startswith("키인 파일: 키인_PO-1001.xlsx") for l in lines)
    assert "TP 가 아직 없는 PO: 없음" in lines
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx")[KEYIN_SHEET]
    assert Decimal(str(ws["L8"].value)) == Decimal("9619") and Decimal(str(ws["M8"].value)) == Decimal("96190")
    assert ws["N8"].value is None
    assert Decimal(str(ws["L10"].value)) == Decimal("2461.167") and ws["N10"].value == "합계 ÷ 수량, 소수 3자리 반올림"
    assert ws["B5"].value == "Q000001 · 요청 2026-11-10 · 유효 2026-12-10"
    assert {r.tp for r in read_ledger(data)} == {"Q000001"}
    recs = tp_records(data)
    assert [(r["상태"], r["PO번호"]) for r in recs] == [(APPLYING, "PO-1001"), (USED, "PO-1001")]   # 넣기 전에 「넣는 중」(검증2 F3)
    assert list((data / "백업").glob("키인_PO-1001_*.xlsx")) and list((data / "백업").glob("PO누적_*.xlsx"))


def test_tp_apply_no_matching_po_waits(work, capsys):
    repo, data = work
    put_codes(data)
    _, tpjs = put_tp(data)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert code == 0 and out.splitlines()[0] == "결과: 아직 쓰지 않음"
    assert [r["상태"] for r in tp_records(data)] == [WAIT]


def test_tp_apply_partial_waits_and_changes_nothing(work, capsys):
    repo, data = work
    put_codes(data)
    _, js = put_po(data)
    process_one(repo, js, PO_NOW)
    keyin = data / "키인파일출력" / "키인_PO-1001.xlsx"
    before = keyin.read_bytes()
    _, tpjs = put_tp(data, 품목=TP_LINES[:3])
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert out.splitlines()[0] == "결과: 아직 쓰지 않음" and "사유:" in out and "일부" in out
    assert keyin.read_bytes() == before and {r.tp for r in read_ledger(data)} == {""}
    assert [r["상태"] for r in tp_records(data)] == [WAIT]
    assert "TP 가 아직 없는 PO: PO-1001" in out


def test_tp_apply_second_time_is_skipped(work, capsys):
    repo, data = work
    put_codes(data)
    process_one(repo, put_po(data)[1], PO_NOW)
    _, tpjs = put_tp(data)
    run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert out.splitlines()[0] == "결과: 건너뜀" and [r["상태"] for r in tp_records(data)] == [APPLYING, USED]


def test_tp_apply_locked_ledger_writes_nothing(work, capsys, monkeypatch):
    repo, data = work
    put_codes(data)
    process_one(repo, put_po(data)[1], PO_NOW)
    keyin = data / "키인파일출력" / "키인_PO-1001.xlsx"
    before = keyin.read_bytes()
    _, tpjs = put_tp(data)
    ledger = data / "PO누적" / "PO누적.xlsx"
    real = __import__("workroom.excel_out", fromlist=["is_locked"]).is_locked
    monkeypatch.setattr("workroom.tp.is_locked", lambda p: p == ledger or real(p))
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert code == 1 and "PO누적" in out and "열려" in out
    assert keyin.read_bytes() == before and tp_records(data) == []


def test_tp_apply_locked_keyin_writes_nothing(work, capsys, monkeypatch):
    repo, data = work
    put_codes(data)
    process_one(repo, put_po(data)[1], PO_NOW)
    keyin = data / "키인파일출력" / "키인_PO-1001.xlsx"
    _, tpjs = put_tp(data)
    monkeypatch.setattr("workroom.tp.is_locked", lambda p: p == keyin)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert code == 1 and "키인_PO-1001" in out and "열려" in out
    assert {r.tp for r in read_ledger(data)} == {""} and tp_records(data) == []


def test_tp_apply_ledger_failure_restores_keyin(work, capsys, monkeypatch):
    repo, data = work
    put_codes(data)
    process_one(repo, put_po(data)[1], PO_NOW)
    keyin = data / "키인파일출력" / "키인_PO-1001.xlsx"
    before = keyin.read_bytes()
    _, tpjs = put_tp(data)

    def boom(*a, **k):
        raise OSError("디스크")
    monkeypatch.setattr("workroom.tp.update_ledger", boom)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))   # 영어 오류 화면 대신 쉬운 안내(검증6)
    assert code == 1 and "파일을 쓰거나 읽지 못해 멈췄습니다" in out and "다시" in out, out
    assert keyin.read_bytes() == before and [(r["상태"], r["PO번호"]) for r in tp_records(data)] == [(APPLYING, "PO-1001")]
    monkeypatch.undo()                                       # 다시 하면 같은 PO 에 마저 넣는다
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert code == 0 and out.splitlines()[0] == "결과: 넣음", out
    assert [r["상태"] for r in tp_records(data)] == [APPLYING, USED] and {r.tp for r in read_ledger(data)} == {"Q000001"}


def test_tp_apply_unreadable_json_is_recorded_as_check(work, capsys):
    repo, data = work
    pdf, js = put_tp(data)
    write_json(js, {"원본파일": pdf.name, "원본지문": fingerprint(pdf), "읽기상태": "읽지 못함", "읽지못한이유": "흐림"})
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(js))
    assert out.splitlines()[0] == "결과: 확인필요" and "흐림" in out
    assert [r["상태"] for r in tp_records(data)] == [CHECK]


def test_tp_apply_broken_json_prints_reason(work, capsys):
    repo, data = work
    _, js = put_tp(data, Q번호="")
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(js))
    assert out.splitlines()[0] == "결과: 확인필요" and "Q번호" in out


def test_tp_waits_then_used_when_po_arrives(work, capsys):
    repo, data = work
    put_codes(data)
    _, tpjs = put_tp(data)
    run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert [r["상태"] for r in tp_records(data)] == [WAIT]
    outcome = process_one(repo, put_po(data)[1], datetime(2026, 11, 16, 11, 0, 0))
    assert outcome.status == "성공", outcome.reasons
    assert any("TP" in n and "Q000001" in n for n in outcome.notes)
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx")[KEYIN_SHEET]
    assert ws["B5"].value == "Q000001 · 요청 2026-11-10 · 유효 2026-12-10"
    assert Decimal(str(ws["M8"].value)) == Decimal("96190") and ws["L9"].value is not None
    assert {r.tp for r in read_ledger(data)} == {"Q000001"}
    assert [(r["상태"], r["PO번호"]) for r in tp_records(data)] == [(WAIT, ""), (USED, "PO-1001")]


def test_process_does_not_use_tp_that_does_not_match(work):
    repo, data = work
    put_codes(data)
    put_tp(data, 품목=TP_LINES[:2])
    from workroom.tp import append_tp_record
    pdf = next((data / "Approved TP").iterdir())
    append_tp_record(data, {"처리일시": "x", "원본파일": pdf.name, "원본지문": fingerprint(pdf), "상태": WAIT})
    outcome = process_one(repo, put_po(data)[1], datetime(2026, 11, 16, 11, 0, 0))
    assert outcome.status == "성공"
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx")[KEYIN_SHEET]
    assert ws["B5"].value is None and {r.tp for r in read_ledger(data)} == {""}
    assert [r["상태"] for r in tp_records(data)] == [WAIT]


def test_process_failure_leaves_waiting_tp_unrecorded(work, capsys, monkeypatch):
    repo, data = work
    put_codes(data)
    _, tpjs = put_tp(data)
    run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    import workroom.process as proc

    def boom(*a, **k):
        raise RuntimeError("PO누적 쓰기 실패")
    monkeypatch.setattr(proc, "update_ledger", boom)
    outcome = process_one(repo, put_po(data)[1], datetime(2026, 11, 16, 11, 0, 0))
    assert outcome.status != "성공"
    assert [r["상태"] for r in tp_records(data)] == [WAIT]
    assert not (data / "키인파일출력" / "키인_PO-1001.xlsx").exists()


def test_reprocess_puts_used_tp_back_to_waiting(work, capsys):
    repo, data = work
    put_codes(data)
    process_one(repo, put_po(data)[1], PO_NOW)
    _, tpjs = put_tp(data)
    run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert [r["상태"] for r in tp_records(data)] == [APPLYING, USED]
    assert "다시 처리할 준비" in reprocess(repo, "PO-1001", datetime(2026, 11, 16, 12, 0, 0))
    assert [r["상태"] for r in tp_records(data)] == [APPLYING, USED, WAIT]
    outcome = process_one(repo, put_po(data)[1], datetime(2026, 11, 16, 13, 0, 0))
    assert outcome.status == "성공"
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx")[KEYIN_SHEET]
    assert ws["B5"].value is not None and tp_records(data)[-1]["상태"] == USED


def test_tp_pending_skips_used(work, capsys):
    repo, data = work
    put_codes(data)
    process_one(repo, put_po(data)[1], PO_NOW)
    pdf1, js1 = put_tp(data, "tp1.pdf")
    pdf2, js2 = put_tp(data, "tp2.pdf", Q번호="Q000002", 품목=[TP_LINES[0]])
    code, out = run(capsys, "--repo", str(repo), "tp-pending")
    lines = out.strip().splitlines()
    assert lines[-1] == "대기 2건"
    items = json.loads("\n".join(lines[:-1]))
    assert {i["원본파일"] for i in items} == {"tp1.pdf", "tp2.pdf"}
    assert set(items[0]) == {"파일", "원본파일", "지문", "이전상태", "읽을파일", "추출파일"}
    assert all(i["추출파일"].endswith(".json") and i["읽을파일"].endswith(".pdf") for i in items)
    run(capsys, "--repo", str(repo), "tp-apply", str(js1))
    code, out = run(capsys, "--repo", str(repo), "tp-pending")
    lines = out.strip().splitlines()
    assert lines[-1] == "대기 1건"
    assert [i["원본파일"] for i in json.loads("\n".join(lines[:-1]))] == ["tp2.pdf"]


def test_tp_pending_empty_and_missing_folder(work, capsys):
    repo, data = work
    code, out = run(capsys, "--repo", str(repo), "tp-pending")
    assert code == 0 and out.strip().splitlines()[-1] == "대기 0건"
    (data / "Approved TP").rmdir()
    code, out = run(capsys, "--repo", str(repo), "tp-pending")
    assert "Approved TP 폴더가 없습니다" in out and out.strip().splitlines()[-1] == "대기 0건"


def test_unrelated_old_po_does_not_trap_tp_for_new_po(work, capsys):
    repo, data = work
    put_codes(data)
    old = [lrow("PO-OLD", 1, "ACMEMODEL1/A", "5", part="VTS-CDU-300", po_date=date(2026, 11, 1))]
    old[0].keyin = "키인_PO-OLD.xlsx"
    update_ledger(data, NOW, lambda rows: rows + old)
    _, tpjs = put_tp(data, 품목=TP_LINES[:2])           # 새 PO 는 A 10 · B 4 두 줄이 아니라 네 줄이므로 아래에서 PO 를 맞춘다
    _, tpjs = put_tp(data, "tp_new.pdf", 품목=TP_LINES)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert out.splitlines()[0] == "결과: 아직 쓰지 않음" and "PO-OLD" in out and "일부" in out
    assert [r["상태"] for r in tp_records(data)] == [WAIT]
    outcome = process_one(repo, put_po(data)[1], datetime(2026, 11, 16, 11, 0, 0))
    assert outcome.status == "성공", outcome.reasons
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx")[KEYIN_SHEET]
    assert Decimal(str(ws["L8"].value)) == Decimal("9619") and Decimal(str(ws["M9"].value)) == Decimal("29533")
    assert {r.po_no: r.tp for r in read_ledger(data) if r.line == 1} == {"PO-OLD": "", "PO-1001": "Q000001"}
    assert [r["상태"] for r in tp_records(data)] == [WAIT, USED]


# ---- 49: 기다리던 TP 는 PO누적의 다른 PO 와도 맞춰 본다 ----
def test_waiting_tp_not_given_to_new_po_when_existing_po_matches_too(work, capsys):
    repo, data = work
    put_codes(data)
    qty = {"ACMEMODEL1/A": "10", "ACMEMODEL2/B": "4", "ACMEMODEL3/C": "6", "ACMEMODEL4/D": "1"}
    rows = []
    for i, (cust, _, spec) in enumerate(CODES, start=1):
        row = lrow("PO-X", i, "", qty[spec], part=cust, po_date=date(2026, 11, 1))   # 사양 코드가 아직 비어 있음
        row.keyin = "키인_PO-X.xlsx"
        rows.append(row)
    update_ledger(data, NOW, lambda old: old + rows)
    _, tpjs = put_tp(data)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert out.splitlines()[0] == "결과: 아직 쓰지 않음", out
    spec_of = {c: s for c, _, s in CODES}

    def fill(all_rows):                                  # factory-add 처럼 나중에 PO-X 의 사양 코드가 채워짐
        for r in all_rows:
            if r.po_no == "PO-X":
                r.spec = spec_of[r.part]
        return all_rows
    update_ledger(data, NOW, fill)
    outcome = process_one(repo, put_po(data)[1], datetime(2026, 11, 16, 11, 0, 0))
    assert outcome.status == "성공", outcome.reasons
    assert {r.po_no: r.tp for r in read_ledger(data)} == {"PO-X": "", "PO-1001": ""}
    assert [r["상태"] for r in tp_records(data)] == [WAIT]
    assert any("PO-X" in n and "PO-1001" in n and "Q000001" in n for n in outcome.notes), outcome.notes
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx")[KEYIN_SHEET]
    assert ws["B5"].value is None


def test_waiting_tp_that_fits_an_existing_po_only_is_left_waiting(work, capsys):
    repo, data = work
    put_codes(data)
    existing = [lrow("PO-X", 1, "ACMEMODEL1/A", "10", part="VTS-CDU-300", po_date=date(2026, 11, 1))]
    existing[0].keyin = "키인_PO-X.xlsx"
    update_ledger(data, NOW, lambda old: old + existing)
    pdf, _ = put_tp(data, 품목=[TP_LINES[0]])
    from workroom.tp import append_tp_record
    append_tp_record(data, {"처리일시": "x", "원본파일": pdf.name, "원본지문": fingerprint(pdf), "상태": WAIT})
    outcome = process_one(repo, put_po(data)[1], datetime(2026, 11, 16, 11, 0, 0))
    assert outcome.status == "성공", outcome.reasons
    assert {r.tp for r in read_ledger(data)} == {""} and [r["상태"] for r in tp_records(data)] == [WAIT]


# ---- 설계 24.7: 유효기간 지난 TP 는 사용자 확인 후 넣기 ----
def test_match_tp_expired_allowed_after_confirmation():
    m = match_tp(doc(valid=date(2026, 11, 15)), [lrow("PO-1")], TODAY, allow_expired=True)
    assert m.po_no == "PO-1" and m.state == USED
    m2 = match_tp(doc(valid=date(2026, 11, 15)), [lrow("PO-1"), lrow("PO-2")], TODAY, allow_expired=True)
    assert m2.po_no is None and m2.state == CHECK and "둘 이상" in m2.reason   # 다른 이유는 넘기지 않는다


def test_tp_apply_expired_stops_then_goes_in_with_flag(work, capsys):
    repo, data = work
    put_codes(data)
    _, js = put_po(data)
    assert process_one(repo, js, PO_NOW).status == "성공"
    _, tpjs = put_tp(data, 유효기간="2026-11-01")
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert out.splitlines()[0] == "결과: 확인필요" and "유효기간(2026-11-01)이 지났습니다" in out and "--allow-expired" in out
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx")[KEYIN_SHEET]
    assert ws["L8"].value is None                                  # 아직 넣지 않음
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs), "--allow-expired")
    assert code == 0 and out.splitlines()[0] == "결과: 넣음", out
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx")[KEYIN_SHEET]
    assert Decimal(str(ws["M8"].value)) == Decimal("96190")
    assert "유효 2026-11-01" in ws["B5"].value and "유효기간 지난 TP, 사용자 확인" in ws["B5"].value
    recs = tp_records(data)
    assert [r["상태"] for r in recs] == [CHECK, APPLYING, USED]
    assert "유효기간 지난 TP, 사용자 확인" in recs[-1]["사유"]


def test_allow_expired_does_nothing_special_for_valid_tp(work, capsys):
    repo, data = work
    put_codes(data)
    _, js = put_po(data)
    assert process_one(repo, js, PO_NOW).status == "성공"
    _, tpjs = put_tp(data)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs), "--allow-expired")
    assert out.splitlines()[0] == "결과: 넣음"
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx")[KEYIN_SHEET]
    assert ws["B5"].value == "Q000001 · 요청 2026-11-10 · 유효 2026-12-10"
    assert "사용자 확인" not in tp_records(data)[-1]["사유"]


def test_waiting_tp_that_expired_is_reported_at_po_time(work, capsys):
    repo, data = work
    put_codes(data)
    _, tpjs = put_tp(data, 유효기간="2026-11-12")
    from workroom.tp import apply_tp
    assert apply_tp(data, tpjs, datetime(2026, 11, 11, 9, 0, 0)).state == WAIT   # 11-11 에는 아직 유효 → 기다림
    assert [r["상태"] for r in tp_records(data)] == [WAIT]
    outcome = process_one(repo, put_po(data)[1], datetime(2026, 11, 16, 11, 0, 0))
    assert outcome.status == "성공"
    assert any("Q000001" in n and "유효기간" in n for n in outcome.notes)
    assert {r.tp for r in read_ledger(data)} == {""}


# ---- 설계 24.9: TP 금액 · 합계는 TP 서류 글자 그대로(계산 · 반올림 없음) ----
def _keyin_tp_total(data):
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx")[KEYIN_SHEET]
    total_row = next(r for r in range(8, 30) if ws.cell(r, 1).value == "Total")
    return Decimal(str(ws.cell(total_row, 13).value)), [Decimal(str(ws.cell(r, 13).value)) for r in range(8, 12)]


def test_load_tp_reads_document_subtotal(tmp_path):
    body = tp_body(**{"승인TP합계": "141,439"})
    assert load_tp(write_json(tmp_path / "t.json", body)).subtotal == Decimal("141439")
    assert load_tp(write_json(tmp_path / "u.json", tp_body())).subtotal is None    # 옛 추출 파일도 읽는다


def test_keyin_tp_total_is_document_subtotal_not_line_sum(work, capsys):
    repo, data = work
    put_codes(data)
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    _, tpjs = put_tp(data, **{"승인TP합계": "141,439"})      # 서류의 줄 금액 합은 141,440(서류가 줄을 반올림해 적음)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert out.splitlines()[0] == "결과: 넣음", out
    total, lines = _keyin_tp_total(data)
    assert lines == [Decimal("96190"), Decimal("29533"), Decimal("14767"), Decimal("950")]   # 줄 금액 = 서류 그대로
    assert total == Decimal("141439")                                                         # 합계 = 서류 그대로
    assert "알림:" in out and "141,440" in out and "141,439" in out


def test_keyin_tp_total_without_document_subtotal_warns(work, capsys):
    repo, data = work
    put_codes(data)
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    _, tpjs = put_tp(data)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert out.splitlines()[0] == "결과: 넣음"
    assert _keyin_tp_total(data)[0] == Decimal("141440")
    assert "알림:" in out and "승인TP합계" in out


def test_keyin_tp_total_matching_subtotal_has_no_warning(work, capsys):
    repo, data = work
    put_codes(data)
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    _, tpjs = put_tp(data, **{"승인TP합계": "141,440"})
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert _keyin_tp_total(data)[0] == Decimal("141440") and "알림:" not in out


def test_waiting_tp_put_at_po_time_uses_document_subtotal(work, capsys):
    repo, data = work
    put_codes(data)
    _, tpjs = put_tp(data, **{"승인TP합계": "141,439"})
    run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    outcome = process_one(repo, put_po(data)[1], datetime(2026, 11, 16, 11, 0, 0))
    assert outcome.status == "성공"
    assert _keyin_tp_total(data)[0] == Decimal("141439")
    assert any("141,439" in n for n in outcome.notes)
