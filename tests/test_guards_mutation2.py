"""변이 시험 2차(검증2 고침 2e90352..8f150af 의 새 방어를 일부러 망가뜨려 보기)에서 기존 시험이 잡지 못한 방어를 지키는 시험.

각 시험 위의 주석은 어떤 변이를 잡는지 적는다(.superpowers/verify2/7-mutation2.md 의 변이 번호).
가짜 자료(ACME)만 쓴다.
"""
import pytest

from tests.test_process import FOUR_LINES, put_po, work  # noqa: F401  (work 는 시험 도구)
from tests.test_process import NOW as PO_NOW
from workroom.process import process_one
from workroom.records import (
    RECORD_COLUMNS, RECORD_FILE, RecordError, RecordFileError, append_record, latest_by_fingerprint, read_records, set_aside,
)


# N06: PO 정리가 부가세 맞추기(settle_vat)의 자리 넘침(유효 60자리)을 잡지 않으면 오류 화면으로 멈춘다.
# 품목 금액 합이 60자리를 넘어야 정확히 더할 수 있고(부가세가 있을 때만 settle_vat 이 더한다), 검산(check)은 그 앞이 아니다.
def test_vat_po_whose_item_sum_needs_too_many_digits_is_check_not_crash(work):
    repo, data = work
    big, tiny = "1" + "0" * 40, "0." + "0" * 25 + "1"
    lines = [dict(FOUR_LINES[0], 수량="1", 단가=big, 금액=big), dict(FOUR_LINES[1], 수량="1", 단가=tiny, 금액=tiny)]
    _, js = put_po(data, 품목=lines, PO합계=big, 기타금액=[{"이름": "부가세", "금액": "10"}])
    outcome = process_one(repo, js, PO_NOW)
    assert outcome.status == "확인필요", outcome
    assert any("60자리" in r for r in outcome.reasons), outcome.reasons
    assert not (data / "T&C출력" / "T&C_PO-1001.xlsx").exists()


# R05: 지금 머리글 그대로인 기록 파일의 마지막 줄 끝에 줄바꿈이 없으면(손으로 고침) 줄바꿈을 먼저 넣고 덧붙인다.
# 빠뜨리면 새 줄이 마지막 줄의 끝 칸에 붙어 두 줄이 한 줄로 망가진다(옛 머리글 파일은 다시 쓰기로 가서 이 길을 타지 않는다).
def test_append_after_last_line_without_newline_keeps_both_rows(tmp_path):
    path = tmp_path / RECORD_FILE
    last = ",".join(["2026-11-16 10:00:00", "a.pdf", "ab", "성공"] + [""] * (len(RECORD_COLUMNS) - 4))
    path.write_bytes(("\ufeff" + ",".join(RECORD_COLUMNS) + "\r\n" + last).encode("utf-8"))
    append_record(tmp_path, {"처리일시": "2026-11-16 11:00:00", "원본파일": "b.pdf", "원본지문": "cd", "상태": "확인필요"})
    rows = read_records(tmp_path)
    assert [(r["원본파일"], r["상태"]) for r in rows] == [("a.pdf", "성공"), ("b.pdf", "확인필요")], rows


# R06: 머리글에 모르는 칸이 있는 기록 파일은 칸을 맞춰 다시 쓰지 않고 멈춘다(그 칸의 값을 조용히 버리지 않게).
def test_append_refuses_record_with_unknown_header_column(tmp_path):
    path = tmp_path / RECORD_FILE
    raw = "\ufeff처리일시,원본파일,원본지문,상태,모르는칸\r\n2026-11-16 10:00:00,a.pdf,ab,성공,손으로 적은 값\r\n".encode("utf-8")
    path.write_bytes(raw)
    with pytest.raises(RecordFileError, match="모르는 칸"):
        append_record(tmp_path, {"처리일시": "2026-11-16 11:00:00", "원본파일": "b.pdf", "원본지문": "cd", "상태": "성공"})
    assert path.read_bytes() == raw


# R11: po-hold --undo 는 따로 둔 PO 만 되돌린다. 확인필요 PO 에 --undo 를 하면 「취소」 줄을 남기지 않고 멈춘다.
def test_po_hold_undo_refuses_a_po_that_was_not_set_aside(work):
    from tests.test_po_hold import bad_sum
    repo, data = work
    pdf, js = bad_sum(data)
    assert process_one(repo, js, PO_NOW).status == "확인필요"
    before = (data / RECORD_FILE).read_bytes()
    with pytest.raises(RecordError, match="따로 둔 PO 가 아닙니다"):
        set_aside(data, "ACME_PO_2002.pdf", "", PO_NOW, undo=True)
    assert (data / RECORD_FILE).read_bytes() == before
    assert [r["상태"] for r in latest_by_fingerprint(data).values()] == ["확인필요"]


# ---- TP: 다툼 규칙 · 넣는 중 ----
def _tp_print(js):
    import json
    return json.loads(js.read_text(encoding="utf-8"))["원본지문"]


# T08: PO 를 다시 처리하면 그 PO 에 「넣는 중」(앞 실행이 넣다 꺼짐)인 TP 도 「아직 쓰지 않음」으로 되돌린다.
# 되돌리지 않으면 그 TP 는 지운 PO 를 계속 붙잡고(넣는 중) 다른 TP · 새로 만든 PO 와 맞춰 보지 못한다.
def test_reprocess_puts_an_applying_tp_back_to_waiting(work):
    from tests.test_tp import CODES, put_tp
    from workroom.factory_codes import FACTORY_FILE, add_codes
    from workroom.process import reprocess
    from workroom.tp import APPLYING, WAIT, latest_tp, record
    repo, data = work
    add_codes(data / FACTORY_FILE, CODES, "시험", PO_NOW, data / "백업")
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    _, js = put_tp(data)
    record(data, PO_NOW, "tp_Q000001.pdf", _tp_print(js), APPLYING, "PO-1001", "시험: 넣다 꺼짐")
    reprocess(repo, "PO-1001", PO_NOW)
    assert [(r["상태"], r["PO번호"]) for r in latest_tp(data).values()] == [(WAIT, "")]


# T02: PO 정리 때 이 PO 에 맞는 TP 가 「확인필요」 하나뿐이면 넣지 않는다(확인필요 TP 는 「새 TP 왔어」로 사람이 확인한 뒤 넣는다).
# 다른 기다리던 TP(맞지 않음)가 있어야 맞춰 보기가 시작된다.
def test_po_time_does_not_put_a_tp_that_is_waiting_for_a_check(work, capsys):
    from datetime import datetime as dt
    from tests.test_cli import run
    from tests.test_tp import CODES, TP_LINES, put_tp
    from workroom.factory_codes import FACTORY_FILE, add_codes
    from workroom.po_ledger import read_ledger
    from workroom.tp import CHECK, record
    repo, data = work
    add_codes(data / FACTORY_FILE, CODES, "시험", PO_NOW, data / "백업")
    _, js1 = put_tp(data, "tp1.pdf", Q번호="Q000001")
    record(data, PO_NOW, "tp1.pdf", _tp_print(js1), CHECK, "", "시험: 확인필요")
    _, js2 = put_tp(data, "tp2.pdf", Q번호="Q000002", 품목=[dict(TP_LINES[0], 수량="99")])     # 이 PO 에 맞지 않는 TP
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(js2))
    assert out.splitlines()[0] == "결과: 아직 쓰지 않음", out
    outcome = process_one(repo, put_po(data)[1], dt(2026, 11, 16, 11, 0, 0))
    assert outcome.status == "성공", outcome.reasons
    assert {r.tp for r in read_ledger(data)} == {""}


# T01: PO 정리 때 다른 TP 가 「넣는 중」으로 잡은 PO 는 후보에서 뺀다. 빼지 않으면 그 PO 와 이 PO 에 똑같이 맞아
# 기다리던 TP 를 이 PO 에 넣지 못한다(넣는 중 PO 는 이미 다른 TP 의 것).
def test_po_time_leaves_out_a_po_another_tp_is_applying(work, capsys):
    from datetime import datetime as dt
    from tests.test_cli import run
    from tests.test_tp import CODES, put_tp
    from workroom.factory_codes import FACTORY_FILE, add_codes
    from workroom.po_ledger import read_ledger
    from workroom.tp import APPLYING, record
    repo, data = work
    add_codes(data / FACTORY_FILE, CODES, "시험", PO_NOW, data / "백업")
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    _, js1 = put_tp(data, "tp1.pdf", Q번호="Q000001")
    record(data, PO_NOW, "tp1.pdf", _tp_print(js1), APPLYING, "PO-1001", "시험: 넣다 꺼짐")
    _, js2 = put_tp(data, "tp2.pdf", Q번호="Q000002")
    record(data, PO_NOW, "tp2.pdf", _tp_print(js2), "아직 쓰지 않음", "", "시험: 기다림")
    _, js = put_po(data, name="ACME_PO_1002.pdf", content=b"%PDF fake 1002", PO번호="PO-1002")
    outcome = process_one(repo, js, dt(2026, 11, 16, 11, 0, 0))
    assert outcome.status == "성공", outcome.reasons
    assert {r.po_no: r.tp for r in read_ledger(data)} == {"PO-1001": "", "PO-1002": "Q000002"}


# N01 · N03: 천 단위 묶음의 첫 묶음은 0 으로 시작하지 않는다(012,345 · 012.345 는 천 단위 표기가 아님).
# 0,500 · 00,123 은 따로 막지만(_ZERO_GROUP), 0 뒤에 숫자가 더 붙은 모양은 정규식이 막는다. 받으면 12345 로 짐작해 읽는다.
@pytest.mark.parametrize("text, style", [("012,345", "us"), ("012,345.50", "us"), ("012.345", "eu"), ("012.345,50", "eu")])
def test_thousands_group_starting_with_zero_is_refused(text, style):
    from workroom.numbers import AmountError, parse_amount
    with pytest.raises(AmountError):
        parse_amount(text, style)


def _two_pos_with_codes(repo, data):
    from tests.test_tp import CODES
    from workroom.factory_codes import FACTORY_FILE, add_codes
    add_codes(data / FACTORY_FILE, CODES, "시험", PO_NOW, data / "백업")
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    _, js = put_po(data, name="ACME_PO_1002.pdf", content=b"%PDF fake 1002", PO번호="PO-1002")
    assert process_one(repo, js, PO_NOW).status == "성공"


# T16: 「넣는 중」으로 적힌 PO 가 PO누적에 없으면(그 사이 줄이 빠짐) 확인필요로 멈춘다. 없으면 빈 목록의 첫 줄을 집다 오류가 난다.
def test_tp_apply_resume_into_a_po_missing_from_the_ledger_is_check(work):
    from tests.test_tp import put_tp
    from workroom.tp import APPLYING, CHECK, apply_tp, record
    repo, data = work
    _two_pos_with_codes(repo, data)
    _, js = put_tp(data)
    record(data, PO_NOW, "tp_Q000001.pdf", _tp_print(js), APPLYING, "PO-0999", "시험: 넣다 꺼짐")
    outcome = apply_tp(data, js, PO_NOW)
    assert outcome.state == CHECK and "PO-0999" in outcome.reason and "없습니다" in outcome.reason, outcome


# T10: 같은 Q번호가 이미 두 PO 의 PO누적 TP 칸에 있으면(옛 판이 넣다 꺼짐 등) 어느 PO 로 마무리할지 짐작하지 않고 확인필요.
def test_tp_apply_refuses_a_q_number_already_in_two_pos(work):
    from tests.test_tp import put_tp
    from workroom.po_ledger import read_ledger, update_ledger
    from workroom.tp import CHECK, apply_tp
    repo, data = work
    _two_pos_with_codes(repo, data)

    def stamp(rows):
        for row in rows:
            row.tp = "Q000001"
        return rows
    update_ledger(data, PO_NOW, stamp)
    keyins = {p.name: p.read_bytes() for p in (data / "키인파일출력").iterdir()}
    _, js = put_tp(data)
    outcome = apply_tp(data, js, PO_NOW)
    assert outcome.state == CHECK and "여러 PO" in outcome.reason, outcome
    assert {p.name: p.read_bytes() for p in (data / "키인파일출력").iterdir()} == keyins
    assert {r.tp for r in read_ledger(data)} == {"Q000001"}


# T21: 기다리던 TP 를 다시 맞출 때(tp-pending) 다른 TP 가 「넣는 중」인 PO 는 후보에서 뺀다. 빼지 않으면 두 PO 에 똑같이 맞아
# 남은 PO 에도 넣지 못한다.
def test_tp_pending_retry_leaves_out_a_po_another_tp_is_applying(work, capsys):
    from tests.test_cli import run
    from tests.test_tp import put_tp
    from workroom.po_ledger import read_ledger
    from workroom.tp import APPLYING, WAIT, record
    repo, data = work
    _two_pos_with_codes(repo, data)
    _, js1 = put_tp(data, "tp1.pdf", Q번호="Q000001")
    record(data, PO_NOW, "tp1.pdf", _tp_print(js1), APPLYING, "PO-1001", "시험: 넣다 꺼짐")
    _, js2 = put_tp(data, "tp2.pdf", Q번호="Q000002")
    record(data, PO_NOW, "tp2.pdf", _tp_print(js2), WAIT, "", "시험: 기다림")
    code, out = run(capsys, "--repo", str(repo), "tp-pending")
    assert code == 0 and "다시 맞춰 넣은 TP: Q000002 → PO PO-1002" in out, out
    assert {r.po_no: r.tp for r in read_ledger(data)} == {"PO-1001": "", "PO-1002": "Q000002"}


# R13: po-hold 에 PO번호를 적었는데 그 PO번호의 PDF 기록(정리 안 됨)이 둘 이상이면 하나를 짐작해 따로 두지 않는다.
def test_po_hold_by_po_number_with_two_pdfs_asks_for_the_file_name(work):
    repo, data = work
    for name, content in (("ACME_PO_2002.pdf", b"%PDF fake 2002"), ("ACME_PO_2002_b.pdf", b"%PDF fake 2002 b")):
        _, js = put_po(data, name=name, content=content, PO번호="PO-2002", PO합계="999")
        assert process_one(repo, js, PO_NOW).status == "확인필요"
    before = (data / RECORD_FILE).read_bytes()
    with pytest.raises(RecordError, match="둘 이상"):
        set_aside(data, "PO-2002", "손으로 처리함", PO_NOW)
    assert (data / RECORD_FILE).read_bytes() == before


# T28: 이미 「유효기간 지남」으로 알린 TP 는 기다리던 다른 TP 가 있어 다시 맞춰 볼 때도 또 기록 · 알리지 않는다.
# (기다리던 TP 가 하나도 없으면 다시 맞추기를 아예 하지 않아 기존 시험으로는 드러나지 않는다.)
def test_expired_tp_is_not_reported_again_while_another_tp_waits(work, capsys):
    from tests.test_cli import run
    from tests.test_tp import CODES, TP_LINES, put_tp, tp_records
    from workroom.factory_codes import FACTORY_FILE, add_codes
    from workroom.tp import EXPIRED, WAIT, record
    repo, data = work
    add_codes(data / FACTORY_FILE, CODES, "시험", PO_NOW, data / "백업")
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    _, js1 = put_tp(data, "tp1.pdf", Q번호="Q000001", 유효기간="2026-11-12")
    record(data, PO_NOW, "tp1.pdf", _tp_print(js1), EXPIRED, "", "시험: 이미 알림")
    _, js2 = put_tp(data, "tp2.pdf", Q번호="Q000002", 품목=[dict(TP_LINES[0], 수량="99")])     # 맞는 PO 가 없는 TP
    record(data, PO_NOW, "tp2.pdf", _tp_print(js2), WAIT, "", "시험: 기다림")
    before = len(tp_records(data))
    for _ in range(2):
        code, out = run(capsys, "--repo", str(repo), "tp-pending")
        assert code == 0 and "넣지 않았습니다" not in out, out
    assert len(tp_records(data)) == before


# T25: 이어 넣기(same_ok)에서 키인의 TP 가 같은 Q번호 · 같은 단가 · 금액이어도 B5 글(요청일 · 유효기간)이 다르면 고친 TP 일 수 있어
# 「이미 들어 있음」으로 건너뛰지 않고 KeyinError.
def test_resume_with_same_values_but_other_validity_is_refused(work):
    from decimal import Decimal
    from workroom.keyin import KeyinError, TpFill, fill_tp
    from workroom.markup import item_code
    repo, data = work
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    keyin = data / "키인파일출력" / "키인_PO-1001.xlsx"
    key = item_code("VTS-CDU-300")
    lines = {key: (Decimal("9619"), Decimal("96190"), False)}
    assert fill_tp(keyin, TpFill("Q000001 · 요청 2026-11-10 · 유효 2026-12-10", lines), data / "백업", PO_NOW) is True
    before = keyin.read_bytes()
    with pytest.raises(KeyinError, match="값이 다릅니다"):
        fill_tp(keyin, TpFill("Q000001 · 요청 2026-11-10 · 유효 2027-06-30", lines), data / "백업", PO_NOW, same_ok=True)
    assert keyin.read_bytes() == before


# T22: TP기록.csv 가 엑셀에 열려 있으면 기다리던 TP 를 다시 맞춰 보지 않는다(아무것도 기록하지 않고 알림 한 줄).
# 미리 보지 않으면 기간 지난 TP 의 「유효기간 지남」 줄을 열린 파일에 쓰려 한다.
def test_retry_waiting_does_nothing_while_tp_record_is_open(work, monkeypatch):
    from tests.test_tp import CODES, put_tp, tp_records
    from workroom.factory_codes import FACTORY_FILE, add_codes
    from workroom.tp import TP_RECORD, WAIT, record, retry_waiting
    repo, data = work
    add_codes(data / FACTORY_FILE, CODES, "시험", PO_NOW, data / "백업")
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    _, js = put_tp(data, 유효기간="2026-11-12")                    # 맞는 PO 가 있지만 기간이 지난 TP
    record(data, PO_NOW, "tp_Q000001.pdf", _tp_print(js), WAIT, "", "시험: 기다림")
    before = len(tp_records(data))
    monkeypatch.setattr("workroom.tp.is_locked", lambda p: p.name == TP_RECORD)
    from datetime import datetime as dt
    lines = retry_waiting(data, dt(2026, 11, 16, 11, 0, 0))
    assert len(lines) == 1 and "열려 있어" in lines[0], lines
    assert len(tp_records(data)) == before


# K02: 키인 파일의 빈 사양 칸은 공장 품목코드가 공장코드표와 같을 때만 채운다. 키인의 공장 코드가 표와 다르면
# (공장코드표를 나중에 다른 코드로 고침) 다른 품목의 사양 코드를 넣게 되므로 그대로 둔다.
def test_keyin_blank_spec_is_not_filled_when_factory_code_differs(work):
    from tests.test_tp import CODES
    from workroom.factory_codes import FACTORY_FILE, FactoryCode, add_codes
    from workroom.keyin import fill_factory, read_keyin
    from workroom.markup import item_code
    repo, data = work
    add_codes(data / FACTORY_FILE, CODES[:3] + [(CODES[3][0], CODES[3][1], "")], "시험", PO_NOW, data / "백업")
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    keyin = data / "키인파일출력" / "키인_PO-1001.xlsx"
    before = keyin.read_bytes()
    table = {item_code("VTS-SENS-LEAK"): FactoryCode("VTS-SENS-LEAK", "OTHERMODEL-00000099", "OTHER/Z")}
    assert fill_factory(keyin, table, data / "백업", PO_NOW) == []
    assert keyin.read_bytes() == before
    assert [r.spec for r in read_keyin(keyin).rows if r.part == "VTS-SENS-LEAK"] == [""]


# C04: 공장 서류로 만든 회차(출하기록 공장서류 칸에 지문)는 손 cidn 이 「멈춘 회차」로 마무리하지 않는다(그 회차는 factory-apply 가
# 마무리한다). PO누적이 낡아 있어도 같은 수량의 손 출하는 새 회차다.
def test_manual_cidn_does_not_finish_a_round_made_from_factory_docs(tmp_path, capsys, monkeypatch):
    from datetime import datetime
    from decimal import Decimal
    from tests.test_cli import run
    from tests.test_crash_safety import _golden, rounds_of
    from workroom.po_ledger import update_ledger
    repo, data = _golden(tmp_path, capsys, monkeypatch)            # 공장 CI 로 만든 1회차(VTS-CDU-300 4대)

    def stale(rows):                                               # 1회차 뒤 PO누적을 못 고친 것처럼
        for row in rows:
            if row.part == "VTS-CDU-300":
                row.shipped, row.left = Decimal(0), row.ordered
        return rows
    update_ledger(data, datetime(2026, 11, 16, 10, 30, 0), stale)
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-CDU-300=4")
    assert code == 0 and "(2회차)" in out and "마무리" not in out, out
    assert rounds_of(data, "PO-1001") == ["1", "2"]


# C09: 앞 회차가 끝났는데 PO누적만 낡은 것으로 판정되면(그 회차 CI 파일 = 출하기록) 새 회차를 만들기 전에 PO누적을 먼저 맞춘다.
# 새 회차가 엑셀에서 실패해도 PO누적은 출하기록대로 남아야 한다(뒤의 resync 는 새 회차가 성공할 때만 돈다).
def test_stale_ledger_of_a_finished_round_is_fixed_even_if_the_next_round_fails(tmp_path, capsys, monkeypatch):
    from tests.test_cli import run
    from tests.test_crash_safety import _golden, assert_books_agree, rounds_of
    from workroom.po_ledger import LedgerError
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    with pytest.MonkeyPatch.context() as mp:                  # 2회차 뒤 PO누적을 못 고침(알림만)
        mp.setattr("workroom.cidn.resync_po", lambda *a, **k: (_ for _ in ()).throw(LedgerError("PO누적.xlsx 가 엑셀에 열려 있습니다")))
        code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1")
    assert code == 0 and "(2회차)" in out, out
    monkeypatch.setattr("workroom.cidn.run_excel_job", lambda job: (False, "시험: 엑셀 실패"))
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1", "VTS-QD-DN25=2")
    assert code == 1, out
    assert rounds_of(data, "PO-1001") == ["1", "2"]
    assert_books_agree(data)


# C14: 출하기록 없이 남은 같은 이름 파일이 열려 있으면(엑셀 · PDF 뷰어) 백업으로 옮기지 않고 멈춘다.
def test_leftover_file_that_is_open_is_not_moved(tmp_path, capsys, monkeypatch):
    from tests.test_cli import run
    from tests.test_crash_safety import _golden, rounds_of
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    left = data / "Factory CIDN출력" / "CIDN_PO-1001_2.xlsx"
    left.write_bytes(b"half")
    monkeypatch.setattr("workroom.cidn.is_locked", lambda p: p.name == left.name)
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1")
    assert code == 1 and "열려 있습니다" in out, out
    assert left.read_bytes() == b"half" and not list((data / "백업").glob("CIDN_PO-1001_2_*"))
    assert rounds_of(data, "PO-1001") == ["1"]


# F10: 공장 CI · DN · PL 로 고객 서류를 다 만들고 공장서류기록을 쓰기 전에 꺼졌다가 다시 넣으면, 앞 실행이 만든 고객 PL 은
# 그대로 쓴다(다시 만들지 않고 백업으로 옮기지도 않음).
def test_factory_apply_recovery_reuses_the_customer_pl_already_made(tmp_path, capsys, monkeypatch):
    from tests.test_cli import run
    from tests.test_crash_safety import Crash, base, fake_excel
    from tests.test_customer_pl import fake_excel as fake_pl_excel, put_ci, put_pl
    import workroom.factory_docs as fd
    fake_excel(monkeypatch)
    fake_pl_excel(monkeypatch)
    repo, data = base(tmp_path)
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    _, ci = put_ci(data)
    _, pl = put_pl(data)
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr(fd, "append_record", lambda *a, **k: (_ for _ in ()).throw(Crash("공장서류기록 직전")))
        with pytest.raises(Crash):
            run(capsys, "--repo", str(repo), "factory-apply", str(ci), str(pl))
    capsys.readouterr()
    made = sorted(p.name for p in (data / "Factory CIDN출력").glob("PL_*"))
    assert len(made) == 2, made
    calls = []
    real = fd.make_pl
    monkeypatch.setattr(fd, "make_pl", lambda *a, **k: calls.append(a) or real(*a, **k))
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(ci), str(pl))
    assert out.splitlines()[0] == "결과: 만듦" and "이미 만든 서류" in out, out
    assert calls == [] and sorted(p.name for p in (data / "Factory CIDN출력").glob("PL_*")) == made
    assert not list((data / "백업").glob("PL_*"))


# P09 · P08: 지난 정리가 멈춰 남은 파일이 엑셀에 열려 있으면 치우지 않고(P08: 치우기 전 잠김 검사), 그 PO 는 「보류」(닫으면
# 다음에 저절로 다시 함)이지 「확인필요」(사람이 고칠 것이 있음)가 아니다(P09).
def test_unfinished_leftover_open_in_excel_makes_the_po_hold(work, monkeypatch):
    from tests.test_process_resume import Crash, LATER, crash_after
    repo, data = work
    _, js = put_po(data)
    with monkeypatch.context() as m:
        crash_after(m, "write_keyin")
        with pytest.raises(Crash):
            process_one(repo, js, PO_NOW)
    keyin = data / "키인파일출력" / "키인_PO-1001.xlsx"
    with monkeypatch.context() as m:
        m.setattr("workroom.process.is_locked", lambda p: p.name == keyin.name)
        outcome = process_one(repo, js, LATER)
    assert outcome.status == "보류" and "엑셀에 열려" in outcome.reasons[0], outcome
    assert keyin.exists()


# C24: 영어 이름만 고객표에 남기는 길(주소 없음)에서 고객표가 읽기 전용이면 CI · DN 을 멈추지 않고 알림만 낸다.
@pytest.mark.skipif(__import__("os").name != "nt", reason="윈도 읽기 전용 속성")
def test_remember_english_name_only_with_read_only_customer_table_is_a_note(tmp_path):
    import os
    import stat
    from types import SimpleNamespace
    from tests.test_crash_safety import base
    from workroom.cidn import remember_address
    from workroom.customers import CUSTOMER_FILE
    repo, data = base(tmp_path)
    ex = SimpleNamespace(customer="뉴코", extra={"고객영문약칭": "NEWCO"}, po_no="PO-9")     # 영문 주소 없음
    table = data / CUSTOMER_FILE
    os.chmod(table, stat.S_IREAD)
    try:
        notes = remember_address(data, ex)
    finally:
        os.chmod(table, stat.S_IREAD | stat.S_IWRITE)
    assert any("읽기 전용" in n for n in notes), notes


# ---- 공장 서류: 앞 실행이 만든 회차 알아보기(_made_before) ----
def _golden_without_factory_record(tmp_path, capsys, monkeypatch):
    """공장 CI(ci1.pdf, DN-0001, VTS-CDU-300 4대)로 1회차를 만든 뒤 공장서류기록만 없는 상태(기록 직전에 꺼진 것과 같음)."""
    from tests.test_crash_safety import _golden
    from workroom.factory_docs import FACTORY_RECORD
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    (data / FACTORY_RECORD).unlink()
    capsys.readouterr()
    return repo, data, data / "Factory CIDN" / "ci1.pdf"


# F04: 같은 공장 서류 지문이 출하기록의 두 회차에 붙어 있으면 어느 회차를 마무리할지 짐작하지 않고 확인필요.
def test_factory_doc_tagged_in_two_rounds_is_check(tmp_path, capsys, monkeypatch):
    from tests.test_cli import run
    from tests.test_crash_safety import put_factory_ci, rounds_of
    from workroom.cidn import SHIP_COLUMNS, SHIP_FILE, SHIP_REQUIRED
    from workroom.records import append_record_csv, fingerprint
    repo, data, pdf = _golden_without_factory_record(tmp_path, capsys, monkeypatch)
    append_record_csv(data / SHIP_FILE, SHIP_COLUMNS, SHIP_REQUIRED,
                      [{"일시": "2026-11-16 10:30:00", "PO번호": "PO-1001", "회차": "2", "파트넘버": "VTS-CDU-300", "수량": "4",
                        "파일": "CIDN_PO-1001.xlsx", "공장서류": fingerprint(pdf)}])
    _, js = put_factory_ci(data, "ci1.pdf", "DN-0001", [("ACMEMODEL1-00000001", "4")], order="ACME-ORD-1")
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert out.splitlines()[0] == "결과: 확인필요" and "여럿" in out, out
    assert rounds_of(data, "PO-1001") == ["1", "2"]


# F07: 앞 실행이 이 공장 서류로 만든 회차의 수량이 지금 서류(다시 읽은 추출)와 다르면 그 회차를 이번 출하로 보지 않고 확인필요.
def test_factory_round_with_other_quantity_than_the_doc_is_check(tmp_path, capsys, monkeypatch):
    from tests.test_cli import run
    from tests.test_crash_safety import put_factory_ci, rounds_of
    repo, data, pdf = _golden_without_factory_record(tmp_path, capsys, monkeypatch)
    _, js = put_factory_ci(data, "ci1.pdf", "DN-0001", [("ACMEMODEL1-00000001", "5")], order="ACME-ORD-1")   # 다시 읽은 수량이 다름
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert out.splitlines()[0] == "결과: 확인필요" and "맞지 않습니다" in out, out
    assert rounds_of(data, "PO-1001") == ["1"]


# P06: 멈춘 정리를 치울 때, 파일 이름이 성공한 PO 와 같아지는 다른 표기(PO-1001. → 파일 이름 PO-1001)의 결과 파일은 건드리지 않는다.
# (po_key 로는 다른 PO 라 앞의 「성공한 PO」 검사들에 걸리지 않는다.)
def test_cleaning_an_unfinished_po_never_touches_a_successful_pos_files(work):
    import json
    from workroom.process import reprocess
    repo, data = work
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    tc, keyin = data / "T&C출력" / "T&C_PO-1001.xlsx", data / "키인파일출력" / "키인_PO-1001.xlsx"
    before = (tc.read_bytes(), keyin.read_bytes())
    marks = data / "추출" / "처리중"
    marks.mkdir(parents=True, exist_ok=True)
    (marks / "cccccccccccccccc.json").write_text(json.dumps(
        {"원본지문": "c" * 64, "PO번호": "PO-1001.", "원본파일": "ACME_PO_1001_dot.pdf", "시작": "2026-11-09 16:00:00", "파일": []},
        ensure_ascii=False), encoding="utf-8")
    reprocess(repo, "PO-1001.", PO_NOW)
    assert (tc.read_bytes(), keyin.read_bytes()) == before


# P18: 따로 둔 PO 를 다시 처리로 되돌리기 전에 처리기록.csv 가 열려 있으면 아무것도 쓰지 않고 알린다.
def test_reprocess_set_aside_po_while_record_is_open_writes_nothing(work, monkeypatch):
    from tests.test_po_hold import bad_sum
    from workroom.process import reprocess
    repo, data = work
    _, js = bad_sum(data)
    assert process_one(repo, js, PO_NOW).status == "확인필요"
    set_aside(data, "PO-2002", "수정본 기다림", PO_NOW)
    before = (data / RECORD_FILE).read_bytes()
    monkeypatch.setattr("workroom.process.is_locked", lambda p: p.name == RECORD_FILE)
    message = reprocess(repo, "PO-2002", PO_NOW)
    assert "열려 있습니다" in message, message
    assert (data / RECORD_FILE).read_bytes() == before


# P04: 성공 기록 뒤에 꺼져 남은 「처리중」 표시는 끝난 정리의 것이다. 같은 PO번호의 새 PDF 를 정리할 때 그 표시를 치움 대상으로
# 보지 않고 지운다(치우려 들면 「끝난 PO」로 멈추고 표시가 계속 남는다).
def test_stale_mark_of_a_finished_po_is_dropped_by_a_new_pdf_of_that_po(work, monkeypatch):
    from tests.test_process_resume import Crash, LATER, crash_before, marks
    repo, data = work
    _, js = put_po(data)
    with monkeypatch.context() as m:
        crash_before(m, "_drop_marks")
        with pytest.raises(Crash):
            process_one(repo, js, PO_NOW)
    assert marks(data)
    _, js2 = put_po(data, name="ACME_PO_1001_rev.pdf", content=b"%PDF fake 1001 rev")
    outcome = process_one(repo, js2, LATER)
    assert not any("끝난(성공) PO" in r for r in outcome.reasons), outcome
    assert marks(data) == []


# P07: 출하 서류가 있는 PO 는 성공 기록이 없어도 멈춘 정리를 치우지 않는다(고객에게 나간 서류의 T&C · 키인 · PO누적 줄).
def test_unfinished_po_with_shipments_is_not_cleaned(work):
    import json
    from workroom.cidn import SHIP_COLUMNS, SHIP_FILE, SHIP_REQUIRED
    from workroom.process import reprocess
    from workroom.records import append_record_csv
    repo, data = work
    tc = data / "T&C출력" / "T&C_PO-2001.xlsx"
    tc.write_bytes(b"left by a stopped run")
    marks = data / "추출" / "처리중"
    marks.mkdir(parents=True, exist_ok=True)
    (marks / "dddddddddddddddd.json").write_text(json.dumps(
        {"원본지문": "d" * 64, "PO번호": "PO-2001", "원본파일": "ACME_PO_2001.pdf", "시작": "2026-11-09 16:00:00",
         "파일": ["T&C출력/T&C_PO-2001.xlsx"]}, ensure_ascii=False), encoding="utf-8")
    append_record_csv(data / SHIP_FILE, SHIP_COLUMNS, SHIP_REQUIRED,
                      [{"일시": "2026-11-09 17:00:00", "PO번호": "PO-2001", "회차": "1", "파트넘버": "VTS-CDU-300", "수량": "1",
                        "파일": "CIDN_PO-2001.xlsx"}])
    message = reprocess(repo, "PO-2001", PO_NOW)
    assert "출하 서류" in message, message
    assert tc.read_bytes() == b"left by a stopped run" and not list((data / "백업").glob("T&C_PO-2001_*"))


# U06: 약칭 줄에 이미 다른 회사의 영문 상호가 있으면(고객 이름이 글자 그대로라 「비슷한 이름」은 아님) 그 줄에 이 PO 의 주소를 쓰지 않는다.
def test_save_address_refuses_a_row_whose_english_name_is_another_company(tmp_path):
    import openpyxl
    from tests.test_customer_similar import table
    from workroom.customers import CUSTOMER_FILE, SimilarName, save_address
    path = table(tmp_path / CUSTOMER_FILE, [["ACME", "ACME", "ACME COOLING CO., LTD", None, None, None]])
    before = [list(r) for r in openpyxl.load_workbook(path).active.iter_rows(values_only=True)]
    with pytest.raises(SimilarName, match="ACME COOLING"):
        save_address(path, "ACME", "ACME LABS INC.", "5, Lab-ro,", "Daejeon", "확인 필요")
    assert [list(r) for r in openpyxl.load_workbook(path).active.iter_rows(values_only=True)] == before


# U10: 영문 상호가 빈 약칭 줄에 다른 회사(PO 의 영문 상호가 약칭과 다른 회사)가 짧은 글자로만 맞으면 「비슷한 이름」이다.
# (영문 상호가 없어 is_similar 로는 견줄 수 없다 — _nameless_other 가 본다.)
def test_similar_name_flags_a_name_less_row_for_another_company(tmp_path):
    from tests.test_customer_similar import table
    from workroom.customers import CUSTOMER_FILE, similar_name
    path = table(tmp_path / CUSTOMER_FILE, [["ACME", "ACME", None, None, None, "영어 이름만 입력, 주소 확인 필요"]])
    found = similar_name(path, "ACME Labs Inc.", "ACME Labs Inc.")
    assert found is not None and found.short == "ACME" and found.similar, found
    assert similar_name(path, "ACME", "ACME Labs Inc.") is None          # 고객 이름이 글자 그대로면 이은 줄로 본다


def _crash_before_factory_record(repo, capsys, *extraction):
    from tests.test_cli import run
    from tests.test_crash_safety import Crash
    import workroom.factory_docs as fd
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr(fd, "append_record", lambda *a, **k: (_ for _ in ()).throw(Crash("공장서류기록 직전")))
        with pytest.raises(Crash):
            run(capsys, "--repo", str(repo), "factory-apply", *map(str, extraction))
    capsys.readouterr()


# F11: 앞 실행이 고객 PL 을 만들다 꺼져 반쪽(엑셀만)이 남았으면, 다시 넣을 때 그 반쪽을 지우기 전에 백업 폴더로 옮긴다.
def test_factory_apply_recovery_backs_up_a_half_made_customer_pl(tmp_path, capsys, monkeypatch):
    from tests.test_cli import run
    from tests.test_crash_safety import base, fake_excel
    from tests.test_customer_pl import fake_excel as fake_pl_excel, put_ci, put_pl
    fake_excel(monkeypatch)
    fake_pl_excel(monkeypatch)
    repo, data = base(tmp_path)
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    _, ci = put_ci(data)
    _, pl = put_pl(data)
    _crash_before_factory_record(repo, capsys, ci, pl)
    pdfs = list((data / "Factory CIDN출력").glob("PL_*.pdf"))
    assert len(pdfs) == 1
    pdfs[0].unlink()                                               # PL 의 PDF 를 만들기 전에 꺼진 것처럼
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(ci), str(pl))
    assert out.splitlines()[0] == "결과: 만듦", out
    assert list((data / "백업").glob("PL_*.xlsx")), list((data / "백업").iterdir())


# F12: 앞 실행이 CI 만으로 만든 회차에, 같은 번호의 PL 이 뒤늦게 함께 들어와도 같은 출하로 보고 마무리한다(PL 은 수량과 상관없음).
def test_factory_apply_recovery_accepts_a_late_pl_with_the_same_ci(tmp_path, capsys, monkeypatch):
    from tests.test_cli import run
    from tests.test_crash_safety import base, fake_excel, rounds_of
    from tests.test_customer_pl import fake_excel as fake_pl_excel, put_ci, put_pl
    fake_excel(monkeypatch)
    fake_pl_excel(monkeypatch)
    repo, data = base(tmp_path)
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    _, ci = put_ci(data)
    _crash_before_factory_record(repo, capsys, ci)
    _, pl = put_pl(data)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(ci), str(pl))
    assert out.splitlines()[0] == "결과: 만듦" and "이미 만든 서류" in out, out
    assert rounds_of(data, "PO-1001") == ["1"]


# P11: 성공 기록은 없는데 출하기록에 이미 그 PO번호의 출하가 있으면(고객에게 서류가 나감) PO 정리가 T&C · PO누적을 새로 만들지 않는다.
def test_po_with_shipments_but_no_success_record_is_not_made(work):
    from workroom.cidn import SHIP_COLUMNS, SHIP_FILE, SHIP_REQUIRED
    from workroom.records import append_record_csv
    repo, data = work
    append_record_csv(data / SHIP_FILE, SHIP_COLUMNS, SHIP_REQUIRED,
                      [{"일시": "2026-11-09 15:00:00", "PO번호": "PO-1001", "회차": "1", "파트넘버": "VTS-CDU-300", "수량": "1",
                        "파일": "CIDN_PO-1001.xlsx"}])
    outcome = process_one(repo, put_po(data)[1], PO_NOW)
    assert outcome.status == "확인필요" and any("출하 서류" in r for r in outcome.reasons), outcome
    assert not (data / "T&C출력" / "T&C_PO-1001.xlsx").exists()


# U03: 고객 이름이 고객표 영문 상호 안에 낱말째 들어 있으면(ACME Cooling ⊂ ACME COOLING KOREA CO., LTD) 같은 회사로 본다.
def test_customer_name_inside_the_english_name_is_not_similar():
    from workroom.customers import is_similar
    assert is_similar("ACME Cooling", "ACME", ["ACME COOLING KOREA CO., LTD"]) is False
    assert is_similar("ACME Labs", "ACME", ["ACME COOLING KOREA CO., LTD"]) is True


# U08: 같은 회사 줄에 주소를 채울 때 이미 적힌 영문 상호는 PO 에 적힌 표기로 바꾸지 않는다(사람이 고친 상호를 지킴).
def test_save_address_keeps_the_english_name_already_in_the_row(tmp_path):
    import openpyxl
    from tests.test_customer_similar import table
    from workroom.customers import CUSTOMER_FILE, save_address
    path = table(tmp_path / CUSTOMER_FILE, [["ACME", "ACME", "ACME COOLING CO., LTD", None, None, None]])
    assert save_address(path, "ACME", "ACME Cooling Co., Ltd.", "5, Lab-ro,", "Daejeon", "확인 필요") == "ACME"
    row = [c.value for c in openpyxl.load_workbook(path).active[2]]
    assert row[2] == "ACME COOLING CO., LTD" and row[3] == "5, Lab-ro,", row
