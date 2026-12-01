"""보관 서류 읽기(po-archive)가 넣은 PO 의 예전 출하분을 이어서 센다(설계 26.3).

그 프로그램은 넣은 PO 를 `보관서류\\기록.csv` 에 남긴다. 출하기록에는 없는 그 출하분을 PO누적 다시 맞추기 · CI · DN 만들기 · PO 정리가 함께 센다.
"""
from datetime import date, datetime
from decimal import Decimal

import pytest

from tests.test_cli import run
from tests.test_factory_docs import ci_json, fake_cidn
from tests.test_ledger_sync import by_part, fake_excel_cidn, lrow, write_ship
from tests.test_process import NOW as PO_NOW, put_po, work  # noqa: F401  (work 는 시험 도구)
from tests.test_tp import put_codes
from workroom.cidn import SHIP_FILE, CidnError, make_cidn
from workroom.earlier import EARLIER_DIR, EARLIER_FILE, earlier
from workroom.po_ledger import DONE, OPEN, LedgerError, LedgerRow, ledger_path, read_ledger, resync_po, update_ledger
from workroom.process import process_one, reprocess
from workroom.records import RecordFileError

NOW = datetime(2026, 11, 30, 10, 0, 0)
D = Decimal
HEAD = "일시,고객,PO번호,줄,고객 품목코드,공장 품목코드,주문 수량,출하 수량,공장 주문번호,한 일,마지막 출하"
BOM, CRLF = chr(0xFEFF), chr(13) + chr(10)
NEW, CHANGED, FILLED, REMOVED = "새 줄", "새 서류대로 고침", "빈 칸 채움", "뺌"


def log(data, *lines):
    """보관 서류 읽기가 쓰는 모양 그대로(BOM · 머리글 · CRLF)."""
    folder = data / EARLIER_DIR
    folder.mkdir(exist_ok=True)
    text = "﻿" + HEAD + "\r\n" + "".join(",".join(line) + "\r\n" for line in lines)
    (folder / EARLIER_FILE).write_bytes(text.encode("utf-8"))


def rec(po, part, shipped, what=NEW, stamp="2026-11-29 10:00:00", ordered="10", factory="ACMEA-00000001", order="140000000001",
        line="1", last=None):
    last = ("2026-03-20" if D(shipped) > 0 else "") if last is None else last
    return (stamp, "ACME", po, line, part, factory, ordered, shipped, order, what, last)


def gone(po, stamp="2026-11-29 12:00:00"):
    return (stamp, "ACME", po, "", "", "", "", "", "", REMOVED, "")


# ---- 기록 읽기 ----
def test_no_log_means_nothing_earlier(tmp_path):
    found = earlier(tmp_path, "PO-1")
    assert not found.known and found.qty("A-1") == 0 and found.order == ""


def test_latest_new_or_changed_batch_is_the_earlier_shipment(tmp_path):
    log(tmp_path,
        rec("PO-1", "0120A001", "3"), rec("PO-1", "0120A002", "1", line="2"),
        rec("PO-2", "0120A001", "9"),
        rec("PO-1", "0120A001", "6", CHANGED, "2026-11-29 11:00:00"), rec("PO-1", "0120A002", "0", CHANGED, "2026-11-29 11:00:00", line="2"),
        rec("PO-1", "0120A001", "10", FILLED, "2026-11-29 12:00:00"))        # 빈 칸만 채운 기록은 출하분이 아니다
    found = earlier(tmp_path, "PO-1")
    assert found.known and found.qty("0120A001") == D(6) and found.qty("0120A002") == 0
    assert found.qty("PCT-0120A001") == D(6)                                 # 글자가 달라도 같은 품목
    assert found.order == "140000000001" and found.factory_of("pct-0120a001") == "ACMEA-00000001"
    assert found.last_of("0120A001") == "2026-03-20" and found.last_of("0120A002") == ""
    assert earlier(tmp_path, "po 1").qty("0120A001") == D(6)                 # PO번호 표기가 조금 달라도 같은 PO
    assert earlier(tmp_path, "PO-2").qty("0120A001") == D(9)
    assert not earlier(tmp_path, "PO-3").known


def test_removed_po_has_nothing_earlier_until_it_is_added_again(tmp_path):
    log(tmp_path, rec("PO-1", "0120A001", "6"), gone("PO-1"))
    assert not earlier(tmp_path, "PO-1").known and earlier(tmp_path, "PO-1").qty("0120A001") == 0
    log(tmp_path, rec("PO-1", "0120A001", "6"), gone("PO-1"), rec("PO-1", "0120A001", "4", stamp="2026-11-29 13:00:00"))
    assert earlier(tmp_path, "PO-1").qty("0120A001") == D(4)


@pytest.mark.parametrize("raw", [b"", (BOM + "일시,PO번호" + CRLF).encode(),
                                 (BOM + HEAD + CRLF + "2026-11-29 10:00:00,ACME,PO-1,1,A-1,,10,여섯,,새 줄," + CRLF).encode(),
                                 (BOM + HEAD + CRLF + "2026-11-29 10:00:00,ACME,PO-1,1,A-1,,10,-6,,새 줄," + CRLF).encode()])
def test_broken_log_stops_instead_of_counting_nothing(tmp_path, raw):
    (tmp_path / EARLIER_DIR).mkdir()
    (tmp_path / EARLIER_DIR / EARLIER_FILE).write_bytes(raw)
    with pytest.raises(RecordFileError):
        earlier(tmp_path, "PO-1")


# ---- PO누적 다시 맞추기 ----
def test_resync_adds_the_earlier_shipment_to_the_shipment_records(tmp_path):
    update_ledger(tmp_path, NOW, lambda old: old + [lrow("PO-1", 1, "PCT-0120A001", "10", "6", "2026-03-20"), lrow("PO-1", 2, "0120A002", "4"),
                                                    lrow("PO-2", 1, "0120A001", "5", "1")])
    log(tmp_path, rec("PO-1", "0120A001", "6"), rec("PO-1", "0120A002", "0", line="2", ordered="4"))
    resync_po(tmp_path, NOW, "PO-1")                                        # 출하기록이 없어도 0 으로 되돌리지 않는다
    got = {r.part: (r.shipped, r.left, r.status, r.last_ship) for r in read_ledger(tmp_path) if r.po_no == "PO-1"}
    assert got == {"PCT-0120A001": (D(6), D(4), OPEN, "2026-03-20"), "0120A002": (D(0), D(4), OPEN, "")}
    write_ship(tmp_path, [("2026-11-30 09:00:00", "PO-1", "1", "PCT-0120A001", "3", "x.xlsx"),
                          ("2026-11-30 09:00:00", "PO-1", "1", "0120A002", "4", "x.xlsx")])
    resync_po(tmp_path, NOW, "PO-1", refresh={"pct-0120a001"})
    resync_po(tmp_path, NOW, "PO-1", refresh={"pct-0120a001"})              # 몇 번 해도 같다
    got = {r.part: (r.shipped, r.left, r.status, r.last_ship) for r in read_ledger(tmp_path) if r.po_no == "PO-1"}
    assert got == {"PCT-0120A001": (D(9), D(1), OPEN, "2026-11-30"), "0120A002": (D(4), D(0), DONE, "2026-11-30")}
    other = [r for r in read_ledger(tmp_path) if r.po_no == "PO-2"][0]
    assert (other.shipped, other.left) == (D(1), D(4))


def test_resync_after_a_cancel_goes_back_to_the_earlier_date_or_blank(tmp_path):
    """취소한 회차의 날짜가 남지 않는다: 기록에 예전 날짜가 있으면 그 날짜, 없으면(옛 기록) 비운다."""
    for last, want in (("2026-03-20", "2026-03-20"), ("", "")):
        update_ledger(tmp_path, NOW, lambda old: [lrow("PO-1", 1, "0120A001", "10", "9", "2026-11-30")])
        log(tmp_path, rec("PO-1", "0120A001", "6", last=last))
        resync_po(tmp_path, NOW, "PO-1", refresh={"0120a001"}, ship_rows=[])
        row = read_ledger(tmp_path)[0]
        assert (row.shipped, row.left, row.last_ship) == (D(6), D(4), want)
    (tmp_path / EARLIER_DIR / EARLIER_FILE).write_bytes(                        # 「마지막 출하」 칸이 없던 때의 기록도 읽는다
        (BOM + HEAD.rsplit(",", 1)[0] + CRLF + "2026-11-29 10:00:00,ACME,PO-1,1,0120A001,,10,6,,새 줄" + CRLF).encode())
    assert earlier(tmp_path, "PO-1").qty("0120A001") == D(6) and earlier(tmp_path, "PO-1").last_of("0120A001") == ""


def test_resync_stops_when_the_earlier_item_is_not_on_the_po(tmp_path):
    update_ledger(tmp_path, NOW, lambda old: old + [lrow("PO-1", 1, "0120A001", "10", "6")])
    log(tmp_path, rec("PO-1", "0120A001", "6"), rec("PO-1", "0120A009", "2", line="2"))
    before = ledger_path(tmp_path).read_bytes()
    with pytest.raises(LedgerError, match="0120A009"):
        resync_po(tmp_path, NOW, "PO-1")
    assert ledger_path(tmp_path).read_bytes() == before


def test_resync_stops_when_two_lines_could_hold_the_earlier_shipment(tmp_path):
    update_ledger(tmp_path, NOW, lambda old: old + [lrow("PO-1", 1, "0120A001", "10"), lrow("PO-1", 2, "PCT-0120A001", "5")])
    log(tmp_path, rec("PO-1", "0120A001", "6"))
    with pytest.raises(LedgerError, match="두 줄"):
        resync_po(tmp_path, NOW, "PO-1")


def test_resync_stops_on_a_broken_log(tmp_path):
    update_ledger(tmp_path, NOW, lambda old: old + [lrow("PO-1", 1, "0120A001", "10", "6")])
    (tmp_path / EARLIER_DIR).mkdir()
    (tmp_path / EARLIER_DIR / EARLIER_FILE).write_bytes(b"")
    before = ledger_path(tmp_path).read_bytes()
    with pytest.raises(RecordFileError):
        resync_po(tmp_path, NOW, "PO-1")
    assert ledger_path(tmp_path).read_bytes() == before


# ---- PO 정리: 보관 서류가 넣은 줄을 0 으로 바꾸지 않는다 ----
def archive_rows(data, po="PO-1001", order="140000000001"):
    """보관 서류 읽기가 넣은 모양: 키인 파일 · TP 는 비어 있고 공장 코드 · 공장 주문번호 · 출하가 채워져 있다."""
    def row(line, part, ordered, shipped, factory, last):
        left = D(ordered) - D(shipped)
        return LedgerRow(po, "ACME", date(2026, 11, 3), line, part, factory, "ACMEA/X/1" if factory else "", D(ordered), D(shipped), left,
                         "", order, "", last, DONE if left <= 0 else OPEN)
    rows = [row(1, "VTS-CDU-300", "10", "6", "ACMEREAL-00000001", "2026-03-20"), row(2, "VTS-MFD-12", "4", "4", "ACMEREAL-00000002", "2026-03-20"),
            row(3, "VTS-QD-DN25", "6", "0", "", ""), row(4, "VTS-SENS-LEAK", "1", "0", "", "")]
    update_ledger(data, NOW, lambda old: old + rows)
    log(data, rec(po, "VTS-CDU-300", "6", factory="ACMEREAL-00000001", order=order),
        rec(po, "VTS-MFD-12", "4", factory="ACMEREAL-00000002", line="2", ordered="4", order=order),
        rec(po, "VTS-QD-DN25", "0", factory="", line="3", ordered="6", order=order),
        rec(po, "VTS-SENS-LEAK", "0", factory="", line="4", ordered="1", order=order))


def test_processing_the_po_keeps_what_was_shipped_before(work):
    repo, data = work
    put_codes(data)
    archive_rows(data)
    outcome = process_one(repo, put_po(data)[1], PO_NOW)
    assert outcome.status == "성공", outcome.reasons
    rows = by_part(data)
    assert len(read_ledger(data)) == 4
    assert {p: (r.shipped, r.left, r.status, r.last_ship) for p, r in rows.items()} == {
        "VTS-CDU-300": (D(6), D(4), OPEN, "2026-03-20"), "VTS-MFD-12": (D(4), D(0), DONE, "2026-03-20"),
        "VTS-QD-DN25": (D(0), D(6), OPEN, ""), "VTS-SENS-LEAK": (D(0), D(1), OPEN, "")}
    assert {r.factory_order for r in rows.values()} == {"140000000001"}        # 공장 주문번호도 그대로
    assert rows["VTS-CDU-300"].factory == "ACMEREAL-00000001" and rows["VTS-CDU-300"].spec == "ACMEA/X/1"   # 서류로 확인된 코드가 남는다
    assert all(r.keyin for r in rows.values())                                 # 키인 파일 이름은 새로 적힌다
    assert any("예전 출하" in note and "VTS-CDU-300 6" in note for note in outcome.notes), outcome.notes


def test_processing_after_the_rows_were_cleaned_still_counts_from_the_log(work, capsys):
    repo, data = work
    put_codes(data)
    archive_rows(data)
    reprocess(repo, "PO-1001", NOW)                                           # 성공 기록이 없는 PO: PO누적 줄을 치운다
    assert read_ledger(data) == []
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    rows = by_part(data)
    assert (rows["VTS-CDU-300"].shipped, rows["VTS-CDU-300"].left, rows["VTS-MFD-12"].status) == (D(6), D(4), DONE)
    assert {r.factory_order for r in rows.values()} == {"140000000001"}        # 기록에 남은 공장 주문번호


def test_processing_stops_when_the_earlier_item_is_not_on_the_po(work):
    repo, data = work
    put_codes(data)
    archive_rows(data)
    log(data, rec("PO-1001", "VTS-CDU-300", "6"), rec("PO-1001", "VTS-OTHER-9", "2", line="2"))
    outcome = process_one(repo, put_po(data)[1], PO_NOW)
    assert outcome.status == "확인필요" and "VTS-OTHER-9" in " ".join(outcome.reasons)
    assert by_part(data)["VTS-CDU-300"].shipped == D(6) and by_part(data)["VTS-CDU-300"].keyin == ""   # 줄은 그대로


# ---- CI · DN: 이미 나간 수량은 다시 내보내지 않는다 ----
def ready(work):
    repo, data = work
    put_codes(data)
    archive_rows(data)
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    return repo, data


def test_manual_cidn_ships_only_what_is_left(work, capsys, monkeypatch):
    repo, data = ready(work)
    fake_excel_cidn(monkeypatch, data)
    with pytest.raises(CidnError, match="남은 수량 4"):
        make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(5)}, NOW)
    assert not (data / SHIP_FILE).exists()
    with pytest.raises(CidnError, match="VTS-MFD-12"):                         # 다 나간 품목
        make_cidn(repo, "PO-1001", {"VTS-MFD-12": D(1)}, NOW)
    result = make_cidn(repo, "PO-1001", None, NOW)                             # 남은 수량 전부
    assert {line.part: line.qty for line in result.plan.lines} == {"VTS-CDU-300": D(4), "VTS-QD-DN25": D(6), "VTS-SENS-LEAK": D(1)}
    assert result.round_no == 1
    assert {(r.shipped, r.left, r.status) for r in by_part(data).values()} == {(r.ordered, D(0), DONE) for r in by_part(data).values()}
    with pytest.raises(CidnError, match="이미 모두 출하"):
        make_cidn(repo, "PO-1001", None, NOW)
    code, out = run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")     # 취소하면 예전 출하분까지만 남는다
    assert code == 0, out
    rows = by_part(data)
    assert (rows["VTS-CDU-300"].shipped, rows["VTS-CDU-300"].left, rows["VTS-CDU-300"].last_ship) == (D(6), D(4), "2026-03-20")
    assert (rows["VTS-MFD-12"].shipped, rows["VTS-MFD-12"].status) == (D(4), DONE)
    assert (rows["VTS-QD-DN25"].shipped, rows["VTS-QD-DN25"].last_ship) == (D(0), "")


def test_ledger_sync_command_keeps_the_earlier_shipment(work, capsys):
    repo, data = ready(work)
    code, out = run(capsys, "--repo", str(repo), "ledger-sync", "PO-1001")
    assert code == 0, out
    assert (by_part(data)["VTS-CDU-300"].shipped, by_part(data)["VTS-MFD-12"].status) == (D(6), DONE)


@pytest.mark.parametrize("code", ["ACMEMODEL1-00000001", "ACMEREAL-00000001"])      # 표의 코드 · 그 PO 줄에만 적힌 코드(설계 25.11)
def test_factory_documents_for_the_rest_finish_the_po(work, capsys, monkeypatch, code):
    repo, data = work
    put_codes(data)
    archive_rows(data, order="ACME-ORD-1")

    def one_line(rows):
        rows = [r for r in rows if r.line == 1]                                # 품목 하나짜리로
        rows[0].factory = code
        return rows
    update_ledger(data, NOW, one_line)
    log(data, rec("PO-1001", "VTS-CDU-300", "6", factory=code, order="ACME-ORD-1"))
    one = [{"파트넘버": "VTS-CDU-300", "품명": "Coolant unit", "수량": "10", "단가": "9,700", "금액": "97,000"}]
    assert process_one(repo, put_po(data, 품목=one, PO합계="97,000")[1], PO_NOW).status == "성공"
    calls = []
    fake_cidn(monkeypatch, calls)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(ci_json(data, "4", code=code)[1]))
    assert out.splitlines()[0] == "결과: 만듦", out
    assert calls == [("PO-1001", {"VTS-CDU-300": D(4)})]
    cdu = by_part(data)["VTS-CDU-300"]
    assert (cdu.shipped, cdu.left, cdu.status) == (D(10), D(0), DONE)


def test_manual_cidn_stops_when_the_earlier_item_is_not_on_the_po(work, monkeypatch):
    """PO 를 정리한 뒤 보관 서류 기록이 달라져 PO 에 없는 품목의 출하가 생기면, 남은 수량을 믿을 수 없으므로 만들지 않는다."""
    repo, data = ready(work)
    fake_excel_cidn(monkeypatch, data)
    log(data, rec("PO-1001", "VTS-CDU-300", "6"), rec("PO-1001", "VTS-OTHER-9", "2", line="2"))
    with pytest.raises(CidnError, match="VTS-OTHER-9"):
        make_cidn(repo, "PO-1001", None, NOW)
    assert not (data / SHIP_FILE).exists() and list((data / "Factory CIDN출력").iterdir()) == []
