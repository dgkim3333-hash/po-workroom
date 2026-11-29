"""공장코드표와 다른 공장 코드가 와도 그 PO 에 한해 만든다(설계 25.11). 표는 건드리지 않고 PO누적의 그 줄에만 적는다."""
from datetime import date
from decimal import Decimal

import openpyxl

from tests.test_cli import run
from tests.test_factory_docs import fake_cidn
from tests.test_factory_match_apply import A, B, C, D, FOUR, ci, po, table_rows  # noqa: F401  (po 는 시험 도구)
from tests.test_process import NOW as PO_NOW, put_po, work  # noqa: F401  (work 는 시험 도구)
from workroom.factory_codes import FACTORY_FILE, add_codes, load_factory
from workroom.factory_match import HOW_QTY, Unknown, propose
from workroom.keyin import KEYIN_SHEET
from workroom.po_ledger import OPEN, LedgerRow, read_ledger
from workroom.process import keyin_path, process_one

OLD = ["ACMEOLD-00000001", "ACMEOLD-00000002", "ACMEOLD-00000003", "ACMEOLD-00000004"]
PARTS = ["VTS-CDU-300", "VTS-MFD-12", "VTS-QD-DN25", "VTS-SENS-LEAK"]
ALL = {"VTS-CDU-300": Decimal(10), "VTS-MFD-12": Decimal(4), "VTS-QD-DN25": Decimal(6), "VTS-SENS-LEAK": Decimal(1)}


def filled(work):
    """표에 네 품목의 옛 공장 코드가 있는 채로 PO-1001 을 정리한다 — PO누적 · 키인 파일에 옛 코드가 미리 채워진다."""
    repo, data = work
    add_codes(data / FACTORY_FILE, [(part, code, "") for part, code in zip(PARTS, OLD)], "시험", PO_NOW, data / "백업")
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    assert [row.factory for row in read_ledger(data)] == OLD
    return repo, data


def row(line, part, left, factory="", shipped="0", po_no="PO-1"):
    return LedgerRow(po_no, "ACME", date(2026, 3, 25), line, part, factory, "", Decimal(left) + Decimal(shipped), Decimal(shipped),
                     Decimal(left), "", "", "", "", OPEN)


# ---- 계산(propose) ----
def test_filled_lines_are_candidates_only_when_widened_and_never_after_a_shipment():
    ledger = [row(1, "01230001", "12", factory="ACMEOLD-1")]
    item = [Unknown("ACMENEW-00000009", Decimal(12))]
    assert propose(item, ledger) == []                                          # 지금처럼: 코드가 채워진 줄은 후보가 아니다
    found = propose(item, ledger, widen=True)
    assert [(p.line, p.how, p.old) for p in found[0].pairs] == [(1, HOW_QTY, "ACMEOLD-1")]
    shipped = [row(1, "01230001", "8", factory="ACMEOLD-1", shipped="4")]         # 이미 출하한 줄의 코드는 공장 서류로 확인된 것
    assert propose([Unknown("ACMENEW-00000009", Decimal(8))], shipped, widen=True) == []
    # 출하한 줄에도 들어갈 수 있으면, 수량이 맞는 다른 줄이 있어도 그 줄로 돌리지 않는다(틀린 품목의 서류가 나가지 않게)
    both = shipped + [row(2, "01230002", "8", factory="ACMEOLD-2")]
    assert propose([Unknown("ACMENEW-00000009", Decimal(8))], both, widen=True, chosen="PO-1") == []
    found = propose([Unknown("ACMENEW-00000009", Decimal(9))], shipped + [row(2, "01230002", "9", factory="ACMEOLD-2")], widen=True)
    assert [p.line for p in found[0].pairs] == [2]                              # 출하한 줄(남은 8)에는 9개가 들어갈 수 없다


def test_empty_lines_have_no_old_code():
    found = propose([Unknown("ACMENEW-00000009", Decimal(12))], [row(1, "01230001", "12")], widen=True)
    assert found[0].pairs[0].old == ""


# ---- 명령 ----
def test_filled_po_is_proposed_made_and_only_its_ledger_lines_change(work, capsys, monkeypatch):
    repo, data = filled(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    before = (data / FACTORY_FILE).read_bytes()
    backups = sorted(p.name for p in (data / "백업").glob("공장코드_*.xlsx"))
    js = ci(data, FOUR)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js)
    assert out.splitlines()[0] == "결과: 확인필요" and calls == [], out
    assert "후보 1: PO PO-1001" in out
    assert f"짝: {A} | 수량 10 | 1번 VTS-CDU-300 | 남은 수량 10 | 수량 · 표에는 {OLD[0]} — 이 PO 에만 {A} 로 적습니다" in out
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-1001", "--match")
    assert out.splitlines()[0] == "결과: 만듦", out
    assert calls == [("PO-1001", ALL)]
    assert (data / FACTORY_FILE).read_bytes() == before                         # 표는 글자 하나 바뀌지 않는다
    assert sorted(p.name for p in (data / "백업").glob("공장코드_*.xlsx")) == backups
    assert "공장코드표에 4개를 넣었습니다" not in out
    assert f"VTS-CDU-300 는 공장코드표에 {OLD[0]} 로 적혀 있는데 이 공장 서류는 {A} 입니다" in out
    assert "표는 그대로 두고" in out
    rows = read_ledger(data)
    assert [r.factory for r in rows] == [A, B, C, D] and rows[0].spec == "ACMEA/X/1" and all(r.left == 0 for r in rows)
    ws = openpyxl.load_workbook(keyin_path(data, "PO-1001"))[KEYIN_SHEET]
    assert [ws.cell(r, 3).value for r in range(8, 12)] == OLD                   # 키인 파일은 고치지 않는다(주문은 이미 넣었다)


def test_empty_line_whose_part_has_another_code_in_the_table_is_made_too(po, capsys, monkeypatch):
    """PO 를 정리한 뒤에 표에 다른 주문의 코드가 들어온 경우(줄은 비어 있고 표의 값만 다르다)."""
    repo, data = po
    add_codes(data / FACTORY_FILE, [("VTS-CDU-300", "ACMEOTHER-99999999", "")], "시험", PO_NOW, data / "백업")
    calls = []
    fake_cidn(monkeypatch, calls)
    js = ci(data, FOUR)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js)
    assert f"| 수량 · 표에는 ACMEOTHER-99999999 — 이 PO 에만 {A} 로 적습니다" in out and calls == []
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-1001", "--match")
    assert out.splitlines()[0] == "결과: 만듦" and calls == [("PO-1001", ALL)], out
    table = load_factory(data / FACTORY_FILE)
    assert table["vts-cdu-300"].factory == "ACMEOTHER-99999999"                 # 덮어쓰지 않는다
    assert (table["vts-mfd-12"].factory, table["vts-qd-dn25"].factory) == (B, C)  # 표에 없던 짝은 지금처럼 배운다
    assert "공장코드표에 3개를 넣었습니다(수량)" in out
    assert [r.factory for r in read_ledger(data)] == [A, B, C, D]


def test_rest_of_the_same_order_is_matched_by_the_code_written_on_the_line(work, capsys, monkeypatch):
    repo, data = filled(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    first = ci(data, [(A, "7", "")])                                            # 7개는 10개 남은 1번 줄에만 들어간다
    code, out = run(capsys, "--repo", str(repo), "factory-apply", first, "--po", "PO-1001", "--match")
    assert out.splitlines()[0] == "결과: 만듦" and calls == [("PO-1001", {"VTS-CDU-300": Decimal(7)})], out
    rest = ci(data, [(A, "3", "")], name="ci2.pdf", number="DN-0002")
    code, out = run(capsys, "--repo", str(repo), "factory-apply", rest)         # 아무것도 붙이지 않는다
    assert out.splitlines()[0] == "결과: 만듦" and "제안:" not in out, out
    assert calls[-1] == ("PO-1001", {"VTS-CDU-300": Decimal(3)})
    rows = read_ledger(data)
    assert (rows[0].factory, rows[0].left) == (A, 0) and rows[1].factory == OLD[1]     # 다른 줄은 그대로
    assert load_factory(data / FACTORY_FILE)["vts-cdu-300"].factory == OLD[0]


def test_factory_order_written_on_the_po_makes_it_without_asking(work, capsys, monkeypatch):
    repo, data = filled(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    run(capsys, "--repo", str(repo), "factory-order", "PO-1001", "ACME-ORD-7")
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, FOUR))
    assert out.splitlines()[0] == "결과: 만듦" and calls == [("PO-1001", ALL)], out
    assert "확인 없이 그 PO 로 만듭니다" in out and f"이 공장 서류는 {A} 입니다" in out
    assert [r.factory for r in read_ledger(data)] == [A, B, C, D]
    assert [load_factory(data / FACTORY_FILE)[p.lower()].factory for p in PARTS] == OLD


def test_line_already_shipped_with_one_code_stops_on_another(work, capsys, monkeypatch):
    repo, data = filled(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, [(OLD[0], "4", "")]))     # 표의 코드로 4개 출하
    assert out.splitlines()[0] == "결과: 만듦", out
    other = ci(data, [(A, "6", "")], name="ci2.pdf", number="DN-0002")
    code, out = run(capsys, "--repo", str(repo), "factory-apply", other, "--po", "PO-1001", "--match")
    assert out.splitlines()[0] == "결과: 확인필요" and len(calls) == 1, out
    assert read_ledger(data)[0].factory == OLD[0]


def test_table_code_goes_to_the_line_that_does_not_carry_another_code(work, capsys, monkeypatch):
    """표의 코드로 온 서류: 같은 품목이 남은 PO 가 둘이어도, 한쪽 줄에 다른 주문의 코드가 적혀 있으면 그 줄이 아니다."""
    from workroom.po_ledger import update_ledger
    repo, data = filled(work)
    update_ledger(data, PO_NOW, lambda old: old + [row(1, "VTS-CDU-300", "10", factory=A, shipped="2", po_no="PO-B")])
    calls = []
    fake_cidn(monkeypatch, calls)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, [(OLD[0], "10", "")]))
    assert out.splitlines()[0] == "결과: 만듦" and calls == [("PO-1001", {"VTS-CDU-300": Decimal(10)})], out
    rows = {r.po_no: r for r in read_ledger(data) if r.part == "VTS-CDU-300"}
    assert rows["PO-B"].left == 10 and rows["PO-B"].factory == A and rows["PO-1001"].left == 0


def test_empty_lines_come_first_so_today_s_proposals_do_not_change(work, capsys, monkeypatch):
    repo, data = work
    add_codes(data / FACTORY_FILE, [("VTS-CDU-300", OLD[0], "")], "시험", PO_NOW, data / "백업")
    two = [{"파트넘버": "VTS-CDU-300", "품명": "Coolant unit", "수량": "12", "단가": "9,700", "금액": "116,400"},
           {"파트넘버": "VTS-MFD-12", "품명": "Manifold", "수량": "12", "단가": "1,850", "금액": "22,200"}]
    assert process_one(repo, put_po(data, 품목=two, PO합계="138,600")[1], PO_NOW).status == "성공"
    fake_cidn(monkeypatch, [])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, [(B, "12", "")]))
    assert f"짝: {B} | 수량 12 | 2번 VTS-MFD-12 | 남은 수량 12 | 수량" in out and "표에는" not in out and "1번 VTS-CDU-300" not in out


def test_check_factory_lists_ledger_lines_that_differ_from_the_table(work, capsys, monkeypatch):
    repo, data = filled(work)
    fake_cidn(monkeypatch, [])
    code, out = run(capsys, "--repo", str(repo), "check-factory")
    assert "공장코드표와 다른" not in out
    run(capsys, "--repo", str(repo), "factory-apply", ci(data, [(A, "7", "")]), "--po", "PO-1001", "--match")
    code, out = run(capsys, "--repo", str(repo), "check-factory")
    assert code == 0 and "PO누적의 공장 코드가 공장코드표와 다른 줄 1개" in out
    assert f"PO PO-1001 | VTS-CDU-300 | 표 {OLD[0]} | PO누적 {A}" in out
