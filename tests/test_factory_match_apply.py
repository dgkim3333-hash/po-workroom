"""공장코드표에 없는 품목의 공장 서류: 단서로 PO 를 제안 → 사용자가 확인(--po … --match) → 만들고 짝을 배운다(설계 25절)."""
from decimal import Decimal

import openpyxl
import pytest

from tests.test_cli import run
from tests.test_factory_docs import body, fake_cidn, put_factory, records, write
from tests.test_process import NOW as PO_NOW, put_po, work  # noqa: F401  (work 는 시험 도구)
from workroom.factory_codes import FACTORY_FILE, add_codes, load_factory, unconfirmed_rows
from workroom.factory_docs import FactoryDocError, load_factory_doc
from workroom.keyin import KEYIN_SHEET
from workroom.po_ledger import read_ledger
from workroom.process import keyin_path, process_one

A, B, C, D = "ACMEA-10000001", "ACMEB-10000002", "ACMEC-10000003", "ACMED-10000004"
FOUR = [(A, "10", "ACMEA/X/1"), (B, "4", "ACMEB/Y"), (C, "6", ""), (D, "1", "")]      # PO-1001 의 네 줄 수량(10 · 4 · 6 · 1)


def lines(items, prices=None):
    return [{"공장품목코드": code, "사양코드": spec, "수량": qty, "단가": (prices or {}).get(code, ""), "출하수량": "", "남은수량": ""}
            for code, qty, spec in items]


def ci(data, items, name="ci.pdf", number="DN-0001", order="ACME-ORD-7", ordered="2026-11-05", prices=None):
    return str(put_factory(data, name, 번호=number, 공장주문번호=order, 공장주문일=ordered, 품목=lines(items, prices))[1])


@pytest.fixture
def po(work):                     # 공장코드표에 짝이 없는 채로 PO-1001(발주일 2026-11-03)을 정리한다
    repo, data = work
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    assert all(not row.factory for row in read_ledger(data))
    return repo, data


def table_rows(data):
    ws = openpyxl.load_workbook(data / FACTORY_FILE).worksheets[0]
    head = [c.value for c in ws[1]]
    return [dict(zip(head, [c.value for c in row])) for row in ws.iter_rows(min_row=2) if row[1].value]


def test_unknown_codes_are_proposed_not_made(po, capsys, monkeypatch):
    repo, data = po
    calls = []
    fake_cidn(monkeypatch, calls)
    before = (data / FACTORY_FILE).read_bytes()
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, FOUR))
    assert code == 0 and out.splitlines()[0] == "결과: 확인필요" and calls == []
    assert "제안: 공장 번호 DN-0001 (공장 PO 번호 ACME-ORD-7 · 공장 주문일 2026-11-05) — 공장코드표에 없는 품목 4가지" in out
    assert "후보 1: PO PO-1001 | 발주일 2026-11-03 | 품목 4가지 · 수량이 남은 수량에 들어맞음 · 공장 주문일(2026-11-05)이 발주일(2026-11-03) 뒤" in out
    assert f"짝: {A} | 수량 10 | 1번 VTS-CDU-300 | 남은 수량 10 | 수량" in out
    assert f"짝: {D} | 수량 1 | 4번 VTS-SENS-LEAK | 남은 수량 1 | 수량" in out
    assert '사용자가 확인하면: 같은 추출 파일들 + --po "PO-1001" --match' in out
    assert (data / FACTORY_FILE).read_bytes() == before                         # 확인 전에는 표를 건드리지 않는다
    assert [r["상태"] for r in records(data)] == ["확인필요"] and "--match" in records(data)[0]["사유"]
    assert all(row.shipped == 0 and not row.factory_order for row in read_ledger(data))


def test_confirmed_match_makes_and_learns_the_pairs(po, capsys, monkeypatch):
    repo, data = po
    calls = []
    fake_cidn(monkeypatch, calls)
    js = ci(data, FOUR)
    run(capsys, "--repo", str(repo), "factory-apply", js)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-1001", "--match")
    assert code == 0 and out.splitlines()[0] == "결과: 만듦", out
    assert calls == [("PO-1001", {"VTS-CDU-300": Decimal(10), "VTS-MFD-12": Decimal(4), "VTS-QD-DN25": Decimal(6),
                                  "VTS-SENS-LEAK": Decimal(1)})]
    assert f"알림: 공장코드표에 4개를 넣었습니다(수량): VTS-CDU-300 → {A}" in out
    table = load_factory(data / FACTORY_FILE)
    assert [(table[k].factory, table[k].spec) for k in ("vts-cdu-300", "vts-mfd-12", "vts-qd-dn25", "vts-sens-leak")] == [
        (A, "ACMEA/X/1"), (B, "ACMEB/Y"), (C, ""), (D, "")]
    mine = [r for r in table_rows(data) if r["Factory Code"] == A][0]
    assert mine["출처"] == "공장 서류 DN-0001" and mine["확인"].startswith("공장 서류로 맞춤(PO PO-1001 · 수량)")
    assert not [r for r in unconfirmed_rows(data / FACTORY_FILE) if r[1] in (A, B, C, D)]     # 사용자가 확인한 짝이다
    assert list((data / "백업").glob("공장코드_*.xlsx"))
    rows = {row.part: row for row in read_ledger(data)}
    assert (rows["VTS-CDU-300"].factory, rows["VTS-CDU-300"].spec, rows["VTS-CDU-300"].factory_order) == (A, "ACMEA/X/1", "ACME-ORD-7")
    assert rows["VTS-CDU-300"].left == 0 and rows["VTS-QD-DN25"].factory == C
    ws = openpyxl.load_workbook(keyin_path(data, "PO-1001"))[KEYIN_SHEET]
    assert [ws.cell(r, 3).value for r in range(8, 12)] == [A, B, C, D]            # 키인 파일의 「공장코드 없음」도 채워진다
    assert [r["상태"] for r in records(data)][-1] == "만듦"


def test_next_shipment_of_learned_items_needs_no_confirmation(po, capsys, monkeypatch):
    repo, data = po
    calls = []
    fake_cidn(monkeypatch, calls)
    first = [(A, "4", ""), (B, "4", ""), (C, "6", ""), (D, "1", "")]              # 1번 줄은 10개 가운데 4개만
    js = ci(data, first)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-1001", "--match")
    assert out.splitlines()[0] == "결과: 확인필요" and "줄을 정해야 함" in out and calls == []     # 4개가 1번인지 2번인지 가릴 수 없다
    assert "들어갈 수 있는 줄: 1번 VTS-CDU-300(남은 수량 10) · 2번 VTS-MFD-12(남은 수량 4)" in out   # 사용자에게 보여 줄 줄(스킬이 따로 찾지 않게)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-1001", "--match",
                    "--pair", f"{A}=1", "--pair", f"{B}=2")
    assert out.splitlines()[0] == "결과: 만듦", out
    assert calls[-1][1]["VTS-CDU-300"] == Decimal(4)
    assert f"공장코드표에 2개를 넣었습니다(사용자가 고름): VTS-CDU-300 → {A}, VTS-MFD-12 → {B}" in out
    assert "공장코드표에 2개를 넣었습니다(수량)" in out                           # 수량으로 정해진 나머지 둘
    rest = ci(data, [(A, "6", "")], name="ci2.pdf", number="DN-0002")
    code, out = run(capsys, "--repo", str(repo), "factory-apply", rest)          # 두 번째 출하: 아무것도 붙이지 않는다
    assert out.splitlines()[0] == "결과: 만듦" and "제안:" not in out, out
    assert calls[-1] == ("PO-1001", {"VTS-CDU-300": Decimal(6)})


def test_same_quantity_lines_use_price_order_and_say_so(work, capsys, monkeypatch):
    repo, data = work
    two = [{"파트넘버": "VTS-CDU-300", "품명": "Coolant unit", "수량": "12", "단가": "9,700", "금액": "116,400"},
           {"파트넘버": "VTS-MFD-12", "품명": "Manifold", "수량": "12", "단가": "1,850", "금액": "22,200"}]
    assert process_one(repo, put_po(data, 품목=two, PO합계="138,600")[1], PO_NOW).status == "성공"
    calls = []
    fake_cidn(monkeypatch, calls)
    js = ci(data, [(B, "12", "ACMEB/Y"), (A, "12", "ACMEA/X")], prices={A: "8.015,97", B: "2.461,07"})
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js)
    assert f"짝: {A} | 수량 12 | 1번 VTS-CDU-300 | 남은 수량 12 | 단가 순서" in out
    assert f"짝: {B} | 수량 12 | 2번 VTS-MFD-12 | 남은 수량 12 | 단가 순서" in out
    assert "8.015" not in out and "8015" not in out                              # 공장 단가는 어디에도 보이지 않는다
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-1001", "--match")
    assert out.splitlines()[0] == "결과: 만듦", out
    assert "공장코드표에 2개를 넣었습니다(단가 순서 · 사용자 확인)" in out
    table = load_factory(data / FACTORY_FILE)
    assert table["vts-cdu-300"].factory == A and table["vts-mfd-12"].factory == B
    for path in list(data.rglob("*.csv")) + list(data.rglob("*.xlsx")):
        if path.suffix == ".csv":
            assert "8.015" not in path.read_text(encoding="utf-8-sig", errors="replace"), path.name
    assert all("8.015" not in str(v) and "8015" not in str(v) for r in table_rows(data) for v in r.values())


def test_same_quantity_lines_without_prices_are_made_but_not_learned(work, capsys, monkeypatch):
    repo, data = work
    two = [{"파트넘버": "VTS-CDU-300", "품명": "Coolant unit", "수량": "12", "단가": "9,700", "금액": "116,400"},
           {"파트넘버": "VTS-MFD-12", "품명": "Manifold", "수량": "12", "단가": "1,850", "금액": "22,200"}]
    assert process_one(repo, put_po(data, 품목=two, PO합계="138,600")[1], PO_NOW).status == "성공"
    calls = []
    fake_cidn(monkeypatch, calls)
    js = ci(data, [(A, "12", ""), (B, "12", "")])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js)
    assert out.count("가릴 수 없음") == 2
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-1001", "--match")
    assert out.splitlines()[0] == "결과: 만듦", out
    assert calls == [("PO-1001", {"VTS-CDU-300": Decimal(12), "VTS-MFD-12": Decimal(12)})]
    assert "공장코드표에" not in out and "vts-cdu-300" not in load_factory(data / FACTORY_FILE)     # 모르는 짝은 배우지 않는다
    assert all(not row.factory for row in read_ledger(data))


def test_match_refuses_a_po_that_does_not_fit(po, capsys, monkeypatch):
    repo, data = po
    calls = []
    fake_cidn(monkeypatch, calls)
    js = ci(data, [(A, "11", ""), (B, "4", ""), (C, "6", ""), (D, "1", "")])      # 11개는 어느 줄에도 안 들어간다
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js)
    assert "후보 없음" in out and calls == []
    assert "--po <PO번호> 만 붙여" in out and "--po <PO번호> --match 를 붙여" not in out     # 짝을 먼저 보고 확인받는다(스킬 5번과 같은 말)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-1001", "--match")
    assert out.splitlines()[0] == "결과: 확인필요" and "들어맞지 않습니다" in out and calls == []
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, FOUR, name="c3.pdf", number="DN-0003"), "--match")
    assert "--po <PO번호> 로 함께" in out and calls == []                         # PO 없이 --match 만으로는 만들지 않는다


def test_factory_order_date_before_the_po_date_is_not_offered(po, capsys, monkeypatch):
    repo, data = po
    fake_cidn(monkeypatch, [])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, FOUR, ordered="2026-11-02"))
    assert "후보 없음" in out


def test_match_does_not_overwrite_a_different_pair_in_the_table(po, capsys, monkeypatch):
    repo, data = po
    add_codes(data / FACTORY_FILE, [("VTS-CDU-300", "ACMEOTHER-99999999", "")], "시험", PO_NOW, data / "백업")
    calls = []
    fake_cidn(monkeypatch, calls)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, FOUR), "--po", "PO-1001", "--match")
    # 설계 25.11: 표와 달라도 그 PO 에 한해 만든다. 표의 값은 여전히 덮어쓰지 않는다(자세한 것은 test_factory_other_code)
    assert out.splitlines()[0] == "결과: 만듦" and "ACMEOTHER-99999999 로 적혀 있는데" in out and len(calls) == 1
    assert load_factory(data / FACTORY_FILE)["vts-cdu-300"].factory == "ACMEOTHER-99999999"


def test_bad_pair_argument(po, capsys):
    repo, data = po
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, FOUR), "--po", "PO-1001", "--match", "--pair", "ACMEA")
    assert code == 1 and "공장품목코드=줄번호" in out


def test_new_fields_are_read_and_old_files_still_load(tmp_path):
    doc = load_factory_doc(write(tmp_path / "n.json", body(공장주문일="2026-03-30", 품목=[
        {"공장품목코드": A, "사양코드": "\\\\ACMEA/X/000300/000100/", "수량": "4", "단가": "8.015,97", "출하수량": "", "남은수량": ""}])))
    assert doc.order_date == "2026-03-30" and doc.lines[0].spec == "\\\\ACMEA/X/000300/000100/" and doc.lines[0].price == Decimal("8015.97")
    old = load_factory_doc(write(tmp_path / "o.json", body()))
    assert old.order_date == "" and old.lines[0].spec == "" and old.lines[0].price is None
    with pytest.raises(FactoryDocError, match="공장주문일"):
        load_factory_doc(write(tmp_path / "b.json", body(공장주문일="30-MAR-26")))


def test_group_keeps_spec_clean_and_price_only_when_the_same():
    from tests.test_factory_docs import ci as doc_ci
    from workroom.factory_docs import DocLine, group_number
    one, two = doc_ci(fp="1"), doc_ci(fp="2")
    one.lines = [DocLine(A, Decimal(4), None, None, "\\\\ACMEA/X/000300/000100/", Decimal("8015.97"))]
    two.lines = [DocLine(A, Decimal(4), None, None, "", Decimal("8015.97"))]
    one.order_date = two.order_date = "2026-03-30"
    shipment = group_number([one, two])
    assert shipment.specs == {A.casefold(): "ACMEA/X/000300/000100"} and shipment.prices == {A.casefold(): Decimal("8015.97")}
    assert shipment.order_date == "2026-03-30"
    two.lines[0].price = Decimal("1")
    two.order_date = "2026-04-01"
    again = group_number([one, two])
    assert again.prices == {} and again.order_date == ""                        # 서류마다 다르면 쓰지 않는다


# ---- 검토(11-29)에서 나온 것 ----
def two_pos(repo, data):
    """PO-A(남은 8 · 4 · 5 세 줄)와 PO-B(남은 5 한 줄)를 PO누적에 올린다. 표에는 짝이 없다."""
    from datetime import date
    from workroom.po_ledger import OPEN, LedgerRow, update_ledger

    def row(po, line, part, left):
        return LedgerRow(po, "ACME", date(2026, 11, 3), line, part, "", "", Decimal(left), Decimal(0), Decimal(left), "", "", "", "", OPEN)
    update_ledger(data, PO_NOW, lambda old: old + [row("PO-A", 1, "VTS-CDU-300", "8"), row("PO-A", 2, "VTS-MFD-12", "4"),
                                                   row("PO-A", 3, "VTS-QD-DN25", "5"), row("PO-B", 1, "VTS-SENS-LEAK", "5")])


def test_match_is_refused_when_two_unknown_groups_are_given_at_once(work, capsys, monkeypatch):
    """확인은 묶음 하나에 대한 것 — 다른 PO 의 출하가 확인한 PO 의 서류에 섞이면 안 된다."""
    repo, data = work
    two_pos(repo, data)
    calls = []
    fake_cidn(monkeypatch, calls)
    s1 = ci(data, [(A, "8", ""), (B, "4", "")], name="s1.pdf", number="DN-0011", order="ORD-A")     # PO-A 의 일부 출하
    s2 = ci(data, [(C, "5", "")], name="s2.pdf", number="DN-0012", order="ORD-B")                  # PO-B 의 것
    code, out = run(capsys, "--repo", str(repo), "factory-apply", s1, s2, "--po", "PO-A", "--match")
    assert out.splitlines()[0] == "결과: 확인필요" and "묶음 하나에만" in out and calls == []
    assert "vts-qd-dn25" not in load_factory(data / FACTORY_FILE) and "vts-sens-leak" not in load_factory(data / FACTORY_FILE)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", s1, "--po", "PO-A", "--match")     # 묶음 하나만 넣으면 된다
    assert out.splitlines()[0] == "결과: 만듦" and calls == [("PO-A", {"VTS-CDU-300": Decimal(8), "VTS-MFD-12": Decimal(4)})], out
    code, out = run(capsys, "--repo", str(repo), "factory-apply", s2)
    assert "후보 1: PO PO-B" in out and "PO-A" not in [line for line in out.splitlines() if line.startswith("  후보")][0]


def test_po_alone_shows_what_would_be_matched_before_anything_is_made(work, capsys, monkeypatch):
    """「후보 없음 → 사용자가 PO 를 말함」: --po 만 주면 그 PO 에 어떻게 짝지을지 먼저 보여 준다(만들지 않는다)."""
    repo, data = work
    two_pos(repo, data)
    calls = []
    fake_cidn(monkeypatch, calls)
    js = ci(data, [(A, "8", ""), (B, "4", "")], order="ORD-A")
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js)
    assert "후보 없음" in out
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-A")
    assert out.splitlines()[0] == "결과: 확인필요" and calls == []
    assert "후보 1: PO PO-A" in out and f"짝: {A} | 수량 8 | 1번 VTS-CDU-300 | 남은 수량 8 | 수량" in out
    assert f"짝: {B} | 수량 4 | 2번 VTS-MFD-12 | 남은 수량 4 | 수량(남은 수량과 같음)" in out     # 5개 남은 줄에도 들어간다 — 짐작이라 따로 적는다
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-B")
    assert "들어맞지 않습니다" in out and calls == []


def test_pair_with_a_wrong_code_or_line_makes_nothing(po, capsys, monkeypatch):
    repo, data = po
    calls = []
    fake_cidn(monkeypatch, calls)
    js = ci(data, FOUR)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-1001", "--match", "--pair", "ACMEZZ-99999999=1")
    assert out.splitlines()[0] == "결과: 확인필요" and "--pair 에 적은 공장코드(ACMEZZ-99999999)" in out and calls == []
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-1001", "--match", "--pair", f"{A}=9")
    assert out.splitlines()[0] == "결과: 확인필요" and f"{A}=9" in out and "들어갈 수 없습니다" in out and calls == []
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-1001", "--match", "--pair", f"{A}=2")
    assert out.splitlines()[0] == "결과: 확인필요" and calls == []                # 10개는 4개 남은 2번 줄에 안 들어간다


def test_confirmed_po_is_the_one_made_even_when_the_part_is_open_in_another_po(work, capsys, monkeypatch):
    repo, data = work
    from datetime import date
    from workroom.po_ledger import OPEN, LedgerRow, update_ledger
    mk = lambda po: LedgerRow(po, "ACME", date(2026, 11, 3), 1, "VTS-CDU-300", "", "", Decimal(6), Decimal(0), Decimal(6), "", "", "", "", OPEN)   # noqa: E731
    update_ledger(data, PO_NOW, lambda old: old + [mk("PO-A"), mk("PO-B")])
    calls = []
    fake_cidn(monkeypatch, calls)
    js = ci(data, [(A, "6", "")])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js)
    assert "후보 1: PO PO-A" in out and "후보 2: PO PO-B" in out and calls == []       # 둘 다 들어맞는다 — 사용자가 고른다
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-B", "--match")
    assert out.splitlines()[0] == "결과: 만듦" and calls == [("PO-B", {"VTS-CDU-300": Decimal(6)})], out
    rows = {r.po_no: r for r in read_ledger(data)}
    assert rows["PO-B"].left == 0 and rows["PO-B"].factory == A and rows["PO-A"].left == 6 and not rows["PO-A"].factory


def test_known_and_unknown_codes_in_one_shipment(work, capsys, monkeypatch):
    repo, data = work
    add_codes(data / FACTORY_FILE, [("VTS-CDU-300", A, "")], "시험", PO_NOW, data / "백업")      # 1번 줄만 표에 있다
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    calls = []
    fake_cidn(monkeypatch, calls)
    js = ci(data, FOUR)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js)
    assert "공장코드표에 없는 품목 3가지" in out and "후보 1: PO PO-1001" in out and f"짝: {A}" not in out and calls == []
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-1001", "--match")
    assert out.splitlines()[0] == "결과: 만듦", out
    assert calls == [("PO-1001", {"VTS-CDU-300": Decimal(10), "VTS-MFD-12": Decimal(4), "VTS-QD-DN25": Decimal(6),
                                  "VTS-SENS-LEAK": Decimal(1)})]
    assert "공장코드표에 3개를 넣었습니다(수량)" in out


def test_match_stops_before_making_when_the_code_table_is_open_in_excel(po, capsys, monkeypatch):
    repo, data = po
    calls = []
    fake_cidn(monkeypatch, calls)
    monkeypatch.setattr("workroom.factory_docs.is_locked", lambda path: path.name == FACTORY_FILE)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, FOUR), "--po", "PO-1001", "--match")
    assert code == 1 and FACTORY_FILE in out and "닫고 다시" in out and calls == []


def test_learning_failure_keeps_the_made_documents_and_lists_the_pairs(po, capsys, monkeypatch):
    repo, data = po
    calls = []
    fake_cidn(monkeypatch, calls)

    def boom(*a, **k):
        raise OSError("쓸 수 없음")
    monkeypatch.setattr("workroom.factory_codes.add_codes", boom)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, FOUR), "--po", "PO-1001", "--match")
    assert out.splitlines()[0] == "결과: 만듦" and len(calls) == 1
    assert "공장코드표에 이 짝을 넣지 못했습니다" in out and f"VTS-CDU-300 → {A}" in out and "factory-add" in out
    assert all(not row.factory for row in read_ledger(data))                    # 표에 못 넣은 짝은 PO누적에도 적지 않는다


def test_price_that_cannot_be_read_never_blocks_the_document_or_shows_up(tmp_path, po, capsys, monkeypatch):
    for text in ("2,461", "12.500", "8.015,97.1", "abc"):        # 구분 글자 하나 뒤 세 자리는 애매 · 나머지는 읽을 수 없는 글자
        doc = load_factory_doc(write(tmp_path / "p.json", body(품목=[
            {"공장품목코드": A, "사양코드": "", "수량": "12", "단가": text, "출하수량": "", "남은수량": ""}])))
        assert doc.lines[0].price is None and doc.lines[0].qty == Decimal(12), text
    repo, data = po
    fake_cidn(monkeypatch, [])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, FOUR, prices={A: "EUR 8.015,97", B: "2,461"}))
    assert "8.015" not in out and "2,461" not in out and "후보 1: PO PO-1001" in out
    with pytest.raises(FactoryDocError, match="애매"):                           # 수량의 애매함 검사는 단가와 상관없이 그대로다
        load_factory_doc(write(tmp_path / "q.json", body(품목=[
            {"공장품목코드": A, "사양코드": "", "수량": "1,500", "단가": "8.015,97", "출하수량": "", "남은수량": ""}])))


def test_factory_price_is_nowhere_but_the_extraction_file(work, capsys, monkeypatch):
    repo, data = work
    two = [{"파트넘버": "VTS-CDU-300", "품명": "Coolant unit", "수량": "12", "단가": "9,700", "금액": "116,400"},
           {"파트넘버": "VTS-MFD-12", "품명": "Manifold", "수량": "12", "단가": "1,850", "금액": "22,200"}]
    assert process_one(repo, put_po(data, 품목=two, PO합계="138,600")[1], PO_NOW).status == "성공"
    fake_cidn(monkeypatch, [])
    js = ci(data, [(A, "12", ""), (B, "12", "")], prices={A: "8.015,97", B: "2.461,07"})
    shown = run(capsys, "--repo", str(repo), "factory-apply", js)[1]
    shown += run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-1001", "--match")[1]
    marks = ("8.015", "8015", "2.461", "2461")
    assert not [m for m in marks if m in shown]
    for path in data.rglob("*"):
        if not path.is_file() or path.parent.name == "추출":
            continue
        if path.suffix == ".xlsx":
            wb = openpyxl.load_workbook(path, data_only=True)
            text = " ".join(str(c) for ws in wb.worksheets for row in ws.iter_rows(values_only=True) for c in row if c is not None)
        elif path.suffix in (".csv", ".txt", ".md", ".yaml", ".json"):
            text = path.read_text(encoding="utf-8-sig", errors="replace")
        else:
            continue
        assert not [m for m in marks if m in text], path.name
