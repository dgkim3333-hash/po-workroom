import csv
import json
from datetime import datetime
from decimal import Decimal
from types import SimpleNamespace

import pytest

from tests.test_cli import run
from tests.test_process import NOW as PO_NOW, put_po, work  # noqa: F401  (work 는 시험 도구)
from tests.test_tp import CODES, put_codes
from workroom.cidn import CidnError
from workroom.factory_codes import FactoryCode
from workroom.factory_docs import (
    DONE_STATE, FACTORY_COLUMNS, FACTORY_RECORD, FACTORY_SCHEMA_EXAMPLE, CHECK, CustomerShipment, DocLine, FactoryDoc,
    FactoryDocError, Package, Shipment, Totals, group_docs, load_factory_doc, plan_customer_docs,
)
from workroom.po_ledger import DONE, OPEN, LedgerRow, read_ledger
from workroom.process import process_one
from workroom.records import fingerprint, work_names

NOW = datetime(2026, 11, 16, 10, 0, 0)
FACTORY = {
    "VTS-CDU-300": FactoryCode("VTS-CDU-300", "ACMEMODEL1-00000001", "ACMEMODEL1/A"),
    "VTS-MFD-12": FactoryCode("VTS-MFD-12", "ACMEMODEL2-00000002", "ACMEMODEL2/B"),
}
F1, F2 = "ACMEMODEL1-00000001", "ACMEMODEL2-00000002"


def ci(qty="4", number="DN-0001", code=F1, order="ACME-ORD-1", fp="1", day="2026-11-12"):
    return FactoryDoc("ci.pdf", fp * 64, "CI", number, day, order, [DocLine(code, Decimal(qty), None, None)], [], None)


def dn(shipped="4", number="DN-0001", code=F1, left="0", order="ACME-ORD-1", fp="2", day="2026-11-13"):
    return FactoryDoc("dn.pdf", fp * 64, "DN", number, day, order, [DocLine(code, None, Decimal(shipped), Decimal(left))], [], None)


def lrow(po="PO-1001", line=1, part="VTS-CDU-300", left="10", order="", status=OPEN):
    return LedgerRow(po, "ACME", None, line, part, "", "", Decimal(left), Decimal(0), Decimal(left), "", order, "키인.xlsx", "", status)


# ---- 묶기 ----
def test_group_ci_dn_same_number_ok():
    pkg = Package("1", Decimal("100"), Decimal("80"), Decimal("60"), Decimal("0.48"), Decimal("20"), Decimal("25"))
    pl = FactoryDoc("pl.pdf", "3" * 64, "PL", "DN-0001", "2026-11-13", "", [], [pkg], Totals(1, Decimal("0.48"), Decimal("20"), Decimal("25")))
    shipments = group_docs([ci("4"), dn("4"), pl])
    assert len(shipments) == 1
    s = shipments[0]
    assert s.number == "DN-0001" and s.factory_order == "ACME-ORD-1" and s.lines == {F1: Decimal("4")}
    assert s.packages == [pkg] and s.totals == Totals(1, Decimal("0.48"), Decimal("20"), Decimal("25"))
    assert s.date == "2026-11-13"          # DN 날짜가 먼저


def test_group_ci_only_uses_ci_date_and_two_numbers_stay_apart():
    shipments = group_docs([ci("4", number="A"), ci("2", number="B", code=F2)])
    assert [(s.number, s.lines, s.date) for s in shipments] == [
        ("A", {F1: Decimal("4")}, "2026-11-12"), ("B", {F2: Decimal("2")}, "2026-11-12")]


def test_group_ci_dn_qty_mismatch_raises():
    with pytest.raises(FactoryDocError, match="수량이 다릅니다"):
        group_docs([ci("4"), dn("3")])


def test_group_sums_two_cis_of_same_number():
    shipments = group_docs([ci("4", fp="1"), ci("2", code=F2, fp="5"), dn("4", fp="2"),
                            FactoryDoc("dn2.pdf", "6" * 64, "DN", "DN-0001", "2026-11-13", "ACME-ORD-1",
                                       [DocLine(F2, None, Decimal("2"), Decimal("0"))], [], None)])
    assert shipments[0].lines == {F1: Decimal("4"), F2: Decimal("2")}


def test_group_dn_zero_shipped_line_is_dropped_and_pl_alone_fails():
    zero = FactoryDoc("dn.pdf", "2" * 64, "DN", "DN-0001", "2026-11-13", "", [
        DocLine(F1, None, Decimal("4"), Decimal("0")), DocLine(F2, None, Decimal("0"), Decimal("3"))], [], None)
    assert group_docs([zero])[0].lines == {F1: Decimal("4")}
    pl = FactoryDoc("pl.pdf", "3" * 64, "PL", "DN-0009", "", "", [], [], None)
    with pytest.raises(FactoryDocError, match="CI"):
        group_docs([pl])


# ---- 고객 서류 계획 ----
def test_plan_merges_two_cis_of_same_po():
    ledger = [lrow(part="VTS-CDU-300", left="12"), lrow(line=2, part="VTS-MFD-12", left="4")]
    s1 = Shipment("A", "", {F1: Decimal("12")}, [], None)
    s2 = Shipment("B", "", {F2: Decimal("4")}, [], None)
    plans = plan_customer_docs([s1, s2], FACTORY, ledger)
    assert plans == [CustomerShipment("PO-1001", {"VTS-CDU-300": Decimal("12"), "VTS-MFD-12": Decimal("4")}, [s1, s2])]


def test_plan_two_pos_make_two_plans():
    ledger = [lrow("PO-1", part="VTS-CDU-300"), lrow("PO-2", part="VTS-MFD-12")]
    s = Shipment("A", "", {F1: Decimal("3"), F2: Decimal("2")}, [], None)
    plans = plan_customer_docs([s], FACTORY, ledger)
    assert [(p.po_no, p.quantities) for p in plans] == [("PO-1", {"VTS-CDU-300": Decimal("3")}), ("PO-2", {"VTS-MFD-12": Decimal("2")})]


def test_plan_uses_factory_order_number_first():
    ledger = [lrow("PO-1", order="ORD-1"), lrow("PO-2", order="ORD-2")]
    plans = plan_customer_docs([Shipment("A", "ord-2", {F1: Decimal("3")}, [], None)], FACTORY, ledger)
    assert [p.po_no for p in plans] == ["PO-2"]


def test_plan_without_order_number_needs_exactly_one_po():
    ledger = [lrow("PO-1"), lrow("PO-2")]
    with pytest.raises(FactoryDocError, match="PO 가 둘 이상"):
        plan_customer_docs([Shipment("A", "", {F1: Decimal("3")}, [], None)], FACTORY, ledger)
    with pytest.raises(FactoryDocError, match="맞는 PO 가 없습니다"):
        plan_customer_docs([Shipment("A", "", {F1: Decimal("3")}, [], None)], FACTORY, [lrow("PO-1", left="0", status=DONE)])


def test_plan_uses_the_po_own_part_text_not_the_code_table_string():
    table = {"01234567": FactoryCode("01234567", F1, "")}
    ledger = [lrow(part="ACMEMOD-01234567")]                 # PO 는 「모델-코드」, 공장코드표는 코드만
    plans = plan_customer_docs([Shipment("A", "", {F1: Decimal("3")}, [], None)], table, ledger)
    assert plans[0].quantities == {"ACMEMOD-01234567": Decimal("3")}


def test_plan_over_remaining_raises():
    with pytest.raises(FactoryDocError, match="남은 수량"):
        plan_customer_docs([Shipment("A", "", {F1: Decimal("11")}, [], None)], FACTORY, [lrow(left="10")])
    two = [Shipment("A", "", {F1: Decimal("6")}, [], None), Shipment("B", "", {F1: Decimal("6")}, [], None)]
    with pytest.raises(FactoryDocError, match="남은 수량"):                # 두 장을 합치면 넘는 경우
        plan_customer_docs(two, FACTORY, [lrow(left="10")])


def test_plan_missing_factory_code_raises():
    with pytest.raises(FactoryDocError, match="공장코드표에 없습니다"):
        plan_customer_docs([Shipment("A", "", {"ACMEMODEL9-00000009": Decimal("1")}, [], None)], FACTORY, [lrow()])


def test_plan_more_than_ten_lines_raises():
    table = {f"P-{i}": FactoryCode(f"P-{i}", f"F-{i}", "") for i in range(11)}
    ledger = [lrow(line=i + 1, part=f"P-{i}", left="1") for i in range(11)]
    s = Shipment("A", "", {f"F-{i}": Decimal("1") for i in range(11)}, [], None)
    with pytest.raises(FactoryDocError, match="10줄"):
        plan_customer_docs([s], table, ledger)


# ---- 읽기 ----
def body(**over):
    base = {"원본파일": "f.pdf", "원본지문": "a" * 64, "읽기상태": "읽음", "읽지못한이유": "", "종류": "CI", "번호": "DN-0001",
            "날짜": "2026-11-12", "공장주문번호": "ACME-ORD-1", "숫자표기": "1.234,56",
            "품목": [{"공장품목코드": F1, "수량": "1.234", "출하수량": "", "남은수량": ""}], "짐": [], "합계": {}, "메모": ""}
    base.update(over)
    return base


def write(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    return path


def test_european_number_style_in_pl(tmp_path):
    pl = body(종류="PL", 품목=[], 짐=[{"짐번호": "1", "길이": "120,5", "너비": "80", "높이": "60", "부피": "0,578", "순중량": "1950,000", "총중량": "2.050,500"}],
              합계={"짐수": "1", "부피": "0,578", "순중량": "1950,000", "총중량": "2.050,500"})
    doc = load_factory_doc(write(tmp_path / "p.json", pl))
    assert doc.kind == "PL" and doc.packages[0].net == Decimal("1950.000") and doc.packages[0].gross == Decimal("2050.500")
    assert doc.packages[0].length == Decimal("120.5") and doc.totals == Totals(1, Decimal("0.578"), Decimal("1950.000"), Decimal("2050.500"))


def test_load_ci_dn_values_exact(tmp_path):
    ci_doc = load_factory_doc(write(tmp_path / "c.json", body()))
    assert ci_doc.lines == [DocLine(F1, Decimal("1234"), None, None)]
    dn_doc = load_factory_doc(write(tmp_path / "d.json", body(종류="DN", 품목=[
        {"공장품목코드": F1, "수량": "", "출하수량": "6", "남은수량": "2"}])))
    assert dn_doc.lines == [DocLine(F1, None, Decimal("6"), Decimal("2"))]


@pytest.mark.parametrize("over, word", [
    ({"종류": "XX"}, "종류"), ({"번호": ""}, "번호"), ({"날짜": "11/12"}, "날짜"), ({"원본지문": "x"}, "원본지문"),
    ({"숫자표기": "?"}, "숫자표기"), ({"품목": []}, "품목"),
    ({"품목": [{"공장품목코드": F1, "수량": "abc"}]}, "수량"),
    ({"품목": [{"공장품목코드": F1, "수량": "0"}]}, "수량"),
    ({"종류": "DN", "품목": [{"공장품목코드": F1, "출하수량": "1"}]}, "남은수량"),
])
def test_load_bad_shape(tmp_path, over, word):
    with pytest.raises(FactoryDocError, match=word):
        load_factory_doc(write(tmp_path / "x.json", body(**over)))


def test_schema_example_loads(tmp_path):
    assert set(FACTORY_SCHEMA_EXAMPLE) == {"원본파일", "원본지문", "읽기상태", "읽지못한이유", "종류", "번호", "날짜", "공장주문번호",
                                           "숫자표기", "품목", "짐", "합계", "메모", "출발지", "공장주문일"}
    assert set(FACTORY_SCHEMA_EXAMPLE["품목"][0]) == {"공장품목코드", "사양코드", "수량", "단가", "출하수량", "남은수량"}
    assert set(FACTORY_SCHEMA_EXAMPLE["짐"][0]) == {"짐번호", "설명", "길이", "너비", "높이", "부피", "순중량", "총중량", "적재"}
    assert set(FACTORY_SCHEMA_EXAMPLE["합계"]) == {"짐수", "부피", "순중량", "총중량"}
    data = dict(FACTORY_SCHEMA_EXAMPLE)
    data["원본지문"] = "c" * 64
    assert load_factory_doc(write(tmp_path / "e.json", data)).number


def test_constants():
    assert FACTORY_RECORD == "공장서류기록.csv" and DONE_STATE == "만듦" and CHECK == "확인필요"
    assert FACTORY_COLUMNS == ["처리일시", "원본파일", "원본지문", "종류", "번호", "상태", "PO번호", "사유", "회차"]


# ---- 명령 ----
def put_factory(data, name, **over):
    pdf = data / "Factory CIDN" / name
    pdf.write_bytes(b"%PDF fake factory " + name.encode())
    print_ = fingerprint(pdf)
    js = work_names(data, print_)[1]
    js.parent.mkdir(parents=True, exist_ok=True)
    write(js, body(원본파일=name, 원본지문=print_, **over))
    return pdf, js


def records(data):
    path = data / FACTORY_RECORD
    return list(csv.DictReader(open(path, encoding="utf-8-sig", newline=""))) if path.exists() else []


def ready(work):
    repo, data = work
    put_codes(data)
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    return repo, data


def fake_cidn(monkeypatch, calls, fail=()):
    """진짜 make_cidn 처럼 출하기록에 회차를 남긴다(엑셀 파일은 만들지 않음)."""
    from workroom.cidn import _append_shipments, shipped_so_far
    from workroom.config import data_folder

    def make(repo, po_no, quantities, now, extraction=None, **kw):
        if po_no in fail:
            raise CidnError("엑셀이 없습니다")
        calls.append((po_no, dict(quantities)))
        data = data_folder(repo)
        round_no = shipped_so_far(data, po_no)[1] + 1
        name = f"CIDN_{po_no}" + ("" if round_no == 1 else f"_{round_no}")
        plan = SimpleNamespace(lines=[SimpleNamespace(part=p, qty=q) for p, q in quantities.items()])
        _append_shipments(data, now, po_no, round_no, plan, f"{name}.xlsx")
        return SimpleNamespace(xlsx=SimpleNamespace(name=f"{name}.xlsx"), pdf=SimpleNamespace(name=f"{name}.pdf"),
                               plan=None, round_no=round_no, notes=[])
    monkeypatch.setattr("workroom.factory_docs.make_cidn", make)


def ci_json(data, qty, name="ci.pdf", number="DN-0001", code="ACMEMODEL1-00000001"):
    return put_factory(data, name, 번호=number, 품목=[{"공장품목코드": code, "수량": qty, "출하수량": "", "남은수량": ""}])


def test_factory_apply_calls_make_cidn_and_updates_ledger(work, capsys, monkeypatch):
    repo, data = ready(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    _, js = ci_json(data, "10")
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert code == 0 and out.splitlines()[0] == "결과: 만듦", out
    assert calls == [("PO-1001", {"VTS-CDU-300": Decimal("10")})]
    rows = {r.part: r for r in read_ledger(data)}
    assert [r.status for r in read_ledger(data) if r.part == "VTS-CDU-300"] == ["출하 완료"]
    cdu = rows["VTS-CDU-300"]
    assert (cdu.shipped, cdu.left, cdu.last_ship, cdu.factory_order) == (Decimal("10"), Decimal("0"), "2026-11-12", "ACME-ORD-1")
    assert rows["VTS-MFD-12"].status == OPEN and rows["VTS-MFD-12"].shipped == Decimal(0)
    recs = records(data)
    assert [(r["종류"], r["번호"], r["상태"], r["PO번호"]) for r in recs] == [("CI", "DN-0001", "만듦", "PO-1001")]
    assert "CIDN_PO-1001.xlsx" in out and list((data / "백업").glob("PO누적_*.xlsx"))


def test_factory_apply_partial_then_rest_uses_factory_order(work, capsys, monkeypatch):
    repo, data = ready(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    run(capsys, "--repo", str(repo), "factory-apply", str(ci_json(data, "4")[1]))
    cdu = [r for r in read_ledger(data) if r.part == "VTS-CDU-300"][0]
    assert (cdu.shipped, cdu.left, cdu.status) == (Decimal("4"), Decimal("6"), OPEN)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(ci_json(data, "6", name="ci2.pdf", number="DN-0002")[1]))
    cdu = [r for r in read_ledger(data) if r.part == "VTS-CDU-300"][0]
    assert (cdu.shipped, cdu.left, cdu.status) == (Decimal("10"), Decimal("0"), DONE)
    assert [c[1] for c in calls] == [{"VTS-CDU-300": Decimal("4")}, {"VTS-CDU-300": Decimal("6")}]


def test_factory_apply_mismatch_records_check_and_makes_nothing(work, capsys, monkeypatch):
    repo, data = ready(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    _, c = ci_json(data, "4")
    _, d = put_factory(data, "dn.pdf", 종류="DN", 품목=[{"공장품목코드": F1, "수량": "", "출하수량": "3", "남은수량": "1"}])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(c), str(d))
    assert out.splitlines()[0] == "결과: 확인필요" and "수량이 다릅니다" in out and calls == []
    assert sorted(r["상태"] for r in records(data)) == ["확인필요", "확인필요"]
    assert {r.shipped for r in read_ledger(data)} == {Decimal(0)}


def test_factory_apply_one_po_fails_others_go_on(work, capsys, monkeypatch):
    repo, data = work
    put_codes(data)
    from workroom.po_ledger import update_ledger
    update_ledger(data, NOW, lambda old: old + [lrow("PO-A", part="VTS-CDU-300", left="5"), lrow("PO-B", part="VTS-MFD-12", left="4")])
    calls = []
    fake_cidn(monkeypatch, calls, fail={"PO-B"})
    _, js = put_factory(data, "two.pdf", 품목=[{"공장품목코드": F1, "수량": "5", "출하수량": "", "남은수량": ""},
                                             {"공장품목코드": F2, "수량": "4", "출하수량": "", "남은수량": ""}])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert code == 0 and out.splitlines()[0] == "결과: 일부만 만듦", out
    assert [c[0] for c in calls] == ["PO-A"] and "PO-B" in out and "엑셀이 없습니다" in out
    by = {r.po_no: r for r in read_ledger(data)}
    assert by["PO-A"].status == DONE and by["PO-A"].shipped == Decimal(5)
    assert by["PO-B"].status == OPEN and by["PO-B"].shipped == Decimal(0)
    rec = records(data)
    assert [(r["상태"], r["PO번호"]) for r in rec] == [("만듦", "PO-A")] and "PO-B" in rec[0]["사유"]


def test_factory_apply_two_pos_same_item_is_check(work, capsys, monkeypatch):
    repo, data = work
    put_codes(data)
    from workroom.po_ledger import update_ledger
    update_ledger(data, NOW, lambda old: old + [lrow("PO-A", part="VTS-MFD-12", left="4"), lrow("PO-B", part="VTS-MFD-12", left="4")])
    calls = []
    fake_cidn(monkeypatch, calls)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(ci_json(data, "4", code=F2)[1]))
    assert out.splitlines()[0] == "결과: 확인필요" and "PO 가 둘 이상" in out and calls == []


def test_factory_apply_make_failure_marks_only_that_po(work, capsys, monkeypatch):
    repo, data = ready(work)
    calls = []
    fake_cidn(monkeypatch, calls, fail={"PO-1001"})
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(ci_json(data, "3")[1]))
    assert out.splitlines()[0] == "결과: 확인필요" and "엑셀이 없습니다" in out
    assert [r["상태"] for r in records(data)] == ["확인필요"]
    assert {r.shipped for r in read_ledger(data)} == {Decimal(0)}


def test_factory_apply_locked_ledger_stops_before_anything(work, capsys, monkeypatch):
    repo, data = ready(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    ledger = data / "PO누적" / "PO누적.xlsx"
    monkeypatch.setattr("workroom.factory_docs.is_locked", lambda p: p == ledger)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(ci_json(data, "3")[1]))
    assert code == 1 and "PO누적" in out and "열려" in out and calls == [] and records(data) == []


def test_factory_apply_second_time_is_skipped(work, capsys, monkeypatch):
    repo, data = ready(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    _, js = ci_json(data, "3")
    run(capsys, "--repo", str(repo), "factory-apply", str(js))
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert out.splitlines()[0] == "결과: 건너뜀" and len(calls) == 1 and len(records(data)) == 1


def test_factory_apply_unreadable_is_recorded(work, capsys, monkeypatch):
    repo, data = ready(work)
    pdf, js = put_factory(data, "bad.pdf")
    write(js, {"원본파일": pdf.name, "원본지문": fingerprint(pdf), "읽기상태": "읽지 못함", "읽지못한이유": "흐림"})
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert out.splitlines()[0] == "결과: 확인필요" and "흐림" in out
    assert [r["상태"] for r in records(data)] == ["확인필요"]


def test_factory_apply_missing_factory_code_makes_nothing(work, capsys, monkeypatch):
    repo, data = ready(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(ci_json(data, "3", code="ACMEMODEL9-00000009")[1]))
    assert out.splitlines()[0] == "결과: 확인필요" and "공장코드표에 없는 품목이 있습니다(ACMEMODEL9-00000009)" in out and calls == []
    assert "후보 없음" in out          # 4줄짜리 PO 에 품목 1가지 — 단서가 맞는 PO 가 없다(설계 25절)


def test_factory_pending_skips_done(work, capsys, monkeypatch):
    repo, data = ready(work)
    fake_cidn(monkeypatch, [])
    pdf1, js1 = ci_json(data, "3", name="one.pdf", number="N1")
    pdf2, _ = ci_json(data, "2", name="two.pdf", number="N2")
    code, out = run(capsys, "--repo", str(repo), "factory-pending")
    assert out.strip().splitlines()[-1] == "대기 2건"
    items = json.loads(out[: out.rindex("]") + 1])
    assert {i["원본파일"] for i in items} == {"one.pdf", "two.pdf"}
    assert all(i["읽을파일"].endswith(".pdf") and i["추출파일"].endswith(".json") for i in items)
    run(capsys, "--repo", str(repo), "factory-apply", str(js1))
    code, out = run(capsys, "--repo", str(repo), "factory-pending")
    assert out.strip().splitlines()[-1] == "대기 1건" and "two.pdf" in out and "one.pdf" not in out


# ---- 45-1: 같은 출하를 두 번 만들지 않음 · 공장 PO 번호 PO 우선 엄격히 ----
def test_failed_load_of_one_doc_blocks_the_whole_number(work, capsys, monkeypatch):
    repo, data = ready(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    _, c = ci_json(data, "4")
    pdf, d = put_factory(data, "dn.pdf", 종류="DN", 품목=[{"공장품목코드": F1, "수량": "", "출하수량": "4"}])     # 남은수량 없음 → 읽기 실패
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(c), str(d))
    assert out.splitlines()[0] == "결과: 확인필요" and calls == []
    assert {r.shipped for r in read_ledger(data)} == {Decimal(0)}
    write(d, body(원본파일="dn.pdf", 원본지문=fingerprint(pdf), 종류="DN",
                  품목=[{"공장품목코드": F1, "수량": "", "출하수량": "4", "남은수량": "0"}]))
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(c), str(d))      # 이번에는 함께 넣는다
    assert out.splitlines()[0] == "결과: 만듦" and len(calls) == 1
    assert [r for r in read_ledger(data) if r.part == "VTS-CDU-300"][0].shipped == Decimal(4)


def test_two_run_scenario_ci_made_then_dn_alone_is_refused(work, capsys, monkeypatch):
    repo, data = ready(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    run(capsys, "--repo", str(repo), "factory-apply", str(ci_json(data, "4")[1]))
    assert len(calls) == 1
    _, d = put_factory(data, "dn.pdf", 종류="DN", 품목=[{"공장품목코드": F1, "수량": "", "출하수량": "4", "남은수량": "0"}])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(d))
    assert out.splitlines()[0] == "결과: 확인필요" and "이미 고객 CI · DN 을 만들었습니다" in out
    assert len(calls) == 1 and [r for r in read_ledger(data) if r.part == "VTS-CDU-300"][0].shipped == Decimal(4)
    code, out = run(capsys, "--repo", str(repo), "factory-pending")
    assert "dn.pdf" not in out                      # 다시 대기 목록에 나오지 않는다


def test_exact_reported_scenario_dn_missing_field_then_dn_alone(work, capsys, monkeypatch):
    repo, data = ready(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    _, c = ci_json(data, "4")
    pdf, d = put_factory(data, "dn.pdf", 종류="DN", 품목=[{"공장품목코드": F1, "수량": "", "출하수량": "4"}])
    run(capsys, "--repo", str(repo), "factory-apply", str(c), str(d))
    write(d, body(원본파일="dn.pdf", 원본지문=fingerprint(pdf), 종류="DN",
                  품목=[{"공장품목코드": F1, "수량": "", "출하수량": "4", "남은수량": "0"}]))
    run(capsys, "--repo", str(repo), "factory-apply", str(d))                          # DN 만 다시
    assert len(calls) <= 1
    assert [r for r in read_ledger(data) if r.part == "VTS-CDU-300"][0].shipped <= Decimal(4)


def test_unknown_number_failure_blocks_everything(work, capsys, monkeypatch):
    repo, data = ready(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    _, bad = put_factory(data, "bad.pdf", 번호="")
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(ci_json(data, "3")[1]), str(bad))
    assert out.splitlines()[0] == "결과: 확인필요" and calls == []


def test_plan_factory_order_match_decides_between_two_open_pos():
    ledger = [lrow("PO-1", order="ORD-1", left="5"), lrow("PO-2", order="ORD-2", left="5")]
    plans = plan_customer_docs([Shipment("A", "ORD-1", {F1: Decimal("5")}, [], None)], FACTORY, ledger)
    assert [p.po_no for p in plans] == ["PO-1"]


def test_plan_factory_order_match_without_open_item_refuses_instead_of_falling_back():
    ledger = [lrow("PO-1", order="ORD-1", left="0", status=DONE), lrow("PO-2", order="")]
    with pytest.raises(FactoryDocError, match="PO-1.*PO-2"):
        plan_customer_docs([Shipment("A", "ORD-1", {F1: Decimal("3")}, [], None)], FACTORY, ledger)
    ledger = [lrow("PO-1", order="ORD-1", left="2"), lrow("PO-2", order="")]
    with pytest.raises(FactoryDocError, match="남은 수량"):
        plan_customer_docs([Shipment("A", "ORD-1", {F1: Decimal("3")}, [], None)], FACTORY, ledger)
    # 주문번호가 어느 PO 와도 안 맞으면 열려 있는 PO 하나 규칙으로
    plans = plan_customer_docs([Shipment("A", "ZZZ", {F1: Decimal("3")}, [], None)], FACTORY, [lrow("PO-2", order="")])
    assert [p.po_no for p in plans] == ["PO-2"]


# ---- 49-2: 이미 만든 번호에 나중에 온 DN 은 앞서 만든 CI 의 수량과 견준다 ----
def test_late_dn_with_different_quantity_is_reported_and_stays_pending(work, capsys, monkeypatch):
    repo, data = ready(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    run(capsys, "--repo", str(repo), "factory-apply", str(ci_json(data, "4")[1]))
    _, d = put_factory(data, "dn.pdf", 종류="DN", 품목=[{"공장품목코드": F1, "수량": "", "출하수량": "3", "남은수량": "7"}])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(d))
    assert out.splitlines()[0] == "결과: 확인필요" and len(calls) == 1, out
    assert "이미 고객 CI · DN 을 만들었습니다" in out and f"{F1} CI 4 · DN 출하 3" in out, out
    assert records(data)[-1]["상태"] == CHECK
    code, out = run(capsys, "--repo", str(repo), "factory-pending")
    assert "dn.pdf" in out


def test_late_dn_with_same_quantity_is_recorded_as_done(work, capsys, monkeypatch):
    repo, data = ready(work)
    calls = []
    fake_cidn(monkeypatch, calls)
    run(capsys, "--repo", str(repo), "factory-apply", str(ci_json(data, "4")[1]))
    _, d = put_factory(data, "dn.pdf", 종류="DN", 품목=[{"공장품목코드": F1, "수량": "", "출하수량": "4", "남은수량": "6"}])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(d))
    assert "다릅니다" not in out and records(data)[-1]["상태"] == DONE_STATE, out


# ---- 최종 고침 C-1: 한 PO 에서 뜻밖의 오류가 나도 앞서 만든 PO 의 공장 서류는 기록된다 ----
def _two_pos(data):
    put_codes(data)
    from workroom.po_ledger import update_ledger
    update_ledger(data, NOW, lambda old: old + [lrow("PO-A", part="VTS-CDU-300", left="5"), lrow("PO-B", part="VTS-MFD-12", left="4")])


def _raise_for_po_b(monkeypatch, error):
    import workroom.factory_docs as fd
    inner = fd.make_cidn

    def make(repo, po_no, quantities, now, **kw):
        if po_no == "PO-B":
            raise error
        return inner(repo, po_no, quantities, now, **kw)
    monkeypatch.setattr("workroom.factory_docs.make_cidn", make)


def test_factory_apply_unexpected_error_in_one_po_keeps_the_other_recorded(work, capsys, monkeypatch):
    from workroom.extraction import ExtractionError
    repo, data = work
    _two_pos(data)
    calls = []
    fake_cidn(monkeypatch, calls)
    _raise_for_po_b(monkeypatch, ExtractionError("숫자 표기가 애매합니다"))
    _, a = ci_json(data, "5", name="a.pdf", number="N-A", code=F1)
    _, b = ci_json(data, "4", name="b.pdf", number="N-B", code=F2)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(a), str(b))
    assert code == 0 and out.splitlines()[0] == "결과: 일부만 만듦", out
    assert "PO-B" in out and "숫자 표기가 애매합니다" in out
    by = {r["원본파일"]: r for r in records(data)}
    assert (by["a.pdf"]["상태"], by["a.pdf"]["PO번호"], by["a.pdf"]["회차"]) == ("만듦", "PO-A", "PO-A:1")
    assert by["b.pdf"]["상태"] == "확인필요" and "숫자 표기가 애매합니다" in by["b.pdf"]["사유"]
    code, out = run(capsys, "--repo", str(repo), "factory-pending")
    assert '"a.pdf"' not in out and '"b.pdf"' in out and out.strip().splitlines()[-1] == "대기 1건", out


def test_factory_apply_unexpected_error_on_shared_doc_does_not_offer_it_again(work, capsys, monkeypatch):
    from workroom.extraction import ExtractionError
    repo, data = work
    _two_pos(data)
    calls = []
    fake_cidn(monkeypatch, calls)
    _raise_for_po_b(monkeypatch, ExtractionError("숫자 표기가 애매합니다"))
    _, js = put_factory(data, "two.pdf", 품목=[{"공장품목코드": F1, "수량": "5", "출하수량": "", "남은수량": ""},
                                             {"공장품목코드": F2, "수량": "4", "출하수량": "", "남은수량": ""}])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert code == 0 and out.splitlines()[0] == "결과: 일부만 만듦", out
    assert [(r["상태"], r["PO번호"]) for r in records(data)] == [("만듦", "PO-A")]
    code, out = run(capsys, "--repo", str(repo), "factory-pending")
    assert '"two.pdf"' not in out, out
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))       # 같은 서류를 다시 넣어도 PO-A 를 두 번 만들지 않는다
    assert [c[0] for c in calls] == ["PO-A"]


def test_factory_apply_records_each_done_doc_before_a_later_crash(work, capsys, monkeypatch):
    repo, data = work
    _two_pos(data)
    fake_cidn(monkeypatch, [])
    _raise_for_po_b(monkeypatch, KeyboardInterrupt())
    _, a = ci_json(data, "5", name="a.pdf", number="N-A", code=F1)
    _, b = ci_json(data, "4", name="b.pdf", number="N-B", code=F2)
    with pytest.raises(KeyboardInterrupt):
        run(capsys, "--repo", str(repo), "factory-apply", str(a), str(b))
    assert [(r["원본파일"], r["상태"], r["PO번호"]) for r in records(data)] == [("a.pdf", "만듦", "PO-A")]


@pytest.mark.parametrize("make_error", [
    lambda: __import__("workroom.extraction", fromlist=["x"]).ExtractionError("추출 파일이 이상합니다"),
    lambda: __import__("workroom.excel_out", fromlist=["x"]).LedgerError("장부가 이상합니다"),
])
def test_main_prints_extraction_and_excel_ledger_errors_without_traceback(work, capsys, monkeypatch, make_error):
    repo, _ = work
    error = make_error()

    def boom(*a, **kw):
        raise error
    monkeypatch.setattr("workroom.factory_docs.apply_factory", boom)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", "x.json")
    assert code == 1 and str(error) in out


# ---- 11-24 친구 흉내 시험: PO 가 둘 이상이면 사용자가 고른 PO 로 다시(손으로 만들지 않아 고객 PL 도 나옴) ----

def test_plan_uses_the_po_the_user_chose_when_an_item_is_in_two_open_pos():
    ledger = [lrow("PO-1", left="5"), lrow("PO-2", left="5")]
    shipment = [Shipment("A", "", {F1: Decimal("3")}, [], None)]
    with pytest.raises(FactoryDocError, match="둘 이상"):
        plan_customer_docs(shipment, FACTORY, ledger)
    assert [p.po_no for p in plan_customer_docs(shipment, FACTORY, ledger, chosen="po 1")] == ["PO-1"]
    with pytest.raises(FactoryDocError, match="PO-9"):
        plan_customer_docs(shipment, FACTORY, ledger, chosen="PO-9")      # 후보가 아닌 PO 로 돌리지 않는다


def test_factory_apply_with_po_makes_the_ambiguous_shipment(work, capsys, monkeypatch):
    repo, data = work
    put_codes(data)
    from workroom.po_ledger import update_ledger
    update_ledger(data, NOW, lambda old: old + [lrow("PO-A", part="VTS-MFD-12", left="4"), lrow("PO-B", part="VTS-MFD-12", left="4")])
    calls = []
    fake_cidn(monkeypatch, calls)
    js = str(ci_json(data, "4", code=F2)[1])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js)
    assert out.splitlines()[0] == "결과: 확인필요" and "--po" in out
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js, "--po", "PO-B")
    assert out.splitlines()[0] == "결과: 만듦", out
    assert [c[0] for c in calls] == ["PO-B"]
