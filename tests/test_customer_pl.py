from datetime import date
from decimal import Decimal
from pathlib import Path
from types import SimpleNamespace

import openpyxl
import pytest

from tests.test_cli import run
from tests.test_factory_docs import F1, F2, FACTORY, put_factory, records
from tests.test_process import NOW as PO_NOW, put_po, work  # noqa: F401  (work 는 시험 도구)
from tests.test_tp import put_codes
from workroom.cidn import CidnError, excel_available, run_excel_job
from workroom.config import data_folder
from workroom.customer_pl import PL_NAME, PlError, PlRow, PlSheet, company_info, make_pl, plan_rows, write_pl
from workroom.factory_docs import CustomerShipment, Package, Shipment, Totals
from workroom.po_ledger import read_ledger
from workroom.process import process_one
from workroom.records import fingerprint

D = Decimal
ADDRESS = "ACME COOLING CO., LTD\n1, Sample-ro,\nSeoul\nSouth Korea"
SHIP_FROM = "ACME FACTORY A.S.\nFACTORY ROAD 1 SAMPLETOWN XX"


def rows2():
    return [PlRow("FG0000001", "full-length", D("120"), D("80"), D("60"), D("0.576"), D("1950.000"), D("2050.500"), "NO"),
            PlRow("FG0000002", "full-length", D("100.5"), D("80"), None, D("0.480"), D("1500"), D("1600.25"), "NO")]


def totals2():
    return Totals(2, D("1.056"), D("3450.000"), D("3650.75"))


def sheet2(**over):
    data = dict(number="DN-0001", print_date=date(2026, 11, 17), po_no="PO-1001", ship_to=ADDRESS, bill_to=ADDRESS,
                ship_from=SHIP_FROM, incoterms="DDP", rows=rows2(), totals=totals2(),
                office="ACME KOREA LIMITED\n1, Office-ro, Seoul", office_more="CORP ID : 000-00-00000")
    data.update(over)
    return PlSheet(**data)


def all_text(ws):
    return " ".join(str(c.value) for row in ws.iter_rows() for c in row if c.value is not None)


# ---- 엑셀 쓰기: 공장 PL 모양(설계 24.11) ----
def test_write_pl_looks_like_the_factory_pl_with_customer_fields(tmp_path):
    path = tmp_path / "PL.xlsx"
    write_pl(path, sheet2())
    ws = openpyxl.load_workbook(path)["PL"]
    assert ws["A2"].value == "PACKING LIST" and ws["A4"].value == "LOADING REFERENCE NUMBER" and ws["C4"].value == "DN-0001"
    assert (ws["A6"].value, ws["C6"].value) == ("Print Date", "17/11/2026")
    assert (ws["A7"].value, ws["C7"].value) == ("Customer PO Number", "PO-1001")        # 고객 PO번호
    assert ws["A8"].value == "Order acknowledgment ref." and ws["C8"].value is None     # 공장 쪽 번호는 비움
    assert (ws["A9"].value, ws["F9"].value, ws["A11"].value) == ("SHIP TO", "SHIP FROM", "BILL TO")
    assert ws["A10"].value == ADDRESS and ws["A12"].value == ADDRESS and ws["F10"].value == SHIP_FROM
    assert (ws["F12"].value, ws["G12"].value, ws["F13"].value, ws["G13"].value) == ("Incoterms", "DDP", "Remarks", None)
    assert [ws.cell(15, c).value for c in range(1, 10)] == [
        "PACKING LIST NUMBER", "DESCRIPTION", "L (mm)", "W (mm)", "H (mm)", "Volume(m3)", "NET WEIGHT (KG)",
        "GROSS WEIGHT (Kg)", "Stackability"]
    assert [ws.cell(16, c).value for c in range(1, 10)] == ["FG0000001", "full-length", 120, 80, 60, 0.576, 1950, 2050.5, "NO"]
    assert ws["E17"].value is None and ws["C17"].value == 100.5
    assert (ws["A18"].value, ws["B18"].value, ws["F18"].value, ws["G18"].value) == ("Total net weight (Kg)", 3450,
                                                                                   "Total volume (m3)", 1.056)
    assert (ws["A19"].value, ws["B19"].value, ws["F19"].value, ws["G19"].value) == ("Total gross weight (Kg)", 3650.75,
                                                                                   "Total Packages", 2)
    assert ws["A22"].value == "REGISTERED OFFICE" and ws["A23"].value.startswith("ACME KOREA") and "CORP ID" in ws["F23"].value
    assert ws.oddHeader.left.text == "Page &P of &N"


def test_write_pl_shows_exact_digits_with_commas_and_missing_address(tmp_path):
    path = tmp_path / "PL.xlsx"
    big = [PlRow("FG1", "", None, None, None, D("0.5"), D("12345.600"), D("12346"))]
    write_pl(path, sheet2(rows=big, totals=Totals(1, D("0.5"), D("12345.600"), D("12346")), ship_to="", bill_to=""))
    ws = openpyxl.load_workbook(path)["PL"]
    assert ws["G16"].number_format == "#,##0.000" and ws["H16"].number_format == "#,##0" and ws["F16"].number_format == "#,##0.0"
    assert ws["A10"].value == "(주소 확인 필요)" and ws["A12"].value == "(주소 확인 필요)"


def test_write_pl_total_mismatch_raises(tmp_path):
    path = tmp_path / "PL.xlsx"
    for bad in (Totals(3, D("1.056"), D("3450"), D("3650.75")), Totals(2, D("1.057"), D("3450"), D("3650.75")),
                Totals(2, D("1.056"), D("3450.001"), D("3650.75")), Totals(2, D("1.056"), D("3450"), D("3650"))):
        with pytest.raises(PlError, match="합계"):
            write_pl(path, sheet2(totals=bad))
        assert not path.exists()


def test_pl_has_no_factory_order_or_bank(tmp_path):
    path = tmp_path / "PL.xlsx"
    write_pl(path, sheet2())
    text = all_text(openpyxl.load_workbook(path)["PL"])
    assert "IBAN" not in text.upper() and "ACME-ORD-1" not in text and "SWIFT" not in text.upper()


# ---- 회사 양식에서 회사 정보 · 로고 ----
def test_company_info_reads_office_terms_and_logo_from_template(tmp_path):
    from tests.test_cidn import make_template
    template = tmp_path / "CIDN양식.xlsx"
    make_template(template)
    wb = openpyxl.load_workbook(template)
    ws = wb["CI"]
    ws["G12"], ws["G13"] = "Terms of Delivery", "DDP"
    ws["B28"], ws["B29"], ws["E29"] = "Registered Office Details", "ACME KOREA LIMITED\n1, Office-ro", "CORP ID : 000-00-00000"
    wb.save(template)
    info = company_info(template)
    assert (info.office, info.office_more, info.incoterms) == ("ACME KOREA LIMITED\n1, Office-ro", "CORP ID : 000-00-00000", "DDP")
    assert company_info(tmp_path / "없음.xlsx").office == ""


# ---- 공장 PL 한 장 → 짐 줄 ----
def pkg(no="FG0000001"):
    return Package(no, D("120"), D("80"), D("60"), D("0.576"), D("1950.000"), D("2050.500"), "full-length", "NO")


def shipment(lines, number="DN-0001", packages=None, totals=None):
    pk = packages if packages is not None else [pkg("FG0000001"), pkg("FG0000002")]
    return Shipment(number, "ACME-ORD-1", lines, pk, totals or Totals(len(pk), D("1.152"), D("3900.000"), D("4101.000")),
                    "2026-11-13", SHIP_FROM)


def test_plan_rows_keeps_factory_description_and_stackability():
    rows, total = plan_rows(shipment({F1: D("4")}))
    assert [(r.no, r.desc, r.stack) for r in rows] == [("FG0000001", "full-length", "NO"), ("FG0000002", "full-length", "NO")]
    assert total == Totals(2, D("1.152"), D("3900.000"), D("4101.000"))


def test_plan_rows_totals_must_match_and_must_exist():
    with pytest.raises(PlError, match="합계"):
        plan_rows(shipment({F1: D("4")}, totals=Totals(2, D("1.152"), D("3900.000"), D("4100.000"))))
    with pytest.raises(PlError, match="합계"):
        plan_rows(Shipment("DN-0001", "", {F1: D("4")}, [pkg()], None, ""))


# ---- 파일 만들기(엑셀은 가짜로) ----
def fake_excel(monkeypatch, ok=True, calls=None):
    monkeypatch.setattr("workroom.customer_pl.excel_available", lambda: True)
    def fake(job):
        if calls is not None:
            calls.append(job)
        if ok:
            Path(job["pdf"]).write_bytes(b"%PDF fake")
        return ok, "" if ok else "ERROR: 엑셀 시험 실패"
    monkeypatch.setattr("workroom.customer_pl.run_excel_job", fake)


def made_po(work):
    repo, data = work
    put_codes(data)
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    return repo, data


def test_make_pl_one_file_per_factory_pl_and_customer_fields(work, monkeypatch):
    repo, data = made_po(work)
    calls = []
    fake_excel(monkeypatch, calls=calls)
    plan = CustomerShipment("PO-1001", {"VTS-CDU-300": D("4")}, [shipment({F1: D("4")}), shipment({F1: D("2")}, number="DN-0002")])
    made = make_pl(repo, plan, FACTORY, 1, today=date(2026, 11, 17))
    assert [(x.name, p.name) for x, p in made] == [("PL_PO-1001_DN-0001.xlsx", "PL_PO-1001_DN-0001.pdf"),
                                                  ("PL_PO-1001_DN-0002.xlsx", "PL_PO-1001_DN-0002.pdf")]
    assert made[0][0].parent.name == "Factory CIDN출력" and [c["pdf_sheets"] for c in calls] == [["PL"], ["PL"]]
    ws = openpyxl.load_workbook(made[1][0])["PL"]
    assert ws["C4"].value == "DN-0002" and ws["C7"].value == "PO-1001" and ws["F10"].value == SHIP_FROM
    assert "ACME-ORD-1" not in all_text(ws)


def test_make_pl_refuses_to_overwrite_and_cleans_up_on_failure(work, monkeypatch):
    repo, data = made_po(work)
    fake_excel(monkeypatch)
    plan = CustomerShipment("PO-1001", {"VTS-CDU-300": D("4")}, [shipment({F1: D("4")})])
    make_pl(repo, plan, FACTORY, 1)
    with pytest.raises(PlError, match="이미"):
        make_pl(repo, plan, FACTORY, 1)
    fake_excel(monkeypatch, ok=False)
    plan3 = CustomerShipment("PO-1001", {"VTS-CDU-300": D("4")}, [shipment({F1: D("4")}, number="DN-0003")])
    with pytest.raises(PlError, match="엑셀"):
        make_pl(repo, plan3, FACTORY, 2)
    assert not (data / "Factory CIDN출력" / "PL_PO-1001_DN-0003.xlsx").exists() and not (data / "Factory CIDN출력" / "PL_PO-1001_DN-0003.pdf").exists()


def test_make_pl_total_mismatch_makes_no_file(work, monkeypatch):
    repo, data = made_po(work)
    fake_excel(monkeypatch)
    bad = shipment({F1: D("4")}, totals=Totals(2, D("1.152"), D("3900.000"), D("1")))
    with pytest.raises(PlError, match="합계"):
        make_pl(repo, CustomerShipment("PO-1001", {"VTS-CDU-300": D("4")}, [bad]), FACTORY, 1)
    assert not list((data / "Factory CIDN출력").glob("PL_*"))


@pytest.mark.skipif(not excel_available(), reason="엑셀이 없는 PC")
def test_make_pl_with_real_excel(work):
    repo, data = made_po(work)
    plan = CustomerShipment("PO-1001", {"VTS-CDU-300": D("4")}, [shipment({F1: D("4")})])
    (xlsx, pdf), = make_pl(repo, plan, FACTORY, 1)
    assert pdf.read_bytes().startswith(b"%PDF")
    ws = openpyxl.load_workbook(xlsx)["PL"]
    assert ws["A2"].value == "PACKING LIST" and ws["A16"].value == "FG0000001" and ws["A18"].value == "Total net weight (Kg)"
    assert "ACME-ORD-1" not in all_text(ws)


def test_run_excel_job_is_shared_with_make_cidn():
    import workroom.cidn as cidn
    assert callable(run_excel_job) and "run_excel_job" in open(cidn.__file__, encoding="utf-8").read().split("def make_cidn")[1]


# ---- factory-apply 와 이어붙이기 ----
PKG_JSON = [{"짐번호": "FG0000001", "길이": "120", "너비": "80", "높이": "60", "부피": "0,576", "순중량": "1950,000", "총중량": "2050,500"}]
TOT_JSON = {"짐수": "1", "부피": "0,576", "순중량": "1950,000", "총중량": "2050,500"}


def fake_cidn(monkeypatch, calls, round_no=1):
    def make(repo, po_no, quantities, now, extraction=None, **kw):
        calls.append((po_no, dict(quantities)))
        from workroom.cidn import _append_shipments          # 진짜 make_cidn 처럼 출하기록을 남긴다
        plan = SimpleNamespace(lines=[SimpleNamespace(part=p, qty=q) for p, q in quantities.items()])
        _append_shipments(data_folder(repo), now, po_no, round_no, plan, f"CIDN_{po_no}.xlsx")
        return SimpleNamespace(xlsx=SimpleNamespace(name=f"CIDN_{po_no}.xlsx"), pdf=SimpleNamespace(name=f"CIDN_{po_no}.pdf"),
                               plan=None, round_no=round_no, notes=[])
    monkeypatch.setattr("workroom.factory_docs.make_cidn", make)


def fake_pl(monkeypatch, calls, fail=None):
    def make(repo, plan, factory, round_no):
        calls.append((plan.po_no, [s.number for s in plan.shipments], round_no, [p.no for s in plan.shipments for p in s.packages]))
        if fail:
            raise PlError(fail)
        return [(Path(f"PL_{plan.po_no}.xlsx"), Path(f"PL_{plan.po_no}.pdf"))]
    monkeypatch.setattr("workroom.factory_docs.make_pl", make)


def put_pl(data, name="pl.pdf", number="DN-0001", **over):
    return put_factory(data, name, 종류="PL", 번호=number, 공장주문번호="", 품목=[], 짐=PKG_JSON, 합계=TOT_JSON, **over)


def put_ci(data, name="ci.pdf", qty="4", number="DN-0001"):
    return put_factory(data, name, 번호=number, 품목=[{"공장품목코드": F1, "수량": qty, "출하수량": "", "남은수량": ""}])


def test_apply_ci_dn_pl_makes_customer_pl_with_the_ci_dn_round(work, capsys, monkeypatch):
    repo, data = made_po(work)
    cidn_calls, pl_calls = [], []
    fake_cidn(monkeypatch, cidn_calls, round_no=2)
    fake_pl(monkeypatch, pl_calls)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(put_ci(data)[1]), str(put_pl(data)[1]))
    assert out.splitlines()[0] == "결과: 만듦", out
    assert pl_calls == [("PO-1001", ["DN-0001"], 2, ["FG0000001"])]
    assert "고객 PL: PL_PO-1001.xlsx, PL_PO-1001.pdf" in out
    assert {(r["종류"], r["상태"]) for r in records(data)} == {("CI", "만듦"), ("PL", "만듦")}


def test_apply_without_pl_does_not_call_make_pl(work, capsys, monkeypatch):
    repo, data = made_po(work)
    cidn_calls, pl_calls = [], []
    fake_cidn(monkeypatch, cidn_calls)
    fake_pl(monkeypatch, pl_calls)
    run(capsys, "--repo", str(repo), "factory-apply", str(put_ci(data)[1]))
    assert len(cidn_calls) == 1 and pl_calls == []


def test_apply_pl_failure_keeps_ci_dn_and_reports_reason(work, capsys, monkeypatch):
    repo, data = made_po(work)
    cidn_calls, pl_calls = [], []
    fake_cidn(monkeypatch, cidn_calls)
    fake_pl(monkeypatch, pl_calls, fail="공장 PL 합계가 짐을 더한 값과 다릅니다")
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(put_ci(data)[1]), str(put_pl(data)[1]))
    assert out.splitlines()[0] == "결과: 만듦" and "공장 PL 합계가 짐을 더한 값과 다릅니다" in out and "고객 PL: " not in out
    assert len(cidn_calls) == 1
    assert [r.shipped for r in read_ledger(data) if r.part == "VTS-CDU-300"] == [D("4")]
    states = {r["종류"]: r["상태"] for r in records(data)}
    assert states == {"CI": "만듦", "PL": "확인필요"}


def test_pl_alone_after_ci_dn_made_makes_only_the_pl(work, capsys, monkeypatch):
    repo, data = made_po(work)
    cidn_calls, pl_calls = [], []
    fake_cidn(monkeypatch, cidn_calls)
    fake_pl(monkeypatch, pl_calls)
    run(capsys, "--repo", str(repo), "factory-apply", str(put_ci(data)[1]))
    before = [(r.shipped, r.left, r.status) for r in read_ledger(data)]
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(put_pl(data)[1]))
    assert out.splitlines()[0] == "결과: 만듦", out
    assert len(cidn_calls) == 1                                     # CI · DN 은 다시 만들지 않는다
    assert pl_calls == [("PO-1001", ["DN-0001"], 1, ["FG0000001"])]
    assert [(r.shipped, r.left, r.status) for r in read_ledger(data)] == before     # PO누적 수량은 그대로
    assert "만든 파일:" not in out and "고객 PL: PL_PO-1001.xlsx" in out
    states = [(r["종류"], r["상태"], r["PO번호"]) for r in records(data)]
    assert ("PL", "만듦", "PO-1001") in states
    code, out = run(capsys, "--repo", str(repo), "factory-pending")
    assert "pl.pdf" not in out


def test_pl_alone_failure_stays_pending_for_retry(work, capsys, monkeypatch):
    repo, data = made_po(work)
    cidn_calls, pl_calls = [], []
    fake_cidn(monkeypatch, cidn_calls)
    fake_pl(monkeypatch, pl_calls, fail="같은 이름의 PL 파일이 이미 있습니다")
    run(capsys, "--repo", str(repo), "factory-apply", str(put_ci(data)[1]))
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(put_pl(data)[1]))
    assert out.splitlines()[0] == "결과: 확인필요" and "같은 이름의 PL 파일이 이미 있습니다" in out
    assert [r["상태"] for r in records(data) if r["종류"] == "PL"] == ["확인필요"]
    code, out = run(capsys, "--repo", str(repo), "factory-pending")
    assert "pl.pdf" in out
    fake_pl(monkeypatch, pl_calls)                                  # 고친 뒤 같은 PL 로 다시
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(put_pl(data)[1]))
    assert out.splitlines()[0] == "결과: 만듦" and len(cidn_calls) == 1


def test_ci_arriving_again_for_a_made_number_is_still_refused_even_with_pl(work, capsys, monkeypatch):
    repo, data = made_po(work)
    cidn_calls, pl_calls = [], []
    fake_cidn(monkeypatch, cidn_calls)
    fake_pl(monkeypatch, pl_calls)
    run(capsys, "--repo", str(repo), "factory-apply", str(put_ci(data)[1]))
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(put_ci(data, name="ci2.pdf")[1]), str(put_pl(data)[1]))
    assert "이미 고객 CI · DN 을 만들었습니다" in out and len(cidn_calls) == 1 and pl_calls == []


# ---- 어떤 이유로 PL 이 실패해도 CI · DN 기록은 남는다 ----
def fake_pl_raises(monkeypatch, error):
    def make(repo, plan, factory, round_no):
        raise error
    monkeypatch.setattr("workroom.factory_docs.make_pl", make)


def test_combined_path_unexpected_pl_error_still_records_ci_dn(work, capsys, monkeypatch):
    repo, data = made_po(work)
    cidn_calls = []
    fake_cidn(monkeypatch, cidn_calls)
    fake_pl_raises(monkeypatch, OSError("PL 파일이 엑셀에 열려 있음"))
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(put_ci(data)[1]), str(put_pl(data)[1]))
    assert code == 0 and out.splitlines()[0] == "결과: 만듦" and "PL 파일이 엑셀에 열려 있음" in out
    assert {r["종류"]: r["상태"] for r in records(data)} == {"CI": "만듦", "PL": "확인필요"}
    run(capsys, "--repo", str(repo), "factory-apply", str(put_ci(data)[1]), str(put_pl(data)[1]))     # 같은 서류로 다시
    assert len(cidn_calls) == 1                                       # CI · DN 을 또 만들지 않는다
    assert [r.shipped for r in read_ledger(data) if r.part == "VTS-CDU-300"] == [D("4")]


def test_pl_alone_unexpected_error_keeps_pl_pending(work, capsys, monkeypatch):
    repo, data = made_po(work)
    cidn_calls, pl_calls = [], []
    fake_cidn(monkeypatch, cidn_calls)
    fake_pl(monkeypatch, pl_calls)
    run(capsys, "--repo", str(repo), "factory-apply", str(put_ci(data)[1]))
    fake_pl_raises(monkeypatch, FileNotFoundError("powershell"))
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(put_pl(data)[1]))
    assert code == 0 and out.splitlines()[0] == "결과: 확인필요" and "powershell" in out
    assert [r["상태"] for r in records(data) if r["종류"] == "PL"] == ["확인필요"] and len(cidn_calls) == 1


def test_make_pl_removes_leftovers_when_something_unexpected_raises(work, monkeypatch):
    repo, data = made_po(work)
    monkeypatch.setattr("workroom.customer_pl.excel_available", lambda: True)

    def boom(job):
        Path(job["pdf"]).write_bytes(b"half")
        raise OSError("엑셀 호출 실패")
    monkeypatch.setattr("workroom.customer_pl.run_excel_job", boom)
    plan = CustomerShipment("PO-1001", {"VTS-CDU-300": D("4")}, [shipment({F1: D("4")})])
    with pytest.raises(OSError):
        make_pl(repo, plan, FACTORY, 1)
    assert not list((data / "Factory CIDN출력").glob("PL_*"))


# ---- 49: 공장 PL 을 읽지 못해도 같은 번호의 고객 CI · DN 은 만든다 ----
def test_pl_doc_that_fails_to_load_does_not_block_ci_dn(work, capsys, monkeypatch):
    repo, data = made_po(work)
    cidn_calls, pl_calls = [], []
    fake_cidn(monkeypatch, cidn_calls)
    fake_pl(monkeypatch, pl_calls)
    _, pl = put_factory(data, "pl.pdf", 종류="PL", 번호="DN-0001", 품목=[], 짐=[{"짐번호": "1", "부피": "0,576"}])   # 순중량 없음 → 읽기 실패
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(put_ci(data)[1]), str(pl))
    assert out.splitlines()[0] == "결과: 일부만 만듦", out
    assert len(cidn_calls) == 1 and pl_calls == []
    assert "순중량" in out and "고객 PL" in out
    assert {r["종류"]: r["상태"] for r in records(data)} == {"CI": "만듦"}       # 지문을 믿을 수 없는 PL 은 기록하지 않는다
    code, out = run(capsys, "--repo", str(repo), "factory-pending")
    assert "pl.pdf" in out and "ci.pdf" not in out


def test_unreadable_pl_doc_does_not_block_ci_dn_and_stays_pending(work, capsys, monkeypatch):
    repo, data = made_po(work)
    cidn_calls, pl_calls = [], []
    fake_cidn(monkeypatch, cidn_calls)
    fake_pl(monkeypatch, pl_calls)
    _, pl = put_pl(data, 읽기상태="읽지 못함", 읽지못한이유="흐림")
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(put_ci(data)[1]), str(pl))
    assert out.splitlines()[0] == "결과: 일부만 만듦" and len(cidn_calls) == 1 and "흐림" in out, out
    assert sorted((r["종류"], r["상태"]) for r in records(data)) == [("CI", "만듦"), ("PL", "확인필요")]
    _, pl = put_pl(data)                                               # 고쳐 읽은 같은 PL → PL 만 만든다
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(pl))
    assert out.splitlines()[0] == "결과: 만듦" and len(cidn_calls) == 1 and len(pl_calls) == 1, out


def test_pl_numbers_with_leading_zero_group_are_not_ambiguous(tmp_path):
    from tests.test_factory_docs import body, write
    from workroom.factory_docs import load_factory_doc
    pkg = [{"짐번호": "1", "길이": "120", "너비": "80", "높이": "60", "부피": "0,576", "순중량": "450,000", "총중량": "520,500"}]
    tot = {"짐수": "1", "부피": "0,576", "순중량": "450,000", "총중량": "520,500"}
    doc = load_factory_doc(write(tmp_path / "pl.json", body(종류="PL", 날짜="", 품목=[], 짐=pkg, 합계=tot)))
    assert doc.packages[0].volume == D("0.576") and doc.packages[0].net == D("450.000") and doc.totals.gross == D("520.500")


def test_pl_numbers_without_any_clue_are_still_ambiguous_and_ci_stays_strict(tmp_path):
    from tests.test_factory_docs import body, write
    from workroom.factory_docs import FactoryDocError, load_factory_doc
    pkg = [{"짐번호": "1", "부피": "1,576", "순중량": "450,000", "총중량": "520,500"}]
    with pytest.raises(FactoryDocError, match="애매"):
        load_factory_doc(write(tmp_path / "pl.json", body(종류="PL", 날짜="", 품목=[], 짐=pkg, 합계={})))
    with pytest.raises(FactoryDocError, match="애매"):                  # CI · DN 수량은 그대로 엄격히(0, 로 시작해도)
        load_factory_doc(write(tmp_path / "ci.json", body(품목=[{"공장품목코드": F1, "수량": "1,000"},
                                                                 {"공장품목코드": F2, "수량": "0,500"}])))


# ---- 옛 모양 공장 PL 추출 파일(SHIP FROM · 설명 · 적재 칸 없음) 알림 ----
def test_old_shape_pl_extraction_is_reported(work, capsys, monkeypatch):
    repo, data = made_po(work)
    fake_cidn(monkeypatch, [])
    fake_pl(monkeypatch, [])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(put_ci(data)[1]), str(put_pl(data)[1]))
    assert out.splitlines()[0] == "결과: 만듦"
    assert "옛 모양" in out and "출발지" in out and "설명" in out and "다시 읽" in out


def test_new_shape_pl_extraction_has_no_old_shape_note(work, capsys, monkeypatch):
    repo, data = made_po(work)
    fake_cidn(monkeypatch, [])
    fake_pl(monkeypatch, [])
    new_pkg = [dict(PKG_JSON[0], 설명="full-length", 적재="NO")]
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(put_ci(data)[1]),
                    str(put_factory(data, "pl.pdf", 종류="PL", 번호="DN-0001", 공장주문번호="", 품목=[], 짐=new_pkg, 합계=TOT_JSON,
                                    출발지="ACME FACTORY")[1]))
    assert out.splitlines()[0] == "결과: 만듦" and "옛 모양" not in out
