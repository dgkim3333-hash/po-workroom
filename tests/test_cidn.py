import json
import shutil
from datetime import datetime
from decimal import Decimal

import openpyxl
import pytest

from tests.helpers import D, ex_four_lines, ex_good
from workroom.cidn import (
    MAX_LINES, SHIP_FILE, SCRIPT, CidnError, build_plan, excel_available, fill_operations, load_po_extraction, make_cidn,
    shipped_so_far,
)
from workroom.extraction import Line

NOW = datetime(2026, 11, 15, 16, 0, 5)
VAT = D("10")


# --- 계산

def test_plan_full_shipment_by_default():
    plan = build_plan(ex_four_lines(), {}, None, VAT)
    assert [(l.part, l.qty, l.price, l.amount) for l in plan.lines] == [
        ("VTS-CDU-300", D("10"), D("9700"), D("97000")), ("VTS-MFD-12", D("4"), D("1850"), D("7400")),
        ("VTS-QD-DN25", D("6"), D("1040"), D("6240")), ("VTS-SENS-LEAK", D("1"), D("950"), D("950")),
    ]
    assert plan.subtotal == D("111590") and plan.vat == D("11159") and plan.total == D("122749")


def test_plan_partial_shipment_uses_po_unit_price():
    plan = build_plan(ex_four_lines(), {}, {"VTS-CDU-300": D("6")}, VAT)
    assert [(l.part, l.qty, l.amount) for l in plan.lines] == [("VTS-CDU-300", D("6"), D("58200"))]
    assert plan.subtotal == D("58200") and plan.vat == D("5820")


def test_plan_default_is_remaining_quantity():
    plan = build_plan(ex_four_lines(), {"vts-cdu-300": D("6"), "vts-sens-leak": D("1")}, None, VAT)
    got = {l.part: l.qty for l in plan.lines}
    assert got == {"VTS-CDU-300": D("4"), "VTS-MFD-12": D("4"), "VTS-QD-DN25": D("6")}   # 다 나간 품목은 빠짐


def test_plan_rejects_over_shipment():
    with pytest.raises(CidnError, match="남은 수량"):
        build_plan(ex_four_lines(), {"vts-cdu-300": D("6")}, {"VTS-CDU-300": D("5")}, VAT)


def test_plan_rejects_unknown_part():
    with pytest.raises(CidnError, match="NO-SUCH"):
        build_plan(ex_four_lines(), {}, {"NO-SUCH": D("1")}, VAT)


def test_plan_rejects_nothing_left():
    done = {"vts-cdu-300": D("10"), "vts-mfd-12": D("4"), "vts-qd-dn25": D("6"), "vts-sens-leak": D("1")}
    with pytest.raises(CidnError, match="모두 출하"):
        build_plan(ex_four_lines(), done, None, VAT)


def test_plan_rejects_too_many_lines():
    lines = [Line(i, f"P-{i}", "x", D("1"), D("10"), D("10")) for i in range(1, MAX_LINES + 2)]
    with pytest.raises(CidnError, match=str(MAX_LINES)):
        build_plan(ex_good(lines=lines, total=D(str(10 * (MAX_LINES + 1)))), {}, None, VAT)


def test_plan_keeps_every_place():
    ex = ex_good(lines=[Line(1, "A", "x", D("3"), D("0.3745"), D("1.1235"))], total=D("1.1235"))
    plan = build_plan(ex, {}, {"A": D("2")}, VAT)
    assert plan.lines[0].amount == D("0.7490") and plan.vat == D("0.07490")


# --- 엑셀에 시킬 일

def test_fill_operations_layout():
    plan = build_plan(ex_four_lines(), {}, None, VAT)
    ops = fill_operations(plan, "PO-1001", "ACME CO\nSeoul\nSouth Korea")
    sets = {(o["sheet"], o["addr"]): o for o in ops if o["op"] == "set"}
    assert sets[("Customer PO", "C2")]["value"] == "PO-1001"
    assert sets[("Customer PO", "B9")] == {"op": "set", "sheet": "Customer PO", "addr": "B9", "kind": "text", "value": "VTS-CDU-300"}
    assert sets[("Customer PO", "G9")]["kind"] == "number" and sets[("Customer PO", "G9")]["value"] == "10"
    assert sets[("Customer PO", "H12")]["value"] == "950"
    assert sets[("Customer PO", "I12")] == {"op": "set", "sheet": "Customer PO", "addr": "I12", "kind": "formula", "value": "=G12*H12"}
    assert sets[("CI", "G7")]["value"] == "\nACME CO\nSeoul\nSouth Korea"
    assert sets[("CI", "G10")]["value"] == "ACME CO\nSeoul\nSouth Korea"
    assert sets[("DN", "G6")]["value"] == "\n\n\nACME CO\nSeoul\nSouth Korea"
    copies = [(o["sheet"], o["from"], o["to"]) for o in ops if o["op"] == "copy"]
    assert ("CI", "B16:J16", "B17:J19") in copies and ("DN", "B15:J15", "B16:J18") in copies
    clears = {(o["sheet"], o["range"]) for o in ops if o["op"] == "clear"}
    assert ("Customer PO", "A9:I24") in clears and ("CI", "B17:J26") in clears and ("DN", "B16:J24") in clears
    order = [o["op"] for o in ops]
    assert order.index("clear") < order.index("set")


def test_fill_operations_strip_hidden_sheet_and_links():
    plan = build_plan(ex_good(), {}, None, VAT)
    ops = fill_operations(plan, "PO-1001", "X")
    assert ops[-3:] == [{"op": "delete_sheet", "sheet": "Sheet1"}, {"op": "delete_sheet", "sheet": "Customer PO (original)"},
                        {"op": "break_links"}]


def test_ps1_knows_new_ops():
    text = SCRIPT.read_text(encoding="utf-8")
    assert "delete_sheet" in text and "break_links" in text and "BreakLink" in text


def test_fill_operations_single_line_has_no_copy():
    plan = build_plan(ex_good(), {}, None, VAT)
    assert not [o for o in fill_operations(plan, "PO-1", "addr") if o["op"] == "copy"]


def make_template(path, partner_rows=(("ACME COOLING CO., LTD", "1 Test-ro,", "Seoul"),)):
    """CIDN 양식과 같은 칸 배치의 가짜 양식(로고 · 문구 없음)."""
    wb = openpyxl.Workbook()
    ci = wb.active
    ci.title = "CI"
    ci["H3"] = "='Customer PO'!C2"
    ci["B15"], ci["D15"], ci["H15"], ci["I15"], ci["J15"] = "ITEM CODE", "DESCRIPTION", "QUANTITY(EA)", "UNIT PRICE(KRW)", "AMOUNT"
    ci["B16"], ci["D16"], ci["H16"], ci["I16"], ci["J16"] = ("='Customer PO'!B9", "='Customer PO'!C9", "='Customer PO'!G9",
                                                         "='Customer PO'!H9", "='Customer PO'!I9")
    ci["B16"].number_format = "@"            # 실제 양식처럼 품목코드 칸이 글자 서식
    ci["G7"], ci["G10"] = "old bill", "old ship"
    ci["I29"], ci["I30"], ci["I31"] = "=SUM(J16:J26)", "=I29*10%", "=SUM(I29:J30)"
    dn = wb.create_sheet("DN")
    dn["H3"] = "='Customer PO'!C2"
    dn["B15"], dn["E15"], dn["J15"] = "='Customer PO'!B9", "='Customer PO'!C9", "='Customer PO'!G9"
    dn["B6"], dn["G6"] = "old", "old"
    po = wb.create_sheet("Customer PO")
    po["B2"], po["C2"], po["E2"] = "Customer PO", "OLD-PO", "OLD"
    po["B8"], po["C8"], po["G8"], po["H8"], po["I8"] = "item code", "description", "qty", "unit price", "amount"
    po["A9"], po["B9"], po["C9"], po["G9"], po["H9"], po["I9"] = 1, "OLD-1", "old", 1, 5, "=G9*H9"
    po["A10"], po["B10"], po["C10"], po["G10"], po["H10"], po["I10"] = 2, "OLD-2", "old2", 2, 7, "=G10*H10"
    po["I25"] = "=SUM(I9:I24)"
    s1 = wb.create_sheet("Sheet1")
    s1.append(["partner name", "address 1", "address 2"])
    for row in partner_rows:
        s1.append(list(row))
    s1.sheet_state = "hidden"
    wb.save(path)


def test_shipped_so_far_sums_records(tmp_path):
    (tmp_path / SHIP_FILE).write_bytes(
        "﻿일시,PO번호,회차,파트넘버,수량,파일\r\n2026-11-15 10:00:00,PO-1,1,A-1,6,x.xlsx\r\n"
        "2026-11-16 10:00:00,PO-1,2,a-1,2,y.xlsx\r\n2026-11-16 10:00:00,PO-2,1,A-1,9,z.xlsx\r\n".encode("utf-8"))
    shipped, rounds = shipped_so_far(tmp_path, "PO-1")
    assert shipped == {"a-1": D("8")} and rounds == 2


# --- 실제 엑셀로 채우기(엑셀이 있는 PC 에서만)

@pytest.mark.skipif(not excel_available(), reason="엑셀이 없는 PC")
def test_make_cidn_with_real_excel(tmp_path):
    from tests.test_process import put_po
    from workroom.init_data import init_workroom
    from workroom.process import process_one
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    make_template(data / "CIDN양식.xlsx")
    _, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"

    result = make_cidn(repo, "PO-1001", {"VTS-CDU-300": D("6"), "VTS-SENS-LEAK": D("1")}, NOW)
    assert result.xlsx.name == "CIDN_PO-1001.xlsx" and result.pdf.read_bytes().startswith(b"%PDF")
    wb = openpyxl.load_workbook(result.xlsx, data_only=True)
    ci, dn, po = wb["CI"], wb["DN"], wb["Customer PO"]
    assert ci["H3"].value == "PO-1001"
    assert (ci["B16"].value, ci["H16"].value, ci["I16"].value, ci["J16"].value) == ("VTS-CDU-300", 6, 9700, 58200)
    assert (ci["B17"].value, ci["J17"].value) == ("VTS-SENS-LEAK", 950)
    assert ci["B18"].value in (None, "", 0)
    assert (ci["I29"].value, ci["I30"].value, ci["I31"].value) == (59150, 5915, 65065)
    assert (dn["B15"].value, dn["J15"].value, dn["B16"].value, dn["J16"].value) == ("VTS-CDU-300", 6, "VTS-SENS-LEAK", 1)
    assert po["B11"].value is None and po["C2"].value == "PO-1001"
    assert "ACME COOLING CO., LTD" in ci["G10"].value
    assert [n for n in result.notes if "누적" not in n] == []      # 누적 파일에 더했다는 알림 · 통화 알림만
    assert "Sheet1" not in openpyxl.load_workbook(result.xlsx).sheetnames     # 숨은 시트는 보내는 엑셀에 없다

    second = make_cidn(repo, "PO-1001", None, NOW)             # 남은 수량 전부
    assert second.xlsx.name == "CIDN_PO-1001_2.xlsx"
    ci2 = openpyxl.load_workbook(second.xlsx, data_only=True)["CI"]
    assert [(ci2.cell(r, 2).value, ci2.cell(r, 8).value) for r in (16, 17, 18)] == [
        ("VTS-CDU-300", 4), ("VTS-MFD-12", 4), ("VTS-QD-DN25", 6)]
    with pytest.raises(CidnError, match="모두 출하"):
        make_cidn(repo, "PO-1001", None, NOW)


@pytest.mark.skipif(not excel_available(), reason="엑셀이 없는 PC")
def test_make_cidn_needs_template_and_processed_po(tmp_path):
    from workroom.init_data import init_workroom
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    with pytest.raises(CidnError, match="처리된 기록이 없습니다"):
        make_cidn(repo, "PO-9", None, NOW)


# --- 마지막 회차 취소(주소를 고친 뒤 다시 만들 때)

def _ship_setup(tmp_path):
    from workroom.init_data import init_workroom
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    (data / SHIP_FILE).write_bytes(
        "﻿일시,PO번호,회차,파트넘버,수량,파일\r\n2026-11-15 10:00:00,PO-1,1,A-1,6,CIDN_PO-1.xlsx\r\n"
        "2026-11-16 10:00:00,PO-2,1,B-1,9,CIDN_PO-2.xlsx\r\n2026-11-16 11:00:00,PO-1,2,A-1,2,CIDN_PO-1_2.xlsx\r\n".encode("utf-8"))
    for name in ("CIDN_PO-1.xlsx", "CIDN_PO-1.pdf", "CIDN_PO-1_2.xlsx", "CIDN_PO-1_2.pdf", "CIDN_PO-2.xlsx"):
        (data / "Factory CIDN출력" / name).write_bytes(b"x")
    return repo, data


def test_cancel_last_round_only(tmp_path):
    from workroom.cidn import cancel_last_cidn
    repo, data = _ship_setup(tmp_path)
    message = cancel_last_cidn(repo, "PO-1", NOW)
    assert "2회차" in message
    names = sorted(p.name for p in (data / "Factory CIDN출력").iterdir())
    assert names == ["CIDN_PO-1.pdf", "CIDN_PO-1.xlsx", "CIDN_PO-2.xlsx"]
    shipped, rounds = shipped_so_far(data, "PO-1")
    assert shipped == {"a-1": D("6")} and rounds == 1
    assert shipped_so_far(data, "PO-2") == ({"b-1": D("9")}, 1)
    raw = (data / SHIP_FILE).read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf") and b"\n" not in raw.replace(b"\r\n", b"")
    assert len(list((data / "백업").iterdir())) == 1


def test_cancel_without_records(tmp_path):
    from workroom.cidn import cancel_last_cidn
    repo, data = _ship_setup(tmp_path)
    with pytest.raises(CidnError, match="출하 기록이 없습니다"):
        cancel_last_cidn(repo, "PO-9", NOW)


def test_cancel_locked_file_does_nothing(tmp_path):
    from workroom.cidn import cancel_last_cidn
    repo, data = _ship_setup(tmp_path)
    with open(data / "Factory CIDN출력" / "CIDN_PO-1_2.xlsx", "rb"):
        with pytest.raises(CidnError, match="열려"):
            cancel_last_cidn(repo, "PO-1", NOW)
    assert shipped_so_far(data, "PO-1")[1] == 2


# --- 양식에 남아 있던 순환 참조(열 때 경고가 뜨는 원인)

def _circular_setup(tmp_path, cell):
    from tests.test_process import put_po
    from workroom.init_data import init_workroom
    from workroom.process import process_one
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    template = data / "CIDN양식.xlsx"
    make_template(template)
    wb = openpyxl.load_workbook(template)
    wb["CI"].print_area = "B2:J31"
    wb["DN"].print_area = "B2:J36"
    wb["DN"][cell] = f"={cell}+1"          # 자기 자신을 가리키는 수식
    wb.save(template)
    _, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"
    return repo, data


@pytest.mark.skipif(not excel_available(), reason="엑셀이 없는 PC")
def test_circular_cell_outside_print_area_is_cleared(tmp_path):
    repo, data = _circular_setup(tmp_path, "F50")
    result = make_cidn(repo, "PO-1001", None, NOW)
    dn = openpyxl.load_workbook(result.xlsx)["DN"]
    assert dn["F50"].value is None
    assert dn["B15"].value == "='Customer PO'!B9"                  # 문서 칸은 그대로
    assert any("순환 참조" in n and "F50" in n for n in result.notes)


@pytest.mark.skipif(not excel_available(), reason="엑셀이 없는 PC")
def test_circular_cell_inside_print_area_is_kept_and_reported(tmp_path):
    repo, data = _circular_setup(tmp_path, "D30")
    result = make_cidn(repo, "PO-1001", None, NOW)
    dn = openpyxl.load_workbook(result.xlsx)["DN"]
    assert dn["D30"].value == "=D30+1"                             # 문서 안의 칸은 프로그램이 지우지 않는다
    assert any("순환 참조" in n and "D30" in n and "직접" in n for n in result.notes)


def test_old_output_cidn_files_are_found_and_cancelled(tmp_path):
    from workroom.cidn import cancel_last_cidn, shipment_files
    repo, data = _ship_setup(tmp_path)
    for name in ("CIDN_PO-1.xlsx", "CIDN_PO-1.pdf", "CIDN_PO-1_2.xlsx", "CIDN_PO-1_2.pdf"):
        (data / "출력").mkdir(exist_ok=True)
        (data / "Factory CIDN출력" / name).replace(data / "출력" / name)    # 옛 출력 폴더에 만든 옛 결과
    found = {p for p in shipment_files(data, "PO-1") if p.exists()}
    assert found == {data / "출력" / n for n in ("CIDN_PO-1.xlsx", "CIDN_PO-1.pdf", "CIDN_PO-1_2.xlsx", "CIDN_PO-1_2.pdf")}
    cancel_last_cidn(repo, "PO-1", NOW)
    assert sorted(p.name for p in (data / "출력").iterdir()) == ["CIDN_PO-1.pdf", "CIDN_PO-1.xlsx"]


# ---- 설계 24.12: 고객에게 가는 엑셀에 예전 주문 · 다른 품목 · 깨진 수식이 남지 않게 ----
def test_fill_operations_cleans_template_leftovers_for_the_customer():
    from workroom.cidn import CidnLine, CidnPlan, fill_operations
    plan = CidnPlan([CidnLine(1, "VTS-CDU-300", "Coolant unit", Decimal("2"), Decimal("10"), Decimal("20"))],
                    Decimal("20"), Decimal("2"), Decimal("22"))
    ops = fill_operations(plan, "PO-1001", "ACME COOLING CO., LTD\n1, Sample-ro,\nSeoul\nSouth Korea")
    assert {"op": "delete_sheet", "sheet": "Customer PO (original)"} in ops          # 예전 주문이 든 시트
    assert {"op": "clear", "sheet": "Customer PO", "range": "J1:Z60"} in ops          # 입력 칸 밖에 남은 다른 품목
    sets = {(o["sheet"], o["addr"]): o["value"] for o in ops if o["op"] == "set"}
    assert sets[("Customer PO", "E2")] == "ACME COOLING CO., LTD"                     # 양식에 남은 다른 고객 이름 대신
    assert sets[("Customer PO", "E3")] == "1, Sample-ro," and sets[("Customer PO", "E4")] == "Seoul"   # 깨진 찾기 수식 대신
    ops2 = fill_operations(plan, "PO-1001", None)
    sets2 = {(o["sheet"], o["addr"]): o["value"] for o in ops2 if o["op"] == "set"}
    assert sets2[("Customer PO", "E2")] == "(주소 확인 필요)" and sets2[("Customer PO", "E3")] == "" and sets2[("Customer PO", "E4")] == ""


# ---- 최종 고침 C-12: --qty 품목코드는 같은 품목 규칙(item_code)으로 맞춘다 ----
def test_build_plan_qty_code_matches_the_same_item_written_differently():
    ex = ex_good(lines=[Line(1, "ACMEMOD-01234567", "Coolant unit", D("10"), D("100"), D("1000")),
                        Line(2, "VTS-MFD-12", "Manifold", D("4"), D("50"), D("200"))])
    plan = build_plan(ex, {"acmemod-01234567": D("3")}, {"01234567": D("6")}, VAT)
    assert [(l.part, l.qty, l.amount) for l in plan.lines] == [("ACMEMOD-01234567", D("6"), D("600"))]
    with pytest.raises(CidnError, match="남은 수량"):                  # 이미 출하한 3 을 같은 품목으로 센다
        build_plan(ex, {"acmemod-01234567": D("3")}, {"01234567": D("8")}, VAT)
    with pytest.raises(CidnError, match="없습니다"):
        build_plan(ex, {}, {"07654321": D("1")}, VAT)


def test_build_plan_qty_code_matching_two_lines_is_refused():
    ex = ex_good(lines=[Line(1, "ACMEMOD-01234567", "A", D("1"), D("1"), D("1")),
                        Line(2, "OTHERMOD-01234567", "B", D("1"), D("1"), D("1"))])
    with pytest.raises(CidnError, match="두 줄"):
        build_plan(ex, {}, {"01234567": D("1")}, VAT)


def test_cidn_points_to_a_similar_po_number_instead_of_saying_process_first(tmp_path):
    """PO번호를 - 로 말했는데 처리기록에는 / 로 있으면 「먼저 PO 정리」가 아니라 비슷한 번호를 알려 준다(고르지는 않음)."""
    from workroom.init_data import init_workroom
    from workroom.records import append_record
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    append_record(data, {"처리일시": "2026-11-24 10:00:00", "원본파일": "lab.pdf", "원본지문": "f" * 64, "PO번호": "LAB/2026/015",
                         "고객명": "ACME Labs", "상태": "성공", "사유": ""})
    with pytest.raises(CidnError) as e:
        load_po_extraction(data, "LAB-2026-015")
    assert "비슷한 PO번호: LAB/2026/015" in str(e.value) and "먼저 PO 정리" not in str(e.value)


# --- 고객 PO 에 적힌 그대로(11-24 대표 결정): 소수 자리 · PO 부가세

def ex_krw_truncated_vat():
    """단가 41,152원 × 3 = 123,456원, PO 부가세 12,345원(원 단위 절사), 합계 135,801원."""
    return ex_good(currency="KRW", lines=[Line(1, "VTS-CDU-300", "Coolant unit", D("3"), D("41152"), D("123456"))],
                   total=D("135801"), others=[("부가세", D("12345"))])


def test_full_shipment_uses_the_po_vat_as_written():
    plan = build_plan(ex_krw_truncated_vat(), {}, None, VAT)
    assert plan.vat == D("12345") and plan.total == D("135801") and plan.vat_from_po


def test_partial_shipment_cannot_use_the_po_vat_and_says_so():
    plan = build_plan(ex_krw_truncated_vat(), {}, {"VTS-CDU-300": D("1")}, VAT)
    assert plan.vat == D("4115.2") and not plan.vat_from_po
    assert any("일부 출하" in n and "부가세" in n for n in plan.notes)


def test_po_without_vat_keeps_the_template_rate():
    plan = build_plan(ex_four_lines(), {}, None, VAT)
    assert plan.vat == D("11159") and not plan.vat_from_po and plan.notes == []


def test_ci_shows_as_many_decimals_as_the_po_wrote():
    ex = ex_good(lines=[Line(1, "VTS-CDU-300", "Coolant unit", D("2"), D("1234.5"), D("2469.0")),
                        Line(2, "VTS-FLT-50", "Filter", D("12"), D("0.3745"), D("4.4940"))],
                 total=D("2473.4940"))
    ops = fill_operations(build_plan(ex, {}, None, VAT), "PO-1", None)
    digits = {(o["sheet"], o["addr"]): o["digits"] for o in ops if o["op"] == "decimals"}
    assert digits[("CI", "I16")] == 1 and digits[("CI", "I17")] == 4        # 단가: PO 에 적힌 자리
    assert digits[("CI", "J16")] == 1 and digits[("CI", "J17")] == 4        # 금액: 수량 × 단가 그대로
    assert digits[("CI", "I29")] == 4 and digits[("CI", "I31")] >= 4
    last_copy = max(i for i, o in enumerate(ops) if o["op"] == "copy")
    assert all(i > last_copy for i, o in enumerate(ops) if o["op"] == "decimals")   # 줄 복사가 서식을 덮지 않게 그 뒤에


def test_krw_po_shows_whole_won_and_the_po_vat_in_the_ci():
    ops = fill_operations(build_plan(ex_krw_truncated_vat(), {}, None, VAT), "PO-1", None)
    digits = {o["addr"]: o["digits"] for o in ops if o["op"] == "decimals" and o["sheet"] == "CI"}
    assert digits["I16"] == 0 and digits["I29"] == 0 and digits["I30"] == 0 and digits["I31"] == 0
    assert {"op": "set", "sheet": "CI", "addr": "I30", "kind": "number", "value": "12345"} in ops


def test_whole_po_total_shows_like_the_po_total():
    """PO 전체를 한 번에: 합계는 PO 에 적힌 모양(138,517) — 금액 칸의 .0 이 합계로 번지지 않게."""
    ex = ex_good(currency="KRW", lines=[Line(1, "VTS-CDU-300", "Coolant unit", D("3"), D("41152"), D("123456")),
                                        Line(2, "VTS-MFD-12", "Manifold", D("2"), D("1234.5"), D("2469.0"))],
                 total=D("138517"), others=[("부가세", D("12592"))])
    ops = fill_operations(build_plan(ex, {}, None, VAT), "PO-1", None)
    digits = {o["addr"]: o["digits"] for o in ops if o["op"] == "decimals" and o["sheet"] == "CI"}
    assert digits["I31"] == 0 and digits["I30"] == 0
    no_vat = ex_good(lines=[Line(1, "VTS-CDU-300", "Coolant unit", D("2"), D("1234.5"), D("2469.0"))], total=D("2469"))
    digits = {o["addr"]: o["digits"] for o in fill_operations(build_plan(no_vat, {}, None, VAT), "PO-1", None)
              if o["op"] == "decimals" and o["sheet"] == "CI"}
    assert digits["I29"] == 0                         # 부가세 없는 PO: PO 합계 = 공급가액 → 그 모양


# ---- 11-24 안 지나간 길 검사: 엑셀이 켜지지 않거나 멈출 때 ----

def test_excel_job_failure_shows_what_powershell_said(monkeypatch):
    import subprocess
    from workroom.cidn import run_excel_job
    monkeypatch.setattr(subprocess, "run", lambda *a, **k: subprocess.CompletedProcess(a, 1, b"", "엑셀 COM 등록 오류".encode("mbcs")))
    ok, text = run_excel_job({"xlsx": "x", "pdf": "y", "pdf_sheets": [], "ops": []})
    assert not ok and "엑셀 COM 등록 오류" in text


def test_excel_timeout_tells_to_look_for_an_excel_window(monkeypatch):
    import subprocess
    from workroom.cidn import run_excel_job

    def slow(*a, **k):
        raise subprocess.TimeoutExpired(a, 300)
    monkeypatch.setattr(subprocess, "run", slow)
    ok, text = run_excel_job({"xlsx": "x", "pdf": "y", "pdf_sheets": [], "ops": []})
    assert not ok and "5분" in text and "창" in text


def test_half_made_file_held_by_a_stuck_excel_gives_a_plain_message(tmp_path, capsys, monkeypatch):
    from tests.test_cli import run
    from pathlib import Path
    from tests.test_crash_safety import _golden
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    monkeypatch.setattr("workroom.cidn.run_excel_job", lambda job: (False, "엑셀이 5분 안에 끝나지 않았습니다"))
    real_unlink = Path.unlink

    def held(self, missing_ok=False):
        if self.suffix == ".xlsx" and self.parent.name == "Factory CIDN출력":
            raise PermissionError(32, "다른 프로세스가 사용 중")
        return real_unlink(self, missing_ok=missing_ok)
    monkeypatch.setattr(Path, "unlink", held)
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1")
    assert code == 1 and "Traceback" not in out and "엑셀을 모두 닫" in out, out
