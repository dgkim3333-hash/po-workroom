"""변이 시험 3차(금액 · 기록 코드 1,579곳을 일부러 틀리게 바꿔 보기, 2026-11-24)에서 기존 시험이 잡지 못한 8곳을 지키는 시험.

지금 코드는 맞다. 각 시험은 주석에 적은 변이(그 줄을 틀리게 바꾼 것)가 들어오면 실패한다.
가짜 자료(ACME)만 쓴다.
"""
from datetime import datetime
from decimal import Decimal
from types import SimpleNamespace

import openpyxl
import pytest

from tests.helpers import ex_four_lines, table_four
from tests.test_ledger_sync import lrow as ledger_row, write_ship
from tests.test_tp import CDU, doc, lrow as tp_row, make_keyin
from workroom.cidn import CidnError, build_plan, fill_operations
from workroom.compute import compute
from workroom.factory_docs import Totals, _pl_parts
from workroom.keyin import KEYIN_SHEET, KeyinError, TpFill, fill_tp, write_keyin
from workroom.markup import item_code
from workroom.po_ledger import OPEN, read_ledger, resync_po, update_ledger
from workroom.tp import USED, WAIT, latest_tp, record, reset_used_tps, tp_fill

NOW = datetime(2026, 11, 24, 10, 0, 0)
D = Decimal


# M1 (po_ledger.py 「PO번호 != po_no 면 건너뜀」을 지움): 같은 파트넘버가 두 PO 에 있을 때
# 다른 PO 의 출하가 이 PO 의 출하로 더해지면 안 된다.
def test_resync_counts_only_this_pos_shipments_when_two_pos_share_a_part(tmp_path):
    update_ledger(tmp_path, NOW, lambda old: old + [ledger_row("PO-1", 1, "A-1", "10"), ledger_row("PO-2", 1, "A-1", "10")])
    write_ship(tmp_path, [("2026-11-20 10:00:00", "PO-1", "1", "A-1", "4", "x.xlsx")])
    resync_po(tmp_path, NOW, "PO-2")
    two = [r for r in read_ledger(tmp_path) if r.po_no == "PO-2"][0]
    assert (two.shipped, two.left, two.status, two.last_ship) == (D(0), D(10), OPEN, "")


# M2 (keyin.py 「tp_total + amount」 → 「-」): TP 서류에 합계가 없으면 Total 줄 TP 금액은 품목 TP 금액을 더한 값.
def test_keyin_total_row_adds_tp_amounts_when_the_tp_has_no_total(tmp_path):
    path = tmp_path / "k.xlsx"
    tp = TpFill("Q-0001 · 요청 2026-11-10 · 유효 2026-12-10", {
        item_code("VTS-CDU-300"): (D("23.6"), D("236.0"), True), item_code("VTS-MFD-12"): (D("10"), D("40"), False)})
    assert tp.total is None
    write_keyin(path, compute(ex_four_lines(), table_four()), CDU, tp, NOW)
    ws = openpyxl.load_workbook(path)[KEYIN_SHEET]
    header = [c.value for c in ws[7]]
    total_row = next(r for r in range(8, 20) if ws.cell(r, 1).value == "Total")
    assert D(str(ws.cell(total_row, header.index("TP 금액(EUR)") + 1).value)) == D("276.0")


# M3 (keyin.py 「B5 가 있거나 TP 칸이 있으면 거부」의 or → and): B5 만 비어 있어도 TP 칸이 이미 차 있으면 덮지 않는다.
def test_fill_tp_refuses_when_tp_cells_are_filled_even_if_b5_is_blank(tmp_path):
    path = make_keyin(tmp_path)
    first = TpFill("Q000001 · 요청 2026-11-10 · 유효 2026-12-10", {item_code("VTS-CDU-300"): (D("9619"), D("96190"), False)})
    fill_tp(path, first, tmp_path / "백업", NOW)
    wb = openpyxl.load_workbook(path)
    wb[KEYIN_SHEET]["B5"].value = None                   # 사용자가 B5 만 지운 경우
    wb.save(path)
    before = path.read_bytes()
    other = TpFill("Q000002 · 요청 2026-11-12 · 유효 2026-12-12", {item_code("VTS-CDU-300"): (D("1"), D("10"), False)})
    with pytest.raises(KeyinError, match="이미 TP"):
        fill_tp(path, other, tmp_path / "백업", NOW)
    assert path.read_bytes() == before


# M4 (cidn.py 「출하 수량 0 이하」 검사를 지움): 음수 · 0 수량은 CI · DN 을 만들지 않는다.
@pytest.mark.parametrize("qty", ["-3", "0"])
def test_build_plan_refuses_zero_or_negative_quantity(qty):
    with pytest.raises(CidnError, match="0 이하"):
        build_plan(ex_four_lines(), {}, {"VTS-CDU-300": D(qty)}, D("10"))


# M5 (cidn.py 품명 「line.desc or ""」 → and): 회사 양식 Customer PO 시트의 품명 칸에 PO 품명이 그대로 들어간다.
def test_fill_operations_writes_the_po_description():
    plan = build_plan(ex_four_lines(), {}, None, D("10"))
    sets = {(o["sheet"], o["addr"]): o for o in fill_operations(plan, "PO-1001", "ACME") if o["op"] == "set"}
    descs = [sets[("Customer PO", f"C{9 + i}")]["value"] for i in range(len(plan.lines))]
    assert descs == [line.desc for line in plan.lines] and all(descs)


# M6 (tp.py TP 줄 맞추기의 「사양 코드 같고 and 수량 같음」 → or): 수량이 같아도 사양 코드가 다른 TP 줄을 가져오지 않는다.
def test_tp_fill_matches_by_spec_even_when_lines_come_in_another_order_with_same_quantity():
    rows = [tp_row("PO-1", 1, "ACMEMODEL1/A", "10", part="VTS-CDU-300"), tp_row("PO-1", 2, "ACMEMODEL2/B", "10", part="VTS-MFD-12")]
    fill = tp_fill(doc([("ACMEMODEL2/B", "10", "200"), ("ACMEMODEL1/A", "10", "1000")]), rows)
    assert fill.lines[item_code("VTS-CDU-300")] == (D("100"), D("1000"), False)
    assert fill.lines[item_code("VTS-MFD-12")] == (D("20"), D("200"), False)


# M7 (tp.py reset_used_tps 의 「넣음 and 이 PO」 → or): PO 를 다시 처리해도 다른 PO 에 넣은 TP 는 그대로 「넣음」.
def test_reset_used_tps_leaves_other_pos_tps_alone(tmp_path):
    record(tmp_path, NOW, "tp_a.pdf", "a" * 64, USED, "PO-1")
    record(tmp_path, NOW, "tp_b.pdf", "b" * 64, USED, "PO-2")
    assert reset_used_tps(tmp_path, NOW, "PO-1") == 1
    states = {row["원본파일"]: (row["상태"], row["PO번호"]) for row in latest_tp(tmp_path).values()}
    assert states["tp_a.pdf"][0] == WAIT
    assert states["tp_b.pdf"] == (USED, "PO-2")


# M8 (factory_docs.py PL 합계 더하기의 시작값 0 → 1): 공장 PL 이 둘이면 짐수 · 부피 · 순중량 · 총중량을 그대로 더한다.
def test_pl_totals_of_two_pl_docs_are_plain_sums():
    pls = [SimpleNamespace(kind="PL", packages=[], totals=Totals(1, D("0.576"), D("1950.000"), D("2050.500"))),
           SimpleNamespace(kind="PL", packages=[], totals=Totals(2, D("0.100"), D("450.000"), D("520.500"))),
           SimpleNamespace(kind="CI", packages=[], totals=None)]
    _, totals = _pl_parts(pls)
    assert totals == Totals(3, D("0.676"), D("2400.000"), D("2571.000"))
