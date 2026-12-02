from datetime import datetime
from decimal import Decimal

import openpyxl

from tests.helpers import ex_four_lines, table_four
from workroom.compute import compute
from workroom.factory_codes import FactoryCode
from workroom.keyin import KEYIN_SHEET, MISSING, TpFill, read_keyin, write_keyin
from workroom.markup import item_code

NOW = datetime(2026, 11, 9, 16, 0, 5)
CDU = {item_code("VTS-CDU-300"): FactoryCode("VTS-CDU-300", "ACMEMODEL1-00000001", "ACMEMODEL1/A")}


def test_write_keyin_layout(tmp_path):
    path = tmp_path / "키인_PO-1001.xlsx"
    result = compute(ex_four_lines(), table_four())
    missing = write_keyin(path, result, CDU, None, NOW)
    ws = openpyxl.load_workbook(path)[KEYIN_SHEET]
    assert ws["A1"].value == "키인 파일"
    assert ws["B2"].value == "PO-1001" and ws["B3"].value == "ACME Cooling"
    assert ws["A7"].value == "줄" and ws["B8"].value == "VTS-CDU-300"
    assert ws["C7"].value == "Factory Code" and ws["D7"].value == "Spec Code" and ws["E7"].value == "품명"
    assert ws["C8"].value == "ACMEMODEL1-00000001" and ws["D8"].value == "ACMEMODEL1/A"
    assert ws["C9"].value == MISSING == "공장코드 없음"
    assert missing == ["VTS-MFD-12", "VTS-QD-DN25", "VTS-SENS-LEAK"]
    assert result.deducted[0].price == Decimal("9409")
    assert Decimal(str(ws["J8"].value)) == Decimal("9409")      # 프로그램 계산값 그대로
    assert Decimal(str(ws["K8"].value)) == result.deducted[0].amount
    assert ws["L8"].value is None and ws["B5"].value is None   # TP 없음
    assert [ws.cell(r, 1).value for r in (12, 13)] == ["Installation fee", "Total"]
    assert Decimal(str(ws["K12"].value)) == result.fee
    assert Decimal(str(ws["H13"].value)) == result.ex.total and Decimal(str(ws["K13"].value)) == result.ex.total
    assert ws["B8"].number_format == "@" and ws["C8"].number_format == "@"


def test_write_keyin_with_tp(tmp_path):
    path = tmp_path / "k.xlsx"
    result = compute(ex_four_lines(), table_four())
    tp = TpFill("Q-0001 / 2026-10-01 / 2026-12-31",
                {item_code("VTS-CDU-300"): (Decimal("23.6"), Decimal("236.0"), True)})
    write_keyin(path, result, CDU, tp, NOW)
    ws = openpyxl.load_workbook(path)[KEYIN_SHEET]
    assert ws["B5"].value == "Q-0001 / 2026-10-01 / 2026-12-31"
    assert Decimal(str(ws["L8"].value)) == Decimal("23.6") and Decimal(str(ws["M8"].value)) == Decimal("236.0")
    assert ws["L9"].value is None


def test_read_keyin_roundtrip(tmp_path):
    path = tmp_path / "k.xlsx"
    write_keyin(path, compute(ex_four_lines(), table_four()), CDU, None, NOW)
    keyin = read_keyin(path)
    assert keyin.po_no == "PO-1001" and keyin.has_tp is False
    assert [(r.part, r.qty, r.factory, r.spec) for r in keyin.rows] == [
        ("VTS-CDU-300", Decimal("10"), "ACMEMODEL1-00000001", "ACMEMODEL1/A"),
        ("VTS-MFD-12", Decimal("4"), "", ""), ("VTS-QD-DN25", Decimal("6"), "", ""),
        ("VTS-SENS-LEAK", Decimal("1"), "", "")]


# ---- 작업 9: fill_factory ----
import pytest

from workroom.factory_codes import FactoryError
from workroom.keyin import fill_factory


def _keyin(tmp_path):
    path = tmp_path / "키인_PO-1001.xlsx"
    write_keyin(path, compute(ex_four_lines(), table_four()), CDU, None, NOW)
    return path


def test_fill_factory_fills_only_missing_cells_for_new_items(tmp_path):
    path = _keyin(tmp_path)
    table = dict(CDU)
    table[item_code("VTS-MFD-12")] = FactoryCode("VTS-MFD-12", "ACMEMODEL2-00000002", "ACMEMODEL2/X")
    filled = fill_factory(path, table, tmp_path / "백업", NOW)
    assert filled == ["VTS-MFD-12"]
    ws = openpyxl.load_workbook(path)[KEYIN_SHEET]
    assert ws["C9"].value == "ACMEMODEL2-00000002" and ws["D9"].value == "ACMEMODEL2/X"
    assert ws["C10"].value == MISSING and ws["C8"].value == "ACMEMODEL1-00000001"   # 다른 칸은 그대로
    assert ws["C9"].number_format == "@" and ws["D9"].number_format == "@"
    assert list((tmp_path / "백업").glob("키인_PO-1001_*.xlsx"))
    assert [r.factory for r in read_keyin(path).rows][:2] == ["ACMEMODEL1-00000001", "ACMEMODEL2-00000002"]


def test_fill_factory_nothing_to_fill_does_not_touch_file(tmp_path):
    path = _keyin(tmp_path)
    before = path.read_bytes()
    assert fill_factory(path, dict(CDU), tmp_path / "백업", NOW) == []
    assert path.read_bytes() == before and not (tmp_path / "백업").exists()


def test_fill_factory_locked_raises_and_keeps_file(tmp_path, monkeypatch):
    path = _keyin(tmp_path)
    before = path.read_bytes()
    table = {item_code("VTS-MFD-12"): FactoryCode("VTS-MFD-12", "ACMEMODEL2-00000002", "")}
    monkeypatch.setattr("workroom.excel_out.is_locked", lambda p: True)
    with pytest.raises(FactoryError, match="열려 있습니다"):
        fill_factory(path, table, tmp_path / "백업", NOW)
    assert path.read_bytes() == before


# ---- 설계 24.4: 옛 칸 순서로 만든 키인 파일도 읽고 고친다 ----
OLD_COLUMNS = ["줄", "Item Code", "품명", "수량", "고객 단가", "고객 금액", "마크업%", "마크업 뺀 단가", "마크업 뺀 금액",
               "Factory Code", "Spec Code", "TP 단가(EUR)", "TP 금액(EUR)", "메모"]


def _old_layout(tmp_path):
    """2026-11-17 전 순서(공장코드가 J열)의 키인 파일."""
    path = tmp_path / "키인_PO-OLD.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = KEYIN_SHEET
    ws["A1"], ws["A2"], ws["B2"] = "키인 파일", "PO번호", "PO-OLD"
    for c, head in enumerate(OLD_COLUMNS, start=1):
        ws.cell(7, c).value = head
    ws.append([1, "VTS-CDU-300", "Coolant unit", 10, 9700, 97000, 3, 9409, 94090, "ACMEMODEL1-00000001", "ACMEMODEL1/A"])
    ws.append([2, "VTS-MFD-12", "Manifold", 4, 1850, 7400, 2, 1813, 7252, MISSING])
    ws.append(["Installation fee", None, None, None, None, None, None, None, 148])
    ws.append(["Total", None, None, None, None, 104400, None, None, 104400])
    wb.save(path)
    return path


def test_read_and_fill_old_layout_keyin(tmp_path):
    path = _old_layout(tmp_path)
    keyin = read_keyin(path)
    assert [(r.part, r.qty, r.factory, r.spec) for r in keyin.rows] == [
        ("VTS-CDU-300", Decimal("10"), "ACMEMODEL1-00000001", "ACMEMODEL1/A"), ("VTS-MFD-12", Decimal("4"), "", "")]
    table = dict(CDU)
    table[item_code("VTS-MFD-12")] = FactoryCode("VTS-MFD-12", "ACMEMODEL2-00000002", "ACMEMODEL2/X")
    assert fill_factory(path, table, tmp_path / "백업", NOW) == ["VTS-MFD-12"]
    ws = openpyxl.load_workbook(path)[KEYIN_SHEET]
    assert ws["J9"].value == "ACMEMODEL2-00000002" and ws["K9"].value == "ACMEMODEL2/X"   # 옛 칸 그대로
    assert ws["C9"].value == "Manifold"


def test_fill_tp_on_new_and_old_layout(tmp_path):
    from workroom.keyin import fill_tp
    fill = TpFill("Q-0001 / 2026-10-01 / 2026-12-31", {item_code("VTS-CDU-300"): (Decimal("23.6"), Decimal("236.0"), False)})
    for path in (_keyin(tmp_path), _old_layout(tmp_path)):
        fill_tp(path, fill, tmp_path / "백업", NOW)
        ws = openpyxl.load_workbook(path)[KEYIN_SHEET]
        header = [c.value for c in ws[7]]
        unit_col = header.index("TP 단가(EUR)") + 1
        total_row = next(r for r in range(8, 20) if ws.cell(r, 1).value == "Total")
        assert Decimal(str(ws.cell(8, unit_col).value)) == Decimal("23.6")
        assert Decimal(str(ws.cell(total_row, header.index("TP 금액(EUR)") + 1).value)) == Decimal("236.0")
