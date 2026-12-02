"""고객 CI · DN 누적 파일(설계 「두 폴더」 2026-12-02): 품목마다 한 줄 · 프로그램만 고침 · 열려 있으면 서류를 만들지 않는다.

Factory CIDN출력\\Factory CIDN누적.xlsx 는 공식 서류(공장 서류로 · 손으로), 고객PO기반 쪽은 tests/test_po_cidn.py.
"""
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

from tests.test_cli import run
from tests.test_factory_docs import ci_json
from tests.test_ledger_sync import fake_excel_cidn, processed
from tests.test_process import work  # noqa: F401  (work 는 시험 도구)
from workroom.cidn import SHIP_FILE, CidnError, cancel_last_cidn, make_cidn
from workroom.cidn_accum import FACTORY, PO_BASED, AccumError, AccumRow, accum_path, add_rows, check_writable, read_accum, remove_rows

NOW = datetime(2026, 12, 2, 10, 0, 0)
LATER = datetime(2026, 12, 3, 9, 30, 0)
D = Decimal


def row(po="PO-1", round_no=1, part="0120A001", qty="6", price="9700000", name="Coolant unit", day=date(2026, 12, 2), customer="ACME",
        file="CIDN_PO-1.xlsx"):
    return AccumRow(day, customer, po, round_no, part, name, D(qty), D(price), D(qty) * D(price), file)


# ---- 누적 파일 ----
def test_paths_and_columns(tmp_path):
    assert accum_path(tmp_path, FACTORY) == tmp_path / "Factory CIDN출력" / "Factory CIDN누적.xlsx"
    assert accum_path(tmp_path, PO_BASED) == tmp_path / "고객PO기반 CIDN출력" / "고객PO기반 CIDN누적.xlsx"
    assert FACTORY.columns == ["날짜", "고객", "PO번호", "회차", "Item Code", "품명", "수량", "단가", "금액", "파일 이름"]
    assert PO_BASED.columns == ["날짜", "고객", "PO번호", "Item Code", "품명", "수량", "단가", "금액", "파일 이름"]


def test_add_rows_appends_one_line_per_item_and_keeps_leading_zeros(tmp_path):
    assert read_accum(tmp_path, FACTORY) == []
    add_rows(tmp_path, FACTORY, NOW, [row(), row(part="0120A002", qty="4", price="1850000.5", name="Manifold")])
    add_rows(tmp_path, FACTORY, LATER, [row(po="PO-2", part="00123456", qty="1", price="950", file="CIDN_PO-2.xlsx", day=date(2026, 12, 3))])
    rows = read_accum(tmp_path, FACTORY)
    assert [(r.po_no, r.round_no, r.part, r.qty, r.price, r.amount, r.file) for r in rows] == [
        ("PO-1", 1, "0120A001", D(6), D(9700000), D(58200000), "CIDN_PO-1.xlsx"),
        ("PO-1", 1, "0120A002", D(4), D("1850000.5"), D("7400002.0"), "CIDN_PO-1.xlsx"),
        ("PO-2", 1, "00123456", D(1), D(950), D(950), "CIDN_PO-2.xlsx")]
    assert rows[0].day == date(2026, 12, 2) and rows[0].customer == "ACME" and rows[0].name == "Coolant unit"
    ws = openpyxl.load_workbook(accum_path(tmp_path, FACTORY)).active
    assert [c.value for c in ws[1]] == FACTORY.columns and ws.max_row == 4
    assert ws.cell(4, 5).value == "00123456" and ws.cell(4, 5).number_format == "@"       # 앞의 0 이 남는다
    assert ws.cell(2, 9).number_format == "#,##0" and ws.cell(3, 8).number_format == "#,##0.0"   # 원 단위 쉼표 · 있는 자리 그대로
    assert ws.cell(2, 9).value == 58200000 and ws.cell(3, 9).value == 7400002


def test_adding_the_same_document_again_replaces_its_lines(tmp_path):
    add_rows(tmp_path, FACTORY, NOW, [row(), row(part="0120A002")])
    add_rows(tmp_path, FACTORY, NOW, [row(round_no=2, file="CIDN_PO-1_2.xlsx")])
    add_rows(tmp_path, FACTORY, LATER, [row(qty="5")])                         # 1회차를 다시(멈췄다 다시 만든 회차)
    rows = read_accum(tmp_path, FACTORY)
    assert sorted((r.round_no, r.part, r.qty) for r in rows) == [(1, "0120A001", D(5)), (2, "0120A001", D(6))]


def test_remove_rows_takes_out_only_that_document(tmp_path):
    add_rows(tmp_path, FACTORY, NOW, [row(), row(round_no=2), row(po="PO-2")])
    assert remove_rows(tmp_path, FACTORY, NOW, "PO-1", 2) == 1
    assert [(r.po_no, r.round_no) for r in read_accum(tmp_path, FACTORY)] == [("PO-1", 1), ("PO-2", 1)]
    assert remove_rows(tmp_path, FACTORY, NOW, "PO-1", 2) == 0                  # 없는 줄: 그대로
    add_rows(tmp_path, PO_BASED, NOW, [row(round_no=None), row(po="PO-2", round_no=None)])
    assert remove_rows(tmp_path, PO_BASED, NOW, "PO-1") == 1
    assert [r.po_no for r in read_accum(tmp_path, PO_BASED)] == ["PO-2"]


def test_writes_keep_a_backup_and_never_run_while_the_file_is_open(tmp_path, monkeypatch):
    add_rows(tmp_path, FACTORY, NOW, [row()])
    add_rows(tmp_path, FACTORY, LATER, [row(po="PO-2")])
    assert len(list((tmp_path / "백업").glob("Factory CIDN누적_*.xlsx"))) == 1   # 처음 만들 때는 백업할 것이 없다
    before = accum_path(tmp_path, FACTORY).read_bytes()
    monkeypatch.setattr("workroom.cidn_accum.is_locked", lambda p: Path(p).name == FACTORY.file)
    for call in (lambda: check_writable(tmp_path, FACTORY), lambda: add_rows(tmp_path, FACTORY, NOW, [row(po="PO-3")]),
                 lambda: remove_rows(tmp_path, FACTORY, NOW, "PO-1", 1)):
        with pytest.raises(AccumError, match="Factory CIDN누적.xlsx.*열려"):
            call()
    assert accum_path(tmp_path, FACTORY).read_bytes() == before


def test_changed_header_or_broken_file_stops(tmp_path):
    add_rows(tmp_path, FACTORY, NOW, [row()])
    path = accum_path(tmp_path, FACTORY)
    wb = openpyxl.load_workbook(path)
    wb.active.cell(1, 2).value = "거래처"
    wb.save(path)
    with pytest.raises(AccumError, match="머리글"):
        check_writable(tmp_path, FACTORY)
    path.write_bytes(b"not excel")
    with pytest.raises(AccumError, match="열 수 없습니다"):
        add_rows(tmp_path, FACTORY, NOW, [row(po="PO-2")])
    assert path.read_bytes() == b"not excel"


# ---- 공식 CI · DN 을 만들 때 · 취소할 때 ----
def test_manual_cidn_goes_to_the_factory_folder_and_adds_its_lines(work, capsys, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-CDU-300=6", "VTS-MFD-12=4")
    assert code == 0 and "Factory CIDN누적.xlsx 에 2줄" in out, out
    assert (data / "Factory CIDN출력" / "CIDN_PO-1001.xlsx").exists() and not (data / "CIDN출력").exists()
    rows = read_accum(data, FACTORY)
    assert [(r.customer, r.po_no, r.round_no, r.part, r.name, r.qty, r.price, r.amount, r.file) for r in rows] == [
        ("ACME", "PO-1001", 1, "VTS-CDU-300", "Coolant unit", D(6), D(9700), D(58200), "CIDN_PO-1001.xlsx"),
        ("ACME", "PO-1001", 1, "VTS-MFD-12", "Manifold", D(4), D(1850), D(7400), "CIDN_PO-1001.xlsx")]
    assert rows[0].day == date.today()
    run(capsys, "--repo", str(repo), "cidn", "PO-1001")                           # 남은 수량 전부(2회차)
    assert sorted({r.round_no for r in read_accum(data, FACTORY)}) == [1, 2] and len(read_accum(data, FACTORY)) == 5      # 2회차: 남은 세 품목
    code, out = run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")
    assert code == 0 and "Factory CIDN누적.xlsx 에서 3줄" in out, out
    assert {r.round_no for r in read_accum(data, FACTORY)} == {1} and len(read_accum(data, FACTORY)) == 2
    assert read_accum(data, PO_BASED) == []


def test_open_accum_file_stops_before_anything_is_made(work, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(6)}, NOW)
    ship = (data / SHIP_FILE).read_bytes()
    files = sorted(p.name for p in (data / "Factory CIDN출력").iterdir())
    monkeypatch.setattr("workroom.cidn_accum.is_locked", lambda p: Path(p).name == FACTORY.file)
    with pytest.raises(CidnError, match="Factory CIDN누적.xlsx.*열려.*만들지 않았습니다"):
        make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(1)}, LATER)
    with pytest.raises(CidnError, match="Factory CIDN누적.xlsx.*열려"):
        cancel_last_cidn(repo, "PO-1001", LATER)
    assert (data / SHIP_FILE).read_bytes() == ship and sorted(p.name for p in (data / "Factory CIDN출력").iterdir()) == files


def test_factory_documents_add_lines_too(work, capsys, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(ci_json(data, "4")[1]))
    assert out.splitlines()[0] == "결과: 만듦", out
    rows = read_accum(data, FACTORY)
    assert [(r.po_no, r.round_no, r.part, r.qty, r.amount) for r in rows] == [("PO-1001", 1, "VTS-CDU-300", D(4), D(38800))]
    assert (data / "Factory CIDN출력" / "CIDN_PO-1001.xlsx").exists()


def test_rounds_made_before_the_accum_file_are_found_in_the_old_folder_and_cancel_cleanly(work, capsys, monkeypatch):
    """예전 CIDN출력 에 만든 회차: 누적에는 없다. 취소하면 그 자리의 파일을 지우고, 누적에서 뺄 것이 없어도 멈추지 않는다."""
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(6)}, NOW)
    old = data / "CIDN출력"
    old.mkdir()
    for path in list((data / "Factory CIDN출력").glob("CIDN_PO-1001.*")):
        path.rename(old / path.name)
    remove_rows(data, FACTORY, NOW, "PO-1001", 1)
    make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(1)}, LATER)                       # 새 회차는 새 폴더 · 누적에
    assert (data / "Factory CIDN출력" / "CIDN_PO-1001_2.xlsx").exists() and [r.round_no for r in read_accum(data, FACTORY)] == [2]
    run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")
    code, out = run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")         # 1회차(예전 폴더)
    assert code == 0 and "1회차" in out, out
    assert not (old / "CIDN_PO-1001.xlsx").exists() and not (old / "CIDN_PO-1001.pdf").exists()
    assert read_accum(data, FACTORY) == []
