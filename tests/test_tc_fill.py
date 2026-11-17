"""T&C 묶음의 eOPF · OSC · SALES 칸을 나중에 채우기(tc-fill). 주문을 시스템에 등록한 뒤에야 나오는 값들이다."""
from datetime import datetime

import openpyxl
import pytest

from tests.test_process import put_po
from workroom.__main__ import main
from workroom.init_data import init_workroom
from workroom.process import process_one
from workroom.tc_block import TcFillError, fill_refs

NOW = datetime(2026, 11, 16, 10, 0, 0)


@pytest.fixture
def work(tmp_path):
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    _, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"
    return repo, data, data / "T&C출력" / "T&C_PO-1001.xlsx"


def cells(path):
    ws = openpyxl.load_workbook(path)["T&C"]
    return ws["P2"].value, ws["Q2"].value, ws["R2"].value


def test_fill_writes_the_three_cells_on_the_first_item_row(work):
    _, _, tc = work
    before = {c.coordinate: c.value for row in openpyxl.load_workbook(tc)["T&C"].iter_rows() for c in row}
    report = fill_refs(tc, "T&C", eopf="ACME-OPF-0001", osc="0012345", sales="KIM")
    assert report.written == {"eOPF": "ACME-OPF-0001", "OSC": "0012345", "SALES": "KIM"} and report.kept == {}
    assert cells(tc) == ("ACME-OPF-0001", "0012345", "KIM")
    ws = openpyxl.load_workbook(tc)["T&C"]
    assert ws["Q2"].data_type == "s" and ws["Q2"].number_format == "@"      # 숫자처럼 보여도 글자(앞자리 0 보존)
    after = {c.coordinate: c.value for row in ws.iter_rows() for c in row}
    changed = {k for k in after if after[k] != before.get(k)}
    assert changed == {"P2", "Q2", "R2"}               # 다른 칸은 그대로


def test_fill_only_what_was_given(work):
    _, _, tc = work
    report = fill_refs(tc, "T&C", eopf="ACME-OPF-0001")
    assert report.written == {"eOPF": "ACME-OPF-0001"} and cells(tc) == ("ACME-OPF-0001", None, None)


def test_fill_keeps_an_existing_value_unless_told_to_replace(work):
    _, _, tc = work
    fill_refs(tc, "T&C", eopf="ACME-OPF-0001", sales="KIM")
    report = fill_refs(tc, "T&C", eopf="ACME-OPF-0002", osc="0012345", sales="KIM")
    assert report.written == {"OSC": "0012345"}
    assert report.kept == {"eOPF": "ACME-OPF-0001"}    # 값이 달라 바꾸지 않았다(같은 값인 SALES 는 말하지 않는다)
    assert cells(tc) == ("ACME-OPF-0001", "0012345", "KIM")
    report = fill_refs(tc, "T&C", eopf="ACME-OPF-0002", replace=True)
    assert report.written == {"eOPF": "ACME-OPF-0002"} and cells(tc)[0] == "ACME-OPF-0002"


def test_fill_needs_something_to_write(work):
    _, _, tc = work
    with pytest.raises(TcFillError, match="적을 값"):
        fill_refs(tc, "T&C")
    with pytest.raises(TcFillError, match="적을 값"):
        fill_refs(tc, "T&C", eopf="   ")


def test_fill_reports_a_missing_or_open_file(work, tmp_path):
    _, _, tc = work
    with pytest.raises(TcFillError, match="없습니다"):
        fill_refs(tmp_path / "none.xlsx", "T&C", eopf="X")
    with open(tc, "rb"):
        with pytest.raises(TcFillError, match="열려"):
            fill_refs(tc, "T&C", eopf="X")
    assert cells(tc) == (None, None, None)


def test_cli_tc_fill(work, capsys):
    repo, data, tc = work
    code = main(["--repo", str(repo), "tc-fill", "PO-1001", "--eopf", "ACME-OPF-0001", "--osc", "0012345"])
    out = capsys.readouterr().out
    assert code == 0 and "T&C_PO-1001.xlsx" in out and "eOPF" in out and "ACME-OPF-0001" in out and "OSC" in out
    assert cells(tc) == ("ACME-OPF-0001", "0012345", None)
    code = main(["--repo", str(repo), "tc-fill", "PO-1001", "--eopf", "ACME-OPF-0002"])
    out = capsys.readouterr().out
    assert code == 0 and "바꾸지 않았습니다" in out and "--replace" in out and cells(tc)[0] == "ACME-OPF-0001"
    assert "tc-fill" in (data / "실행기록.txt").read_text(encoding="utf-8-sig") or "T&C칸" in (data / "실행기록.txt").read_text(encoding="utf-8-sig")


def test_cli_tc_fill_unknown_po(work, capsys):
    repo, _, _ = work
    code = main(["--repo", str(repo), "tc-fill", "PO-9", "--eopf", "X"])
    assert code == 1 and "T&C 묶음" in capsys.readouterr().out


def test_tc_block_goes_to_tc_out(work):
    _, data, tc = work
    assert tc.exists() and tc.parent == data / "T&C출력"
    assert not (data / "출력").exists()


def test_tc_fill_finds_old_output_when_not_in_tc_out(work, capsys):
    repo, data, tc = work
    (data / "출력").mkdir()
    old = data / "출력" / tc.name
    tc.replace(old)                      # 옛 출력 폴더에만 있는 T&C 묶음
    code = main(["--repo", str(repo), "tc-fill", "PO-1001", "--eopf", "ACME-OPF-0001"])
    assert code == 0 and cells(old)[0] == "ACME-OPF-0001"
    assert not tc.exists()
