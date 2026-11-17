"""이미 만든 키인 파일의 「고객」 칸을 같은 PO 의 T&C 묶음 고객 이름에 맞춤(설계 24.13). 가짜 자료만 쓴다."""
from datetime import datetime
from unittest import mock

import openpyxl

from tests.test_process import put_po, work  # noqa: F401  (pytest fixture)
from workroom.keyin_sync import sync_customers
from workroom.process import process_one

NOW = datetime(2026, 11, 17, 9, 0, 0)
LATER = datetime(2026, 11, 17, 21, 0, 0)


def keyin(data):
    return data / "키인파일출력" / "키인_PO-1001.xlsx"


def set_b3(data, value):
    wb = openpyxl.load_workbook(keyin(data))
    wb.active["B3"].value = value
    wb.save(keyin(data))


def b3(data):
    return openpyxl.load_workbook(keyin(data)).active["B3"].value


def made(work):
    repo, data = work
    _, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"
    set_b3(data, "ACME Cooling")                  # 예전 판처럼 PO 글자가 들어간 키인 파일
    return repo, data


def test_preview_lists_difference_without_writing(work):  # noqa: F811
    repo, data = made(work)
    rows = sync_customers(data, LATER, write=False)
    assert [(r.po_no, r.keyin_name, r.tc_name, r.status) for r in rows] == [("PO-1001", "ACME Cooling", "ACME", "바꿀 것")]
    assert b3(data) == "ACME Cooling"
    assert not list((data / "백업").glob("키인_PO-1001_*"))


def test_write_changes_to_tc_name_with_backup(work):  # noqa: F811
    repo, data = made(work)
    rows = sync_customers(data, LATER, write=True)
    assert rows[0].status == "바꿈"
    assert b3(data) == "ACME"
    assert len(list((data / "백업").glob("키인_PO-1001_*.xlsx"))) == 1
    assert sync_customers(data, LATER, write=False)[0].status == "같음"       # 두 번 해도 그대로


def test_same_name_is_left_alone(work):  # noqa: F811
    repo, data = work
    _, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"
    assert sync_customers(data, LATER, write=True)[0].status == "같음"
    assert not list((data / "백업").glob("키인_PO-1001_*"))


def test_missing_tc_block_is_reported_not_changed(work):  # noqa: F811
    repo, data = made(work)
    (data / "T&C출력" / "T&C_PO-1001.xlsx").unlink()
    rows = sync_customers(data, LATER, write=True)
    assert rows[0].status == "T&C 묶음 없음" and b3(data) == "ACME Cooling"


def test_locked_keyin_is_not_written(work):  # noqa: F811
    repo, data = made(work)
    with mock.patch("workroom.excel_out.is_locked", side_effect=lambda p: p.name.startswith("키인_")):
        rows = sync_customers(data, LATER, write=True)
    assert rows[0].status == "엑셀에 열려 있음" and b3(data) == "ACME Cooling"


def test_excel_lock_files_are_skipped(work):  # noqa: F811
    repo, data = made(work)
    (data / "키인파일출력" / "~$키인_PO-1001.xlsx").write_bytes(b"lock")
    assert [r.po_no for r in sync_customers(data, LATER, write=False)] == ["PO-1001"]


def test_cli_preview_then_write(work, capsys):  # noqa: F811
    from workroom.__main__ import main
    repo, data = made(work)
    capsys.readouterr()
    assert main(["--repo", str(repo), "keyin-customer"]) == 0
    out = capsys.readouterr().out
    assert out.startswith("결과: 미리보기") and "PO-1001 | ACME Cooling | ACME | 바꿀 것" in out
    assert b3(data) == "ACME Cooling"
    assert main(["--repo", str(repo), "keyin-customer", "--write"]) == 0
    out = capsys.readouterr().out
    assert out.startswith("결과: 바꿈 1개") and b3(data) == "ACME"
