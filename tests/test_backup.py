"""49-2: 한 명령 안에서 같은 시각으로 여러 번 고쳐도 백업이 덮어쓰이지 않는다."""
from datetime import date, datetime
from decimal import Decimal

from workroom.factory_codes import FACTORY_FILE, add_codes
from workroom.po_ledger import OPEN, LedgerRow, ledger_path, update_ledger

NOW = datetime(2026, 11, 16, 10, 0, 0)


def row(po, qty="1"):
    return LedgerRow(po, "ACME", date(2026, 11, 3), 1, "P-1", "", "", Decimal(qty), Decimal(0), Decimal(qty), "", "", "키인.xlsx",
                     "", OPEN)


def test_ledger_backups_with_the_same_second_do_not_overwrite(tmp_path):
    update_ledger(tmp_path, NOW, lambda old: old + [row("PO-1")])
    first = ledger_path(tmp_path).read_bytes()
    update_ledger(tmp_path, NOW, lambda old: old + [row("PO-2")])
    second = ledger_path(tmp_path).read_bytes()
    update_ledger(tmp_path, NOW, lambda old: old + [row("PO-3")])
    names = sorted(p.name for p in (tmp_path / "백업").iterdir())
    assert names == ["PO누적_20261116_100000.xlsx", "PO누적_20261116_100000_2.xlsx"]
    assert (tmp_path / "백업" / names[0]).read_bytes() == first           # 명령 앞의 판이 남아 있다
    assert (tmp_path / "백업" / names[1]).read_bytes() == second


def test_factory_code_backups_with_the_same_second_do_not_overwrite(tmp_path):
    table = tmp_path / FACTORY_FILE
    add_codes(table, [("VTS-CDU-300", "ACMEMODEL1-00000001", "ACMEMODEL1/A")], "시험", NOW, tmp_path / "백업")
    add_codes(table, [("VTS-MFD-12", "ACMEMODEL2-00000002", "")], "시험", NOW, tmp_path / "백업")
    add_codes(table, [("VTS-QD-DN25", "ACMEMODEL3-00000003", "")], "시험", NOW, tmp_path / "백업")
    assert len(list((tmp_path / "백업").iterdir())) == 2


def test_backup_copy_names(tmp_path):
    from workroom.backup import backup_copy
    src = tmp_path / "표.xlsx"
    src.write_bytes(b"1")
    a = backup_copy(src, tmp_path / "백업", NOW)
    src.write_bytes(b"2")
    b = backup_copy(src, tmp_path / "백업", NOW)
    src.write_bytes(b"3")
    c = backup_copy(src, tmp_path / "백업", NOW)
    assert [p.name for p in (a, b, c)] == ["표_20261116_100000.xlsx", "표_20261116_100000_2.xlsx", "표_20261116_100000_3.xlsx"]
    assert [p.read_bytes() for p in (a, b, c)] == [b"1", b"2", b"3"]
