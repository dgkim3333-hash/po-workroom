"""엑셀에 열린 파일을 일 시작 전에 알림(설계 24.5)."""
import json

from tests.test_cli import run, setup
from workroom.locks import OPEN_PREFIX, open_files, open_files_line


def fake_locks(monkeypatch, *names):
    monkeypatch.setattr("workroom.locks.is_locked", lambda path: path.name in names and path.exists())


def test_open_files_for_po_lists_tables_and_ledger(tmp_path, capsys, monkeypatch):
    _, data = setup(tmp_path, capsys)
    (data / "PO누적" / "PO누적.xlsx").write_bytes(b"x")
    fake_locks(monkeypatch, "마크업표.xlsx", "PO누적.xlsx")
    assert open_files(data, "po") == ["마크업표.xlsx", "PO누적/PO누적.xlsx"]


def test_open_files_for_tp_includes_keyin_files(tmp_path, capsys, monkeypatch):
    _, data = setup(tmp_path, capsys)
    (data / "키인파일출력" / "키인_PO-1.xlsx").write_bytes(b"x")
    (data / "키인파일출력" / "~$키인_PO-1.xlsx").write_bytes(b"x")
    fake_locks(monkeypatch, "키인_PO-1.xlsx", "~$키인_PO-1.xlsx")
    assert open_files(data, "tp") == ["키인파일출력/키인_PO-1.xlsx"]
    assert open_files(data, "po") == []


def test_open_files_line_none_when_all_closed(tmp_path, capsys, monkeypatch):
    _, data = setup(tmp_path, capsys)
    fake_locks(monkeypatch)
    assert open_files_line(data, "factory") is None


def test_pending_commands_print_open_files_first(tmp_path, capsys, monkeypatch):
    repo, data = setup(tmp_path, capsys)
    fake_locks(monkeypatch, "고객표.xlsx")
    for command in ("pending", "factory-pending"):
        code, out = run(capsys, "--repo", str(repo), command)
        lines = out.strip().splitlines()
        assert code == 0 and lines[0].startswith(OPEN_PREFIX) and "고객표.xlsx" in lines[0], command
        assert json.loads("\n".join(lines[1:-1])) == [] and lines[-1] == "대기 0건"
    code, out = run(capsys, "--repo", str(repo), "tp-pending")
    assert not out.startswith(OPEN_PREFIX)   # TP 는 고객표를 쓰지 않는다
