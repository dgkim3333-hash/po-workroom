import json

from tests.test_process import put_po
from workroom.__main__ import main
from workroom.markup import MARKUP_FILE


def run(capsys, *args):
    code = main(list(args))
    return code, capsys.readouterr().out


def setup(tmp_path, capsys):
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    code, out = run(capsys, "--repo", str(repo), "init", "--data", str(data))
    assert code == 0 and out.startswith("작업실 준비:")
    return repo, data


def test_cli_init_twice_keeps_data(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    (data / MARKUP_FILE).write_bytes(b"mine")
    code, out = run(capsys, "--repo", str(repo), "init", "--data", str(data))
    assert code == 0 and (data / MARKUP_FILE).read_bytes() == b"mine"


def test_cli_init_rejects_onedrive(tmp_path, capsys):
    repo = tmp_path / "repo"
    repo.mkdir()
    code, out = run(capsys, "--repo", str(repo), "init", "--data", str(tmp_path / "OneDrive" / "x"))
    assert code == 1 and "OneDrive" in out


def test_cli_pending_outputs_json(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    pdf, _ = put_po(data)
    code, out = run(capsys, "--repo", str(repo), "pending")
    lines = out.strip().splitlines()
    assert code == 0 and lines[-1] == "대기 1건"
    items = json.loads("\n".join(lines[:-1]))
    assert len(items) == 1
    assert items[0]["파일"] == str(pdf) and items[0]["원본파일"] == pdf.name and items[0]["이전상태"] == ""
    assert set(items[0]) == {"파일", "원본파일", "지문", "이전상태", "읽을파일", "추출파일", "읽은내용있음"}


def test_cli_process_first_line(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    _, js = put_po(data)
    code, out = run(capsys, "--repo", str(repo), "process", str(js))
    lines = out.splitlines()
    assert code == 0 and lines[0] == "결과: 성공"
    assert "PO번호: PO-1001" in lines
    assert any(line.startswith("만든 파일:") for line in lines)


def test_cli_process_check_shows_reason(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    _, js = put_po(data, PO합계="1")
    code, out = run(capsys, "--repo", str(repo), "process", str(js))
    assert out.splitlines()[0] == "결과: 확인필요"
    assert any(line.startswith("사유:") for line in out.splitlines())


def test_cli_check_markup(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    code, out = run(capsys, "--repo", str(repo), "check-markup")
    assert code == 0 and out.strip() == "마크업표 정상: 파트 8개"
    (data / MARKUP_FILE).write_text("x")
    code, out = run(capsys, "--repo", str(repo), "check-markup")
    assert code == 1 and "열지 못했습니다" in out


def test_cli_reprocess(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    _, js = put_po(data)
    run(capsys, "--repo", str(repo), "process", str(js))
    code, out = run(capsys, "--repo", str(repo), "reprocess", "PO-1001")
    assert code == 0 and "다시 처리할 준비" in out


def test_cli_without_init(tmp_path, capsys):
    code, out = run(capsys, "--repo", str(tmp_path), "pending")
    assert code == 1 and "init" in out


def test_cli_memo_path(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    code, out = run(capsys, "--repo", str(repo), "memo-path", "ACME Cooling Co., Ltd.")
    assert code == 0 and out.strip() == str(data / "고객메모" / "ACME Cooling Co., Ltd.md")


def test_cli_process_prints_notes(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    _, js = put_po(data, 고객명="Other Corp")
    code, out = run(capsys, "--repo", str(repo), "process", str(js))
    assert any(line.startswith("알림:") and "고객표" in line for line in out.splitlines())


def test_cli_cidn_errors_are_plain_messages(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-9")
    assert code == 1 and "처리된 기록이 없습니다" in out
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-9", "--qty", "A-1")
    assert code == 1 and "품목코드=수량" in out


def test_cli_cidn_makes_files(tmp_path, capsys):
    import pytest
    from workroom.cidn import excel_available
    if not excel_available():
        pytest.skip("엑셀이 없는 PC")
    from tests.test_cidn import make_template
    repo, data = setup(tmp_path, capsys)
    make_template(data / "CIDN양식.xlsx")
    _, js = put_po(data)
    run(capsys, "--repo", str(repo), "process", str(js))        # 남은 수량 전부로 CI · DN 까지 만든다
    run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")  # 나눠 출하하려면 그것을 취소하고
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-CDU-300=6")
    lines = out.splitlines()
    assert code == 0 and lines[0].startswith("CI · DN 을 만들었습니다: CIDN_PO-1001.xlsx, CIDN_PO-1001.pdf")
    assert any("공급가액 58,200" in line and "부가세 5,820" in line and "합계 64,020" in line for line in lines)


def test_cli_pending_warns_old_inbox(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    (data / "입력").mkdir()
    (data / "입력" / "b.pdf").write_bytes(b"b")
    code, out = run(capsys, "--repo", str(repo), "pending")
    assert code == 0
    assert "알림: 옛 입력 폴더에 PDF 1개가 있습니다. PO입력 으로 옮겨 주세요" in out
    assert out.rstrip().splitlines()[-1] == "대기 0건"


def test_cli_pending_warns_missing_po_inbox(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    (data / "PO입력").rmdir()
    code, out = run(capsys, "--repo", str(repo), "pending")
    assert code == 0
    assert "알림: PO입력 폴더가 없습니다. init 을 다시 실행하세요" in out
    assert out.rstrip().splitlines()[-1] == "대기 0건"


def test_cli_check_factory(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    code, out = run(capsys, "--repo", str(repo), "check-factory")
    assert code == 0 and "공장코드표 정상: 품목 1개" in out


def test_cli_check_factory_shows_unconfirmed_rows(tmp_path, capsys):
    """11-29: 자동으로 넣고 확인하지 않은 줄(시험용 가짜 값일 수 있다)을 점검이 보여 준다."""
    import openpyxl
    repo, data = setup(tmp_path, capsys)
    path = data / "공장코드.xlsx"
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[0]
    for n in range(12):
        ws.append([None, f"0200{n:04d}", "ACMEPART", f"ACMEPART-{n:08d}", None, None, "캡처", "2026-11-17", "자동 입력(캡처) 2026-11-17, 확인 필요", None])
    ws.append([None, "02009999", "ACMEPART", "ACMEPART-99999999", None, None, "사이트(크롬확장)", "2026-11-20", "자동 입력(사이트(크롬확장)) 2026-11-20, 확인 필요", None])
    wb.save(path)
    code, out = run(capsys, "--repo", str(repo), "check-factory")
    lines = out.splitlines()
    assert code == 0 and lines[0] == "공장코드표 정상: 품목 14개"
    assert lines[1].startswith("확인 필요로 남은 줄 13개") and "캡처 · 2026-11-17 · 12줄" in lines[1] and "사이트(크롬확장) · 2026-11-20 · 1줄" in lines[1]
    assert "02000000 → ACMEPART-00000000" in lines[2] and lines[2].endswith("외 3개")
    assert "02000009 →" in lines[2] and "02000010 →" not in lines[2]      # 열 줄까지만 늘어놓는다
    assert "「확인」 칸의 글을 지우세요" in lines[3] and "시험용으로 넣은 값이면 그 줄을 지우세요" in lines[3]


def test_cli_check_factory_error(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    (data / "공장코드.xlsx").write_bytes(b"not excel")
    code, out = run(capsys, "--repo", str(repo), "check-factory")
    assert code == 1 and "공장코드.xlsx" in out


# ---- 작업 9: factory-add ----
from datetime import datetime

import openpyxl
import pytest

from tests.helpers import ex_four_lines, table_four
from workroom.compute import compute
from workroom.config import ACCUM_DIR, KEYIN_OUT
from workroom.factory_codes import FACTORY_FILE, factory_for, load_factory
from workroom.keyin import KEYIN_SHEET, MISSING, write_keyin
from workroom.po_ledger import read_ledger, rows_for_po, update_ledger

FNOW = datetime(2026, 11, 16, 9, 0, 0)


@pytest.fixture
def work_with_keyin(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    result = compute(ex_four_lines(), table_four())
    table = load_factory(data / FACTORY_FILE)
    write_keyin(data / KEYIN_OUT / "키인_PO-1001.xlsx", result, table, None, FNOW)
    update_ledger(data, FNOW, lambda old: old + rows_for_po(result, table, "키인_PO-1001.xlsx", "ACME"))
    capsys.readouterr()
    return repo, data


def _j_k(data):
    ws = openpyxl.load_workbook(data / KEYIN_OUT / "키인_PO-1001.xlsx")[KEYIN_SHEET]
    return ws["C9"].value, ws["D9"].value


def test_factory_add_fills_keyin_and_ledger(work_with_keyin, capsys):
    repo, data = work_with_keyin
    assert _j_k(data)[0] == MISSING
    code, out = run(capsys, "--repo", str(repo), "factory-add", "VTS-MFD-12=ACMEMODEL2-00000002:ACMEMODEL2/X",
                    "--source", "캡처")
    assert code == 0
    assert "넣음" in out and "VTS-MFD-12" in out
    assert "키인 파일을 고쳤습니다: 키인_PO-1001.xlsx" in out
    assert _j_k(data) == ("ACMEMODEL2-00000002", "ACMEMODEL2/X")
    rows = [r for r in read_ledger(data) if r.part == "VTS-MFD-12"]
    assert [r.factory for r in rows] == ["ACMEMODEL2-00000002"] and [r.spec for r in rows] == ["ACMEMODEL2/X"]
    assert [r.factory for r in read_ledger(data) if r.part != "VTS-MFD-12"] == [""] * 3
    assert factory_for(load_factory(data / FACTORY_FILE), "VTS-MFD-12").factory == "ACMEMODEL2-00000002"


def test_factory_add_keeps_existing_value(work_with_keyin, capsys):
    repo, data = work_with_keyin
    run(capsys, "--repo", str(repo), "factory-add", "VTS-MFD-12=ACMEMODEL2-00000002", "--source", "캡처")
    code, out = run(capsys, "--repo", str(repo), "factory-add", "VTS-MFD-12=ACMEMODEL9-00000009", "--source", "캡처")
    assert code == 0
    assert "바꾸지 않았습니다" in out and "VTS-MFD-12" in out
    assert factory_for(load_factory(data / FACTORY_FILE), "VTS-MFD-12").factory == "ACMEMODEL2-00000002"
    assert _j_k(data)[0] == "ACMEMODEL2-00000002"


def test_factory_add_locked_keyin_changes_nothing(work_with_keyin, capsys, monkeypatch):
    repo, data = work_with_keyin
    snap = {p: p.read_bytes() for p in (data / FACTORY_FILE, data / ACCUM_DIR / "PO누적.xlsx",
                                        data / KEYIN_OUT / "키인_PO-1001.xlsx")}
    monkeypatch.setattr("workroom.excel_out.is_locked", lambda p: p.name == "키인_PO-1001.xlsx")
    code, out = run(capsys, "--repo", str(repo), "factory-add", "VTS-MFD-12=ACMEMODEL2-00000002", "--source", "캡처")
    assert code == 1 and "키인_PO-1001.xlsx" in out and "닫고 다시" in out
    assert {p: p.read_bytes() for p in snap} == snap
    assert not list((data / "백업").glob("공장코드_*")) and not list((data / "백업").glob("PO누적_*"))


def test_factory_add_locked_ledger_changes_nothing(work_with_keyin, capsys, monkeypatch):
    repo, data = work_with_keyin
    snap = {p: p.read_bytes() for p in (data / FACTORY_FILE, data / KEYIN_OUT / "키인_PO-1001.xlsx")}
    monkeypatch.setattr("workroom.excel_out.is_locked", lambda p: p.name == "PO누적.xlsx")
    code, out = run(capsys, "--repo", str(repo), "factory-add", "VTS-MFD-12=ACMEMODEL2-00000002")
    assert code == 1 and "PO누적.xlsx" in out
    assert {p: p.read_bytes() for p in snap} == snap


def test_factory_add_bad_entry(work_with_keyin, capsys):
    repo, data = work_with_keyin
    code, out = run(capsys, "--repo", str(repo), "factory-add", "VTS-MFD-12")
    assert code == 1 and "고객코드=공장코드" in out


def test_factory_missing_lists_codes_once(work_with_keyin, capsys):
    repo, data = work_with_keyin
    code, out = run(capsys, "--repo", str(repo), "factory-missing")
    lines = out.strip().splitlines()
    assert code == 0 and lines[0] == "공장코드 없음 4개"
    assert any(line.startswith("VTS-MFD-12 | ") and "PO-1001" in line for line in lines[1:])
    assert len(lines) == 5 and len({line.split(" | ")[0] for line in lines[1:]}) == 4


def test_factory_missing_shrinks_after_factory_add(work_with_keyin, capsys):
    repo, data = work_with_keyin
    run(capsys, "--repo", str(repo), "factory-add", "VTS-MFD-12=ACMEMODEL2-00000002")
    code, out = run(capsys, "--repo", str(repo), "factory-missing")
    assert out.splitlines()[0] == "공장코드 없음 3개" and "VTS-MFD-12" not in out


def test_factory_missing_none(tmp_path, capsys):
    repo, data = setup(tmp_path, capsys)
    code, out = run(capsys, "--repo", str(repo), "factory-missing")
    assert code == 0 and out.strip() == "공장코드 없음 0개"
