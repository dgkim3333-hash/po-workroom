"""keyin-paste: 키인 파일의 품목마다 고객 품목코드 · 공장 품목코드 · 공장 사양 코드를 복사 상자로 보여 줄 글(11-29 대표 요청).

회사 주문 화면에 사용자가 손으로 붙여 넣을 값이다. 프로그램은 키인 파일을 읽기만 한다.
"""
import os
from datetime import datetime

import pytest

from tests.helpers import ex_four_lines, table_four
from workroom.__main__ import main
from workroom.compute import compute
from workroom.config import KEYIN_OUT
from workroom.factory_codes import FactoryCode
from workroom.init_data import init_workroom
from workroom.keyin import write_keyin
from workroom.markup import item_code

NOW = datetime(2026, 11, 29, 9, 0, 5)
CDU = {item_code("VTS-CDU-300"): FactoryCode("VTS-CDU-300", "ACMEMODEL1-00000001", "ACMEMODEL1/A")}
ALL = dict(CDU, **{item_code(code): FactoryCode(code, f"ACMEPART{n}-0000000{n}", "")
                   for n, code in enumerate(("VTS-MFD-12", "VTS-QD-DN25", "VTS-SENS-LEAK"), start=2)})


@pytest.fixture
def work(tmp_path):
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    (data / KEYIN_OUT).mkdir(exist_ok=True)
    return repo, data


def put_keyin(data, po_no, factory, age=0):
    ex = ex_four_lines()
    ex.po_no = po_no
    path = data / KEYIN_OUT / f"키인_{po_no}.xlsx"
    write_keyin(path, compute(ex, table_four()), factory, None, NOW)
    stamp = NOW.timestamp() - age
    os.utime(path, (stamp, stamp))
    return path


def run(repo, *args):
    return main(["--repo", str(repo), "keyin-paste", *args])


def test_keyin_paste_prints_three_values_per_line(work, capsys):
    repo, data = work
    put_keyin(data, "PO-1001", ALL)
    assert run(repo) == 0
    out = capsys.readouterr().out.splitlines()
    assert out[0] == "키인 파일: 키인_PO-1001.xlsx | PO번호 PO-1001 | 고객 ACME Cooling | 품목 4줄"
    assert out[1].startswith("1번 | 수량 10 | ")
    assert out[2:5] == ["고객 품목코드: VTS-CDU-300", "공장 품목코드: ACMEMODEL1-00000001", "공장 사양 코드: ACMEMODEL1/A"]
    assert out[5].startswith("2번 | 수량 4 | ")
    assert out[6:9] == ["고객 품목코드: VTS-MFD-12", "공장 품목코드: ACMEPART2-00000002", "공장 사양 코드: 없음"]
    assert not any(line.startswith("알림: 공장코드가 없는") for line in out)
    assert sum(line.startswith("고객 품목코드: ") for line in out) == 4


def test_keyin_paste_warns_when_factory_code_is_missing(work, capsys):
    repo, data = work
    put_keyin(data, "PO-1001", CDU)
    assert run(repo) == 0
    out = capsys.readouterr().out.splitlines()
    assert "공장 품목코드: 없음" in out and "공장 품목코드: 공장코드 없음" not in out
    note = next(line for line in out if line.startswith("알림: 공장코드가 없는 품목 3줄"))
    assert "2번 VTS-MFD-12" in note and "4번 VTS-SENS-LEAK" in note and "공장코드 사이트에서 찾아 줘" in note


def test_keyin_paste_picks_newest_or_the_po_asked(work, capsys):
    repo, data = work
    put_keyin(data, "PO-OLD", ALL, age=3600)
    put_keyin(data, "PO-NEW", ALL)
    assert run(repo) == 0
    out = capsys.readouterr().out.splitlines()
    assert "PO번호 PO-NEW" in out[0]
    assert out[-1] == "다른 키인 파일: PO-OLD (보려면 keyin-paste <PO번호>)"
    assert run(repo, "po-old") == 0                                  # PO번호는 대소문자를 가리지 않는다
    assert "PO번호 PO-OLD" in capsys.readouterr().out.splitlines()[0]


def test_keyin_paste_says_when_there_is_nothing(work, capsys):
    repo, data = work
    assert run(repo) == 1
    assert "키인 파일이 없습니다" in capsys.readouterr().out
    put_keyin(data, "PO-1001", ALL)
    assert run(repo, "PO-9999") == 1
    out = capsys.readouterr().out
    assert "PO번호 PO-9999 의 키인 파일이 없습니다" in out and "PO-1001" in out


def test_keyin_paste_does_not_change_the_file(work):
    repo, data = work
    path = put_keyin(data, "PO-1001", CDU)
    before = (path.read_bytes(), path.stat().st_mtime_ns)
    assert run(repo) == 0
    assert (path.read_bytes(), path.stat().st_mtime_ns) == before
    assert sorted(p.name for p in (data / KEYIN_OUT).iterdir()) == [path.name]   # 잠금 · 사본을 남기지 않는다


def record(data, po_no, when):
    from workroom.records import RECORD_COLUMNS, append_record
    row = dict.fromkeys(RECORD_COLUMNS, "")
    row.update({"처리일시": when, "원본파일": f"{po_no}.pdf", "원본지문": po_no * 8, "상태": "성공", "PO번호": po_no})
    append_record(data, row)


def test_keyin_paste_picks_the_po_processed_last_not_the_file_touched_last(work, capsys):
    """「새 TP 왔어」 · 공장코드 넣기가 옛 PO 의 키인 파일을 다시 저장한다 — 고친 시각이 아니라 정리한 차례로 고른다."""
    repo, data = work
    put_keyin(data, "PO-A", ALL)                      # 지난주에 정리했는데 방금 TP 가 들어가 파일이 새로 저장됨
    put_keyin(data, "PO-B", ALL, age=3600)            # 오늘 정리한 PO
    record(data, "PO-A", "2026-11-20 10:00:00")
    record(data, "PO-B", "2026-11-29 08:00:00")
    assert run(repo) == 0
    out = capsys.readouterr().out.splitlines()
    assert "PO번호 PO-B" in out[0]
    assert out[-1] == "다른 키인 파일: PO-A (보려면 keyin-paste <PO번호>)"


def test_keyin_paste_reports_files_it_could_not_read(work, capsys):
    repo, data = work
    put_keyin(data, "PO-1001", ALL, age=3600)
    (data / KEYIN_OUT / "키인_PO-BAD.xlsx").write_bytes(b"not an excel file")      # 가장 새 파일이 망가짐
    assert run(repo) == 0
    out = capsys.readouterr().out.splitlines()
    assert "PO번호 PO-1001" in out[0]
    note = next(line for line in out if line.startswith("알림: 읽지 못한 키인 파일 1개"))
    assert "키인_PO-BAD.xlsx" in note and "PO번호를 확인" in note
    assert run(repo, "PO-BAD") == 1
    out = capsys.readouterr().out
    assert "PO번호 PO-BAD 의 키인 파일이 없습니다" in out and "읽지 못한 키인 파일 1개: 키인_PO-BAD.xlsx" in out


def test_keyin_paste_keeps_the_other_files_line_short(work, capsys):
    repo, data = work
    for n in range(8):
        put_keyin(data, f"PO-{n}", ALL, age=n * 60)
    assert run(repo) == 0
    last = capsys.readouterr().out.splitlines()[-1]
    assert last == "다른 키인 파일: PO-1, PO-2, PO-3, PO-4, PO-5 외 2개 (보려면 keyin-paste <PO번호>)"
    assert run(repo, "PO-99") == 1
    assert "있는 PO: PO-0, PO-1, PO-2, PO-3, PO-4 외 3개" in capsys.readouterr().out


def test_keyin_paste_reads_a_file_without_the_name_column(work, capsys):
    import openpyxl
    from workroom.keyin import KEYIN_SHEET
    repo, data = work
    path = put_keyin(data, "PO-1001", ALL)
    wb = openpyxl.load_workbook(path)
    wb[KEYIN_SHEET]["E7"].value = "다른 이름"                 # 품명 칸 머리글이 바뀐 파일
    wb.save(path)
    assert run(repo) == 0
    out = capsys.readouterr().out.splitlines()
    assert out[1] == "1번 | 수량 10 | " and out[2] == "고객 품목코드: VTS-CDU-300"
