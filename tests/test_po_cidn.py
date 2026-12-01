"""고객 PO 만으로 고객 CI · DN 을 만든다(설계 「두 폴더」 2026-12-02): 회사 안에서 쓰는 서류.

PO 정리(T&C · 키인 · PO누적)와 공식 CI · DN(출하기록)과는 서로 모르는 사이다 — 그쪽 파일을 건드리지 않는다.
"""
import json
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest

from tests.test_cli import run
from tests.test_ledger_sync import fake_excel_cidn
from tests.test_process import NOW as PO_NOW, put_po, work  # noqa: F401  (work 는 시험 도구)
from workroom.cidn import SHIP_FILE, make_cidn
from workroom.cidn_accum import FACTORY, PO_BASED, read_accum
from workroom.po_cidn import RECORD_FILE
from workroom.po_ledger import ledger_path, read_ledger
from workroom.process import process_one
from workroom.records import RECORD_FILE as PO_RECORD

D = Decimal
OUT = "고객PO기반 CIDN출력"


def pending(capsys, repo):
    code, out = run(capsys, "--repo", str(repo), "po-cidn-pending")
    assert code == 0, out
    lines = out.strip().splitlines()
    return json.loads("\n".join(lines[:-1])), lines[-1]


def made_names(data):
    return sorted(p.name for p in (data / OUT).iterdir() if p.name.startswith("CIDN_"))


def test_new_po_makes_only_the_cidn_and_adds_one_line_per_item(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    pdf, js = put_po(data)
    rows, last = pending(capsys, repo)
    assert last == "대기 1건" and rows[0]["원본파일"] == pdf.name and Path(rows[0]["읽을파일"]).exists()
    code, out = run(capsys, "--repo", str(repo), "po-cidn", str(js))
    assert code == 0 and out.splitlines()[0] == "결과: 만듦", out
    assert "PO번호: PO-1001" in out and "CIDN_PO-1001.xlsx, CIDN_PO-1001.pdf" in out and "품목 4줄" in out
    assert "고객PO기반 CIDN누적.xlsx 에 4줄" in out
    assert made_names(data) == ["CIDN_PO-1001.pdf", "CIDN_PO-1001.xlsx"]
    got = read_accum(data, PO_BASED)
    assert [(r.customer, r.po_no, r.round_no, r.part, r.name, r.qty, r.price, r.amount, r.file) for r in got] == [
        ("ACME", "PO-1001", None, "VTS-CDU-300", "Coolant unit", D(10), D(9700), D(97000), "CIDN_PO-1001.xlsx"),
        ("ACME", "PO-1001", None, "VTS-MFD-12", "Manifold", D(4), D(1850), D(7400), "CIDN_PO-1001.xlsx"),
        ("ACME", "PO-1001", None, "VTS-QD-DN25", "Quick disconnect", D(6), D(1040), D(6240), "CIDN_PO-1001.xlsx"),
        ("ACME", "PO-1001", None, "VTS-SENS-LEAK", "Leak sensor", D(1), D(950), D(950), "CIDN_PO-1001.xlsx")]
    assert got[0].day == date.today()
    # 서로 모르는 사이: PO 정리 · 공식 쪽 파일은 하나도 생기지 않는다
    assert not ledger_path(data).exists() and not (data / SHIP_FILE).exists() and not (data / PO_RECORD).exists()
    assert list((data / "T&C출력").iterdir()) == [] and list((data / "키인파일출력").iterdir()) == []
    assert read_accum(data, FACTORY) == [] and not any((data / "Factory CIDN출력").iterdir())
    assert pending(capsys, repo)[1] == "대기 0건"


def test_items_without_markup_are_no_problem(work, capsys, monkeypatch):
    """마크업표에 없는 품목이 있어도 만든다(고객 PO 의 값만 옮긴다)."""
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    lines = [{"파트넘버": "NOT-IN-MARKUP-1", "품명": "Something new", "수량": "3", "단가": "1,000", "금액": "3,000"}]
    _, js = put_po(data, 품목=lines, PO합계="3,000")
    code, out = run(capsys, "--repo", str(repo), "po-cidn", str(js))
    assert out.splitlines()[0] == "결과: 만듦", out
    assert [(r.part, r.amount) for r in read_accum(data, PO_BASED)] == [("NOT-IN-MARKUP-1", D(3000))]


def test_same_po_file_is_made_only_once_until_asked_again(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    _, js = put_po(data)
    run(capsys, "--repo", str(repo), "po-cidn", str(js))
    stamp = (data / OUT / "CIDN_PO-1001.xlsx").stat().st_mtime_ns
    code, out = run(capsys, "--repo", str(repo), "po-cidn", str(js))
    assert code == 0 and out.splitlines()[0] == "결과: 건너뜀" and "이미 만들었습니다" in out, out
    assert (data / OUT / "CIDN_PO-1001.xlsx").stat().st_mtime_ns == stamp and len(read_accum(data, PO_BASED)) == 4
    code, out = run(capsys, "--repo", str(repo), "po-cidn", str(js), "--again")
    assert out.splitlines()[0] == "결과: 만듦" and "다시 만들었습니다" in out, out
    assert len(read_accum(data, PO_BASED)) == 4 and made_names(data) == ["CIDN_PO-1001.pdf", "CIDN_PO-1001.xlsx"]
    assert len(list((data / "백업").glob("CIDN_PO-1001_*.xlsx"))) == 1          # 예전 파일은 백업으로


def test_a_different_file_with_the_same_po_number_is_not_overwritten(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    _, js = put_po(data)
    run(capsys, "--repo", str(repo), "po-cidn", str(js))
    one = [{"파트넘버": "VTS-CDU-300", "품명": "Coolant unit", "수량": "2", "단가": "9,700", "금액": "19,400"}]
    _, js2 = put_po(data, name="ACME_PO_1001_rev.pdf", content=b"%PDF fake 1001 rev", 품목=one, PO합계="19,400")
    code, out = run(capsys, "--repo", str(repo), "po-cidn", str(js2))
    assert out.splitlines()[0] == "결과: 확인필요" and "같은 PO번호" in out and "ACME_PO_1001.pdf" in out, out
    assert [r.qty for r in read_accum(data, PO_BASED)][0] == D(10)
    code, out = run(capsys, "--repo", str(repo), "po-cidn", str(js2), "--again")      # 수정본으로 바꾸겠다고 한 뒤
    assert out.splitlines()[0] == "결과: 만듦", out
    assert [(r.part, r.qty) for r in read_accum(data, PO_BASED)] == [("VTS-CDU-300", D(2))]
    assert pending(capsys, repo)[1] == "대기 0건"                                 # 먼저 것은 바뀐 것으로 적힌다


def test_open_accum_file_stops_before_anything_is_made(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    _, js = put_po(data)
    monkeypatch.setattr("workroom.cidn_accum.is_locked", lambda p: Path(p).name == PO_BASED.file)
    code, out = run(capsys, "--repo", str(repo), "po-cidn", str(js))
    assert code == 0 and out.splitlines()[0] == "결과: 보류" and "고객PO기반 CIDN누적.xlsx" in out and "열려" in out, out
    assert made_names(data) == [] and not (data / RECORD_FILE).exists()
    assert pending(capsys, repo)[1] == "대기 1건"


def test_unreadable_or_mismatched_reading_makes_nothing(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    _, js = put_po(data, 읽기상태="읽지 못함", 읽지못한이유="스캔이 흐림")
    code, out = run(capsys, "--repo", str(repo), "po-cidn", str(js))
    assert out.splitlines()[0] == "결과: 확인필요" and "스캔이 흐림" in out, out
    _, js = put_po(data, name="b.pdf", content=b"%PDF b", 원본지문="0" * 64)
    code, out = run(capsys, "--repo", str(repo), "po-cidn", str(js))
    assert out.splitlines()[0] == "결과: 확인필요" and "PO입력" in out, out
    assert made_names(data) == [] and read_accum(data, PO_BASED) == []


def test_excel_failure_leaves_nothing_behind(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    monkeypatch.setattr("workroom.cidn.run_excel_job", lambda job: (False, "엑셀이 멈춤"))
    _, js = put_po(data)
    code, out = run(capsys, "--repo", str(repo), "po-cidn", str(js))
    assert out.splitlines()[0] == "결과: 확인필요" and "엑셀" in out, out
    assert made_names(data) == [] and read_accum(data, PO_BASED) == [] and pending(capsys, repo)[1] == "대기 1건"


def test_cancel_removes_the_files_and_the_lines(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    _, js = put_po(data)
    run(capsys, "--repo", str(repo), "po-cidn", str(js))
    code, out = run(capsys, "--repo", str(repo), "po-cidn-cancel", "PO-1001")
    assert code == 0 and "취소했습니다" in out and "4줄" in out, out
    assert made_names(data) == [] and read_accum(data, PO_BASED) == []
    assert pending(capsys, repo)[1] == "대기 1건"                                 # 다시 만들 수 있다
    code, out = run(capsys, "--repo", str(repo), "po-cidn-cancel", "PO-1001")
    assert code == 1 and "만든 기록이 없습니다" in out


def test_the_two_ways_do_not_know_each_other(work, capsys, monkeypatch):
    """같은 PO 를 PO 정리 · 공식 CI DN · 고객PO기반으로 각각 해도 서로 묻거나 바꾸지 않는다. 순서도 상관없다."""
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    from tests.test_tp import put_codes
    put_codes(data)
    _, js = put_po(data)
    assert run(capsys, "--repo", str(repo), "po-cidn", str(js))[1].splitlines()[0] == "결과: 만듦"
    assert process_one(repo, js, PO_NOW).status == "성공"                        # 그 뒤 PO 정리
    assert all(r.shipped == 0 for r in read_ledger(data))                        # 회사 안 서류는 출하가 아니다
    make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(6)}, PO_NOW)                    # 공식 서류(일부 출하)
    assert [(r.part, r.qty) for r in read_accum(data, FACTORY)] == [("VTS-CDU-300", D(6))]
    assert len(read_accum(data, PO_BASED)) == 4 and made_names(data) == ["CIDN_PO-1001.pdf", "CIDN_PO-1001.xlsx"]
    assert (data / "Factory CIDN출력" / "CIDN_PO-1001.xlsx").exists()
    code, out = run(capsys, "--repo", str(repo), "po-cidn", str(js), "--again")  # 공식 서류가 있어도 다시 만든다
    assert out.splitlines()[0] == "결과: 만듦" and {r.shipped for r in read_ledger(data)} == {D(6), D(0)}


def test_pending_tells_when_the_po_was_already_read(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    pdf, js = put_po(data)
    (data / "PO입력" / "second.pdf").write_bytes(b"%PDF second")
    rows, last = pending(capsys, repo)
    by = {r["원본파일"]: r for r in rows}
    assert last == "대기 2건"
    assert by[pdf.name]["읽은내용있음"] is True and Path(by[pdf.name]["추출파일"]) == js      # 다시 읽지 않아도 된다
    assert by["second.pdf"]["읽은내용있음"] is False and Path(by["second.pdf"]["읽을파일"]).exists()
