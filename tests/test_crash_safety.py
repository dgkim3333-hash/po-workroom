"""중간에 꺼져도 두 번 만들지 않게(검증2 F1 · F3 · F4 · F5) · 기록 파일 안전 쓰기 · 작은 고침(M4 · M6 · M10 · M13).

꺼짐 흉내: 데이터 폴더에 쓰는 N번째 동작(파일 열기 · 교체 · 지우기 · 복사) 직전에 Crash(BaseException)를 일으킨다.
그 뒤 같은 명령을 다시 실행하고, 장부끼리(출하기록 · PO누적 · 공장서류기록 · TP기록 · 결과 파일)가 맞는지 본다.
"""
import builtins
import io
import os
import shutil
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

from tests.test_cidn import make_template
from tests.test_cli import run
from tests.test_process import FOUR_LINES, put_po
from tests.test_tp import put_codes, put_tp
from workroom.cidn import SHIP_FILE, CidnError, _ship_rows, build_plan, cancel_last_cidn, make_cidn, shipped_so_far
from workroom.factory_docs import FACTORY_RECORD, latest_records, pending_factory, read_records
from workroom.init_data import init_workroom
from workroom.markup import part_key
from workroom.po_ledger import read_ledger
from workroom.process import process_one
from workroom.worklock import LOCK_NAME
from workroom.records import (
    RECORD_FILE, RecordFileError, append_record, append_record_csv, fingerprint, read_record_csv, read_records as po_records,
    work_names,
)
from workroom.tp import APPLYING, TP_RECORD, USED, latest_tp, read_tp_records

NOW = datetime(2026, 11, 16, 10, 0, 0)
LATER = datetime(2026, 11, 16, 11, 0, 0)
F1, F2 = "ACMEMODEL1-00000001", "ACMEMODEL2-00000002"


class Crash(BaseException):
    """전원 꺼짐 흉내. Exception 이 아니라서 프로그램의 except Exception 에 잡히지 않는다."""


class Injector:
    def __init__(self, root: Path, at: int):
        self.root = os.path.normcase(os.path.abspath(root))
        self.at, self.count, self.ops = at, 0, []

    def hit(self, kind, p):
        try:
            text = os.path.normcase(os.path.abspath(os.fspath(p)))
        except TypeError:
            return
        if not text.startswith(self.root):
            return
        if Path(text).name == os.path.normcase(LOCK_NAME):   # 저장 차례 표시는 데이터가 아니다(설계 24.17) — 꺼짐 지점으로 세지 않는다
            return
        self.count += 1
        self.ops.append(f"{self.count} {kind} {Path(text).name}")
        if self.at and self.count == self.at:
            raise Crash(self.ops[-1])


def inject(mp, root, at):
    """데이터 폴더에 쓰는 동작마다 세고, at 번째 직전에 Crash. at=0 이면 세기만."""
    inj = Injector(root, at)
    real_open = builtins.open

    def open_(file, mode="r", *a, **k):
        if isinstance(file, (str, bytes, os.PathLike)) and any(c in mode for c in "wax+"):
            inj.hit(f"open[{mode}]", file)
        return real_open(file, mode, *a, **k)
    mp.setattr(builtins, "open", open_)
    mp.setattr(io, "open", open_)
    for name in ("replace", "rename", "unlink", "remove"):
        real = getattr(os, name)

        def wrap(src, *a, _real=real, _name=name, **k):
            inj.hit(_name, src)
            return _real(src, *a, **k)
        mp.setattr(os, name, wrap)
    for name in ("copy2", "copyfile"):
        real = getattr(shutil, name)

        def wrap(src, dst, *a, _real=real, _name=name, **k):
            inj.hit(_name, dst)
            return _real(src, dst, *a, **k)
        mp.setattr(shutil, name, wrap)
    return inj


def fake_excel(mp):
    """엑셀 대신: 양식 사본의 입력 시트(Customer PO)에 품목 · 수량만 적고 PDF 를 만든다. 값 검증은 통과로 본다."""
    def job(job):
        sets = [op for op in job["ops"] if op["op"] == "set" and op["sheet"] == "Customer PO"]
        wb = openpyxl.load_workbook(job["xlsx"])
        ws = wb["Customer PO"]
        for op in job["ops"]:                                   # 양식에 남은 예전 품목 칸을 지운다(진짜 엑셀 작업처럼)
            if op["op"] == "clear" and op["sheet"] == "Customer PO":
                for row in ws[op["range"]]:
                    for cell in row:
                        cell.value = None
        for op in sets:
            ws[op["addr"]] = Decimal(op["value"]) if op["kind"] == "number" else op["value"]
        wb.save(job["xlsx"])
        Path(job["pdf"]).write_bytes(b"%PDF fake")
        return True, ""
    mp.setattr("workroom.cidn.excel_available", lambda: True)
    mp.setattr("workroom.cidn.run_excel_job", job)
    mp.setattr("workroom.cidn._verify", lambda *a, **k: [])


def base(tmp_path, name="base"):
    repo, data = tmp_path / f"{name}_repo", tmp_path / f"{name}_data"
    repo.mkdir()
    init_workroom(repo, data)
    put_codes(data)
    make_template(data / "CIDN양식.xlsx")
    return repo, data


def clone(tmp_path, repo, data, name):
    """준비해 둔 상태를 새 폴더에 복사(사례마다 처음 상태에서 시작)."""
    new_repo, new_data = tmp_path / f"{name}_repo", tmp_path / f"{name}_data"
    shutil.copytree(data, new_data)
    shutil.copytree(repo, new_repo)
    (new_repo / "작업실위치.txt").write_text(str(new_data), encoding="utf-8")
    return new_repo, new_data


def put_factory_ci(data, name, number, lines, order=""):
    import json
    pdf = data / "Factory CIDN" / name
    pdf.write_bytes(b"%PDF fake factory " + name.encode())
    print_ = fingerprint(pdf)
    js = work_names(data, print_)[1]
    js.parent.mkdir(parents=True, exist_ok=True)
    body = {"원본파일": name, "원본지문": print_, "읽기상태": "읽음", "읽지못한이유": "", "종류": "CI", "번호": number,
            "날짜": "2026-11-12", "공장주문번호": order, "숫자표기": "1,234.56",
            "품목": [{"공장품목코드": c, "수량": q, "출하수량": "", "남은수량": ""} for c, q in lines],
            "짐": [], "합계": {}, "메모": "", "출발지": ""}
    js.write_text(json.dumps(body, ensure_ascii=False), encoding="utf-8")
    return pdf, js


def ship_sums(data):
    sums = {}
    for r in _ship_rows(data):
        key = (r["PO번호"], part_key(r["파트넘버"]))
        sums[key] = sums.get(key, Decimal(0)) + Decimal(r["수량"])
    return sums


def assert_books_agree(data):
    """PO누적 출하 = 출하기록 합, 남은 = 주문 − 출하, 출하기록의 파일이 Factory CIDN출력에 있다."""
    sums = ship_sums(data)
    for row in read_ledger(data):
        assert row.shipped == sums.get((row.po_no, part_key(row.part)), Decimal(0)), (row.po_no, row.part, row.shipped)
        assert row.left == row.ordered - row.shipped
    for r in _ship_rows(data):
        assert (data / "Factory CIDN출력" / r["파일"]).exists(), r["파일"]


def rounds_of(data, po_no):
    return sorted({r["회차"] for r in _ship_rows(data) if r["PO번호"] == po_no})


# ---- F1 factory-apply: 한 공장 서류 → PO 둘(검증 3 의 15곳 모두) ----
def _multi_base(tmp_path):
    repo, data = base(tmp_path)
    _, js = put_po(data, name="ACME_PO_2001.pdf", content=b"%PDF 2001", PO번호="PO-2001", 품목=[FOUR_LINES[0]], PO합계="97,000")
    assert process_one(repo, js, NOW).status == "성공"
    _, js = put_po(data, name="ACME_PO_2002.pdf", content=b"%PDF 2002", PO번호="PO-2002", 품목=[FOUR_LINES[1]], PO합계="7,400")
    assert process_one(repo, js, NOW).status == "성공"
    return repo, data


def _multi_ok(data, js):
    assert rounds_of(data, "PO-2001") == ["1"] and rounds_of(data, "PO-2002") == ["1"]
    assert ship_sums(data) == {("PO-2001", "vts-cdu-300"): Decimal(5), ("PO-2002", "vts-mfd-12"): Decimal(4)}
    assert_books_agree(data)
    made = [r for r in read_records(data) if r["상태"] == "만듦"]
    assert len(made) == 1 and set(made[0]["PO번호"].split(", ")) == {"PO-2001", "PO-2002"}, read_records(data)
    assert set(made[0]["회차"].split(", ")) == {"PO-2001:1", "PO-2002:1"}
    assert pending_factory(data) == []
    names = sorted(p.name for p in (data / "Factory CIDN출력").iterdir() if p.name.startswith("CIDN_"))
    assert names == ["CIDN_PO-2001.pdf", "CIDN_PO-2001.xlsx", "CIDN_PO-2002.pdf", "CIDN_PO-2002.xlsx"]
    rows = {r.po_no: r for r in read_ledger(data)}
    assert rows["PO-2001"].left == Decimal(5) and rows["PO-2002"].left == Decimal(0)


def test_factory_apply_crash_at_every_write_point_never_doubles(tmp_path, capsys, monkeypatch):
    fake_excel(monkeypatch)
    repo0, data0 = _multi_base(tmp_path)
    lines = [(F1, "5"), (F2, "4")]
    # 한 번 끝까지 해 보며 쓰기 동작 수를 센다
    repo, data = clone(tmp_path, repo0, data0, "dry")
    _, js = put_factory_ci(data, "ci_multi.pdf", "DN-0100", lines)
    with pytest.MonkeyPatch.context() as mp:
        inj = inject(mp, data, 0)
        code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert code == 0 and out.splitlines()[0] == "결과: 만듦", out
    _multi_ok(data, js)
    total = inj.count
    assert total >= 15, inj.ops
    for n in range(1, total + 1):
        repo, data = clone(tmp_path, repo0, data0, f"n{n:02d}")
        _, js = put_factory_ci(data, "ci_multi.pdf", "DN-0100", lines)
        with pytest.MonkeyPatch.context() as mp:
            inj = inject(mp, data, n)
            with pytest.raises(Crash):
                run(capsys, "--repo", str(repo), "factory-apply", str(js))
        capsys.readouterr()
        code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))     # 같은 명령을 다시
        assert code == 0, (n, inj.ops[-1], out)
        try:
            _multi_ok(data, js)
        except AssertionError as e:
            raise AssertionError(f"{n}번째 쓰기({inj.ops[-1]}) 직전에 꺼진 뒤 다시 실행: {out}") from e
        code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))     # 한 번 더 해도 그대로
        assert out.splitlines()[0] == "결과: 건너뜀", out
        _multi_ok(data, js)


def test_factory_apply_recovery_says_it_only_filled_the_records(tmp_path, capsys, monkeypatch):
    fake_excel(monkeypatch)
    repo, data = _multi_base(tmp_path)
    _, js = put_factory_ci(data, "ci_multi.pdf", "DN-0100", [(F1, "5"), (F2, "4")])
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr("workroom.factory_docs.append_record", lambda *a, **k: (_ for _ in ()).throw(Crash("공장서류기록 직전")))
        with pytest.raises(Crash):
            run(capsys, "--repo", str(repo), "factory-apply", str(js))
    capsys.readouterr()
    assert {r["공장서류"] for r in _ship_rows(data)} == {fingerprint(data / "Factory CIDN" / "ci_multi.pdf")}
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert code == 0 and out.splitlines()[0] == "결과: 만듦", out
    assert out.count("이미 만든 서류 — 기록을 채움") == 2 and "CIDN_PO-2001_2" not in out, out
    _multi_ok(data, js)


def test_factory_apply_half_cancelled_round_is_not_made_again(tmp_path, capsys, monkeypatch):
    """출하기록에는 그 서류의 회차가 남았는데 파일이 없으면(취소하다 멈춤) 새로 만들지 않고 취소를 다시 하라고 한다."""
    fake_excel(monkeypatch)
    repo, data = _multi_base(tmp_path)
    _, js = put_factory_ci(data, "ci_one.pdf", "DN-0200", [(F1, "5")])
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr("workroom.factory_docs.append_record", lambda *a, **k: (_ for _ in ()).throw(Crash("기록 직전")))
        with pytest.raises(Crash):
            run(capsys, "--repo", str(repo), "factory-apply", str(js))
    capsys.readouterr()
    for name in ("CIDN_PO-2001.xlsx", "CIDN_PO-2001.pdf"):
        (data / "Factory CIDN출력" / name).unlink()
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert out.splitlines()[0] == "결과: 확인필요" and "취소해 줘" in out, out
    assert rounds_of(data, "PO-2001") == ["1"]


def test_factory_apply_old_ship_record_header_is_upgraded(tmp_path, capsys, monkeypatch):
    """옛 출하기록(공장서류 칸 없음)에 덧붙일 때 머리글을 바꿔 다시 쓰고 옛 줄은 그대로 둔다."""
    fake_excel(monkeypatch)
    repo, data = _multi_base(tmp_path)
    (data / SHIP_FILE).write_bytes("﻿일시,PO번호,회차,파트넘버,수량,파일\r\n2026-11-01 09:00:00,PO-OLD,1,X-1,2,CIDN_PO-OLD.xlsx\r\n"
                                   .encode("utf-8"))
    _, js = put_factory_ci(data, "ci_one.pdf", "DN-0300", [(F2, "4")])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert code == 0 and out.splitlines()[0] == "결과: 만듦", out
    raw = (data / SHIP_FILE).read_bytes().decode("utf-8-sig")
    assert raw.splitlines()[0] == "일시,PO번호,회차,파트넘버,수량,파일,공장서류"
    rows = _ship_rows(data)
    assert [(r["PO번호"], r["공장서류"]) for r in rows] == [("PO-OLD", ""), ("PO-2002", fingerprint(data / "Factory CIDN" / "ci_one.pdf"))]


# ---- cidn(사용자 명령): 다시 말해도 같은 회차를 또 만들지 않음 · 기록 없이 남은 파일 ----
def _golden(tmp_path, capsys, monkeypatch):
    """PO-1001 정리 + 공장 CI(DN-0001, VTS-CDU-300 4대)로 1회차를 만든 상태."""
    fake_excel(monkeypatch)
    repo, data = base(tmp_path)
    assert process_one(repo, put_po(data)[1], NOW).status == "성공"
    _, js = put_factory_ci(data, "ci1.pdf", "DN-0001", [(F1, "4")], order="ACME-ORD-1")
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert code == 0 and out.splitlines()[0] == "결과: 만듦", out
    return repo, data


def test_cidn_crash_at_every_write_point_then_same_command(tmp_path, capsys, monkeypatch):
    repo0, data0 = _golden(tmp_path, capsys, monkeypatch)
    args = ["cidn", "PO-1001", "--qty", "VTS-MFD-12=1"]
    repo, data = clone(tmp_path, repo0, data0, "dry")
    with pytest.MonkeyPatch.context() as mp:
        inj = inject(mp, data, 0)
        code, out = run(capsys, "--repo", str(repo), *args)
    assert code == 0, out
    total = inj.count
    for n in range(1, total + 1):
        repo, data = clone(tmp_path, repo0, data0, f"c{n:02d}")
        with pytest.MonkeyPatch.context() as mp:
            inj = inject(mp, data, n)
            with pytest.raises(Crash):
                run(capsys, "--repo", str(repo), *args)
        capsys.readouterr()
        code, out = run(capsys, "--repo", str(repo), *args)
        assert code == 0, (n, inj.ops[-1], out)
        assert rounds_of(data, "PO-1001") == ["1", "2"], (n, inj.ops[-1], out)
        assert (data / "Factory CIDN출력" / "CIDN_PO-1001_2.xlsx").exists() and (data / "Factory CIDN출력" / "CIDN_PO-1001_2.pdf").exists()
        assert_books_agree(data)


def test_cidn_same_command_after_crash_before_ledger_finishes_round(tmp_path, capsys, monkeypatch):
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr("workroom.cidn.resync_po", lambda *a, **k: (_ for _ in ()).throw(Crash("PO누적 직전")))
        with pytest.raises(Crash):
            run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1")
    capsys.readouterr()
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1")
    assert code == 0 and "(2회차)" in out and "마무리했습니다" in out, out
    assert rounds_of(data, "PO-1001") == ["1", "2"]
    assert_books_agree(data)
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1")    # 끝난 뒤 다시 말하면 새 회차
    assert code == 0 and "(3회차)" in out, out


def test_cidn_leftover_file_without_record_is_moved_to_backup(tmp_path, capsys, monkeypatch):
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    (data / "Factory CIDN출력" / "CIDN_PO-1001_2.xlsx").write_bytes(b"half")       # 앞 실행이 엑셀 작업 뒤 기록 전에 꺼져 남은 것
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1")
    assert code == 0 and "(2회차)" in out and "백업 폴더로 옮기고" in out, out
    assert [p.read_bytes() for p in (data / "백업").glob("CIDN_PO-1001_2_*.xlsx")] == [b"half"]


# ---- F4 · F5 cidn-cancel ----
def _cancel_ok(data):
    assert rounds_of(data, "PO-1001") == []
    assert not list((data / "Factory CIDN출력").glob("CIDN_PO-1001*"))
    assert_books_agree(data)
    latest = latest_records(data)
    assert [r["상태"] for r in latest.values()] == ["다시 처리"]
    assert [p.path.name for p in pending_factory(data)] == ["ci1.pdf"]


def test_cidn_cancel_crash_at_every_write_point_then_again(tmp_path, capsys, monkeypatch):
    repo0, data0 = _golden(tmp_path, capsys, monkeypatch)
    repo, data = clone(tmp_path, repo0, data0, "dry")
    with pytest.MonkeyPatch.context() as mp:
        inj = inject(mp, data, 0)
        code, out = run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")
    assert code == 0, out
    _cancel_ok(data)
    total = inj.count
    assert inj.ops[-1].endswith("replace ~출하기록.csv.tmp"), inj.ops          # 출하기록은 맨 마지막에 임시 파일 + 교체
    for n in range(1, total + 1):
        repo, data = clone(tmp_path, repo0, data0, f"k{n:02d}")
        with pytest.MonkeyPatch.context() as mp:
            inj = inject(mp, data, n)
            with pytest.raises(Crash):
                run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")
        capsys.readouterr()
        assert (data / SHIP_FILE).stat().st_size > 0
        code, out = run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")
        assert code == 0 and "1회차" in out, (n, inj.ops[-1], out)
        _cancel_ok(data)
        _, js = put_factory_ci(data, "ci1.pdf", "DN-0001", [(F1, "4")], order="ACME-ORD-1")   # 공장 서류로 다시 만들 수 있다
        code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
        assert out.splitlines()[0] == "결과: 만듦" and rounds_of(data, "PO-1001") == ["1"], (n, out)
        assert_books_agree(data)


def test_cidn_cancel_torn_write_keeps_ship_record(tmp_path, capsys, monkeypatch):
    """출하기록을 쓰려고 연 직후 꺼져도(쓰다 만 파일) 진짜 출하기록은 그대로다(F5)."""
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    before = (data / SHIP_FILE).read_bytes()
    real_open = builtins.open

    def torn(file, mode="r", *a, **k):
        handle = real_open(file, mode, *a, **k)
        if "w" in mode and str(file).endswith("출하기록.csv.tmp"):
            raise Crash("쓰다 만 파일")
        return handle
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr(builtins, "open", torn)
        mp.setattr(io, "open", torn)
        with pytest.raises(Crash):
            cancel_last_cidn(repo, "PO-1001", LATER)
    import gc
    gc.collect()
    assert (data / SHIP_FILE).read_bytes() == before
    code, out = run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")
    assert code == 0, out
    _cancel_ok(data)


# ---- F3 tp-apply ----
def _tp_base(tmp_path):
    repo, data = base(tmp_path)
    assert process_one(repo, put_po(data)[1], NOW).status == "성공"
    return repo, data


def _tp_ok(repo, data):
    assert {r.tp for r in read_ledger(data) if r.po_no == "PO-1001"} == {"Q000001"}
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx")["키인"]
    assert str(ws["B5"].value).startswith("Q000001 · ")
    latest = list(latest_tp(data).values())
    assert [(r["상태"], r["PO번호"]) for r in latest] == [(USED, "PO-1001")]
    # 같은 품목 · 수량의 새 PO 를 정리해도 이 TP 는 또 쓰지 않는다
    _, js = put_po(data, name="ACME_PO_1003.pdf", content=b"%PDF 1003", PO번호="PO-1003")
    assert process_one(repo, js, LATER).status == "성공"
    assert {r.tp for r in read_ledger(data) if r.po_no == "PO-1003"} == {""}


def test_tp_apply_crash_at_every_write_point_then_same_command(tmp_path, capsys):
    repo0, data0 = _tp_base(tmp_path)
    repo, data = clone(tmp_path, repo0, data0, "dry")
    _, tpjs = put_tp(data)
    with pytest.MonkeyPatch.context() as mp:
        inj = inject(mp, data, 0)
        code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert code == 0 and out.splitlines()[0] == "결과: 넣음", out
    total = inj.count
    assert "tp기록.csv" in inj.ops[0].lower(), inj.ops                  # 「넣는 중」을 맨 먼저 적는다
    for n in range(1, total + 1):
        repo, data = clone(tmp_path, repo0, data0, f"t{n:02d}")
        _, tpjs = put_tp(data)
        with pytest.MonkeyPatch.context() as mp:
            inj = inject(mp, data, n)
            with pytest.raises(Crash):
                run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
        capsys.readouterr()
        code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
        first = out.splitlines()[0]
        assert code == 0 and (first == "결과: 넣음" or (first == "결과: 건너뜀" and n == total)), (n, inj.ops[-1], out)
        _tp_ok(repo, data)


def test_tp_left_in_ledger_by_old_version_is_finished_not_reused(tmp_path, capsys):
    """옛 판이 PO누적 · 키인에 넣고 TP기록 전에 꺼진 TP: 다시 넣으면 그 PO 로 마무리하고, 새 PO 에는 쓰지 않는다."""
    repo, data = _tp_base(tmp_path)
    _, tpjs = put_tp(data)
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr("workroom.tp.record", lambda *a, **k: None)          # 옛 판처럼 TP기록 없이 키인 · PO누적만
        run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    capsys.readouterr()
    assert read_tp_records(data) == []
    from workroom.tp import WAIT, record
    record(data, NOW, "tp_Q000001.pdf", fingerprint(data / "Approved TP" / "tp_Q000001.pdf"), WAIT, "", "맞는 PO 가 아직 없습니다")
    _, js = put_po(data, name="ACME_PO_1003.pdf", content=b"%PDF 1003", PO번호="PO-1003")
    assert process_one(repo, js, LATER).status == "성공"
    assert {r.tp for r in read_ledger(data) if r.po_no == "PO-1003"} == {""}
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert code == 0 and out.splitlines()[0] == "결과: 넣음" and "PO-1001" in out, out
    assert {r.tp for r in read_ledger(data)} == {"Q000001", ""}


# ---- F5 망가진 기록 파일: 빈 기록으로 보지 않는다 ----
RECORDS = [RECORD_FILE, SHIP_FILE, FACTORY_RECORD, TP_RECORD]


@pytest.mark.parametrize("name", RECORDS)
@pytest.mark.parametrize("raw, why", [
    (b"", "0바이트"),
    ("﻿2026-11-16 10:00:00,a,b,c\r\n".encode("utf-8"), "머리글"),
    (b"\xff\xfe\x00garbage", "글자"),
])
def test_broken_record_file_is_refused_not_empty(tmp_path, name, raw, why):
    path = tmp_path / name
    path.write_bytes(raw)
    with pytest.raises(RecordFileError, match=why):
        read_record_csv(path, ["처리일시"] if name != SHIP_FILE else ["일시"])
    with pytest.raises(RecordFileError):
        append_record_csv(path, ["처리일시", "x"], ["처리일시"], [{"처리일시": "t"}])
    assert path.read_bytes() == raw


def test_truncated_last_line_is_refused_but_complete_last_line_without_newline_is_fine(tmp_path):
    path = tmp_path / RECORD_FILE
    head = "﻿처리일시,원본파일,원본지문,상태\r\n2026-11-16 10:00:00,a.pdf,ab,성공\r\n"
    path.write_bytes((head + "2026-11-16 11:00:00,b.p").encode("utf-8"))
    with pytest.raises(RecordFileError, match="잘렸"):
        po_records(path.parent)
    path.write_bytes((head + "2026-11-16 11:00:00,b.pdf,cd,확인필요").encode("utf-8"))    # 손으로 고쳐 줄바꿈만 없는 파일
    assert [r["원본파일"] for r in po_records(path.parent)] == ["a.pdf", "b.pdf"]
    append_record(path.parent, {"처리일시": "2026-11-16 12:00:00", "원본파일": "c.pdf", "원본지문": "ef", "상태": "성공"})
    assert [r["원본파일"] for r in po_records(path.parent)] == ["a.pdf", "b.pdf", "c.pdf"]


def test_missing_record_file_is_still_empty(tmp_path):
    assert read_record_csv(tmp_path / SHIP_FILE, ["일시"]) == []
    assert shipped_so_far(tmp_path, "PO-1") == ({}, 0)


@pytest.mark.parametrize("name, args", [
    (RECORD_FILE, ["pending"]),
    (SHIP_FILE, ["ledger-sync", "PO-1001"]),
    (SHIP_FILE, ["cidn-cancel", "PO-1001"]),
    (FACTORY_RECORD, ["factory-pending"]),
    (TP_RECORD, ["tp-pending"]),
])
def test_cli_stops_with_plain_message_on_zero_byte_record(tmp_path, capsys, monkeypatch, name, args):
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    (data / name).write_bytes(b"")
    ledger = (data / "PO누적" / "PO누적.xlsx").read_bytes()
    code, out = run(capsys, "--repo", str(repo), *args)
    assert code == 1 and "망가졌습니다" in out and name in out, out
    assert (data / "PO누적" / "PO누적.xlsx").read_bytes() == ledger          # ledger-sync 가 출하를 0 으로 덮지 않는다


# ---- 작은 고침 ----
def _plan_ex():
    from types import SimpleNamespace
    line = SimpleNamespace(part="VTS-MFD-12", desc="Manifold", qty=Decimal(4), price=Decimal("1850"))
    return SimpleNamespace(po_no="PO-1", lines=[line], total=Decimal("7400"), others=[])   # 실제 추출처럼 합계 · 다른 금액 칸도


def test_qty_without_value_is_an_error_not_all_shipped():
    with pytest.raises(CidnError, match="품목코드=수량"):
        build_plan(_plan_ex(), {}, {}, Decimal(10))


def test_fractional_qty_for_whole_unit_item_is_refused():
    with pytest.raises(CidnError, match="정수"):
        build_plan(_plan_ex(), {}, {"VTS-MFD-12": Decimal("1.5")}, Decimal(10))
    assert build_plan(_plan_ex(), {}, {"VTS-MFD-12": Decimal("2.0")}, Decimal(10)).lines[0].qty == Decimal("2.0")


def test_cli_qty_without_value(tmp_path, capsys, monkeypatch):
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty")
    assert code == 1 and "품목코드=수량" in out and "모두 출하" not in out, out


@pytest.mark.skipif(os.name != "nt", reason="윈도 읽기 전용 속성")
def test_read_only_file_is_not_called_open_in_excel(tmp_path, capsys, monkeypatch):
    import stat
    from workroom.excel_out import ReadOnlyFileError, is_locked
    from workroom.locks import open_files
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    ledger = data / "PO누적" / "PO누적.xlsx"
    os.chmod(ledger, stat.S_IREAD)
    try:
        with pytest.raises(ReadOnlyFileError, match="읽기 전용"):
            is_locked(ledger)
        code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1")
        assert code == 1 and "읽기 전용" in out and "엑셀에 열려" not in out, out
        assert any("읽기 전용" in name for name in open_files(data, "factory"))
        assert rounds_of(data, "PO-1001") == ["1"]
    finally:
        os.chmod(ledger, stat.S_IREAD | stat.S_IWRITE)


@pytest.mark.parametrize("raw", [b"", b"PK\x03\x04broken"])
def test_broken_keyin_file_gives_plain_error(tmp_path, capsys, raw):
    repo, data = _tp_base(tmp_path)
    (data / "키인파일출력" / "키인_PO-1001.xlsx").write_bytes(raw)
    _, tpjs = put_tp(data)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert "Traceback" not in out and "키인_PO-1001.xlsx 를 열지 못했습니다" in out, out


# ==== 고침 H1-2(검토 결과) ====
def _keyin_rows(data, name="키인_PO-1001.xlsx"):
    ws = openpyxl.load_workbook(data / "키인파일출력" / name)["키인"]
    return [[c.value for c in row] for row in ws.iter_rows()]


def test_revised_tp_with_same_q_number_is_check_not_used(tmp_path, capsys):
    """같은 Q번호로 고친 TP(지문이 다름)는 「넣음」이 아니라 확인필요. 키인은 그대로."""
    import copy
    from tests.test_tp import TP_LINES
    repo, data = _tp_base(tmp_path)
    _, tpjs = put_tp(data)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert out.splitlines()[0] == "결과: 넣음", out
    before = _keyin_rows(data)
    lines = copy.deepcopy(TP_LINES)
    lines[0]["승인TP"] = "90,000"
    _, tpjs2 = put_tp(data, name="tp_Q000001_rev.pdf", 품목=lines, 유효기간="2026-12-31")
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs2))
    assert out.splitlines()[0] == "결과: 확인필요" and "같은 Q번호의 다른 TP" in out and "PO-1001" in out, out
    assert _keyin_rows(data) == before
    states = {r["원본파일"]: r["상태"] for r in latest_tp(data).values()}
    assert states == {"tp_Q000001.pdf": USED, "tp_Q000001_rev.pdf": "확인필요"}


def test_resume_with_different_values_in_keyin_is_check(tmp_path):
    """이어 넣을 때 키인에 같은 Q번호지만 값이 다른 TP 가 있으면 건너뛰지 않고 KeyinError."""
    from workroom.keyin import KeyinError, TpFill, fill_tp
    repo, data = _tp_base(tmp_path)
    keyin = data / "키인파일출력" / "키인_PO-1001.xlsx"
    from workroom.markup import item_code
    key = item_code("VTS-CDU-300")
    fill = TpFill("Q000001 · 요청 2026-11-10 · 유효 2027-12-10", {key: (Decimal("9619"), Decimal("96190"), False)})
    assert fill_tp(keyin, fill, data / "백업", NOW) is True
    assert fill_tp(keyin, fill, data / "백업", NOW, same_ok=True) is False           # 같은 값이면 그대로 둔다
    other = TpFill(fill.label, {key: (Decimal("9000"), Decimal("90000"), False)})
    with pytest.raises(KeyinError, match="값이 다릅니다"):
        fill_tp(keyin, other, data / "백업", NOW, same_ok=True)


def _read_only(path):
    import stat
    os.chmod(path, stat.S_IREAD)


def _writable(path):
    import stat
    os.chmod(path, stat.S_IREAD | stat.S_IWRITE)


@pytest.mark.skipif(os.name != "nt", reason="윈도 읽기 전용 속성")
def test_keyin_sync_goes_on_past_a_read_only_keyin(tmp_path, capsys):
    from workroom.keyin_sync import sync_customers
    repo, data = _tp_base(tmp_path)
    _, js = put_po(data, name="ACME_PO_1003.pdf", content=b"%PDF 1003", PO번호="PO-1003")
    assert process_one(repo, js, LATER).status == "성공"
    for name in ("키인_PO-1001.xlsx", "키인_PO-1003.xlsx"):
        wb = openpyxl.load_workbook(data / "키인파일출력" / name)
        wb["키인"]["B3"].value = "다른 이름"
        wb.save(data / "키인파일출력" / name)
    ro = data / "키인파일출력" / "키인_PO-1001.xlsx"
    _read_only(ro)
    try:
        rows = sync_customers(data, LATER, write=True)
    finally:
        _writable(ro)
    by = {r.file: r.status for r in rows}
    assert "읽기 전용" in by["키인_PO-1001.xlsx"] and by["키인_PO-1003.xlsx"] == "바꿈", by


@pytest.mark.skipif(os.name != "nt", reason="윈도 읽기 전용 속성")
def test_tp_pending_lists_even_if_ledger_is_read_only(tmp_path, capsys):
    from workroom.po_ledger import update_ledger
    repo, data = _tp_base(tmp_path)

    def blank(rows):
        for row in rows:
            if row.part == "VTS-MFD-12":
                row.spec = ""
        return rows
    update_ledger(data, NOW, blank)
    put_tp(data)
    ledger = data / "PO누적" / "PO누적.xlsx"
    _read_only(ledger)
    try:
        code, out = run(capsys, "--repo", str(repo), "tp-pending")
    finally:
        _writable(ledger)
    assert code == 0 and "읽기 전용" in out and "대기 1건" in out, out


@pytest.mark.skipif(os.name != "nt", reason="윈도 읽기 전용 속성")
def test_remember_address_read_only_customer_table_is_a_note(tmp_path, monkeypatch):
    from types import SimpleNamespace
    from workroom.cidn import remember_address
    from workroom.customers import CUSTOMER_FILE
    repo, data = base(tmp_path)
    monkeypatch.setattr("workroom.cidn._english_address", lambda ex: ("NEWCO LTD", "1 Test-ro", "Seoul", "시험", []))
    ex = SimpleNamespace(customer="뉴코", extra={"고객영문약칭": "NEWCO"}, po_no="PO-9")
    table = data / CUSTOMER_FILE
    _read_only(table)
    try:
        notes = remember_address(data, ex)
    finally:
        _writable(table)
    assert any("읽기 전용" in n for n in notes), notes


def test_orphan_name_used_by_another_po_record_is_refused(tmp_path, capsys, monkeypatch):
    """safe_name 이 같은 다른 PO(「PO-1.」 · 「PO-1」)의 출하기록 파일은 옮기지 않고 멈춘다."""
    from workroom.cidn import _set_aside_orphans
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    target = data / "Factory CIDN출력" / "CIDN_PO-1001_2.xlsx"
    target.write_bytes(b"other po")
    append_record_csv(data / SHIP_FILE, ["일시", "PO번호", "회차", "파트넘버", "수량", "파일", "공장서류"],
                      ["일시", "PO번호", "회차", "파트넘버", "수량"],
                      [{"일시": "2026-11-16 09:00:00", "PO번호": "PO-1001.", "회차": "2", "파트넘버": "VTS-MFD-12",
                        "수량": "1", "파일": "CIDN_PO-1001_2.xlsx"}])
    with pytest.raises(CidnError, match="같은 이름"):
        _set_aside_orphans(data, LATER, [target])
    assert target.read_bytes() == b"other po"


def test_half_written_multi_item_round_is_not_made_again(tmp_path, capsys, monkeypatch):
    """두 품목 회차의 앞 줄만 남고 끊긴 뒤 같은 말을 다시 하면 새 회차를 만들지 않고 멈춘다."""
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    append_record_csv(data / SHIP_FILE, ["일시", "PO번호", "회차", "파트넘버", "수량", "파일", "공장서류"],
                      ["일시", "PO번호", "회차", "파트넘버", "수량"],
                      [{"일시": "2026-11-16 10:30:00", "PO번호": "PO-1001", "회차": "2", "파트넘버": "VTS-MFD-12",
                        "수량": "1", "파일": "CIDN_PO-1001_2.xlsx"}])
    for suffix in (".xlsx", ".pdf"):
        (data / "Factory CIDN출력" / f"CIDN_PO-1001_2{suffix}").write_bytes(b"x")
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1", "VTS-QD-DN25=2")
    assert code == 1 and "2회차" in out and "CI DN 취소해 줘" in out, out     # H1-3: 안내는 취소 뒤 전체 다시
    assert rounds_of(data, "PO-1001") == ["1", "2"]


def test_truncated_factory_tag_is_refused(tmp_path, capsys, monkeypatch):
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    raw = (data / SHIP_FILE).read_bytes()
    assert raw.endswith(b"\r\n")
    (data / SHIP_FILE).write_bytes(raw[:-12])                    # 마지막 칸(공장서류 지문)이 잘림
    with pytest.raises(RecordFileError, match="잘렸"):
        _ship_rows(data)


def test_cancel_again_after_crash_logs_once(tmp_path, capsys, monkeypatch):
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr("workroom.cidn.rewrite_record_csv", lambda *a, **k: (_ for _ in ()).throw(Crash("출하기록 직전")))
        with pytest.raises(Crash):
            cancel_last_cidn(repo, "PO-1001", LATER)
    code, out = run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")
    assert code == 0, out
    log = (data / "실행기록.txt").read_text(encoding="utf-8-sig")
    assert log.count("CIDN취소 PO-1001 1회차") == 1, log


# ==== 고침 H1-3(검토 결과) ====
def _round_xlsx(path, lines):
    """만든 고객 CI 엑셀처럼 입력 시트(Customer PO) 9행부터 품목코드(B) · 수량(G)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Customer PO"
    for i, (part, qty) in enumerate(lines):
        ws.cell(9 + i, 2).value, ws.cell(9 + i, 7).value = part, qty
    wb.save(path)


def _half_round(data, readable=True):
    """2회차(VTS-MFD-12 1 · VTS-QD-DN25 2)의 서류는 다 만들었는데 출하기록에는 앞 줄만 남고 꺼진 상태."""
    append_record_csv(data / SHIP_FILE, ["일시", "PO번호", "회차", "파트넘버", "수량", "파일", "공장서류"],
                      ["일시", "PO번호", "회차", "파트넘버", "수량"],
                      [{"일시": "2026-11-16 10:30:00", "PO번호": "PO-1001", "회차": "2", "파트넘버": "VTS-MFD-12",
                        "수량": "1", "파일": "CIDN_PO-1001_2.xlsx"}])
    for suffix in (".xlsx", ".pdf"):
        (data / "Factory CIDN출력" / f"CIDN_PO-1001_2{suffix}").write_bytes(b"x")
    if readable:
        _round_xlsx(data / "Factory CIDN출력" / "CIDN_PO-1001_2.xlsx", [("VTS-MFD-12", 1), ("VTS-QD-DN25", 2)])


def test_half_round_guidance_is_cancel_then_whole_shipment(tmp_path, capsys, monkeypatch):
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    _half_round(data)
    args = ["cidn", "PO-1001", "--qty", "VTS-MFD-12=1", "VTS-QD-DN25=2"]
    code, out = run(capsys, "--repo", str(repo), *args)
    assert code == 1 and "서류와 기록이 맞지 않습니다" in out and "CI DN 취소해 줘" in out and "전체" in out, out
    assert "남은 품목만" not in out and "ledger-sync" not in out, out
    code, out = run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")      # 안내대로: 반쪽 회차를 지운다
    assert code == 0 and "2회차" in out, out
    assert rounds_of(data, "PO-1001") == ["1"]
    assert not (data / "Factory CIDN출력" / "CIDN_PO-1001_2.xlsx").exists() and not (data / "Factory CIDN출력" / "CIDN_PO-1001_2.pdf").exists()
    assert_books_agree(data)
    code, out = run(capsys, "--repo", str(repo), *args)                         # 이번 출하 전체를 다시
    assert code == 0 and "(2회차)" in out, out
    assert ship_sums(data)[("PO-1001", "vts-mfd-12")] == Decimal(1) and ship_sums(data)[("PO-1001", "vts-qd-dn25")] == Decimal(2)
    assert_books_agree(data)


def test_factory_half_round_guidance_is_cancel(tmp_path, capsys, monkeypatch):
    """공장 서류로 만든 회차의 기록이 일부 품목만 남았으면 factory-apply 도 같은 안내(취소 뒤 다시 넣기)."""
    fake_excel(monkeypatch)
    repo, data = base(tmp_path)
    assert process_one(repo, put_po(data)[1], NOW).status == "성공"
    _, js = put_factory_ci(data, "ci_two.pdf", "DN-0400", [(F1, "5"), (F2, "2")])
    pdf_print = fingerprint(data / "Factory CIDN" / "ci_two.pdf")
    append_record_csv(data / SHIP_FILE, ["일시", "PO번호", "회차", "파트넘버", "수량", "파일", "공장서류"],
                      ["일시", "PO번호", "회차", "파트넘버", "수량"],
                      [{"일시": "2026-11-16 10:30:00", "PO번호": "PO-1001", "회차": "1", "파트넘버": "VTS-CDU-300",
                        "수량": "5", "파일": "CIDN_PO-1001.xlsx", "공장서류": pdf_print}])
    for suffix in (".xlsx", ".pdf"):
        (data / "Factory CIDN출력" / f"CIDN_PO-1001{suffix}").write_bytes(b"x")
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))      # 파일을 읽을 수 없으면 취소 뒤 다시 넣기(J-I1)
    assert out.splitlines()[0] == "결과: 확인필요" and "CI 파일" in out and "읽지 못해" in out and "CI DN 취소해 줘" in out, out
    assert "ledger-sync" not in out and "아직 들어가지 않았는데" not in out, out
    code, sync = run(capsys, "--repo", str(repo), "ledger-sync", "PO-1001")        # ledger-sync 로는 풀리지 않는다 — 안내에서 뺐다
    code, again = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert again.splitlines()[0] == "결과: 확인필요" and "CI DN 취소해 줘" in again and "ledger-sync" not in again, again
    _round_xlsx(data / "Factory CIDN출력" / "CIDN_PO-1001.xlsx", [("VTS-CDU-300", 5), ("VTS-MFD-12", 2)])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert out.splitlines()[0] == "결과: 확인필요" and "서류와 기록이 맞지 않습니다" in out and "CI DN 취소해 줘" in out, out
    assert "공장 서류를 다시 넣어" in out, out
    code, out = run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")
    assert code == 0 and rounds_of(data, "PO-1001") == [], out
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert out.splitlines()[0] == "결과: 만듦", out
    assert ship_sums(data) == {("PO-1001", "vts-cdu-300"): Decimal(5), ("PO-1001", "vts-mfd-12"): Decimal(2)}
    assert_books_agree(data)


def test_orphan_name_clash_says_which_po_and_file(tmp_path, capsys, monkeypatch):
    from workroom.cidn import _set_aside_orphans
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    target = data / "Factory CIDN출력" / "CIDN_PO-1001_2.xlsx"
    target.write_bytes(b"other po")
    append_record_csv(data / SHIP_FILE, ["일시", "PO번호", "회차", "파트넘버", "수량", "파일", "공장서류"],
                      ["일시", "PO번호", "회차", "파트넘버", "수량"],
                      [{"일시": "2026-11-16 09:00:00", "PO번호": "PO-1001.", "회차": "2", "파트넘버": "VTS-MFD-12",
                        "수량": "1", "파일": "CIDN_PO-1001_2.xlsx"}])
    with pytest.raises(CidnError) as e:
        _set_aside_orphans(data, LATER, [target])
    assert "PO-1001." in str(e.value) and str(target) in str(e.value) and "2회차" in str(e.value), str(e.value)


@pytest.mark.skipif(os.name != "nt", reason="윈도 읽기 전용 속성")
def test_cli_keyin_customer_write_reports_read_only_and_exits_1(tmp_path, capsys):
    repo, data = _tp_base(tmp_path)
    path = data / "키인파일출력" / "키인_PO-1001.xlsx"
    wb = openpyxl.load_workbook(path)
    wb["키인"]["B3"].value = "다른 이름"
    wb.save(path)
    _read_only(path)
    try:
        code, out = run(capsys, "--repo", str(repo), "keyin-customer", "--write")
    finally:
        _writable(path)
    assert code == 1 and "키인_PO-1001.xlsx" in out and "읽기 전용이라 고치지 못했습니다" in out, out


def test_tp_apply_skips_po_held_by_another_applying_tp(tmp_path, capsys):
    """다른 TP 가 「넣는 중」으로 잡은 PO(PO누적에 Q번호는 아직 없음)는 이 TP 의 후보가 아니다."""
    from workroom.tp import record
    repo, data = _tp_base(tmp_path)
    pdf, _ = put_tp(data, name="tp_A.pdf", Q번호="Q000009")
    record(data, NOW, "tp_A.pdf", fingerprint(pdf), APPLYING, "PO-1001", "넣는 중")
    assert {r.tp for r in read_ledger(data)} == {""}
    _, js = put_tp(data, name="tp_B.pdf", Q번호="Q000010")
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(js))
    assert out.splitlines()[0] != "결과: 넣음" and "넣는 중" in out, out
    assert {r.tp for r in read_ledger(data)} == {""}
    assert _keyin_rows(data)[4][1] is None                                   # B5 그대로


def test_cli_customer_address_similar_row_without_address(tmp_path, capsys, monkeypatch):
    import workroom.__main__ as cli
    from tests.test_customer_similar import table
    from workroom.customers import CUSTOMER_FILE
    table(tmp_path / CUSTOMER_FILE, [["ACME", "ACME", "ACME COOLING CO., LTD", None, None, "영어 이름만 입력, 주소 확인 필요"]])
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    code, out = run(capsys, "--repo", str(tmp_path), "customer-address", "ACME Labs Inc.")
    assert code == 0 and out.startswith("비슷한 이름") and "다른 회사일 수 있음" in out and "customer-link" in out, out
    assert "새 고객" in out and "주소 없음" in out, out


# ==== 고침 H1-4: PO누적만 낡은 끝난 회차는 반쪽으로 보지 않는다 ====
def test_finished_round_with_stale_ledger_is_not_a_half_round(tmp_path, capsys, monkeypatch):
    from workroom.po_ledger import LedgerError
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    with pytest.MonkeyPatch.context() as mp:                  # PO누적이 잠겨 있어 2회차 뒤 맞추지 못함(알림만)
        mp.setattr("workroom.cidn.resync_po", lambda *a, **k: (_ for _ in ()).throw(LedgerError("PO누적.xlsx 가 엑셀에 열려 있습니다")))
        code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1")
    assert code == 0 and "(2회차)" in out and "고치지 못했습니다" in out, out
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1", "VTS-QD-DN25=2")
    assert code == 0 and "(3회차)" in out and "맞지 않습니다" not in out, out
    assert rounds_of(data, "PO-1001") == ["1", "2", "3"]
    assert ship_sums(data) == {("PO-1001", "vts-cdu-300"): Decimal(4), ("PO-1001", "vts-mfd-12"): Decimal(2),
                               ("PO-1001", "vts-qd-dn25"): Decimal(2)}
    assert_books_agree(data)


def test_half_round_with_unreadable_file_gives_both_ways(tmp_path, capsys, monkeypatch):
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    _half_round(data, readable=False)
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1", "VTS-QD-DN25=2")
    assert code == 1 and "ledger-sync PO-1001" in out and "CI DN 취소해 줘" in out and "전체" in out, out
    assert rounds_of(data, "PO-1001") == ["1", "2"]


# ==== 고침 J(최종 검토) ====
from tests.test_customer_similar import work  # noqa: E402,F401  (비슷한 이름 고객표가 깔린 데이터 폴더)


def _link_args(text):
    """안내 글의 customer-link 명령 부분을 셸처럼 나눈 인자들(customer-link 뒤)."""
    import re
    import shlex
    found = re.search(r"customer-link (.+?)(?:\)|,|$)", text)
    assert found, text
    return shlex.split(found.group(1))


def test_link_hint_quotes_a_two_word_short():
    from workroom.customers import link_hint
    assert _link_args(link_hint("ACME COOLING", "ACME Labs Inc.")) == ["ACME COOLING", "ACME Labs Inc."]


def test_cli_customer_address_two_word_short_command_has_two_args(tmp_path, capsys, monkeypatch):
    import workroom.__main__ as cli
    from tests.test_customer_similar import table
    from workroom.customers import CUSTOMER_FILE
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    table(tmp_path / CUSTOMER_FILE, [["ACME COOLING", "ACME", "ACME COOLING CO., LTD", None, None, None]])
    code, out = run(capsys, "--repo", str(tmp_path), "customer-address", "ACME Labs Inc.")
    assert out.startswith("비슷한 이름") and _link_args(out) == ["ACME COOLING", "ACME Labs Inc."], out
    table(tmp_path / CUSTOMER_FILE, [["ACME COOLING", "ACME", "ACME COOLING CO., LTD", "1, Test-ro,", "Seoul", None]])
    code, out = run(capsys, "--repo", str(tmp_path), "customer-address", "ACME Labs Inc.")
    assert out.startswith("비슷한 이름") and _link_args(out) == ["ACME COOLING", "ACME Labs Inc."], out


def test_process_stopped_on_similar_name_does_not_say_keep_as_new_customer(work):
    repo, data = work
    _, js = put_po(data, 고객명="ACME Labs Inc.")
    outcome = process_one(repo, js, NOW)
    text = " ".join(outcome.reasons)
    assert outcome.status == "확인필요" and "새 고객으로 둡니다" not in text, text
    assert "영어 약칭을 새로 정해" in text and "다시 정리합니다" in text, text


def _waiting_setup(tmp_path, state, **over):
    from workroom.tp import record
    repo, data = _tp_base(tmp_path)
    pdf, _ = put_tp(data, **over)
    record(data, NOW, pdf.name, fingerprint(pdf), state, "", "시험")
    rows = [r for r in read_ledger(data) if r.po_no == "PO-1001"]
    return data, rows


def test_expired_only_tp_does_not_say_tp_record_is_locked(tmp_path, monkeypatch):
    from workroom.tp import EXPIRED, use_waiting_tp
    data, rows = _waiting_setup(tmp_path, EXPIRED, 유효기간="2026-11-01")
    monkeypatch.setattr("workroom.tp.is_locked", lambda p: Path(p).name == TP_RECORD)
    use, notes = use_waiting_tp(data, rows, NOW.date())
    assert use is None and not any("열려" in n for n in notes) and any("유효기간" in n for n in notes), notes


def test_waiting_tp_lock_is_still_reported_when_a_tp_would_go_in(tmp_path, monkeypatch):
    from workroom.tp import WAIT, use_waiting_tp
    data, rows = _waiting_setup(tmp_path, WAIT)
    monkeypatch.setattr("workroom.tp.is_locked", lambda p: Path(p).name == TP_RECORD)
    use, notes = use_waiting_tp(data, rows, NOW.date())
    assert use is None and any("열려" in n for n in notes), notes


def test_check_state_tp_matching_this_po_is_reported(tmp_path):
    from workroom.tp import CHECK, use_waiting_tp
    data, rows = _waiting_setup(tmp_path, CHECK)
    use, notes = use_waiting_tp(data, rows, NOW.date())
    assert use is None and any("Q000001(확인필요)" in n and "새 TP 왔어" in n for n in notes), notes


# ---- 검증5(상태 기반 무작위 시험): 다시 처리가 꺼진 뒤 ----
def _reprocess_tp_golden(tmp_path, capsys):
    repo, data = _tp_base(tmp_path)
    _, tpjs = put_tp(data)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert out.startswith("결과: 넣음"), out
    return repo, data


def test_reprocess_crash_at_every_write_point_then_same_command_frees_the_tp(tmp_path, capsys):
    repo0, data0 = _reprocess_tp_golden(tmp_path, capsys)
    repo, data = clone(tmp_path, repo0, data0, "dry")
    with pytest.MonkeyPatch.context() as mp:
        inj = inject(mp, data, 0)
        code, out = run(capsys, "--repo", str(repo), "reprocess", "PO-1001")
    assert code == 0, out
    for n in range(1, inj.count + 1):
        repo, data = clone(tmp_path, repo0, data0, f"r{n:02d}")
        with pytest.MonkeyPatch.context() as mp:
            inj = inject(mp, data, n)
            with pytest.raises(Crash):
                run(capsys, "--repo", str(repo), "reprocess", "PO-1001")
        capsys.readouterr()
        code, out = run(capsys, "--repo", str(repo), "reprocess", "PO-1001")
        assert code == 0, (n, inj.ops[-1], out)
        stuck = [r["원본파일"] for r in latest_tp(data).values() if r.get("상태") in (USED, APPLYING)]
        assert not stuck, (n, inj.ops[-1], out)
        _, js = put_po(data)
        assert process_one(repo, js, LATER).status == "성공", (n, inj.ops[-1])
        _tp_ok(repo, data)


def test_cidn_after_reprocess_crash_never_ships_a_po_missing_from_the_ledger(tmp_path, capsys, monkeypatch):
    fake_excel(monkeypatch)
    repo0, data0 = _tp_base(tmp_path)
    repo, data = clone(tmp_path, repo0, data0, "dry")
    with pytest.MonkeyPatch.context() as mp:
        inj = inject(mp, data, 0)
        run(capsys, "--repo", str(repo), "reprocess", "PO-1001")
    for n in range(1, inj.count + 1):
        repo, data = clone(tmp_path, repo0, data0, f"s{n:02d}")
        with pytest.MonkeyPatch.context() as mp:
            inj = inject(mp, data, n)
            with pytest.raises(Crash):
                run(capsys, "--repo", str(repo), "reprocess", "PO-1001")
        capsys.readouterr()
        code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001")
        if _ship_rows(data):
            assert [r for r in read_ledger(data) if r.po_no == "PO-1001"], (n, inj.ops[-1], out)
            assert_books_agree(data)
        else:
            assert "다시 처리" in out or "처리된 기록이 없습니다" in out, (n, inj.ops[-1], out)
