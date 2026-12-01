"""49-1: 출하기록이 정본. 손으로 만든 CI · DN · 취소 · 공장 서류 모두 PO누적을 출하기록대로 다시 맞춘다."""
import csv
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import pytest

from tests.test_cli import run
from tests.test_factory_docs import ci_json, fake_cidn, put_factory, records
from tests.test_process import NOW as PO_NOW, put_po, work  # noqa: F401  (work 는 시험 도구)
from tests.test_tp import put_codes
from workroom.cidn import SHIP_FILE, CidnError, cancel_last_cidn, make_cidn
from workroom.factory_docs import FACTORY_COLUMNS, FACTORY_RECORD, read_records
from workroom.po_ledger import DONE, OPEN, LedgerError, LedgerRow, ledger_path, read_ledger, resync_po, update_ledger

NOW = datetime(2026, 11, 16, 10, 0, 0)
LATER = datetime(2026, 11, 17, 9, 30, 0)
D = Decimal


def fake_excel_cidn(monkeypatch, data):
    """진짜 make_cidn 을 쓰되 엑셀 부분만 가짜로(양식 복사 · PDF · 출하기록은 진짜)."""
    template = data / "CIDN양식.xlsx"
    if not template.exists():
        template.write_bytes(b"fake template")
    monkeypatch.setattr("workroom.cidn.excel_available", lambda: True)

    def job(j):
        Path(j["pdf"]).write_bytes(b"%PDF fake cidn")
        return True, ""
    monkeypatch.setattr("workroom.cidn.run_excel_job", job)
    monkeypatch.setattr("workroom.cidn._verify", lambda *a: [])


def processed(work):
    repo, data = work
    put_codes(data)
    from workroom.process import process_one
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    return repo, data


def by_part(data, po="PO-1001"):
    return {r.part: r for r in read_ledger(data) if r.po_no == po}


def write_ship(data, lines):
    path = data / SHIP_FILE
    text = "﻿일시,PO번호,회차,파트넘버,수량,파일\r\n" + "".join(",".join(line) + "\r\n" for line in lines)
    path.write_bytes(text.encode("utf-8"))


def lrow(po, line, part, ordered, shipped="0", last=""):
    left = D(ordered) - D(shipped)
    return LedgerRow(po, "ACME", date(2026, 11, 3), line, part, "", "", D(ordered), D(shipped), left, "", "", "키인.xlsx", last,
                     DONE if left <= 0 else OPEN)


# ---- resync_po ----
def test_resync_po_recomputes_from_shipment_records(tmp_path):
    update_ledger(tmp_path, NOW, lambda old: old + [lrow("PO-1", 1, "A-1", "10", "3", "2026-11-01"), lrow("PO-1", 2, "B-1", "4"),
                                                    lrow("PO-1", 3, "C-1", "2", "2", "2026-11-01"), lrow("PO-2", 1, "A-1", "5", "1")])
    write_ship(tmp_path, [("2026-11-15 10:00:00", "PO-1", "1", "A-1", "6", "x.xlsx"),
                          ("2026-11-16 10:00:00", "PO-1", "2", "a-1", "2", "y.xlsx"),
                          ("2026-11-16 10:00:00", "PO-1", "2", "B-1", "4", "y.xlsx")])
    rows = resync_po(tmp_path, NOW, "PO-1")
    got = {r.part: (r.shipped, r.left, r.status, r.last_ship) for r in read_ledger(tmp_path) if r.po_no == "PO-1"}
    assert got == {"A-1": (D(8), D(2), OPEN, "2026-11-01"), "B-1": (D(4), D(0), DONE, "2026-11-16"),
                   "C-1": (D(0), D(2), OPEN, "")}
    assert {r.part for r in rows} == {"A-1", "B-1", "C-1"}
    other = [r for r in read_ledger(tmp_path) if r.po_no == "PO-2"][0]
    assert (other.shipped, other.left) == (D(1), D(4))                  # 다른 PO 는 건드리지 않는다
    resync_po(tmp_path, NOW, "PO-1")                                     # 여러 번 해도 같다
    assert {r.part: (r.shipped, r.left) for r in read_ledger(tmp_path) if r.po_no == "PO-1"} == {
        k: v[:2] for k, v in got.items()}


def test_resync_po_without_rows_writes_nothing(tmp_path):
    assert resync_po(tmp_path, NOW, "PO-1") == []
    assert not ledger_path(tmp_path).exists()
    update_ledger(tmp_path, NOW, lambda old: old + [lrow("PO-2", 1, "A-1", "5")])
    before = ledger_path(tmp_path).read_bytes()
    assert resync_po(tmp_path, NOW, "PO-1") == [] and ledger_path(tmp_path).read_bytes() == before


# ---- 손으로 만든 CI · DN · 취소 ----
def test_manual_cidn_and_cancel_keep_ledger_in_step(work, capsys, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-CDU-300=6")
    assert code == 0 and "1회차" in out, out
    cdu = by_part(data)["VTS-CDU-300"]
    assert (cdu.shipped, cdu.left, cdu.status) == (D(6), D(4), OPEN) and cdu.last_ship == date.today().isoformat()
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001")                        # 남은 수량 전부
    assert {p: (r.shipped, r.left, r.status) for p, r in by_part(data).items()} == {
        "VTS-CDU-300": (D(10), D(0), DONE), "VTS-MFD-12": (D(4), D(0), DONE), "VTS-QD-DN25": (D(6), D(0), DONE),
        "VTS-SENS-LEAK": (D(1), D(0), DONE)}
    code, out = run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")
    assert code == 0 and "2회차" in out and "PO누적" in out, out
    rows = by_part(data)
    assert (rows["VTS-CDU-300"].shipped, rows["VTS-CDU-300"].left, rows["VTS-CDU-300"].status) == (D(6), D(4), OPEN)
    assert (rows["VTS-MFD-12"].shipped, rows["VTS-MFD-12"].left, rows["VTS-MFD-12"].last_ship) == (D(0), D(4), "")
    run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")
    assert {(r.shipped, r.left, r.status) for r in by_part(data).values()} == {(D(0), r.ordered, OPEN) for r in by_part(data).values()}


def test_manual_cidn_sets_last_shipment_date(work, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(6)}, NOW)
    make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(1)}, LATER)
    assert by_part(data)["VTS-CDU-300"].last_ship == "2026-11-17" and by_part(data)["VTS-MFD-12"].last_ship == ""


def test_manual_cidn_refuses_when_ledger_is_open_and_makes_nothing(work, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    ledger = ledger_path(data)
    monkeypatch.setattr("workroom.cidn.is_locked", lambda p: Path(p) == ledger)
    with pytest.raises(CidnError, match="PO누적.*열려"):
        make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(6)}, NOW)
    assert not (data / SHIP_FILE).exists() and list((data / "Factory CIDN출력").iterdir()) == []


def test_cancel_refuses_when_ledger_is_open_and_changes_nothing(work, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(6)}, NOW)
    before = (data / SHIP_FILE).read_bytes()
    ledger = ledger_path(data)
    monkeypatch.setattr("workroom.cidn.is_locked", lambda p: Path(p) == ledger)
    with pytest.raises(CidnError, match="PO누적"):
        cancel_last_cidn(repo, "PO-1001", NOW)
    assert (data / SHIP_FILE).read_bytes() == before and (data / "Factory CIDN출력" / "CIDN_PO-1001.xlsx").exists()


def test_resync_failure_after_documents_is_reported_and_fixed_by_ledger_sync(work, capsys, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)

    def boom(*a, **k):
        raise LedgerError("PO누적.xlsx 가 엑셀에 열려 있습니다. 닫고 다시 하세요")
    monkeypatch.setattr("workroom.cidn.resync_po", boom)
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-CDU-300=6")
    assert code == 0 and "CI · DN 을 만들었습니다" in out and "ledger-sync PO-1001" in out, out
    assert by_part(data)["VTS-CDU-300"].shipped == 0
    monkeypatch.undo()
    code, out = run(capsys, "--repo", str(repo), "ledger-sync", "PO-1001")
    assert code == 0 and out.splitlines()[0].startswith("결과:"), out
    assert (by_part(data)["VTS-CDU-300"].shipped, by_part(data)["VTS-CDU-300"].left) == (D(6), D(4))


# ---- 공장 서류: factory-done · 취소한 회차 다시 처리 ----
def test_factory_done_stops_duplicate_invoice_after_manual_cidn(work, capsys, monkeypatch):
    repo, data = processed(work)
    calls = []
    fake_cidn(monkeypatch, calls, fail={"PO-1001"})                      # 공장 서류로는 만들지 못함 → 확인필요
    pdf, js = ci_json(data, "4")
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert out.splitlines()[0] == "결과: 확인필요"
    monkeypatch.undo()
    fake_excel_cidn(monkeypatch, data)
    run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-CDU-300=4")      # 손으로 만듦
    code, out = run(capsys, "--repo", str(repo), "factory-done", str(js), "--note", "cidn 으로 손으로 만듦")
    assert code == 0 and out.splitlines()[0] == "결과: 손으로 처리함 1건", out
    assert records(data)[-1]["상태"] == "손으로 처리함" and "cidn 으로 손으로 만듦" in records(data)[-1]["사유"]
    code, out = run(capsys, "--repo", str(repo), "factory-pending")
    assert "ci.pdf" not in out
    calls = []
    fake_cidn(monkeypatch, calls)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js))
    assert out.splitlines()[0] == "결과: 건너뜀" and calls == [], out
    assert by_part(data)["VTS-CDU-300"].shipped == D(4)
    _, dn = put_factory(data, "dn.pdf", 종류="DN", 품목=[{"공장품목코드": "ACMEMODEL1-00000001", "수량": "", "출하수량": "4",
                                                          "남은수량": "6"}])
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(dn))   # 같은 번호의 DN 이 나중에 와도 다시 만들지 않는다
    assert calls == [] and "이미 고객 CI · DN 을 만들었습니다" in out, out


def test_factory_done_accepts_pdf_path(work, capsys, monkeypatch):
    repo, data = processed(work)
    pdf, js = ci_json(data, "4")
    code, out = run(capsys, "--repo", str(repo), "factory-done", str(pdf))
    assert code == 0 and out.splitlines()[0] == "결과: 손으로 처리함 1건", out
    rec = records(data)[-1]
    assert (rec["원본파일"], rec["종류"], rec["번호"], rec["상태"]) == ("ci.pdf", "CI", "DN-0001", "손으로 처리함")
    assert "cidn" not in rec["사유"] and "손으로" in rec["사유"]       # 11-20 시험: 친구가 보는 메모에 명령 이름을 쓰지 않는다


def test_cancel_of_factory_round_reopens_its_docs_and_refeeding_remakes(work, capsys, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    pl_calls = []

    def make_pl(repo_, plan, factory, round_no):
        pl_calls.append(round_no)
        out = data / "Factory CIDN출력"
        made = []
        for shipment in plan.shipments:                              # 공장 PL 한 장마다 PL_<PO>_<번호>(24.11)
            stem = f"PL_{plan.po_no}_{shipment.number}"
            for suffix in (".xlsx", ".pdf"):
                (out / (stem + suffix)).write_bytes(b"pl")
            made.append((out / f"{stem}.xlsx", out / f"{stem}.pdf"))
        return made
    monkeypatch.setattr("workroom.factory_docs.make_pl", make_pl)
    _, ci = ci_json(data, "4")
    pkg = [{"짐번호": "1", "길이": "120", "너비": "80", "높이": "60", "부피": "0,576", "순중량": "450,000", "총중량": "520,500"}]
    _, pl = put_factory(data, "pl.pdf", 종류="PL", 날짜="", 공장주문번호="", 품목=[], 짐=pkg,
                        합계={"짐수": "1", "부피": "0,576", "순중량": "450,000", "총중량": "520,500"})
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(ci), str(pl))
    assert out.splitlines()[0] == "결과: 만듦" and pl_calls == [1], out
    assert {r["종류"]: r["회차"] for r in records(data)} == {"CI": "PO-1001:1", "PL": "PO-1001:1"}
    assert by_part(data)["VTS-CDU-300"].shipped == D(4)
    code, out = run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")
    assert code == 0 and "다시" in out and "공장 서류" in out, out
    assert not (data / "Factory CIDN출력" / "PL_PO-1001_DN-0001.xlsx").exists() and not (data / "Factory CIDN출력" / "PL_PO-1001_DN-0001.pdf").exists()
    assert by_part(data)["VTS-CDU-300"].shipped == D(0)
    code, out = run(capsys, "--repo", str(repo), "factory-pending")
    assert "ci.pdf" in out and "pl.pdf" in out and out.strip().splitlines()[-1] == "대기 2건", out
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(ci), str(pl))
    assert out.splitlines()[0] == "결과: 만듦" and pl_calls == [1, 1], out
    assert (data / "Factory CIDN출력" / "PL_PO-1001_DN-0001.xlsx").exists() and by_part(data)["VTS-CDU-300"].shipped == D(4)


def test_cancel_of_manual_round_does_not_reopen_factory_docs(work, capsys, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    _, ci = ci_json(data, "4")
    run(capsys, "--repo", str(repo), "factory-apply", str(ci))
    make_cidn(repo, "PO-1001", {"VTS-MFD-12": D(1)}, LATER)              # 2회차는 손으로
    code, out = run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")
    assert "2회차" in out and "공장 서류" not in out
    assert [r["상태"] for r in records(data)] == ["만듦"]


def test_old_factory_record_without_round_column_is_upgraded(work, capsys, monkeypatch):
    repo, data = processed(work)
    old = "﻿처리일시,원본파일,원본지문,종류,번호,상태,PO번호,사유\r\n2026-11-15 10:00:00,old.pdf," + "e" * 64 + \
          ",CI,N-OLD,만듦,PO-9,옛 기록\r\n"
    (data / FACTORY_RECORD).write_bytes(old.encode("utf-8"))
    calls = []
    fake_cidn(monkeypatch, calls)
    run(capsys, "--repo", str(repo), "factory-apply", str(ci_json(data, "4")[1]))
    rows = read_records(data)
    assert list(rows[0]) == FACTORY_COLUMNS and FACTORY_COLUMNS[-1] == "회차"
    assert (rows[0]["원본파일"], rows[0]["회차"]) == ("old.pdf", "") and rows[1]["회차"] == "PO-1001:1"
    with open(data / FACTORY_RECORD, encoding="utf-8-sig", newline="") as f:
        assert all(len(r) == len(FACTORY_COLUMNS) for r in csv.reader(f))


# ---- 최종 고침 C-6: 늦게 온 PL 은 그 번호의 회차로 적고, 다른 회차 취소가 그 PL 을 지우지 않는다 ----
def test_late_pl_gets_the_round_of_its_number_and_survives_other_round_cancel(work, capsys, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    pl_calls = []

    def make_pl(repo_, plan, factory, round_no):
        pl_calls.append(round_no)
        made = []
        for shipment in plan.shipments:
            stem = f"PL_{plan.po_no}_{shipment.number}"
            for suffix in (".xlsx", ".pdf"):
                (data / "Factory CIDN출력" / (stem + suffix)).write_bytes(b"pl")
            made.append((data / "Factory CIDN출력" / f"{stem}.xlsx", data / "Factory CIDN출력" / f"{stem}.pdf"))
        return made
    monkeypatch.setattr("workroom.factory_docs.make_pl", make_pl)
    run(capsys, "--repo", str(repo), "factory-apply", str(ci_json(data, "4")[1]))                                   # 1회차 DN-0001
    run(capsys, "--repo", str(repo), "factory-apply", str(ci_json(data, "3", name="ci2.pdf", number="DN-0002")[1]))  # 2회차 DN-0002
    pkg = [{"짐번호": "1", "길이": "120", "너비": "80", "높이": "60", "부피": "0,576", "순중량": "450,000", "총중량": "520,500"}]
    _, pl = put_factory(data, "pl.pdf", 종류="PL", 번호="DN-0001", 날짜="", 공장주문번호="", 품목=[], 짐=pkg,
                        합계={"짐수": "1", "부피": "0,576", "순중량": "450,000", "총중량": "520,500"})
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(pl))                                         # DN-0001 의 PL 이 늦게
    assert out.splitlines()[0] == "결과: 만듦" and pl_calls == [1], out
    assert [r["회차"] for r in records(data) if r["종류"] == "PL"] == ["PO-1001:1"]
    code, out = run(capsys, "--repo", str(repo), "cidn-cancel", "PO-1001")                                         # 2회차 취소
    assert code == 0 and "2회차" in out, out
    assert (data / "Factory CIDN출력" / "PL_PO-1001_DN-0001.xlsx").exists() and (data / "Factory CIDN출력" / "PL_PO-1001_DN-0001.pdf").exists()


# ---- 최종 고침 C2-2: 출하기록을 남긴 뒤의 실행기록 쓰기는 실패해도 CI · DN 을 실패로 하지 않는다 ----
def test_run_log_failure_after_shipment_is_only_a_note(work, monkeypatch):  # noqa: F811
    import builtins
    import workroom.cidn as cidn_mod
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    real_open = builtins.open

    def failing_open(file, mode="r", *args, **kwargs):
        if str(file).endswith(cidn_mod.RUN_LOG) and "a" in mode:
            raise PermissionError(13, "다른 프로그램이 쓰는 중", str(file))
        return real_open(file, mode, *args, **kwargs)
    monkeypatch.setattr(builtins, "open", failing_open)
    result = make_cidn(repo, "PO-1001", None, NOW)
    monkeypatch.setattr(builtins, "open", real_open)
    assert result.round_no == 1 and result.xlsx.exists() and result.pdf.exists()
    assert any("실행기록" in n for n in result.notes), result.notes
    with open(data / SHIP_FILE, encoding="utf-8-sig", newline="") as f:
        rounds = {r["회차"] for r in csv.DictReader(f)}
    assert rounds == {"1"}
    assert all(r.left == 0 for r in by_part(data).values())        # PO누적도 출하기록대로 맞춤
