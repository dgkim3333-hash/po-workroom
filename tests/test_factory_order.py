"""공장 PO 번호를 주문 넣은 직후 PO누적에 적어 두기(factory-order) → 그 번호의 공장 서류는 묻지 않고 그 PO 로(설계 25.10)."""
from decimal import Decimal

import pytest

from tests.test_cli import run
from tests.test_factory_docs import fake_cidn, records
from tests.test_factory_match_apply import A, B, C, D, FOUR, ci, po, two_pos  # noqa: F401  (po 는 시험 도구)
from tests.test_process import NOW as PO_NOW, put_po, work  # noqa: F401
from workroom.factory_codes import FACTORY_FILE, load_factory
from workroom.po_ledger import LedgerError, read_ledger, set_factory_order
from workroom.process import process_one


def orders(data, po_no="PO-1001"):
    return [row.factory_order for row in read_ledger(data) if row.po_no == po_no]


def test_factory_order_is_written_on_every_line_of_the_po(po, capsys):
    repo, data = po
    code, out = run(capsys, "--repo", str(repo), "factory-order", "PO-1001", " 140000000001 ")
    assert code == 0 and out.strip() == "PO누적.xlsx 에 넣었습니다: PO PO-1001 의 공장 PO 번호 = 140000000001 (4줄)"
    assert orders(data) == ["140000000001"] * 4
    assert list((data / "백업").glob("PO누적_*.xlsx"))                              # 고치기 전 사본
    code, out = run(capsys, "--repo", str(repo), "factory-order", "PO-1001", "140000000001")
    assert code == 0 and "이미 공장 PO 번호 140000000001 가 적혀 있습니다" in out


def test_factory_order_never_overwrites_or_reuses_a_number(work, capsys):
    repo, data = work
    two_pos(repo, data)
    assert "넣었습니다" in set_factory_order(data, PO_NOW, "PO-A", "ORD-1")
    with pytest.raises(LedgerError, match="이미 다른 공장 PO 번호\\(ORD-1\\)"):
        set_factory_order(data, PO_NOW, "PO-A", "ORD-2")
    with pytest.raises(LedgerError, match="이미 PO PO-A 에 적혀 있습니다"):
        set_factory_order(data, PO_NOW, "PO-B", "ord-1")                            # 대소문자만 다른 같은 번호
    assert orders(data, "PO-A") == ["ORD-1"] * 3 and orders(data, "PO-B") == [""]
    code, out = run(capsys, "--repo", str(repo), "factory-order", "PO-B", "ORD-1")
    assert code == 1 and "적지 않았습니다" in out


def test_factory_order_needs_a_known_po_and_a_sane_number(work, capsys):
    repo, data = work
    two_pos(repo, data)
    code, out = run(capsys, "--repo", str(repo), "factory-order", "PO-Z", "ORD-1")
    assert code == 1 and "PO PO-Z 가 PO누적.xlsx 에 없습니다" in out
    code, out = run(capsys, "--repo", str(repo), "factory-order", "poa", "ORD-1")
    assert code == 1 and "비슷한 PO번호: PO-A" in out and orders(data, "PO-A") == [""] * 3     # 대신 고르지 않는다
    for bad in ("", "12", "주문번호", "140000 000001", "1" * 41):
        with pytest.raises(LedgerError, match="모양이 이상합니다"):
            set_factory_order(data, PO_NOW, "PO-A", bad)


def test_shipment_with_the_written_order_number_is_made_without_asking(po, capsys, monkeypatch):
    repo, data = po
    run(capsys, "--repo", str(repo), "factory-order", "PO-1001", "ACME-ORD-7")
    calls = []
    fake_cidn(monkeypatch, calls)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, FOUR))        # --po 도 --match 도 없다
    assert code == 0 and out.splitlines()[0] == "결과: 만듦", out
    assert calls == [("PO-1001", {"VTS-CDU-300": Decimal(10), "VTS-MFD-12": Decimal(4), "VTS-QD-DN25": Decimal(6),
                                  "VTS-SENS-LEAK": Decimal(1)})]
    assert "공장 PO 번호 ACME-ORD-7 가 PO PO-1001 에 적혀 있어 확인 없이 그 PO 로 만듭니다" in out and "제안:" not in out
    assert "공장코드표에 4개를 넣었습니다(수량)" in out
    assert load_factory(data / FACTORY_FILE)["vts-cdu-300"].factory == A
    assert [r["상태"] for r in records(data)] == ["만듦"]


def test_written_order_number_picks_the_po_even_when_another_po_fits_too(work, capsys, monkeypatch):
    repo, data = work
    from datetime import date
    from workroom.po_ledger import OPEN, LedgerRow, update_ledger
    mk = lambda name: LedgerRow(name, "ACME", date(2026, 11, 3), 1, "VTS-CDU-300", "", "", Decimal(6), Decimal(0), Decimal(6), "", "", "", "", OPEN)   # noqa: E731
    update_ledger(data, PO_NOW, lambda old: old + [mk("PO-A"), mk("PO-B")])
    run(capsys, "--repo", str(repo), "factory-order", "PO-B", "ACME-ORD-7")
    calls = []
    fake_cidn(monkeypatch, calls)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, [(A, "6", "")]))
    assert out.splitlines()[0] == "결과: 만듦" and calls == [("PO-B", {"VTS-CDU-300": Decimal(6)})], out


def test_same_quantity_lines_fully_shipped_are_made_without_asking_but_not_learned(work, capsys, monkeypatch):
    repo, data = work
    two = [{"파트넘버": "VTS-CDU-300", "품명": "Coolant unit", "수량": "12", "단가": "9,700", "금액": "116,400"},
           {"파트넘버": "VTS-MFD-12", "품명": "Manifold", "수량": "12", "단가": "1,850", "금액": "22,200"}]
    assert process_one(repo, put_po(data, 품목=two, PO합계="138,600")[1], PO_NOW).status == "성공"
    run(capsys, "--repo", str(repo), "factory-order", "PO-1001", "ACME-ORD-7")
    calls = []
    fake_cidn(monkeypatch, calls)
    js = ci(data, [(A, "12", ""), (B, "12", "")], prices={A: "8.015,97", B: "2.461,07"})
    code, out = run(capsys, "--repo", str(repo), "factory-apply", js)
    assert out.splitlines()[0] == "결과: 만듦" and calls == [("PO-1001", {"VTS-CDU-300": Decimal(12), "VTS-MFD-12": Decimal(12)})], out
    assert "공장코드표에" not in out                                                # 단가 순서는 짐작 — 확인받지 않았으니 배우지 않는다
    assert "vts-cdu-300" not in load_factory(data / FACTORY_FILE)


def test_order_number_alone_does_not_decide_ambiguous_lines(work, capsys, monkeypatch):
    """어느 PO 인지는 확실해도, 줄 짝이 고객 서류를 바꿀 수 있으면 묻는다."""
    repo, data = work
    two_pos(repo, data)                                                         # PO-A: 남은 8 · 4 · 5
    run(capsys, "--repo", str(repo), "factory-order", "PO-A", "ORD-A")
    calls = []
    fake_cidn(monkeypatch, calls)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, [(A, "4", "")], order="ORD-A"))
    assert out.splitlines()[0] == "결과: 확인필요" and calls == []                # 4개는 8개 줄의 일부일 수도, 4개 줄 전부일 수도 있다
    assert "같은 공장 PO 번호가 이 PO 에 적혀 있음" in out and "수량(남은 수량과 같음)" in out
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, [(B, "2", ""), (C, "2", "")], name="c2.pdf",
                                                                    number="DN-0002", order="ORD-A"))
    assert out.splitlines()[0] == "결과: 확인필요" and "줄을 정해야 함" in out and calls == []


def test_wrong_number_written_means_no_silent_match(po, capsys, monkeypatch):
    repo, data = po
    run(capsys, "--repo", str(repo), "factory-order", "PO-1001", "OTHER-ORDER")
    calls = []
    fake_cidn(monkeypatch, calls)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, FOUR))        # 서류의 번호는 ACME-ORD-7
    assert out.splitlines()[0] == "결과: 확인필요" and "후보 없음" in out and calls == []


def test_written_order_number_does_not_override_a_line_the_user_picked_wrongly(po, capsys, monkeypatch):
    """번호가 맞아도, 사용자가 들어갈 수 없는 줄을 정했으면 묻지 않고 만들지 않는다."""
    repo, data = po
    run(capsys, "--repo", str(repo), "factory-order", "PO-1001", "ACME-ORD-7")
    calls = []
    fake_cidn(monkeypatch, calls)
    code, out = run(capsys, "--repo", str(repo), "factory-apply", ci(data, FOUR), "--pair", f"{A}=9")
    assert out.splitlines()[0] == "결과: 확인필요" and calls == [] and "들어갈 수 없습니다" in out
