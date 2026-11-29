"""공장 서류를 공장코드표 없이 PO 에 맞추기(설계 25절) — 단서로 후보 찾기 · 줄 짝짓기. 계산만 시험한다."""
from datetime import date
from decimal import Decimal

from workroom.factory_match import HOW_ANY, HOW_PICK, HOW_PRICE, HOW_QTY, HOW_WHOLE, Unknown, propose
from workroom.po_ledger import OPEN, LedgerRow

D = Decimal


def row(po="PO-1", line=1, part="01230001", left="12", factory="", order="", day=date(2026, 3, 25)):
    return LedgerRow(po, "ACME", day, line, part, factory, "", D(left), D(0), D(left), "", order, "", "", OPEN)


def unknown(code="ACMEMODEL1-00000001", qty="12", price=None, spec=""):
    return Unknown(code, D(qty), spec, D(price) if price is not None else None)


def test_one_po_fits_and_quantities_decide_the_lines():
    ledger = [row(line=1, part="01230001", left="12"), row(line=2, part="01230002", left="3")]
    found = propose([unknown("ACMEA-00000001", "3"), unknown("ACMEB-00000002", "12")], ledger, order_date="2026-03-30")
    assert [c.po_no for c in found] == ["PO-1"]
    one = found[0]
    assert [(p.code, p.line, p.part, p.how) for p in one.pairs] == [("ACMEA-00000001", 2, "01230002", HOW_QTY),
                                                                   ("ACMEB-00000002", 1, "01230001", HOW_QTY)]
    assert one.problem == "" and len(one.learn) == 2
    assert "품목 2가지" in one.why and any("2026-03-30" in w and "2026-03-25" in w for w in one.why)


def test_item_count_must_match_unless_the_user_chose_the_po():
    ledger = [row(line=1, left="12"), row(line=2, part="01230002", left="12"), row(line=3, part="01230003", left="5")]
    assert propose([unknown("ACMEA-00000001", "5")], ledger) == []            # 3줄짜리 PO 에 품목 1가지 — 제안하지 않는다
    picked = propose([unknown("ACMEA-00000001", "5")], ledger, chosen="PO-1")
    # 사용자가 PO 를 정했으면 줄을 찾는다. 12개 남은 줄에도 들어가므로 「수량」이 아니라 「남은 수량과 같음」(짐작)으로 적는다
    assert [(p.line, p.how) for p in picked[0].pairs] == [(3, HOW_WHOLE)] and picked[0].learn


def test_shipped_quantity_must_fit_the_remaining_quantity():
    ledger = [row(line=1, left="4")]
    assert propose([unknown(qty="5")], ledger) == []
    assert propose([unknown(qty="4")], ledger)[0].pairs[0].left == D(4)
    assert propose([unknown(qty="1")], ledger)[0].pairs[0].how == HOW_QTY     # 나눠 출하


def test_factory_order_date_before_the_po_date_is_not_a_candidate():
    ledger = [row(day=date(2026, 3, 25))]
    assert propose([unknown()], ledger, order_date="2026-03-24") == []
    assert len(propose([unknown()], ledger, order_date="2026-03-25")) == 1
    assert len(propose([unknown()], ledger)) == 1                              # 날짜를 모르면 날짜 단서 없이


def test_two_pos_fit_and_the_nearer_po_date_comes_first():
    ledger = [row(po="PO-A-OLD", day=date(2026, 1, 10)), row(po="PO-Z-NEW", day=date(2026, 3, 25))]
    found = propose([unknown()], ledger, order_date="2026-03-30")
    assert [c.po_no for c in found] == ["PO-Z-NEW", "PO-A-OLD"]                # 이름 순서가 아니라 발주일이 가까운 순서


def test_po_with_another_factory_order_is_skipped_and_same_order_wins():
    ledger = [row(po="PO-A", order="ORD-9"), row(po="PO-B"), row(po="PO-C", order="ORD-1")]
    found = propose([unknown()], ledger, factory_order="ORD-1")
    assert [c.po_no for c in found] == ["PO-C"] and found[0].by_order
    assert [c.po_no for c in propose([unknown()], [row(po="PO-A", order="ORD-9"), row(po="PO-B")], factory_order="ORD-1")] == ["PO-B"]


def test_lines_that_already_have_a_factory_code_are_not_offered():
    ledger = [row(line=1, factory="ACMEKNOWN-00000009"), row(line=2, part="01230002")]
    found = propose([unknown()], ledger)
    assert [p.line for p in found[0].pairs] == [2]


def test_same_quantity_lines_are_paired_by_price_order():
    ledger = [row(line=1, part="01230001", left="12"), row(line=2, part="01230002", left="12")]
    items = [unknown("ACMEFAN-00000002", "12", price="2461.07"), unknown("ACMEBODY-00000001", "12", price="8015.97")]
    prices = lambda po: {1: D("19040000"), 2: D("6350000")}                   # noqa: E731
    one = propose(items, ledger, prices=prices)[0]
    assert {p.code: (p.line, p.how) for p in one.pairs} == {"ACMEBODY-00000001": (1, HOW_PRICE), "ACMEFAN-00000002": (2, HOW_PRICE)}
    assert one.problem == "" and len(one.learn) == 2


def test_same_quantity_lines_without_prices_can_be_made_but_not_learned():
    ledger = [row(line=1, left="12"), row(line=2, part="01230002", left="12")]
    one = propose([unknown("ACMEA-00000001"), unknown("ACMEB-00000002")], ledger)[0]
    assert [p.how for p in one.pairs] == [HOW_ANY, HOW_ANY] and one.problem == "" and one.learn == []
    assert sorted(p.line for p in one.pairs) == [1, 2]
    tie = propose([unknown("ACMEA-00000001", price="5"), unknown("ACMEB-00000002", price="5")], ledger,
                  prices=lambda po: {1: D(9), 2: D(8)})[0]
    assert [p.how for p in tie.pairs] == [HOW_ANY, HOW_ANY]                    # 단가가 같으면 순서로 가르지 않는다


def test_same_quantity_lines_partly_shipped_need_the_user_to_pick():
    ledger = [row(line=1, left="12"), row(line=2, part="01230002", left="12")]
    one = propose([unknown("ACMEA-00000001", "4"), unknown("ACMEB-00000002", "4")], ledger)[0]
    assert "가릴 수 없는 품목" in one.problem and one.learn == []
    picked = propose([unknown("ACMEA-00000001", "4"), unknown("ACMEB-00000002", "4")], ledger,
                     picks={"ACMEA-00000001": 2, "ACMEB-00000002": 1})[0]
    assert {p.code: (p.line, p.how) for p in picked.pairs} == {"ACMEA-00000001": (2, HOW_PICK), "ACMEB-00000002": (1, HOW_PICK)}
    assert picked.problem == "" and len(picked.learn) == 2


def test_only_pos_and_taken_lines_narrow_the_search():
    ledger = [row(po="PO-A", line=1), row(po="PO-A", line=2, part="01230002"), row(po="PO-B", line=1)]
    found = propose([unknown()], ledger, only_pos={"PO-A"}, taken={("PO-A", 1)})
    assert [(c.po_no, c.pairs[0].line) for c in found] == [("PO-A", 2)]


def test_nothing_fits():
    assert propose([unknown()], []) == []
    assert propose([unknown()], [row(left="0")]) == []


# ---- 검토(11-29)에서 나온 것 ----
def test_user_pick_beats_the_whole_quantity_guess():
    ledger = [row(line=1, left="12"), row(line=2, part="01230002", left="5")]
    guess = propose([unknown(qty="5")], ledger, chosen="PO-1")[0]
    assert [(p.line, p.how) for p in guess.pairs] == [(2, HOW_WHOLE)]
    picked = propose([unknown(qty="5")], ledger, chosen="PO-1", picks={"ACMEMODEL1-00000001": 1})[0]
    assert [(p.line, p.how) for p in picked.pairs] == [(1, HOW_PICK)] and picked.problem == ""     # 12개 줄의 나눠 출하


def test_pick_that_cannot_fit_is_a_problem_not_silently_replaced():
    ledger = [row(line=1, left="12"), row(line=2, part="01230002", left="12")]
    items = [unknown("ACMEA-00000001", price="9"), unknown("ACMEB-00000002", price="5")]
    prices = lambda po: {1: D(100), 2: D(50)}                                  # noqa: E731
    no_line = propose(items, ledger, prices=prices, picks={"ACMEA-00000001": 7})[0]
    assert "ACMEA-00000001=7" in no_line.problem and no_line.learn == []
    too_big = propose([unknown(qty="12")], [row(line=1, left="4"), row(line=2, part="01230002", left="12")], chosen="PO-1",
                      picks={"ACMEMODEL1-00000001": 1})[0]
    assert "들어갈 수 없습니다" in too_big.problem
    both_same = propose(items, ledger, picks={"ACMEA-00000001": 1, "ACMEB-00000002": 1})[0]
    assert both_same.problem                                                   # 두 품목을 한 줄에 넣을 수 없다


def test_many_same_quantity_items_are_never_called_certain():
    """방법이 수천 가지여도(품목 8가지 · 남은 1인 줄 8개) 하나로 정해졌다고 하지 않는다."""
    ledger = [row(line=n, part=f"0123000{n}", left="1") for n in range(1, 9)]
    items = [unknown(f"ACME{n}-0000000{n}", "1") for n in range(1, 9)]
    one = propose(items, ledger)[0]
    assert {p.how for p in one.pairs} == {HOW_ANY} and one.learn == [] and one.problem == ""
    assert sorted(p.line for p in one.pairs) == list(range(1, 9))
    priced = propose([unknown(f"ACME{n}-0000000{n}", "1", price=str(n)) for n in range(1, 9)], ledger,
                     prices=lambda po: {n: D(n * 10) for n in range(1, 9)})[0]
    assert {p.how for p in priced.pairs} == {HOW_PRICE}
    assert {p.code[4]: p.line for p in priced.pairs} == {str(n): n for n in range(1, 9)}     # 싼 것끼리 · 비싼 것끼리


def test_an_order_already_written_on_another_po_is_not_moved_to_the_chosen_po():
    ledger = [row(po="PO-A"), row(po="PO-B", order="ORD-1")]
    assert propose([unknown()], ledger, factory_order="ORD-1", chosen="PO-A") == []
    assert [c.po_no for c in propose([unknown()], ledger, factory_order="ORD-1", chosen="PO-B")] == ["PO-B"]


def test_one_pick_can_settle_the_other_line():
    ledger = [row(line=1, left="12"), row(line=2, part="01230002", left="12")]
    one = propose([unknown("ACMEA-00000001", "4"), unknown("ACMEB-00000002", "4")], ledger, picks={"ACMEA-00000001": 2})[0]
    assert {p.code: (p.line, p.how) for p in one.pairs} == {"ACMEA-00000001": (2, HOW_PICK), "ACMEB-00000002": (1, HOW_QTY)}
    assert one.problem == ""


def test_candidate_that_cannot_be_made_teaches_nothing():
    """무작위 대조(11-29)에서 나온 것: 줄을 정해야 하는 후보에 수량으로 정해진 짝이 섞여 있어도 배울 짝은 없다."""
    ledger = [row(line=1, left="12"), row(line=2, part="01230002", left="12"), row(line=3, part="01230003", left="1")]
    one = propose([unknown("ACMEA-00000001", "4"), unknown("ACMEB-00000002", "4"), unknown("ACMEC-00000003", "1")], ledger)[0]
    assert one.problem and HOW_QTY in {p.how for p in one.pairs} and one.learn == []
