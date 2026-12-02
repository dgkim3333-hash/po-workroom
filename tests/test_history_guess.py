"""공장 CI 를 T&C 이력만으로 추정해 맞추기(설계 「T&C 이력으로 추정」 2026-12-02). 가짜 ACME 자료만 쓴다.

공장코드표에 그 공장코드가 없고 PO누적에도 그 PO 가 없을 때: T&C 이력에서 품목 수 · 수량이 꼭 같은 PO 를 후보로 낸다.
"""
from datetime import date, datetime
from decimal import Decimal

import pytest

from tests.test_cli import run
from tests.test_factory_docs import fake_cidn, put_codes, put_factory
from tests.test_process import work  # noqa: F401  (pytest fixture)
from tests.test_tc_history import HEAD, put_history
from workroom.factory_codes import FACTORY_FILE, add_codes, load_factory, unconfirmed_rows
from workroom.po_ledger import read_ledger
from workroom.records import po_key
from workroom.tc_history import HistoryLine, HistoryPo, guess_candidates

NOW = datetime(2026, 12, 2, 17, 0, 0)
D = Decimal


def po(no, day, *lines, customer="ACME"):
    return HistoryPo(no, customer, day, "", "", "T&C", 2, [HistoryLine(part, "", D(qty), D(1000)) for part, qty in lines])


POS = [po("PO-A", date(2026, 3, 1), ("0120A001", 10), ("0120A002", 4)),
       po("PO-B", date(2026, 2, 1), ("0120A003", 4), ("0120A004", 10)),          # 수량 묶음이 같다(차례만 다름)
       po("PO-C", date(2026, 3, 9), ("0120A001", 10), ("0120A002", 4)),          # 공장 주문일보다 뒤
       po("PO-D", None, ("0120A005", 10), ("0120A006", 4)),                       # 날짜 모름
       po("PO-E", date(2026, 3, 2), ("0120A001", 12), ("0120A002", 4)),          # 수량이 넉넉하기만 하다(일부 출하일 수 있음)
       po("PO-F", date(2026, 3, 3), ("0120A001", 10), ("0120A002", 4), ("0120A007", 1)),   # 품목이 하나 더
       po("PO-G", date(2026, 3, 4), ("0120A001", 10))]                            # 품목이 하나 모자람
LINES = {"ACMEA-00000001": D(10), "ACMEB-00000002": D(4)}


def names(found):
    return [p.po_no for p in found]


def test_only_pos_with_exactly_the_same_quantities_are_guessed_nearest_date_first():
    found = guess_candidates(POS, LINES, {}, "2026-03-05", set())
    assert names(found) == ["PO-A", "PO-B", "PO-D"]         # 공장 주문일에 가까운 앞 날짜부터, 날짜 모르는 PO 는 뒤


def test_without_an_order_date_every_dated_po_stays_and_the_newest_comes_first():
    assert names(guess_candidates(POS, LINES, {}, "", set())) == ["PO-C", "PO-A", "PO-B", "PO-D"]


def test_a_po_already_in_the_ledger_is_not_guessed():
    assert names(guess_candidates(POS, LINES, {}, "2026-03-05", {po_key("po a")})) == ["PO-B", "PO-D"]


def test_what_the_code_table_already_knows_must_agree():
    known = {"ACMEB-00000002": ("0120A004",)}                # 표에 있는 코드: 4대짜리가 0120A004 라고 한다
    assert names(guess_candidates(POS, LINES, known, "2026-03-05", set())) == []         # PO-B 의 0120A004 는 10대다
    known = {"ACMEA-00000001": ("PCT-0120A004", "0120A999")}                             # 하나만 맞으면 된다 · 앞 접두사는 무시
    assert names(guess_candidates(POS, LINES, known, "2026-03-05", set())) == ["PO-B"]


def test_the_same_factory_code_on_two_lines_was_already_added_up():
    assert names(guess_candidates([po("PO-H", date(2026, 3, 1), ("0120A001", 14))], {"ACMEA-00000001": D(14)}, {}, "", set())) == ["PO-H"]


# ---- 명령 ----
def rows_for(*pos_rows):
    out = [HEAD]
    for day, no, items in pos_rows:
        first = True
        for part, qty in items:
            out.append(["", day if first else None, "ACME" if first else None, no if first else None, "THERMAL", None, part, "",
                        9700 * qty, 0.03, None, None, qty, None, "에이씨엠이 시험센터" if first else None, "OPF-1" if first else None, None, None])
            first = False
    return out


def two_item_ci(data, order_day="2026-04-01", codes=("ACMEX-00000011", "ACMEY-00000022"), qtys=("10", "4")):
    return put_factory(data, "ci_guess.pdf", 번호="DN-0077", 공장주문일=order_day,
                       품목=[{"공장품목코드": code, "수량": qty, "출하수량": "", "남은수량": ""} for code, qty in zip(codes, qtys)])


def test_history_find_guesses_when_the_factory_codes_are_not_in_the_table(work, capsys):  # noqa: F811
    repo, data = work
    put_codes(data)
    put_history(data, rows_for((datetime(2026, 3, 26), "ACME-PO-77", [("VTS-CDU-300", 10), ("VTS-MFD-12", 4)]),
                               (datetime(2026, 2, 2), "ACME-PO-55", [("VTS-QD-DN25", 4), ("VTS-CDU-300", 10)]),
                               (datetime(2026, 4, 9), "ACME-PO-99", [("VTS-CDU-300", 10), ("VTS-MFD-12", 4)]),      # 공장 주문일 뒤
                               (datetime(2026, 3, 1), "ACME-PO-44", [("VTS-CDU-300", 12), ("VTS-MFD-12", 4)])))     # 수량이 다름
    _, js = two_item_ci(data)
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert code == 0, out
    lines = out.splitlines()
    assert any(line.startswith("공장코드표에 없는 공장코드: ACMEX-00000011, ACMEY-00000022") and "추정" in line for line in lines), out
    assert any(line.startswith("추정: ") and "품목 2가지" in line and "수량 10, 4" in line and "공장 주문일 2026-04-01" in line for line in lines), out
    guessed = [line for line in lines if line.startswith("추정 후보 ")]
    assert [line.split(" | ")[0] for line in guessed] == ["추정 후보 1: ACME-PO-77", "추정 후보 2: ACME-PO-55"], out
    assert "ACME | 2026-03-26 | 에이씨엠이 시험센터 | OPF-1 | 품목 VTS-CDU-300×10, VTS-MFD-12×4" in guessed[0]
    assert "수량이 같은 PO 가 1건 더 있습니다" in out
    assert "ACME-PO-44" not in out and "뒤에 받은 PO 라 뺐습니다: ACME-PO-99(2026-04-09)" in out       # 날짜로 뺀 것은 까닭과 함께 알린다
    assert not any(line.startswith("후보: ") for line in lines)


def test_history_find_says_so_when_nothing_has_exactly_these_quantities(work, capsys):  # noqa: F811
    repo, data = work
    put_history(data, rows_for((datetime(2026, 3, 1), "ACME-PO-44", [("VTS-CDU-300", 12), ("VTS-MFD-12", 4)])))
    _, js = two_item_ci(data)
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert code == 0 and "추정 후보 없음" in out and "PO번호를 알려 주세요" in out and "추정 후보 1" not in out, out


def test_history_find_is_unchanged_when_every_code_is_in_the_table(work, capsys):  # noqa: F811
    from tests.test_factory_docs import ci_json
    repo, data = work
    put_history(data)
    put_codes(data)
    _, js = ci_json(data, "6")
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert "후보: ACME-PO-77 | ACME | 2026-03-26 | 에이씨엠이 시험센터 | OPF-0001" in out and "추정" not in out


def test_guess_then_register_then_match_makes_the_documents_and_learns_the_sure_pairs(work, capsys, monkeypatch):  # noqa: F811
    repo, data = work
    put_history(data, rows_for((datetime(2026, 3, 26), "ACME-PO-77", [("VTS-CDU-300", 10), ("VTS-MFD-12", 4)])))
    calls = []
    fake_cidn(monkeypatch, calls)
    _, js = two_item_ci(data)
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert "추정 후보 1: ACME-PO-77" in out and "더 있습니다" not in out
    code, out = run(capsys, "--repo", str(repo), "history-register", "ACME-PO-77")
    assert code == 0 and out.startswith("결과: 등록"), out
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js), "--po", "ACME-PO-77", "--match")
    assert code == 0 and out.splitlines()[0] == "결과: 만듦", out
    assert calls == [("ACME-PO-77", {"VTS-CDU-300": D(10), "VTS-MFD-12": D(4)})]
    table = load_factory(data / FACTORY_FILE)
    assert table["vts-cdu-300"].factory == "ACMEX-00000011" and table["vts-mfd-12"].factory == "ACMEY-00000022"
    assert {row[0] for row in unconfirmed_rows(data / FACTORY_FILE)} >= {"VTS-CDU-300", "VTS-MFD-12"}      # 「확인 필요」로 남는다
    assert {r.status for r in read_ledger(data) if r.po_no == "ACME-PO-77"} == {"출하 완료"}


def test_items_with_the_same_quantity_are_not_learned(work, capsys, monkeypatch):  # noqa: F811
    repo, data = work
    put_history(data, rows_for((datetime(2026, 3, 26), "ACME-PO-77", [("VTS-CDU-300", 5), ("VTS-MFD-12", 5)])))
    fake_cidn(monkeypatch, [])
    _, js = two_item_ci(data, qtys=("5", "5"))
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert "추정 후보 1: ACME-PO-77" in out
    run(capsys, "--repo", str(repo), "history-register", "ACME-PO-77")
    code, out = run(capsys, "--repo", str(repo), "factory-apply", str(js), "--po", "ACME-PO-77", "--match")
    assert "Traceback" not in out
    table = load_factory(data / FACTORY_FILE)
    assert "vts-cdu-300" not in table and "vts-mfd-12" not in table, out       # 어느 것이 짝인지 모르면 표에 넣지 않는다


def test_without_an_order_date_the_shipping_date_rules_out_later_pos(work, capsys):  # noqa: F811
    """대표 PC 자료에서 나온 것: 공장 주문일이 없는 서류에 출하(8월)보다 뒤(10월)에 받은 PO 가 추정 후보로 나왔다."""
    repo, data = work
    put_history(data, rows_for((datetime(2026, 3, 26), "ACME-PO-77", [("VTS-CDU-300", 10), ("VTS-MFD-12", 4)]),
                               (datetime(2026, 10, 30), "ACME-PO-99", [("VTS-QD-DN25", 10), ("VTS-CDU-300", 4)])))
    _, js = put_factory(data, "ci_guess.pdf", 번호="DN-0077", 날짜="2026-08-10",
                        품목=[{"공장품목코드": "ACMEX-00000011", "수량": "10", "출하수량": "", "남은수량": ""},
                              {"공장품목코드": "ACMEY-00000022", "수량": "4", "출하수량": "", "남은수량": ""}])
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert "공장 주문일 모름 · 출하일 2026-08-10" in out, out
    assert "추정 후보 1: ACME-PO-77" in out and "추정 후보 2" not in out and "더 있습니다" not in out
    assert "출하일(2026-08-10)보다 뒤에 받은 PO 라 뺐습니다: ACME-PO-99(2026-10-30)" in out
