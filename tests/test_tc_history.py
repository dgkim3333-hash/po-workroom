"""T&C이력 폴더로 예전 PO 찾기 · 등록(설계 24.10). 가짜 ACME 자료만 쓴다."""
import json
import os
import time
from datetime import datetime
from decimal import Decimal

import openpyxl
import pytest

from tests.test_cli import run
from tests.test_factory_docs import ci_json, put_codes
from tests.test_process import work  # noqa: F401  (pytest fixture)
from workroom.cidn import load_po_extraction
from workroom.factory_codes import FACTORY_FILE, load_factory
from workroom.factory_docs import group_docs, load_factory_doc, plan_customer_docs
from workroom.po_ledger import read_ledger
from workroom.records import latest_by_fingerprint
from workroom.tc_history import (
    HISTORY_DIR, HistoryError, find_candidates, latest_history_file, read_history, register_po,
)

NOW = datetime(2026, 11, 17, 9, 0, 0)
HEAD = [0.0006921, "YYYYMMDD", "Customer Name", "Customer PO Num", "FS Category", "Line Num", "ITEM CODE", "Item Description",
        "Revenue Base Amt(KRW)", "T&C", "T&C reclass", "INPUT", "q'ty", "PER UNIT", "PJT/USD", "eOPF", "OSC(If applicable)", "SALES"]


def history_rows():
    return [
        HEAD,
        ["", datetime(2026, 3, 26), "ACME", "ACME-PO-77", "THERMAL", None, "VTS-CDU-300", "", 97000, 0.03, None, None, 10, None,
         "에이씨엠이 시험센터", "OPF-0001", None, "KIM"],
        ["", None, None, None, "THERMAL", None, "VTS-MFD-12", "Manifold", 7400, 0.02, None, None, 4, None, None, None, None, None],
        ["", None, None, "TOTAL(KRW)", None, None, None, None, 104400, None, None, None, None, None, None, None, None, None],
        ["", datetime(2026, 4, 2), "ACME", "ACME-PO-88", "THERMAL", None, "VTS-CDU-300", "", 29100, 0.03, None, None, 3, None,
         None, None, None, None],
        ["", datetime(2026, 4, 9), "ACME", "ACME-PO-99", "THERMAL", None, "VTS-QD-DN25", "", 1000, 0.03, None, None, 3, None,
         None, None, None, None],
    ]


def put_history(data, rows=None, name="T&C.xlsx"):
    folder = data / HISTORY_DIR
    folder.mkdir(exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "T&C(202603~)"
    for row in rows or history_rows():
        ws.append(row)
    path = folder / name
    wb.save(path)
    return path


def test_init_makes_history_folder(work):  # noqa: F811
    _, data = work
    assert (data / HISTORY_DIR).is_dir() and HISTORY_DIR == "T&C이력"


def test_latest_history_file_is_newest_xlsx_and_skips_lock_file(work):  # noqa: F811
    _, data = work
    assert latest_history_file(data) is None
    old = put_history(data, name="T&C_옛날.xlsx")
    os.utime(old, (time.time() - 3600, time.time() - 3600))
    new = put_history(data, name="T&C.xlsx")
    (data / HISTORY_DIR / "~$T&C.xlsx").write_bytes(b"lock")
    assert latest_history_file(data) == new


def test_read_history_groups_follow_up_rows_under_the_po(work):  # noqa: F811
    _, data = work
    pos = read_history(put_history(data))
    assert [p.po_no for p in pos] == ["ACME-PO-77", "ACME-PO-88", "ACME-PO-99"]
    first = pos[0]
    assert first.customer == "ACME" and str(first.date) == "2026-03-26" and first.site == "에이씨엠이 시험센터"
    assert first.eopf == "OPF-0001"
    assert [(l.part, l.qty, l.amount, l.desc) for l in first.lines] == [
        ("VTS-CDU-300", Decimal(10), Decimal(97000), ""), ("VTS-MFD-12", Decimal(4), Decimal(7400), "Manifold")]


def test_find_candidates_needs_every_item_and_enough_quantity(work):  # noqa: F811
    _, data = work
    pos = read_history(put_history(data))
    assert [p.po_no for p in find_candidates(pos, {"VTS-CDU-300": Decimal(6)}, set())] == ["ACME-PO-77"]
    assert [p.po_no for p in find_candidates(pos, {"VTS-CDU-300": Decimal(2)}, set())] == ["ACME-PO-77", "ACME-PO-88"]
    assert find_candidates(pos, {"VTS-CDU-300": Decimal(2), "VTS-QD-DN25": Decimal(1)}, set()) == []
    assert [p.po_no for p in find_candidates(pos, {"VTS-CDU-300": Decimal(2)}, {"acmepo77"})] == ["ACME-PO-88"]   # 이미 등록됨


def test_register_po_writes_ledger_record_and_extraction(work):  # noqa: F811
    _, data = work
    put_history(data)
    put_codes(data)
    message = register_po(data, "ACME-PO-77", NOW)
    assert "ACME-PO-77" in message and "T&C 묶음" in message
    rows = [r for r in read_ledger(data) if r.po_no == "ACME-PO-77"]
    assert [(r.part, r.ordered, r.left, r.customer, r.factory) for r in rows] == [
        ("VTS-CDU-300", Decimal(10), Decimal(10), "ACME", "ACMEMODEL1-00000001"),
        ("VTS-MFD-12", Decimal(4), Decimal(4), "ACME", "ACMEMODEL2-00000002")]
    ex = load_po_extraction(data, "ACME-PO-77")
    assert [(l.part, l.qty, l.price, l.amount) for l in ex.lines] == [
        ("VTS-CDU-300", Decimal(10), Decimal(9700), Decimal(97000)), ("VTS-MFD-12", Decimal(4), Decimal(1850), Decimal(7400))]
    assert ex.customer == "ACME" and ex.total == Decimal(104400) and ex.extra["현장"] == "에이씨엠이 시험센터"
    assert any(r.get("PO번호") == "ACME-PO-77" and r.get("상태") == "성공" for r in latest_by_fingerprint(data).values())
    assert not list((data / "T&C출력").glob("*.xlsx")) and not list((data / "키인파일출력").glob("*.xlsx"))


def test_register_po_refuses_duplicates_and_uneven_prices(work):  # noqa: F811
    _, data = work
    put_history(data)
    put_codes(data)
    register_po(data, "ACME-PO-77", NOW)
    with pytest.raises(HistoryError, match="이미"):
        register_po(data, "acme po 77", NOW)
    with pytest.raises(HistoryError, match="나눠떨어지지"):
        register_po(data, "ACME-PO-99", NOW)                      # 1,000 ÷ 3
    assert not [r for r in read_ledger(data) if r.po_no == "ACME-PO-99"]
    with pytest.raises(HistoryError, match="찾지 못했"):
        register_po(data, "ACME-PO-00", NOW)


def test_registered_old_po_is_found_by_factory_documents(work):  # noqa: F811
    _, data = work
    put_history(data)
    put_codes(data)
    _, js = ci_json(data, "4")
    shipments = group_docs([load_factory_doc(js)])
    register_po(data, "ACME-PO-77", NOW)
    plans = plan_customer_docs(shipments, load_factory(data / FACTORY_FILE), read_ledger(data))
    assert [(p.po_no, p.quantities) for p in plans] == [("ACME-PO-77", {"VTS-CDU-300": Decimal(4)})]


def test_cli_history_find_and_register(work, capsys):  # noqa: F811
    repo, data = work
    put_history(data)
    put_codes(data)
    _, js = ci_json(data, "6")
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert code == 0 and "T&C이력 파일: T&C.xlsx" in out
    assert "후보: ACME-PO-77 | ACME | 2026-03-26 | 에이씨엠이 시험센터 | OPF-0001" in out and "ACME-PO-88" not in out
    code, out = run(capsys, "--repo", str(repo), "history-register", "ACME-PO-77")
    assert code == 0 and out.startswith("결과: 등록")
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert "후보 없음" in out and "PO누적에 이미" in out   # 등록한 뒤에는 PO누적에서 바로 찾는다


def test_cli_history_find_without_history_file(work, capsys):  # noqa: F811
    repo, data = work
    put_codes(data)
    _, js = ci_json(data, "6")
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert "T&C이력 폴더에 T&C 파일이 없습니다" in out


def test_read_history_handles_messy_rows_like_the_real_file(work):  # noqa: F811
    _, data = work
    rows = history_rows()[:3] + [
        HEAD,                                                                         # 중간에 다시 나온 머리글
        ["", datetime(2026, 5, 1), "ACME", "ACME-PO-55", "AC POWER", None, "VTS-CDU-300", "", 9700, 0.03, None, None, 1, None,
         None, None, None, None],
        ["", None, None, "Freight, local delivery", "AC POWER", None, "ACME-TRN-FDS", "", 36559999.99999999, 0.03, None, None,
         60, None, None, None, None, None],                                           # PO 칸에 설명 · 금액 끝이 지저분함
        ["", None, None, None, None, None, "Option - filter", None, None, None, None, None, None, None, None, None, None, None],
    ]
    pos = {p.po_no: p for p in read_history(put_history(data, rows))}
    assert set(pos) == {"ACME-PO-77", "ACME-PO-55"}                                  # 머리글 · 설명 줄이 PO 가 되지 않음
    assert [l.part for l in pos["ACME-PO-77"].lines] == ["VTS-CDU-300", "VTS-MFD-12"]
    assert [l.part for l in pos["ACME-PO-55"].lines] == ["VTS-CDU-300"]                # 금액 빈 메모 줄은 건너뜀
    assert pos["ACME-PO-55"].problems and "정수가 아니라" in pos["ACME-PO-55"].problems[0]
    put_codes(data)
    with pytest.raises(HistoryError, match="정확한 값을 알 수 없는"):
        register_po(data, "ACME-PO-55", NOW)


def test_customer_names_counts_pos_per_name_newest_first(work):  # noqa: F811  (24.14)
    from workroom.tc_history import customer_names
    repo, data = work
    rows = history_rows() + [["", datetime(2026, 5, 1), "BETA COOLING", "B-1", "THERMAL", None, "VTS-CDU-300", "", 9700, 0.03,
                              None, None, 1, None, None, None, None, None]]
    put_history(data, rows)
    names = customer_names(read_history(latest_history_file(data)))
    assert [(n.name, n.count, str(n.last)) for n in names] == [("BETA COOLING", 1, "2026-05-01"), ("ACME", 3, "2026-04-09")]


def test_cli_history_customers(work, capsys):  # noqa: F811
    repo, data = work
    put_history(data)
    code, out = run(capsys, "--repo", str(repo), "history-customers")
    assert code == 0 and out.startswith("결과: 고객 이름 1개") and "ACME | PO 3건 | 마지막 2026-04-09" in out


def test_cli_history_customers_without_file(work, capsys):  # noqa: F811
    repo, data = work
    code, out = run(capsys, "--repo", str(repo), "history-customers")
    assert code == 0 and out.startswith("결과: T&C 이력 파일이 없습니다")


# ---- 최종 고침 C-2: 등록한 추출 JSON 이 다시 읽히지 않으면 PO누적에 올리지 않는다 ----
def _one_po(price_amount, qty, code="VTS-CDU-300", po="ACME-PO-66", head=None):
    return [head or HEAD, ["", datetime(2026, 5, 2), "ACME", po, "THERMAL", None, code, "", price_amount, 0.03, None, None, qty,
                           None, None, None, None, None]]


def test_register_po_writes_thousand_commas_so_three_decimal_price_is_readable(work):  # noqa: F811
    _, data = work
    put_history(data, _one_po(1005, 8))                               # 단가 125.625(점 뒤 3자리)
    put_codes(data)
    register_po(data, "ACME-PO-66", NOW)
    ex = load_po_extraction(data, "ACME-PO-66")
    assert [(l.qty, l.price, l.amount) for l in ex.lines] == [(Decimal(8), Decimal("125.625"), Decimal(1005))]
    assert ex.total == Decimal(1005)


def test_register_po_refuses_before_ledger_when_extraction_would_be_ambiguous(work):  # noqa: F811
    _, data = work
    put_history(data, _one_po(1, 8))                                  # 단가 0.125 · 금액 1 · 합계 1: 콤마가 들어갈 자리가 없다
    put_codes(data)
    with pytest.raises(HistoryError, match="PO 정리해 줘") as e:
        register_po(data, "ACME-PO-66", NOW)
    assert "애매" in str(e.value)
    assert not [r for r in read_ledger(data) if r.po_no == "ACME-PO-66"]
    assert not any(r.get("PO번호") == "ACME-PO-66" for r in latest_by_fingerprint(data).values())
    assert not list((data / "추출").glob("*.json"))


# ---- 최종 고침 C-11: 숫자 칸 품목코드 · 달러 묶음 ----
def test_numeric_item_code_cell_is_matched_with_leading_zeros_and_warned(work, capsys):  # noqa: F811
    from workroom.factory_codes import add_codes
    repo, data = work
    put_codes(data)
    add_codes(data / FACTORY_FILE, [("07654321", "ACMEMODEL9-00000009", "")], "시험", NOW, data / "백업")
    put_history(data, _one_po(30000, 3, code=7654321))                # 엑셀이 07654321 을 숫자 7654321 로 바꿔 둔 칸
    pos = read_history(latest_history_file(data))
    assert [p.po_no for p in find_candidates(pos, {("07654321",): Decimal(3)}, set())] == ["ACME-PO-66"]
    _, js = ci_json(data, "3", code="ACMEMODEL9-00000009")
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert "후보: ACME-PO-66" in out and "품목코드 칸이 숫자라 앞자리 0 이 빠졌을 수 있음" in out, out
    message = register_po(data, "ACME-PO-66", NOW)
    assert [r.part for r in read_ledger(data) if r.po_no == "ACME-PO-66"] == ["07654321"]
    assert "앞자리 0" in message


def test_usd_bundle_in_history_is_read_with_its_own_currency(work):  # noqa: F811
    _, data = work
    usd_head = [h.replace("(KRW)", "(USD)") if isinstance(h, str) else h for h in HEAD]
    rows = history_rows()[:4] + [usd_head] + _one_po(1005, 8, po="ACME-PO-USD")[1:] + [
        ["", None, None, "TOTAL(USD)", None, None, None, None, 1005, None, None, None, None, None, None, None, None, None],
        HEAD] + _one_po(9700, 1, po="ACME-PO-KRW")[1:]
    put_history(data, rows)
    put_codes(data)
    pos = {p.po_no: p for p in read_history(latest_history_file(data))}
    assert (pos["ACME-PO-77"].currency, pos["ACME-PO-USD"].currency, pos["ACME-PO-KRW"].currency) == ("KRW", "USD", "KRW")
    register_po(data, "ACME-PO-USD", NOW)
    assert load_po_extraction(data, "ACME-PO-USD").currency == "USD"


def test_history_starting_with_usd_bundle_is_found(work):  # noqa: F811
    _, data = work
    usd_head = [h.replace("(KRW)", "(USD)") if isinstance(h, str) else h for h in HEAD]
    put_history(data, _one_po(1005, 8, po="ACME-PO-USD", head=usd_head))
    assert [(p.po_no, p.currency) for p in read_history(latest_history_file(data))] == [("ACME-PO-USD", "USD")]


def test_find_candidates_does_not_print_warning_itself(work, capsys):  # noqa: F811
    _, data = work
    put_history(data, _one_po(30000, 3, code=7654321))
    pos = read_history(latest_history_file(data))
    capsys.readouterr()
    assert [p.po_no for p in find_candidates(pos, {("07654321",): Decimal(3)}, set())] == ["ACME-PO-66"]
    assert capsys.readouterr().out == ""        # 알림은 history-find 명령이 찍는다


# ---- 최종 고침 C2-4: 수량 0 줄은 쉬운 말로 거절(나눗셈 오류 없이), 아무것도 등록하지 않는다 ----
def test_register_po_refuses_zero_quantity_line(work):  # noqa: F811
    _, data = work
    put_history(data, _one_po(0, 0))
    put_codes(data)
    with pytest.raises(HistoryError, match="수량이 0") as e:
        register_po(data, "ACME-PO-66", NOW)
    assert "PO 정리해 줘" in str(e.value)
    assert not [r for r in read_ledger(data) if r.po_no == "ACME-PO-66"]
    assert not any(r.get("PO번호") == "ACME-PO-66" for r in latest_by_fingerprint(data).values())
    assert not list((data / "추출").glob("*.json"))


def test_cli_history_register_zero_quantity_has_no_traceback(work, capsys):  # noqa: F811
    repo, data = work
    put_history(data, _one_po(1000, 0))
    put_codes(data)
    code, out = run(capsys, "--repo", str(repo), "history-register", "ACME-PO-66")
    assert "수량이 0" in out and "Traceback" not in out and "DivisionByZero" not in out


# ---- 최종 고침 C2-5: 글자 칸의 애매한 숫자 표기(1.234,56 등)는 조용히 바꾸지 않고 등록하지 않는다 ----
@pytest.mark.parametrize("text, expected", [
    ("1,234.56", Decimal("1234.56")), ("1234.56", Decimal("1234.56")), ("12,345", Decimal(12345)), ("7", Decimal(7)),
    ("0.125", Decimal("0.125")), (" 1,000 ", Decimal(1000)),
])
def test_number_reads_plain_text_numbers(text, expected):
    from workroom.tc_history import _number
    assert _number(text) == expected


@pytest.mark.parametrize("text", ["1.234,56", "1.234.567", "12,34", "1,23", "1 234", "1e5", "NaN", "1,234.567,8", "1.234"])
def test_number_refuses_ambiguous_text(text):
    from workroom.tc_history import _number
    got = _number(text)
    assert isinstance(got, str) and ("애매" in got or "숫자가 아님" in got), got


def test_register_po_refuses_ambiguous_text_amount(work):  # noqa: F811
    _, data = work
    put_history(data, _one_po("1.234,56", 1))
    put_codes(data)
    pos = read_history(latest_history_file(data))
    assert pos[0].problems and not pos[0].lines
    with pytest.raises(HistoryError, match="정확한 값을 알 수 없는") as e:
        register_po(data, "ACME-PO-66", NOW)
    assert "1.234,56" in str(e.value) and "애매" in str(e.value)
    assert not [r for r in read_ledger(data) if r.po_no == "ACME-PO-66"]


# ---- 최종 고침 C2 덤: CI 단계에서 막힐 PO 는 등록 때 미리 거절 ----
def test_register_po_refuses_duplicate_item_lines(work):  # noqa: F811
    _, data = work
    rows = _one_po(9700, 1) + [["", None, None, None, "THERMAL", None, "VTS-CDU-300", "", 9700, 0.03, None, None, 1, None,
                                None, None, None, None]]
    put_history(data, rows)
    put_codes(data)
    with pytest.raises(HistoryError, match="두 줄"):
        register_po(data, "ACME-PO-66", NOW)
    assert not [r for r in read_ledger(data) if r.po_no == "ACME-PO-66"]


def test_register_po_refuses_more_than_excel_digits(work):  # noqa: F811
    _, data = work
    put_history(data, _one_po("1,234,567,890,123,456", 1))
    put_codes(data)
    with pytest.raises(HistoryError, match="15자리"):
        register_po(data, "ACME-PO-66", NOW)
    assert not [r for r in read_ledger(data) if r.po_no == "ACME-PO-66"]


# ---- 11-24 실제 이력 대조 시험에서: 줄을 소리 없이 빠뜨리지 않는다 ----

def _row(customer, po, part, amount, qty, date_=None):
    return ["", date_, customer, po, "THERMAL", None, part, "", amount, 0.03, None, None, qty, None, None, None, None, None]


def test_lines_written_above_the_po_number_row_are_kept_but_the_po_is_not_registered(work):  # noqa: F811
    """머리글 · TOTAL 바로 뒤에 PO번호 · 고객 이름 없이 품목 줄이 먼저 오고, 셋째 줄에 PO번호가 적힌 묶음."""
    _, data = work
    total = ["", None, None, "TOTAL(KRW)", None, None, None, None, 1, None, None, None, None, None, None, None, None, None]
    path = put_history(data, [HEAD, _row("ACME", "ACME-PO-1", "VTS-CDU-300", 100, 1, datetime(2026, 3, 1)), total,
                               _row(None, None, "VTS-MFD-12", 200, 2), _row(None, None, "VTS-QD-DN25", 300, 3),
                               _row("ACME", "ACME-PO-2", "VTS-SENS-LEAK", 400, 4, datetime(2026, 3, 2)), total])
    pos = {p.po_no: p for p in read_history(path)}
    assert [l.part for l in pos["ACME-PO-2"].lines] == ["VTS-MFD-12", "VTS-QD-DN25", "VTS-SENS-LEAK"]
    assert pos["ACME-PO-2"].problems and "확실하지 않" in pos["ACME-PO-2"].problems[0]
    assert pos["ACME-PO-1"].problems == []


def test_a_po_whose_first_row_has_no_customer_is_not_dropped(work):  # noqa: F811
    _, data = work
    total = ["", None, None, "TOTAL(KRW)", None, None, None, None, 1, None, None, None, None, None, None, None, None, None]
    path = put_history(data, [HEAD, _row("ACME", "ACME-PO-1", "VTS-CDU-300", 100, 1, datetime(2026, 3, 1)), total,
                               _row(None, "ACME-PO-3", "VTS-MFD-12", 200, 2, datetime(2026, 3, 5)), _row(None, None, "VTS-QD-DN25", 300, 3)])
    pos = {p.po_no: p for p in read_history(path)}
    assert [l.part for l in pos["ACME-PO-3"].lines] == ["VTS-MFD-12", "VTS-QD-DN25"]
    assert pos["ACME-PO-3"].problems and "고객 이름" in pos["ACME-PO-3"].problems[0]
