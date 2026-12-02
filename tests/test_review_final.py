"""2026-12-02 마지막 검증(친구 PC 가 겪을 길 · 다른 눈의 검토 · 망가뜨려 보기와 무작위 자료)에서 나온 것. 가짜 ACME 자료만 쓴다."""
from datetime import date, datetime
from decimal import Decimal

import openpyxl
import pytest

from tests.test_cli import run
from tests.test_code_names import old_codes_file
from tests.test_factory_docs import put_factory
from tests.test_history_guess import rows_for
from tests.test_process import work  # noqa: F401  (pytest fixture)
from tests.test_tc_history import HEAD, put_history
from workroom.factory_codes import FACTORY_FILE, add_codes, drop_codes, note_items
from workroom.markup import item_from, item_prefix
from workroom.tc_history import HISTORY_DIR, HistoryLine, HistoryPo, _day, guess_candidates

NOW = datetime(2026, 12, 2, 21, 0, 0)
D = Decimal
CAPTURE = "자동 입력(캡처) 2026-11-17, 확인 필요"


def doc(data, name, number, items, order="ACME-ORD-1", day="2026-04-10", ordered="2026-04-01", kind="CI"):
    return put_factory(data, name, 종류=kind, 번호=number, 공장주문번호=order, 날짜=day, 공장주문일=ordered,
                       품목=[{"공장품목코드": code, "수량": qty, "출하수량": "", "남은수량": ""} for code, qty in items])[1]


def guessed(out):
    return [line.split(" | ")[0].split(": ", 1)[1] for line in out.splitlines() if line.startswith("추정 후보 ") and "없음" not in line]


# ---- 같은 공장 PO 번호의 출하는 한 묶음으로 추정한다(표가 일부만 알아도) ----
def test_shipments_of_one_factory_order_are_guessed_together_even_when_the_table_knows_some(work, capsys):  # noqa: F811
    repo, data = work
    add_codes(data / FACTORY_FILE, [("VTS-MFD-12", "ACMEY-00000022", "")], "시험", NOW, data / "백업")
    put_history(data, rows_for((datetime(2026, 3, 26), "ACME-PO-77", [("VTS-CDU-300", 10), ("VTS-MFD-12", 4)]),
                               (datetime(2026, 3, 20), "ACME-PO-TEN", [("VTS-QD-DN25", 10)])))
    one = doc(data, "ci1.pdf", "DN-0001", [("ACMEX-00000011", "10")])
    two = doc(data, "ci2.pdf", "DN-0002", [("ACMEY-00000022", "4")])
    code, out = run(capsys, "--repo", str(repo), "history-find", str(one), str(two))
    assert code == 0 and guessed(out) == ["ACME-PO-77"], out          # 10대짜리 다른 PO 가 후보로 나오면 안 된다
    assert "ACME-PO-TEN" not in out and not any(line.startswith("후보: ") for line in out.splitlines())
    assert "품목 2가지" in out and "공장 번호 DN-0001, DN-0002" in out


def test_factory_codes_and_order_numbers_written_differently_are_one_group(work, capsys):  # noqa: F811
    repo, data = work
    put_history(data, rows_for((datetime(2026, 3, 26), "ACME-PO-77", [("VTS-CDU-300", 10), ("VTS-MFD-12", 4)])))
    one = doc(data, "ci1.pdf", "DN-0001", [("ACMEX-00000011", "6"), ("ACMEY-00000022", "4")], order="ACME-ORD-1")
    two = doc(data, "ci2.pdf", "DN-0002", [("acmex-00000011", "4")], order="acme-ord-1 ")
    code, out = run(capsys, "--repo", str(repo), "history-find", str(one), str(two))
    assert guessed(out) == ["ACME-PO-77"] and "품목 2가지" in out and "수량 10, 4" in out, out


def test_two_documents_with_the_very_same_lines_stop_the_guess(work, capsys):  # noqa: F811
    """공장 CI 와 DN 의 번호를 다르게 읽으면 같은 출하가 둘로 세어져 수량이 두 배가 된다."""
    repo, data = work
    put_history(data, rows_for((datetime(2026, 3, 26), "ACME-PO-DBL", [("VTS-CDU-300", 20), ("VTS-MFD-12", 8)])))
    one = doc(data, "ci.pdf", "INV-1", [("ACMEX-00000011", "10"), ("ACMEY-00000022", "4")])
    two = doc(data, "dn.pdf", "DN-0077", [("ACMEX-00000011", "10"), ("ACMEY-00000022", "4")])
    code, out = run(capsys, "--repo", str(repo), "history-find", str(one), str(two))
    assert guessed(out) == [] and "INV-1" in out and "DN-0077" in out and "꼭 같습니다" in out and "PO번호를 알려 주세요" in out, out


def test_documents_without_a_factory_po_number_are_guessed_one_by_one_with_a_warning(work, capsys):  # noqa: F811
    repo, data = work
    put_history(data, rows_for((datetime(2026, 3, 26), "ACME-PO-ONE", [("VTS-CDU-300", 10)])))
    one = doc(data, "ci1.pdf", "DN-0001", [("ACMEX-00000011", "10")], order="")
    two = doc(data, "ci2.pdf", "DN-0002", [("ACMEY-00000022", "4")], order="")
    code, out = run(capsys, "--repo", str(repo), "history-find", str(one), str(two))
    assert "공장 PO 번호가 없는 서류가 2묶음" in out and "틀릴 수 있습니다" in out, out


# ---- 후보에서 빼는 PO 와 그 까닭 ----
def text_rows(*extra):
    return [HEAD] + list(extra)


def test_a_po_whose_lines_could_not_be_read_exactly_is_not_guessed(work, capsys):  # noqa: F811
    repo, data = work
    put_history(data, text_rows(
        ["", datetime(2026, 3, 26), "ACME", "ACME-PO-TXT", "THERMAL", None, "VTS-CDU-300", "", 97000, 0.03, None, None, 10, None, None, None, None, None],
        ["", None, None, None, "THERMAL", None, "VTS-MFD-12", "", 7400, 0.02, None, None, 4, None, None, None, None, None],
        ["", None, None, None, "THERMAL", None, "VTS-QD-DN25", "", 1000, 0.02, None, None, "1식", None, None, None, None, None]))
    js = doc(data, "ci.pdf", "DN-0001", [("ACMEX-00000011", "10"), ("ACMEY-00000022", "4")])
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert guessed(out) == [] and "ACME-PO-TXT" in out and "정확히 읽지 못" in out, out


def test_a_po_with_a_numeric_item_code_that_lost_its_zero_is_not_guessed(work, capsys):  # noqa: F811
    repo, data = work
    put_history(data, text_rows(
        ["", datetime(2026, 3, 26), "ACME", "ACME-PO-NUM", "THERMAL", None, 1200001, "", 97000, 0.03, None, None, 10, None, None, None, None, None],
        ["", datetime(2026, 3, 27), "ACME", "ACME-PO-OK", "THERMAL", None, 12345678, "", 97000, 0.03, None, None, 10, None, None, None, None, None]))
    js = doc(data, "ci.pdf", "DN-0001", [("ACMEX-00000011", "10")])
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert guessed(out) == ["ACME-PO-OK"], out                          # 8자리 숫자는 0 이 빠진 것이 아니다
    assert "ACME-PO-NUM" in out and "앞자리 0" in out and "PO 정리해 줘" in out and "더 있습니다" not in out


def test_the_reason_is_told_when_the_only_match_came_after_the_factory_order(work, capsys):  # noqa: F811
    repo, data = work
    put_history(data, rows_for((datetime(2026, 4, 3), "ACME-PO-77", [("VTS-CDU-300", 10), ("VTS-MFD-12", 4)])))
    js = doc(data, "ci.pdf", "DN-0001", [("ACMEX-00000011", "10"), ("ACMEY-00000022", "4")], ordered="2026-04-01")
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert guessed(out) == [] and "ACME-PO-77(2026-04-03)" in out and "뒤에 받은 PO" in out, out


def test_the_same_po_on_two_sheets_is_one_candidate(work, capsys):  # noqa: F811
    repo, data = work
    rows = rows_for((datetime(2026, 3, 26), "ACME-PO-77", [("VTS-CDU-300", 10), ("VTS-MFD-12", 4)]))
    folder = data / HISTORY_DIR
    folder.mkdir(exist_ok=True)
    wb = openpyxl.Workbook()
    for i, title in enumerate(("T&C(202603~)", "T&C 사본")):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = title
        for row in rows:
            ws.append(row)
    wb.save(folder / "T&C.xlsx")
    js = doc(data, "ci.pdf", "DN-0001", [("ACMEX-00000011", "10"), ("ACMEY-00000022", "4")])
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert guessed(out) == ["ACME-PO-77"] and "더 있습니다" not in out, out


# ---- 추정 계산 ----
def test_known_codes_are_matched_whichever_order_they_come_in():
    po = HistoryPo("PO-X", "ACME", date(2026, 3, 1), "", "", "T&C", 2, [HistoryLine("0120A001", "", D(5), D(1)), HistoryLine("0120A002", "", D(5), D(1))])
    lines = {"F1-00000001": D(5), "F2-00000002": D(5)}
    for known in ({"F1-00000001": ("0120A001", "0120A002"), "F2-00000002": ("0120A001",)},
                  {"F2-00000002": ("0120A001",), "F1-00000001": ("0120A001", "0120A002")}):
        assert [p.po_no for p in guess_candidates([po], lines, known, "", set())] == ["PO-X"], known


@pytest.mark.parametrize("value, expected", [(datetime(2026, 3, 26, 9, 0), date(2026, 3, 26)), (date(2026, 3, 26), date(2026, 3, 26)),
                                             (20260326, date(2026, 3, 26)), ("20260326", date(2026, 3, 26)), (" 2026-03-26 ", date(2026, 3, 26)),
                                             ("2026.03.26", date(2026, 3, 26)), (20261326, None), ("미정", None), (None, None), (45000, None)])
def test_dates_written_as_numbers_or_text_are_read(value, expected):
    assert _day(value) == expected


# ---- 품목(Item)으로 볼 수 있는 글 ----
@pytest.mark.parametrize("text, expected", [
    ("ACMEITEM0X-0120A001", "ACMEITEM0X"), ("10B14749GF1-0120A001", "10B14749GF1"), ("ACME0X-0120A001", "ACME0X"),
    ("M8-0120A001", ""), ("REV2-0120A001", ""), ("2026-0120A001", ""), ("ACMEA-0120A001", ""), ("PCT-0120A001", ""),   # 너무 짧다
    ("0120A002-0120A001", ""), ("0120A001--CDU300XL", ""),                                                             # 앞부분이 품목코드 모양이다
    ("202612-0120A001", ""), ("ABCDEFGH-0120A001", ""),                                                                # 숫자뿐 · 글자뿐
])
def test_only_a_word_that_looks_like_an_item_is_taken(text, expected):
    assert item_prefix(text) == expected
    assert item_from("0120A001", f"{text} Unit") == (expected if text.endswith("0120A001") else "")


def test_items_that_disagree_between_orders_are_not_written(tmp_path):
    path = tmp_path / FACTORY_FILE
    old_codes_file(path, [("0120A001", "ACMEA-00000001", ""), ("0120A002", "ACMEB-00000002", "")])
    filled: list[str] = []
    told = note_items(path, [("ALPHAITEM1", "0120A001"), ("BETAITEM02", "PCT-0120A001"), ("ALPHAITEM1", "0120A001"), ("GAMMAITEM3", "0120A002")],
                      NOW, tmp_path / "백업", filled)
    assert filled == ["GAMMAITEM3(0120A002)"]
    assert len(told) == 1 and "0120A001" in told[0] and "ALPHAITEM1" in told[0] and "BETAITEM02" in told[0] and "적지 않았습니다" in told[0]
    ws = openpyxl.load_workbook(path).worksheets[0]
    assert [ws.cell(r, 1).value for r in (2, 3)] == [None, "GAMMAITEM3"]


# ---- 공장코드표 ----
def test_a_waiting_row_with_its_own_note_still_gets_the_unconfirmed_mark(tmp_path):
    path = tmp_path / FACTORY_FILE
    old_codes_file(path, [("0120A009", None, None, None, None, None, "나중에 찾기", "공장에 물어볼 것")])
    add_codes(path, [("0120A009", "ACMEZ-00000009", "")], "공장 서류 DN-1", NOW, tmp_path / "백업", note="공장 서류로 맞춤(PO PO-1 · 수량) 2026-12-02, 확인 필요")
    ws = openpyxl.load_workbook(path).worksheets[0]
    note = ws.cell(2, 9).value
    assert "나중에 찾기" in note and "확인 필요" in note and ws.cell(2, 10).value == "공장에 물어볼 것"
    from workroom.factory_codes import unconfirmed_rows
    assert [row[0] for row in unconfirmed_rows(path)] == ["0120A009"]


def test_dropping_a_row_of_a_table_with_excel_features_leaves_cells_beside_the_table(tmp_path):
    path = tmp_path / FACTORY_FILE
    old_codes_file(path, [("0120A001", "ACMEA-00000001", "", None, "서류", "2026-11-17", None, None),
                          ("00123456", "ACMEB-99000002", None, None, "캡처", "2026-11-17", CAPTURE, None)])
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[0]
    ws["J3"] = "=LEN(B3)"                                                       # 표 옆에 사용자가 적어 둔 수식
    ws["K3"] = "옆에 적은 글"
    wb.save(path)
    assert drop_codes(path, ["00123456"], NOW, tmp_path / "백업") == [("00123456", "ACMEB-99000002")]
    ws = openpyxl.load_workbook(path).worksheets[0]
    assert ws["J3"].value == "=LEN(B3)" and ws["K3"].value == "옆에 적은 글"
    assert [c.value for c in ws[3]][:8] == [None] * 8 and ws["A1"].value == "고객 품목코드"


# ---- 일부러 망가뜨려 보기에서 시험이 못 잡은 곳 ----
def test_a_po_received_on_the_factory_order_day_itself_is_still_a_candidate():
    po = HistoryPo("PO-X", "ACME", date(2026, 4, 1), "", "", "T&C", 2, [HistoryLine("0120A001", "", D(5), D(1))])
    assert [p.po_no for p in guess_candidates([po], {"F1-00000001": D(5)}, {}, "2026-04-01", set())] == ["PO-X"]
    assert guess_candidates([po], {"F1-00000001": D(5)}, {}, "2026-03-31", set()) == []


def test_history_find_uses_what_the_table_knows_and_skips_registered_pos(work, capsys):  # noqa: F811
    repo, data = work
    add_codes(data / FACTORY_FILE, [("VTS-MFD-12", "ACMEY-00000022", "")], "시험", NOW, data / "백업")
    put_history(data, rows_for((datetime(2026, 3, 26), "ACME-PO-77", [("VTS-CDU-300", 10), ("VTS-MFD-12", 4)]),
                               (datetime(2026, 3, 20), "ACME-PO-66", [("VTS-CDU-300", 10), ("VTS-MFD-12", 4)]),
                               (datetime(2026, 3, 25), "ACME-PO-55", [("VTS-CDU-300", 10), ("VTS-QD-DN25", 4)])))     # 4대짜리가 다른 품목
    js = doc(data, "ci.pdf", "DN-0001", [("ACMEX-00000011", "10"), ("ACMEY-00000022", "4")])
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert guessed(out) == ["ACME-PO-77", "ACME-PO-66"], out            # 표가 아는 코드(4대 = VTS-MFD-12)와 어긋나는 PO 는 빠진다
    code, out = run(capsys, "--repo", str(repo), "history-register", "ACME-PO-77")
    assert out.startswith("결과: 등록") and "--po" in out, out
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert "ACME-PO-77 |" not in out, out                                # 이미 올린 PO 는 다시 후보로 내지 않는다


def test_keyin_paste_tells_when_a_code_in_the_keyin_file_is_no_longer_in_the_table(work, capsys):  # noqa: F811
    from tests.test_keyin_paste import ALL, put_keyin
    from tests.test_keyin_paste import run as paste
    repo, data = work
    put_keyin(data, "PO-1", ALL)
    assert paste(repo) == 0
    out = capsys.readouterr().out
    assert "알림: 키인 파일의 공장코드가 지금 공장코드.xlsx 와 다릅니다" in out and "(표에 없음)" in out and "다시 처리" in out, out


def test_a_po_registered_by_mistake_can_be_taken_back(work, capsys):  # noqa: F811
    """추정 후보에 「맞아」라고 해 올린 뒤 짝 보기에서 「아니야」가 되면: 다시 처리(reprocess)로 PO누적에서 뺀다."""
    from workroom.po_ledger import read_ledger
    repo, data = work
    put_history(data, rows_for((datetime(2026, 3, 26), "ACME-PO-77", [("VTS-CDU-300", 10), ("VTS-MFD-12", 4)])))
    js = doc(data, "ci.pdf", "DN-0001", [("ACMEX-00000011", "10"), ("ACMEY-00000022", "4")])
    run(capsys, "--repo", str(repo), "history-register", "ACME-PO-77")
    assert {r.po_no for r in read_ledger(data)} == {"ACME-PO-77"}
    code, out = run(capsys, "--repo", str(repo), "reprocess", "ACME-PO-77")
    assert code == 0 and "PO누적.xlsx 에서 2줄을 뺐습니다" in out and "Traceback" not in out, out
    assert read_ledger(data) == []
    code, out = run(capsys, "--repo", str(repo), "history-find", str(js))
    assert guessed(out) == ["ACME-PO-77"], out                          # 다시 후보로 나온다
