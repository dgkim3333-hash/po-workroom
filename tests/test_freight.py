"""PO 아래쪽에 금액만 적힌 운임(설계 24.2). 가짜 ACME 자료만 쓴다."""
from datetime import datetime

import openpyxl
import pytest

from tests.test_process import FOUR_LINES, put_po, work  # noqa: F401  (pytest fixture)
from workroom.__main__ import main
from workroom.config import LOCATION_FILE
from workroom.freight import FreightError, remember, remembered, transport_codes
from workroom.markup import MARKUP_FILE
from workroom.process import process_one
from workroom.records import memo_path

NOW = datetime(2026, 11, 17, 9, 0, 0)


def add_markup_rows(data, rows):
    wb = openpyxl.load_workbook(data / MARKUP_FILE)
    ws = wb.active
    header = [c.value for c in ws[1]]
    if "FS Category" not in header:
        ws.cell(1, len(header) + 1, "FS Category")
        header.append("FS Category")
    for part, rate, category in rows:
        r = ws.max_row + 1
        ws.cell(r, 1, part)
        ws.cell(r, 2, rate)
        ws.cell(r, header.index("FS Category") + 1, category)
    wb.save(data / MARKUP_FILE)


TRN = [("ACME-TRN-FDS", 3, "AC POWER"), ("ACME-TRN-FDS-AIR", 3, "THERMAL"), ("ACME-TRN-SEA", 0, None)]


def test_transport_codes_are_the_trn_rows_of_the_markup_table(work):  # noqa: F811
    _, data = work
    add_markup_rows(data, TRN)
    codes = transport_codes(data / MARKUP_FILE)
    assert [c.code for c in codes] == ["ACME-TRN-FDS", "ACME-TRN-FDS-AIR", "ACME-TRN-SEA"]
    assert codes[0].rate == 3 and codes[0].category == "AC POWER" and codes[2].category == ""


def test_remember_then_remembered(work):  # noqa: F811
    _, data = work
    add_markup_rows(data, TRN)
    assert remembered(data, "ACME Cooling") is None
    remember(data, "ACME Cooling", "acme-trn-fds-air", NOW)
    assert remembered(data, "ACME Cooling") == "ACME-TRN-FDS-AIR"   # 마크업표에 적힌 글자 그대로
    text = memo_path(data, "ACME Cooling").read_text(encoding="utf-8")
    assert "운임 코드: ACME-TRN-FDS-AIR" in text and "2026-11-17" in text
    remember(data, "ACME Cooling", "ACME-TRN-SEA", NOW)            # 바꾸면 마지막 것을 쓴다
    assert remembered(data, "ACME Cooling") == "ACME-TRN-SEA"


def test_remember_keeps_existing_memo_text(work):  # noqa: F811
    _, data = work
    add_markup_rows(data, TRN)
    path = memo_path(data, "ACME Cooling")
    path.write_text("# ACME Cooling\n- 합계 이름표: Grand Total\n", encoding="utf-8")
    remember(data, "ACME Cooling", "ACME-TRN-FDS", NOW)
    text = path.read_text(encoding="utf-8")
    assert "합계 이름표: Grand Total" in text and "운임 코드: ACME-TRN-FDS" in text


def test_remember_refuses_code_not_in_markup_table(work):  # noqa: F811
    _, data = work
    add_markup_rows(data, TRN)
    with pytest.raises(FreightError) as e:
        remember(data, "ACME Cooling", "NOPE-TRN-1", NOW)
    assert "마크업표" in str(e.value)
    assert not memo_path(data, "ACME Cooling").exists()


FREIGHT_LINE = {"파트넘버": "ACME-TRN-FDS", "품명": "운임 (PO 아래쪽 금액)", "수량": "1", "단가": "120", "금액": "120"}


def test_process_reports_freight_line_from_footer(work):  # noqa: F811
    repo, data = work
    add_markup_rows(data, TRN)
    _, js = put_po(data, **{"품목": FOUR_LINES + [FREIGHT_LINE], "PO합계": "111,710", "운임코드": "ACME-TRN-FDS"})
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons
    assert any("운임" in n and "ACME-TRN-FDS" in n and "120" in n for n in outcome.notes)


def test_process_freight_code_without_its_line_goes_to_check(work):  # noqa: F811
    repo, data = work
    add_markup_rows(data, TRN)
    _, js = put_po(data, **{"운임코드": "ACME-TRN-FDS"})
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요"
    assert any("운임코드" in r and "ACME-TRN-FDS" in r for r in outcome.reasons)


def test_cli_freight_code_lists_and_remembers(work, capsys):  # noqa: F811
    repo, data = work
    add_markup_rows(data, TRN)
    (repo / LOCATION_FILE).write_text(str(data), encoding="utf-8")
    assert main(["--repo", str(repo), "freight-code", "ACME Cooling"]) == 0
    out = capsys.readouterr().out
    assert "기억한 운임 코드: 없음" in out
    assert "ACME-TRN-FDS | 3% | AC POWER" in out and "ACME-TRN-SEA | 0% |" in out
    assert main(["--repo", str(repo), "freight-code", "ACME Cooling", "ACME-TRN-FDS-AIR"]) == 0
    assert "ACME-TRN-FDS-AIR" in capsys.readouterr().out
    assert main(["--repo", str(repo), "freight-code", "ACME Cooling"]) == 0
    assert "기억한 운임 코드: ACME-TRN-FDS-AIR" in capsys.readouterr().out
