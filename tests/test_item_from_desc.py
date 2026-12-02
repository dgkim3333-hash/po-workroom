"""Item 을 품명 칸에서도 찾는다(2026-12-02 대표 지시 — 설계 「코드 이름」 4절에 이어).

고객 PO 가 품명 칸을 「품목-품목코드 설명」으로 적고 규격 칸에 품목코드만 적는 경우가 있다(대표 PC 의 실제 PO).
품목코드 칸에는 품목이 없으니, 품명 칸의 첫 낱말이 「품목-품목코드」이고 그 품목코드가 같은 줄의 것과 같을 때 앞부분을 Item 으로 본다.
"""
from datetime import datetime

import openpyxl
import pytest

from tests.test_cli import run
from tests.test_process import put_po, work  # noqa: F401  (work 는 시험 도구)
from workroom.factory_codes import FACTORY_FILE, add_codes, write_example_factory
from workroom.markup import item_from
from workroom.process import process_one

NOW = datetime(2026, 12, 2, 18, 0, 0)
LINES = [{"파트넘버": "0120A001", "품명": "ACMEITEM0X-0120A001 Coolant unit", "수량": "10", "단가": "9,700", "금액": "97,000"},
         {"파트넘버": "0120A002", "품명": "ACMEITEM0X-0120A002 Fan module", "수량": "4", "단가": "1,850", "금액": "7,400"},
         {"파트넘버": "0120A003", "품명": "Leak sensor", "수량": "1", "단가": "950", "금액": "950"}]


@pytest.mark.parametrize("part, desc, expected", [
    ("0120A001", "ACMEITEM0X-0120A001 Coolant unit", "ACMEITEM0X"),      # 품명 칸의 첫 낱말
    ("0120A001", "  acmeitem0x-0120a001\tCoolant", "acmeitem0x"),        # 적힌 글자 그대로 · 앞 빈칸 · 탭
    ("0120A001", "ACMEITEM0X-0120A001", "ACMEITEM0X"),                   # 설명 없이 그것만
    ("ACMEITEM0X-0120A001", "Coolant unit", "ACMEITEM0X"),               # 품목코드 칸에 붙어 온 것(전부터 되던 것)
    ("ACMEITEM0X-0120A001", "OTHERITEM9-0120A001 Coolant", "ACMEITEM0X"),  # 둘 다 있으면 품목코드 칸이 먼저
    ("0120A001", "ACMEITEM0X-0120A002 Coolant unit", ""),                # 품목코드가 다르면 Item 이 아니다
    ("0120A001", "Coolant unit ACMEITEM0X-0120A001", ""),                # 첫 낱말이 아니면 보지 않는다
    ("0120A001", "Coolant unit", ""), ("0120A001", "", ""), ("0120A001", None, ""),
    ("0120A001", "0120A001 Coolant unit", ""),                           # 품목코드만 다시 적힌 것
])
def test_item_from_the_part_or_the_first_word_of_the_description(part, desc, expected):
    assert item_from(part, desc) == expected


def items(data):
    ws = openpyxl.load_workbook(data / FACTORY_FILE).worksheets[0]
    head = [c.value for c in ws[1]]
    return {row[head.index("Item Code")]: row[head.index("Item")] for row in ws.iter_rows(min_row=2, values_only=True) if row[head.index("Item Code")]}


def ready(work, capsys, codes=True):  # noqa: F811
    repo, data = work
    code, out = run(capsys, "--repo", str(repo), "markup-add", "0120A001=3:THERMAL", "0120A002=3:THERMAL", "0120A003=3:THERMAL", "--source", "시험")
    assert code == 0, out
    write_example_factory(data / FACTORY_FILE)
    if codes:
        add_codes(data / FACTORY_FILE, [("0120A001", "ACMEA-00000001", ""), ("0120A002", "ACMEB-00000002", ""), ("0120A003", "ACMEC-00000003", "")],
                  "시험", NOW, data / "백업")
    _, js = put_po(data, 품목=LINES, PO합계="105,350")
    return repo, data, js


def test_processing_a_po_writes_the_item_found_in_the_description(work, capsys):  # noqa: F811
    repo, data, js = ready(work, capsys)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons
    assert any("Item 칸에 이 PO 의 품목을 적었습니다" in n and "ACMEITEM0X(0120A001)" in n and "ACMEITEM0X(0120A002)" in n for n in outcome.notes), outcome.notes
    got = items(data)
    assert (got["0120A001"], got["0120A002"], got["0120A003"]) == ("ACMEITEM0X", "ACMEITEM0X", None)


def test_adding_a_factory_code_later_still_fills_the_item_from_the_processed_po(work, capsys):  # noqa: F811
    repo, data, js = ready(work, capsys, codes=False)
    assert process_one(repo, js, NOW).status == "성공"
    code, out = run(capsys, "--repo", str(repo), "factory-add", "0120A001=ACMEA-00000001", "0120A003=ACMEC-00000003", "--source", "캡처")
    assert code == 0 and "Item 칸에 품목을 적었습니다: ACMEITEM0X(0120A001)" in out, out
    got = items(data)
    assert got["0120A001"] == "ACMEITEM0X" and got["0120A003"] is None


def test_factory_items_fills_blank_items_of_a_table_that_was_filled_before(work, capsys):  # noqa: F811
    """이미 정리한 PO 는 읽어 둔 내용이 남아 있다: 다시 정리하지 않고 표의 빈 Item 칸을 채운다."""
    repo, data, js = ready(work, capsys, codes=False)
    assert process_one(repo, js, NOW).status == "성공"
    add_codes(data / FACTORY_FILE, [("0120A001", "ACMEA-00000001", ""), ("0120A002", "ACMEB-00000002", ""), ("0120A003", "ACMEC-00000003", "")],
              "시험", NOW, data / "백업")                                         # 다른 길로 넣은 줄: Item 이 비어 있다
    assert items(data)["0120A001"] is None
    code, out = run(capsys, "--repo", str(repo), "factory-items")
    assert code == 0 and out.splitlines()[0] == "결과: 2줄의 Item 칸을 채웠습니다", out
    assert "ACMEITEM0X(0120A001)" in out and "ACMEITEM0X(0120A002)" in out and "0120A003" not in out
    got = items(data)
    assert (got["0120A001"], got["0120A002"], got["0120A003"]) == ("ACMEITEM0X", "ACMEITEM0X", None)
    before = (data / FACTORY_FILE).read_bytes()
    code, out = run(capsys, "--repo", str(repo), "factory-items")
    assert code == 0 and out.splitlines()[0] == "결과: 채울 Item 칸이 없습니다" and (data / FACTORY_FILE).read_bytes() == before


def test_factory_items_never_replaces_an_item_a_person_wrote(work, capsys):  # noqa: F811
    repo, data, js = ready(work, capsys)
    wb = openpyxl.load_workbook(data / FACTORY_FILE)
    ws = wb.worksheets[0]
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 2).value == "0120A001":
            ws.cell(r, 1).value = "HANDITEM01"
    wb.save(data / FACTORY_FILE)
    assert process_one(repo, js, NOW).status == "성공"
    code, out = run(capsys, "--repo", str(repo), "factory-items")
    assert code == 0 and "HANDITEM01" in out and "바꾸지 않았습니다" in out, out
    assert items(data)["0120A001"] == "HANDITEM01"


def test_factory_items_ignores_a_po_that_was_cancelled(work, capsys):  # noqa: F811
    repo, data, js = ready(work, capsys, codes=False)
    assert process_one(repo, js, NOW).status == "성공"
    run(capsys, "--repo", str(repo), "reprocess", "PO-1001")                    # 취소한 PO 의 읽어 둔 내용은 근거로 쓰지 않는다
    add_codes(data / FACTORY_FILE, [("0120A001", "ACMEA-00000001", "")], "시험", NOW, data / "백업")
    code, out = run(capsys, "--repo", str(repo), "factory-items")
    assert code == 0 and out.splitlines()[0] == "결과: 채울 Item 칸이 없습니다", out
