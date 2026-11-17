"""새 고객 첫 PO 의 T&C 고객 이름(설계 24.3). 가짜 자료만 쓴다."""
from datetime import datetime

import openpyxl

from tests.test_process import put_po, work  # noqa: F401  (pytest fixture)
from workroom.customers import CUSTOMER_FILE, find_address
from workroom.process import process_one

NOW = datetime(2026, 11, 17, 9, 0, 0)
NEW_CUSTOMER = {"고객명": "베타냉각", "고객영문명": "BETA COOLING CO., LTD", "고객영문주소1": "1, Test-ro, Test-gu,",
                "고객영문주소2": "Seoul", "주소출처": "주소변환"}


def tc_customer(data):
    ws = openpyxl.load_workbook(data / "T&C출력" / "T&C_PO-1001.xlsx").active
    return ws["C2"].value


def ledger_customers(data):
    ws = openpyxl.load_workbook(data / "PO누적" / "PO누적.xlsx").active
    rows = list(ws.iter_rows(values_only=True))
    at = rows[0].index("고객")
    return {r[at] for r in rows[1:]}


def test_first_po_of_new_customer_uses_short_name_it_will_save(work):  # noqa: F811
    repo, data = work
    _, js = put_po(data, **NEW_CUSTOMER)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons
    assert tc_customer(data) == "BETA COOLING"
    assert ledger_customers(data) == {"BETA COOLING"}
    assert find_address(data / CUSTOMER_FILE, "베타냉각").short == "BETA COOLING"   # 고객표 줄과 같은 약칭
    assert any("BETA COOLING" in n and "새 고객" in n for n in outcome.notes)
    assert not any("PO 에 적힌 대로" in n for n in outcome.notes)


def test_new_customer_without_english_address_keeps_po_name(work):  # noqa: F811
    repo, data = work
    _, js = put_po(data, **{"고객명": "베타냉각"})
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons
    assert tc_customer(data) == "베타냉각"
    assert any("PO 에 적힌 대로" in n for n in outcome.notes)
