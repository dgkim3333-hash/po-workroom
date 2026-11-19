"""새 고객 첫 PO 의 T&C 고객 이름(설계 24.3). 가짜 자료만 쓴다."""
from datetime import datetime

import openpyxl

from tests.test_process import put_po, work  # noqa: F401  (pytest fixture)
from workroom.customers import CUSTOMER_FILE, find_address
from workroom.process import process_one

NOW = datetime(2026, 11, 17, 9, 0, 0)
NEW_CUSTOMER = {"고객명": "베타냉각", "고객영문명": "BETA COOLING CO., LTD", "고객영문주소1": "1, Test-ro, Test-gu,",
                "고객영문주소2": "Seoul", "주소출처": "주소변환"}


def load_short(data, customer):
    from workroom.customers import load_customers, short_name
    return short_name(load_customers(data / CUSTOMER_FILE), customer)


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


def test_new_customer_without_english_name_stops(work):  # noqa: F811  (24.14 공장 · 회사 시스템은 영어만)
    repo, data = work
    _, js = put_po(data, **{"고객명": "베타냉각"})
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요"
    assert any("영어 이름" in r and "고객영문약칭" in r for r in outcome.reasons)
    assert not (data / "T&C출력" / "T&C_PO-1001.xlsx").exists()
    assert not (data / "키인파일출력" / "키인_PO-1001.xlsx").exists()


def test_english_address_without_english_name_stops(work):  # noqa: F811  (예전엔 한글 이름이 약칭이 됐음)
    repo, data = work
    _, js = put_po(data, **{**NEW_CUSTOMER, "고객영문명": ""})
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요" and any("영어 이름" in r for r in outcome.reasons)


def test_english_short_from_extraction_is_used_and_remembered(work):  # noqa: F811
    repo, data = work
    _, js = put_po(data, **{"고객명": "베타냉각", "고객영문약칭": "BETA"})
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons
    assert tc_customer(data) == "BETA" and keyin_customer(data) == "BETA" and ledger_customers(data) == {"BETA"}
    assert load_short(data, "베타냉각") == "BETA"                       # 다음 PO 부터는 묻지 않음
    assert any("BETA" in n and "고객표" in n for n in outcome.notes)


def test_english_short_with_address_saves_same_short(work):  # noqa: F811
    repo, data = work
    _, js = put_po(data, **{**NEW_CUSTOMER, "고객영문약칭": "BETA"})
    assert process_one(repo, js, NOW).status == "성공"
    assert tc_customer(data) == "BETA"
    found = find_address(data / CUSTOMER_FILE, "베타냉각")
    assert found.short == "BETA" and found.name == "BETA COOLING CO., LTD"


def test_hangul_in_extraction_short_is_ignored(work):  # noqa: F811
    repo, data = work
    _, js = put_po(data, **{"고객명": "베타냉각", "고객영문약칭": "베타"})
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요" and any("영어 이름" in r for r in outcome.reasons)


def test_hangul_short_in_customer_table_stops(work):  # noqa: F811
    repo, data = work
    wb = openpyxl.load_workbook(data / CUSTOMER_FILE)
    ws = wb.worksheets[0]
    ws.append(["감마", "감마냉동"])
    wb.save(data / CUSTOMER_FILE)
    _, js = put_po(data, **{"고객명": "감마냉동"})
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요"
    assert any("감마" in r and "한글" in r for r in outcome.reasons)


def keyin_customer(data):
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx").active
    return ws["B3"].value


def test_keyin_customer_cell_uses_same_short_name_as_tc(work):  # noqa: F811  (24.13)
    repo, data = work
    _, js = put_po(data)                                   # 고객표에 있는 고객 → 약칭 ACME
    assert process_one(repo, js, NOW).status == "성공"
    assert keyin_customer(data) == tc_customer(data) == "ACME"


def test_keyin_customer_cell_new_customer_short_name(work):  # noqa: F811
    repo, data = work
    _, js = put_po(data, **NEW_CUSTOMER)
    assert process_one(repo, js, NOW).status == "성공"
    assert keyin_customer(data) == "BETA COOLING"


# ---- 최종 고침 C-5: 영문 상호만 있고 영문 주소가 없어도 약칭은 영문 상호에서 만든다 ----
def test_english_name_without_english_address_still_makes_the_short_name(work):  # noqa: F811
    repo, data = work
    _, js = put_po(data, **{"고객명": "베타냉각", "고객영문명": "BETA COOLING CO., LTD"})
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons
    assert tc_customer(data) == "BETA COOLING" and ledger_customers(data) == {"BETA COOLING"}
    assert load_short(data, "베타냉각") == "BETA COOLING"                       # 고객표에도 같은 약칭(주소는 아직 없음)
    assert find_address(data / CUSTOMER_FILE, "베타냉각") is None
    assert any("주소" in n and "BETA COOLING" in n for n in outcome.notes)


def test_planned_short_ignores_a_hangul_address_but_uses_the_english_name():
    from tests.helpers import ex_good
    from workroom.cidn import planned_short
    ex = ex_good()
    ex.extra.update({"고객영문명": "BETA COOLING CO., LTD", "고객영문주소1": "서울 시험로 1", "고객영문주소2": ""})
    assert planned_short(ex) == "BETA COOLING"
    ex.extra.update({"고객영문명": "베타냉각", "고객영문주소1": ""})
    assert planned_short(ex) is None


# ---- 최종 고침 C3: 새 고객의 약칭이 고객표에서 다른 회사 것이면 PO 를 만들지 않는다 ----
def put_table(data, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["약칭", "고객명에 들어가는 글자", "영문 상호", "주소 1", "주소 2", "확인"])
    for row in rows:
        ws.append(row)
    wb.save(data / CUSTOMER_FILE)


def nothing_made(data):
    assert not (data / "T&C출력" / "T&C_PO-1001.xlsx").exists()
    assert not list((data / "키인파일출력").glob("*.xlsx"))
    assert not (data / "PO누적" / "PO누적.xlsx").exists() or ledger_customers(data) == set()


def test_new_customer_short_taken_by_another_company_stops(work):  # noqa: F811
    repo, data = work
    put_table(data, [["BETA COOLING", "BETA COOLING", "BETA COOLING SYSTEMS INC", "9, Other-ro,", "Busan", None]])
    before = (data / CUSTOMER_FILE).read_bytes()
    _, js = put_po(data, **NEW_CUSTOMER)                     # 영문 상호 BETA COOLING CO., LTD → 약칭 BETA COOLING
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요", outcome
    assert any("약칭 BETA COOLING 이 다른 회사(BETA COOLING SYSTEMS INC)에 이미 있습니다" in r and "고객영문약칭" in r
               for r in outcome.reasons), outcome.reasons
    nothing_made(data)
    assert (data / CUSTOMER_FILE).read_bytes() == before


def test_chosen_english_short_taken_by_another_company_stops(work):  # noqa: F811
    repo, data = work
    put_table(data, [["BETA", "BETA", "BETA TRADING CO., LTD", "9, Other-ro,", "Busan", None]])
    _, js = put_po(data, **{"고객명": "베타냉각", "고객영문약칭": "BETA"})
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요" and any("약칭 BETA 이 다른 회사" in r for r in outcome.reasons), outcome.reasons
    nothing_made(data)


def test_new_customer_short_of_the_same_company_is_fine(work):  # noqa: F811
    repo, data = work
    put_table(data, [["BETA", "BETA", "Beta Cooling Co., Ltd.", "1, Test-ro, Test-gu,", "Seoul", None]])
    _, js = put_po(data, **{**NEW_CUSTOMER, "고객영문약칭": "BETA"})
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons
    assert tc_customer(data) == "BETA"


def test_po_process_skill_explains_short_taken_reason():
    from pathlib import Path
    text = (Path(__file__).parents[1] / ".claude" / "skills" / "po-process" / "SKILL.md").read_text(encoding="utf-8")
    assert "다른 회사" in text and "고객영문약칭" in text
    line = next(l for l in text.splitlines() if "다른 회사" in l)
    assert "고객영문약칭" in line
