"""검증2 P10: 고객 이름이 고객표의 짧은 글자(ACME)에만 맞고 영문 상호가 다른 회사면 「비슷한 이름」 — 말없이 다른 회사 주소 · 약칭을 쓰지 않는다."""
import json

import openpyxl
import pytest

from tests.test_cidn import make_template
from tests.test_process import NOW, put_po
from workroom.cidn import resolve_address
from tests.helpers import ex_good
from workroom.customers import CUSTOMER_FILE, find_address, link_name
from workroom.init_data import init_workroom
from workroom.process import process_one

HEADERS = ["약칭", "고객명에 들어가는 글자", "영문 상호", "주소 1", "주소 2", "확인"]


def table(path, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(HEADERS)
    for row in rows:
        ws.append(row)
    wb.save(path)
    return path


@pytest.fixture
def work(tmp_path):
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)          # 가짜 예시 고객표: ACME / 글자 ACME / ACME COOLING CO., LTD
    return repo, data


def test_find_address_marks_a_partial_english_match_as_similar(work):
    _, data = work
    path = data / CUSTOMER_FILE
    assert find_address(path, "ACME Labs Inc.").similar is True
    assert find_address(path, "ACME Datacenter").similar is True
    assert find_address(path, "ACME Cooling Co., Ltd.").similar is False
    assert find_address(path, "ACME COOLING CO., LTD.Korea").similar is False
    assert find_address(path, "ACME").similar is False                  # 글자 그대로 고객 이름
    assert find_address(path, "(주)에이씨엠이 냉각").similar is False     # 한글 이름은 영문 상호와 견줄 수 없어 그대로


def test_import_style_table_short_row_does_not_lend_its_address(tmp_path):
    path = table(tmp_path / CUSTOMER_FILE, [["ACME", "ACME COOLING", "ACME COOLING CO., LTD", "1, Test-ro,", "Seoul", None],
                                            ["ACME", "ACME", None, None, None, None]])
    assert find_address(path, "ACME Labs Inc.").similar is True
    assert find_address(path, "ACME Cooling Co., Ltd.").similar is False


def test_cli_customer_address_says_similar_name(work, capsys):
    from workroom.__main__ import main
    repo, data = work
    assert main(["--repo", str(repo), "customer-address", "ACME Labs Inc."]) == 0
    out = capsys.readouterr().out.strip()
    assert out.startswith("비슷한 이름:") and "주소 있음" not in out, out
    assert "ACME COOLING CO., LTD" in out and "customer-link" in out
    assert main(["--repo", str(repo), "customer-address", "ACME Cooling Co., Ltd."]) == 0
    assert capsys.readouterr().out.startswith("주소 있음:")


def test_customer_link_settles_the_similar_name(work, capsys):
    from workroom.__main__ import main
    repo, data = work
    link_name(data / CUSTOMER_FILE, "ACME", "ACME Labs Inc.", NOW, data / "백업")
    assert find_address(data / CUSTOMER_FILE, "ACME Labs Inc.").similar is False
    assert main(["--repo", str(repo), "customer-address", "ACME Labs Inc."]) == 0
    assert capsys.readouterr().out.startswith("주소 있음:")


def test_process_stops_on_a_similar_name_without_an_english_short(work):
    repo, data = work
    _, js = put_po(data, 고객명="ACME Labs Inc.")
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요", outcome.reasons
    text = " ".join(outcome.reasons)
    assert "ACME COOLING CO., LTD" in text and "customer-link" in text and "고객영문약칭" in text
    assert not any((data / "T&C출력").iterdir())


def test_process_uses_the_chosen_english_short_for_another_company(work):
    repo, data = work
    _, js = put_po(data, 고객명="ACME Labs Inc.", 고객영문약칭="ACME LABS", 고객영문주소1="5, Lab-ro,", 고객영문주소2="Daejeon",
                   주소출처="PO 영문")
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons
    tc = next(p for p in (data / "T&C출력").iterdir() if p.name.startswith("T&C_"))
    cells = [v for row in openpyxl.load_workbook(tc).active.iter_rows(values_only=True) for v in row if v]
    assert "ACME LABS" in cells and "ACME" not in [c for c in cells if isinstance(c, str) and c.strip() == "ACME"]
    found = find_address(data / CUSTOMER_FILE, "ACME Labs Inc.")
    assert (found.short, found.line1, found.similar) == ("ACME LABS", "5, Lab-ro,", False)
    assert find_address(data / CUSTOMER_FILE, "ACME Cooling").short == "ACME"       # 원래 회사 줄은 그대로


def test_ci_does_not_take_the_other_company_address(work, tmp_path):
    repo, data = work
    template = data / "CIDN양식.xlsx"
    make_template(template, partner_rows=())
    block, notes = resolve_address(data, template, ex_good(customer="ACME Labs Inc."))
    assert block is None or "ACME COOLING" not in block
    assert any("일부만" in n and "ACME COOLING CO., LTD" in n for n in notes), notes


def test_ci_with_a_po_address_but_no_english_name_does_not_claim_a_save(work):
    repo, data = work
    template = data / "CIDN양식.xlsx"
    make_template(template, partner_rows=())
    before = openpyxl.load_workbook(data / CUSTOMER_FILE).active.max_row
    ex = ex_good(customer="ACME Labs Inc.", extra={"고객영문주소1": "5, Lab-ro,", "고객영문주소2": "Daejeon", "주소출처": "PO 영문"})
    block, notes = resolve_address(data, template, ex)
    assert block is not None and "5, Lab-ro," in block and "ACME COOLING" not in block
    assert not any("저장했습니다" in n for n in notes), notes
    assert openpyxl.load_workbook(data / CUSTOMER_FILE).active.max_row == before


def test_po_english_name_of_the_same_company_is_not_similar(work):
    """PO 에 적힌 영문 상호(고객영문명)가 고객표의 영문 상호와 같은 회사면 「비슷한 이름」이 아니다(새 약칭 줄을 만들지 않음)."""
    repo, data = work
    _, js = put_po(data, 고객명="ACME Thermal Div.", 고객영문명="ACME Cooling Co., Ltd.")
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons
    found = find_address(data / CUSTOMER_FILE, "ACME Thermal Div.", english="ACME Cooling Co., Ltd.")
    assert found.similar is False and found.short == "ACME"
    shorts = [r[0] for r in openpyxl.load_workbook(data / CUSTOMER_FILE).active.iter_rows(min_row=2, values_only=True)]
    assert "ACME COOLING" not in shorts


# ---- 검증2 E2 I-2: 주소가 아직 없는 다른 회사 줄을 CI 경로가 덮어쓰지 않는다 ----
def test_ci_never_overwrites_another_companys_row_without_address(work):
    repo, data = work
    path = table(data / CUSTOMER_FILE, [["ACME", "ACME", "ACME COOLING CO., LTD", None, None, None]])
    before = [list(r) for r in openpyxl.load_workbook(path).active.iter_rows(values_only=True)]
    template = data / "CIDN양식.xlsx"
    make_template(template, partner_rows=())
    ex = ex_good(customer="ACME Labs Inc.", extra={"고객영문주소1": "5, Lab-ro,", "고객영문주소2": "Daejeon", "주소출처": "PO 영문"})
    block, notes = resolve_address(data, template, ex)
    after = [list(r) for r in openpyxl.load_workbook(path).active.iter_rows(values_only=True)]
    assert after == before, after                               # ACME (COOLING) 줄의 영문 상호 · 주소 칸은 그대로
    assert block is not None and "5, Lab-ro," in block and "ACME COOLING" not in block
    assert any("일부만" in n and "customer-link" in n for n in notes), notes
    assert not any("저장했습니다" in n for n in notes), notes


def test_save_address_refuses_a_similar_row_even_without_names(tmp_path):
    from workroom.customers import CustomerError, save_address
    path = table(tmp_path / CUSTOMER_FILE, [["ACME", "ACME", "ACME COOLING CO., LTD", None, None, None]])
    before = [list(r) for r in openpyxl.load_workbook(path).active.iter_rows(values_only=True)]
    import pytest as _pytest
    with _pytest.raises(CustomerError) as e:
        save_address(path, "ACME Labs Inc.", "", "5, Lab-ro,", "Daejeon", "확인 필요")
    assert "비슷한 이름" in str(e.value) and "customer-link" in str(e.value)
    with _pytest.raises(CustomerError):            # 다른 회사 영문 상호를 그 줄에 쓰지 않는다(약칭도 같게 주어도)
        save_address(path, "ACME Labs Inc.", "ACME LABS INC.", "5, Lab-ro,", "Daejeon", "확인 필요", "ACME")
    assert [list(r) for r in openpyxl.load_workbook(path).active.iter_rows(values_only=True)] == before


# ---- 검증2 E3-1: 영문 상호 칸이 빈 줄에 다른 회사 영문 상호 · 주소가 들어가지 않는다 ----
def test_name_less_row_is_not_lent_to_another_company(tmp_path):
    data = tmp_path
    path = table(data / CUSTOMER_FILE, [["ACME", "ACME", None, None, None, "영어 이름만 입력, 주소 확인 필요"]])
    template = data / "CIDN양식.xlsx"
    make_template(template, partner_rows=())
    ex = ex_good(customer="ACME Labs Inc.", extra={"고객영문명": "ACME Labs Inc.", "고객영문주소1": "5, Lab-ro,",
                                                    "고객영문주소2": "Daejeon", "주소출처": "PO 영문"})
    block, notes = resolve_address(data, template, ex)
    rows = [list(r) for r in openpyxl.load_workbook(path).active.iter_rows(values_only=True)]
    assert rows[1] == ["ACME", "ACME", None, None, None, "영어 이름만 입력, 주소 확인 필요"], rows   # ACME 줄은 그대로
    assert block is not None and "5, Lab-ro," in block
    assert all(r[0] != "ACME" or r[3] is None for r in rows[1:]), rows


def test_save_address_refuses_a_name_less_row_of_another_company(tmp_path):
    from workroom.customers import CustomerError, save_address
    path = table(tmp_path / CUSTOMER_FILE, [["ACME", "ACME", None, None, None, None]])
    with pytest.raises(CustomerError):      # 같은 약칭으로는 쓰지 않는다(ACME 줄은 다른 회사일 수 있음)
        save_address(path, "ACME Labs Inc.", "ACME Labs Inc.", "5, Lab-ro,", "Daejeon", "확인 필요", "ACME")
    assert save_address(path, "ACME Labs Inc.", "ACME Labs Inc.", "5, Lab-ro,", "Daejeon", "확인 필요") == "ACME LABS"
    rows = [list(r) for r in openpyxl.load_workbook(path).active.iter_rows(values_only=True)]
    assert rows[1] == ["ACME", "ACME", None, None, None, None]            # ACME 줄은 그대로, 새 줄로
    path = table(tmp_path / "t2.xlsx", [["ACME", "ACME", None, None, None, None]])
    link_name(path, "ACME", "ACME Labs Inc.", NOW, tmp_path / "백업")     # 같은 회사라고 이으면 채운다
    assert save_address(path, "ACME Labs Inc.", "ACME Labs Inc.", "5, Lab-ro,", "Daejeon", "확인 필요") == "ACME"


def test_english_only_path_saves_the_english_name(work):
    from workroom.cidn import remember_address
    repo, data = work
    ex = ex_good(customer="(주)베타 냉각", extra={"고객영문명": "Beta Cooling Co., Ltd."})
    notes = remember_address(data, ex)
    rows = [list(r) for r in openpyxl.load_workbook(data / CUSTOMER_FILE).active.iter_rows(values_only=True)]
    mine = [r for r in rows if r[0] == "BETA COOLING"]
    assert mine and mine[0][2] == "Beta Cooling Co., Ltd." and mine[0][3] is None, (rows, notes)


def test_no_address_note_uses_the_po_customer_name_when_similar(work):
    repo, data = work
    template = data / "CIDN양식.xlsx"
    make_template(template, partner_rows=())
    block, notes = resolve_address(data, template, ex_good(customer="ACME Labs Inc."))
    assert block is None
    last = notes[-1]
    assert "'ACME Labs Inc.' 의 주소가 없어" in last and "'ACME' 의 주소가 없어" not in last, notes


# ---- 검증2 E4-1: 다른 회사 알림 끝의 길 안내 · 구두점만 다른 옛 줄은 채움 ----
HINT = "같은 회사야」(customer-link"


def test_short_taken_and_similar_notes_end_with_the_link_hint(work):
    from workroom.cidn import remember_address
    from workroom.customers import ShortTaken
    repo, data = work
    e = ShortTaken("ACME", "ACME COOLING CO., LTD", "ACME Labs Inc.")
    assert "「ACME Labs Inc. 는 ACME COOLING CO., LTD 와 같은 회사야」(customer-link \"ACME\" \"ACME Labs Inc.\")" in str(e), str(e)
    assert str(e).endswith("아니면 새 고객으로 둡니다")
    notes = remember_address(data, ex_good(customer="ACME Labs Inc.", extra={"고객영문약칭": "ACME"}))
    assert any(HINT in n and "아니면 새 고객으로 둡니다" in n for n in notes), notes
    template = data / "CIDN양식.xlsx"
    make_template(template, partner_rows=())
    _, notes = resolve_address(data, template, ex_good(customer="ACME Labs Inc."))
    assert any(HINT in n for n in notes), notes
    _, js = put_po(data, 고객명="ACME Labs Inc.")
    outcome = process_one(repo, js, NOW)
    assert any(HINT in r for r in outcome.reasons), outcome.reasons


def test_name_less_row_differing_only_in_punctuation_is_filled(tmp_path):
    from workroom.customers import save_address
    path = table(tmp_path / CUSTOMER_FILE, [["ACME COOLING", "Acme Cooling", None, None, None, None]])
    assert save_address(path, "ACME COOLING CO., LTD.", "ACME COOLING CO., LTD.", "1, Test-ro,", "Seoul", "확인") == "ACME COOLING"
    rows = [list(r) for r in openpyxl.load_workbook(path).active.iter_rows(values_only=True)]
    assert rows[1][:4] == ["ACME COOLING", "Acme Cooling", "ACME COOLING CO., LTD.", "1, Test-ro,"], rows
