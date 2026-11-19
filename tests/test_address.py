"""고객 주소: 고객표 → PO 에서 읽은 주소(주소변환 결과) 순서로 정하고, 새 주소는 고객표에 저장한다(PO 정리 때도)."""
import json
from datetime import datetime

import openpyxl
import pytest

from tests.helpers import ex_good
from tests.test_cidn import make_template
from tests.test_process import put_po
from workroom import customers
from workroom.cidn import NO_ADDRESS, excel_available, remember_address, resolve_address
from workroom.customers import CUSTOMER_FILE, CustomerError, find_address, save_address, short_name, load_customers
from workroom.extraction import SCHEMA_EXAMPLE, load_extraction
from workroom.init_data import init_workroom

NOW = datetime(2026, 11, 15, 16, 0, 5)
HEADERS = ["약칭", "고객명에 들어가는 글자", "영문 상호", "주소 1", "주소 2", "확인"]


def table(path, rows, headers=HEADERS):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)
    return path


def rows_of(path):
    return [list(row) for row in openpyxl.load_workbook(path).active.iter_rows(values_only=True)]


# ---- 고객표 ----

def test_example_table_has_the_address_columns(tmp_path):
    customers.write_example_customers(tmp_path / CUSTOMER_FILE)
    assert rows_of(tmp_path / CUSTOMER_FILE)[0] == HEADERS


def test_find_address_uses_any_row_of_the_same_short_name(tmp_path):
    path = table(tmp_path / CUSTOMER_FILE, [
        ["ACME", "에이씨엠이", None, None, None, None],
        ["ACME", "ACME", "ACME COOLING CO., LTD", "1, Test-ro, Test-gu,", "Seoul", "자동 입력, 확인 필요"],
        ["OTHER", "Other", "OTHER CORP", "2, Test-ro,", "Busan", None],
    ])
    found = find_address(path, "(주)에이씨엠이 냉각")
    assert (found.short, found.name, found.line1, found.line2) == ("ACME", "ACME COOLING CO., LTD", "1, Test-ro, Test-gu,", "Seoul")
    assert found.note == "자동 입력, 확인 필요"
    assert find_address(path, "Other Corp").note == ""
    assert find_address(path, "Nobody Inc") is None


def test_find_address_reads_an_old_two_column_table(tmp_path):
    path = table(tmp_path / CUSTOMER_FILE, [["ACME", "ACME"]], headers=HEADERS[:2])
    assert find_address(path, "ACME Cooling") is None
    assert find_address(tmp_path / "없는파일.xlsx", "ACME") is None


def test_save_address_adds_a_new_customer(tmp_path):
    path = table(tmp_path / CUSTOMER_FILE, [["OTHER", "Other", "OTHER CORP", "2, Test-ro,", "Busan", None]])
    short = save_address(path, "(주)에이씨엠이 냉각", "Acme Cooling Co., Ltd.", "1, Test-ro, Test-gu,", "Seoul", "자동 입력(주소변환), 확인 필요")
    assert short == "ACME COOLING"
    assert rows_of(path)[-1] == ["ACME COOLING", "에이씨엠이 냉각", "Acme Cooling Co., Ltd.", "1, Test-ro, Test-gu,", "Seoul",
                                 "자동 입력(주소변환), 확인 필요"]
    assert len(rows_of(path)) == 3
    assert short_name(load_customers(path), "(주)에이씨엠이 냉각") == "ACME COOLING"
    assert find_address(path, "주식회사 에이씨엠이 냉각").line2 == "Seoul"


def test_save_address_without_an_english_name_never_makes_a_korean_short(tmp_path):
    """설계 24.14: 영문 상호 · 영어 약칭이 없으면 한글 고객 이름을 약칭으로 만들지 않는다(고객표는 그대로)."""
    path = table(tmp_path / CUSTOMER_FILE, [])
    before = rows_of(path)
    with pytest.raises(customers.NoEnglishShort) as e:
        save_address(path, "(주)에이씨엠이 냉각", "", "1, Test-ro,", "Seoul", "확인 필요")
    assert "영어" in str(e.value) and isinstance(e.value, CustomerError)
    with pytest.raises(customers.NoEnglishShort):
        save_address(path, "(주)에이씨엠이 냉각", "", "1, Test-ro,", "Seoul", "확인 필요", "에이씨엠이")   # 준 약칭이 한글이어도
    assert rows_of(path) == before
    assert save_address(path, "(주)에이씨엠이 냉각", "", "1, Test-ro,", "Seoul", "확인 필요", "ACME KR") == "ACME KR"


def test_save_address_fills_an_existing_customer_and_widens_an_old_table(tmp_path):
    path = table(tmp_path / CUSTOMER_FILE, [["ACME", "ACME"], ["ACME", "에이씨엠이"]], headers=HEADERS[:2])
    # 영문 상호가 없는 옛 줄은 고객 이름이 글자 그대로일 때만 채운다(검증2 E3 — 짧은 글자만 맞은 다른 회사가 빌려 쓰지 않게)
    short = save_address(path, "ACME", "ACME COOLING CO., LTD", "1, Test-ro,", "Seoul", "확인 필요")
    assert short == "ACME"
    assert rows_of(path) == [HEADERS, ["ACME", "ACME", "ACME COOLING CO., LTD", "1, Test-ro,", "Seoul", "확인 필요"],
                             ["ACME", "에이씨엠이", None, None, None, None]]


def test_save_address_never_overwrites_an_address(tmp_path):
    path = table(tmp_path / CUSTOMER_FILE, [["ACME", "ACME", "ACME COOLING CO., LTD", "1, Test-ro,", "Seoul", None]])
    before = rows_of(path)
    save_address(path, "ACME Cooling", "X", "9, Other-ro,", "Busan", "확인 필요")
    assert rows_of(path) == before


def test_save_address_reports_an_open_file(tmp_path):
    path = table(tmp_path / CUSTOMER_FILE, [])
    with open(path, "rb"):
        with pytest.raises(CustomerError, match="열려"):
            save_address(path, "ACME Cooling", "ACME", "1, Test-ro,", "Seoul", "확인 필요")


# ---- 추출 JSON 의 주소 칸 ----

ADDRESS_KEYS = ("고객주소", "고객영문명", "고객영문주소1", "고객영문주소2", "주소출처")


def test_schema_has_the_address_keys():
    for key in ADDRESS_KEYS:
        assert SCHEMA_EXAMPLE[key] == ""


def test_extraction_carries_the_address(tmp_path):
    body = dict(SCHEMA_EXAMPLE, 고객주소="서울특별시 시험구 시험로 1", 고객영문주소1="1, Test-ro, Test-gu,", 고객영문주소2="Seoul",
                주소출처="주소변환")
    path = tmp_path / "x.json"
    path.write_text(json.dumps(body, ensure_ascii=False), encoding="utf-8")
    ex = load_extraction(path)
    assert ex.extra["고객영문주소1"] == "1, Test-ro, Test-gu," and ex.extra["주소출처"] == "주소변환" and ex.extra["고객영문명"] == ""
    old = {key: value for key, value in SCHEMA_EXAMPLE.items() if key not in ADDRESS_KEYS}
    path.write_text(json.dumps(old, ensure_ascii=False), encoding="utf-8")
    assert load_extraction(path).extra["고객영문주소1"] == ""       # 옛 추출 파일도 읽는다


# ---- 주소 정하기 ----

@pytest.fixture
def work(tmp_path):
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    table(data / CUSTOMER_FILE, [])
    template = data / "CIDN양식.xlsx"
    make_template(template, partner_rows=(("PARTNER CO., LTD", "7, Old-ro,", "Seoul"),))
    return repo, data, template


def with_address(**extra):
    base = dict(고객주소="", 고객영문명="", 고객영문주소1="", 고객영문주소2="", 주소출처="")
    base.update(extra)
    return base


def test_customer_table_wins(work):
    _, data, template = work
    table(data / CUSTOMER_FILE, [["ACME", "ACME", "ACME COOLING CO., LTD", "1, Test-ro,", "Seoul", None]])
    block, notes = resolve_address(data, template, ex_good(extra=with_address(고객영문주소1="9, Other-ro,", 고객영문주소2="Busan")))
    assert block == "ACME COOLING CO., LTD\n1, Test-ro,\nSeoul\nSouth Korea" and notes == []


def test_customer_table_check_mark_is_passed_on(work):
    _, data, template = work
    table(data / CUSTOMER_FILE, [["ACME", "ACME", "ACME COOLING CO., LTD", "1, Test-ro,", "Seoul", "자동 입력(주소변환), 확인 필요"]])
    block, notes = resolve_address(data, template, ex_good(extra=with_address()))
    assert block.startswith("ACME COOLING CO., LTD") and len(notes) == 1 and "확인" in notes[0] and "ACME" in notes[0]


def test_resolve_address_ignores_template_hidden_sheet(work):   # 고객표에 없으면 숨은 시트에 있어도 주소 없음
    _, data, template = work
    block, notes = resolve_address(data, template, ex_good(customer="Partner Co", extra=with_address()))
    assert block is None and "주소가 없어" in notes[0] and "양식" not in notes[0]


def test_new_customer_address_is_used_and_saved(work):
    _, data, template = work
    ex = ex_good(customer="(주)에이씨엠이 냉각", extra=with_address(
        고객주소="서울특별시 시험구 시험로 1", 고객영문명="Acme Cooling Co., Ltd.", 고객영문주소1="1, Test-ro, Test-gu,",
        고객영문주소2="Seoul", 주소출처="주소변환"))
    block, notes = resolve_address(data, template, ex)
    assert block == "Acme Cooling Co., Ltd.\n1, Test-ro, Test-gu,\nSeoul\nSouth Korea"
    assert len(notes) == 1 and "고객표" in notes[0] and "확인" in notes[0]
    saved = rows_of(data / CUSTOMER_FILE)[-1]
    assert saved[:5] == ["ACME COOLING", "에이씨엠이 냉각", "Acme Cooling Co., Ltd.", "1, Test-ro, Test-gu,", "Seoul"]
    assert "주소변환" in saved[5] and "확인 필요" in saved[5]
    again, notes = resolve_address(data, template, ex_good(customer="(주)에이씨엠이 냉각", extra=with_address()))
    assert again == block and "확인" in notes[0]         # 두 번째부터는 고객표에서


def test_one_line_english_address_is_split_into_two(work):
    _, data, template = work
    ex = ex_good(customer="New Corp", extra=with_address(고객영문주소1="12 Sample-ro, Sample-gu, Sample-si, Gyeonggi-do, Korea",
                                                         주소출처="PO 영문"))
    block, _ = resolve_address(data, template, ex)
    assert block == "New Corp\n12, Sample-ro, Sample-gu,\nSample-si, Gyeonggi-do\nSouth Korea"


def test_korean_text_is_never_put_in_the_address(work):
    _, data, template = work
    ex = ex_good(customer="New Corp", extra=with_address(고객영문주소1="서울특별시 시험구 시험로 1", 주소출처="주소변환"))
    block, notes = resolve_address(data, template, ex)
    assert block is None and any("한글" in note for note in notes)
    assert len(rows_of(data / CUSTOMER_FILE)) == 1          # 저장하지 않는다


def test_unknown_customer_without_address(work):
    _, data, template = work
    block, notes = resolve_address(data, template, ex_good(customer="New Corp", extra=with_address(고객주소="서울특별시 시험구 시험로 1")))
    assert block is None and len(notes) == 1
    assert NO_ADDRESS in notes[0] and "고객표" in notes[0] and "서울특별시 시험구 시험로 1" in notes[0]


def test_address_is_still_used_when_the_table_cannot_be_saved(work):
    _, data, template = work
    ex = ex_good(customer="New Corp", extra=with_address(고객영문주소1="1, Test-ro,", 고객영문주소2="Seoul", 주소출처="주소변환"))
    with open(data / CUSTOMER_FILE, "rb"):
        block, notes = resolve_address(data, template, ex)
    assert block == "New Corp\n1, Test-ro,\nSeoul\nSouth Korea"
    assert any("저장하지 못했습니다" in note for note in notes)


# ---- 명령 ----

def test_cli_customer_address(work, capsys):
    from workroom.__main__ import main
    repo, data, _ = work
    table(data / CUSTOMER_FILE, [["ACME", "ACME", "ACME COOLING CO., LTD", "1, Test-ro,", "Seoul", None]])
    assert main(["--repo", str(repo), "customer-address", "ACME Cooling"]) == 0
    assert capsys.readouterr().out.strip() == "주소 있음: ACME COOLING CO., LTD / 1, Test-ro, / Seoul"
    assert main(["--repo", str(repo), "customer-address", "Partner Co"]) == 0
    assert capsys.readouterr().out.strip() == "주소 없음"        # 양식의 숨은 시트는 보지 않는다
    assert main(["--repo", str(repo), "customer-address", "Nobody"]) == 0
    assert capsys.readouterr().out.strip() == "주소 없음"


# ---- 실제 엑셀 ----

@pytest.mark.skipif(not excel_available(), reason="엑셀이 없는 PC")
def test_cidn_shows_the_new_customer_address(work):
    from workroom.cidn import make_cidn
    from workroom.process import process_one
    repo, data, _ = work
    _, js = put_po(data, 고객명="(주)에이씨엠이 냉각", 고객영문명="Acme Cooling Co., Ltd.", 고객영문주소1="1, Test-ro, Test-gu,",
                   고객영문주소2="Seoul", 주소출처="주소변환")
    assert process_one(repo, js, NOW).status == "성공"
    result = make_cidn(repo, "PO-1001", None, NOW, extraction=js)
    ci = openpyxl.load_workbook(result.xlsx)["CI"]
    assert ci["G10"].value == "Acme Cooling Co., Ltd.\n1, Test-ro, Test-gu,\nSeoul\nSouth Korea"
    assert any("고객표" in note for note in result.notes)


def test_remember_address_saves_for_a_new_customer(work):
    _, data, _ = work
    ex = ex_good(customer="Gamma Corp", extra=with_address(고객영문명="GAMMA CORP", 고객영문주소1="9, Test-ro,", 고객영문주소2="Busan", 주소출처="주소변환"))
    notes = remember_address(data, ex)
    assert find_address(data / CUSTOMER_FILE, "Gamma Corp").line1 == "9, Test-ro,"
    assert len(notes) == 1 and "고객표" in notes[0] and "확인" in notes[0]
    assert remember_address(data, ex) == []          # 이미 있으면 아무것도 하지 않는다


def test_remember_address_does_nothing_without_english_address(work):
    _, data, _ = work
    assert remember_address(data, ex_good(customer="Gamma Corp", extra=with_address())) == []


# ---- 49-2: PO 정리 때의 알림은 CI · DN 을 말하지 않는다(그때는 CI · DN 이 없다) ----
def test_po_time_address_note_points_to_the_customer_table(work):
    _, data, _ = work
    ex = ex_good(customer="New Corp", extra=with_address(고객영문주소1="1, Test-ro,", 고객영문주소2="Seoul", 주소출처="주소변환"))
    notes = remember_address(data, ex)
    assert len(notes) == 1 and "고객표의 주소를 확인하고, 맞으면 확인 칸을 지우세요" in notes[0] and "CI · DN" not in notes[0], notes
    with open(data / CUSTOMER_FILE, "rb"):
        notes = remember_address(data, ex_good(customer="Other Corp", extra=with_address(고객영문주소1="2, Test-ro,")))
    assert len(notes) == 1 and "저장하지 못했습니다" in notes[0] and "CI · DN" not in notes[0], notes


# ---- 최종 고침 C-3: 영문 글자는 낱말 단위로 맞춘다(TASK 에 SK, PACMEX 에 ACME 가 걸리지 않게) ----
@pytest.mark.parametrize("customer, expected", [
    ("TASK Systems", None), ("PACMEX Ltd", None), ("Skyline Co", None),
    ("ACME Cooling", "ACME"), ("(주)ACME냉각", "ACME"), ("acme-korea", "ACME"), ("SK Hynix", "SK"), ("sk", "SK"),
])
def test_short_name_matches_english_keywords_as_whole_words(customer, expected):
    table_ = [("acme", "ACME"), ("sk", "SK")]
    assert short_name(table_, customer) == expected


def test_short_name_english_phrase_and_korean_longest_match():
    assert short_name([("acme cooling", "AC")], "ACME COOLING CO., LTD") == "AC"
    assert short_name([("acme cooling", "AC")], "ACME COOLINGS") is None
    korean = [("에이씨엠이", "A"), ("에이씨엠이 냉각", "B")]
    assert short_name(korean, "(주)에이씨엠이 냉각") == "B" and short_name(korean, "에이씨엠이전자") == "A"


def test_find_and_save_address_do_not_borrow_a_shorter_english_name(tmp_path):
    path = table(tmp_path / CUSTOMER_FILE, [["ACME", "ACME", "ACME COOLING CO., LTD", "1, Test-ro,", "Seoul", None],
                                            ["SK", "SK", "SK CORP", "3, Test-ro,", "Ulsan", None]])
    assert find_address(path, "PACMEX Ltd") is None and find_address(path, "TASK Systems") is None
    short = save_address(path, "PACMEX Ltd", "PACMEX LTD", "5, Test-ro,", "Daegu", "확인 필요")
    assert short == "PACMEX" and rows_of(path)[-1][:4] == ["PACMEX", "PACMEX Ltd", "PACMEX LTD", "5, Test-ro,"]
    assert find_address(path, "PACMEX Ltd").line2 == "Daegu" and find_address(path, "ACME Cooling").line2 == "Seoul"


def test_cli_customer_address_uses_whole_words(tmp_path, capsys, monkeypatch):
    from tests.test_cli import run
    import workroom.__main__ as cli
    table(tmp_path / CUSTOMER_FILE, [["SK", "SK", "SK CORP", "3, Test-ro,", "Ulsan", None]])
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    assert run(capsys, "--repo", str(tmp_path), "customer-address", "TASK Systems")[1].strip() == "주소 없음"
    assert run(capsys, "--repo", str(tmp_path), "customer-address", "SK Hynix")[1].startswith("주소 있음: SK CORP")


# ---- 최종 고침 C-4: 고객표를 고치기 전에 백업한다 ----
def test_save_address_backs_up_the_table_before_writing(tmp_path):
    path = table(tmp_path / CUSTOMER_FILE, [["OTHER", "Other", "OTHER CORP", "2, Test-ro,", "Busan", None]])
    before = path.read_bytes()
    save_address(path, "ACME Cooling", "ACME COOLING CO., LTD", "1, Test-ro,", "Seoul", "확인 필요", now=NOW)
    copies = list((tmp_path / "백업").glob("고객표_*.xlsx"))
    assert [c.name for c in copies] == ["고객표_20261115_160005.xlsx"] and copies[0].read_bytes() == before
    save_address(path, "ACME Cooling", "X", "9, Other-ro,", "Busan", "확인 필요", now=NOW)    # 바꿀 것이 없으면 백업도 없다
    assert len(list((tmp_path / "백업").glob("고객표_*.xlsx"))) == 1


# ---- 최종 고침 C2-1: 글자 끝이 문장 부호면 그쪽은 경계를 보지 않고, 영문 글자 뒤의 숫자 · 한글은 경계로 본다 ----
@pytest.mark.parametrize("key, customer, expected", [
    ("acme co., ltd.", "ACME Co., Ltd.Korea", "X"),        # 글자 끝이 「.」 → 뒤에 영문자가 붙어도 맞음
    ("a.c.m.e.", "A.C.M.E.KOREA", "X"),
    ("acme", "ACME2공장", "X"), ("acme", "ACME1", "X"),      # 영문 글자 뒤의 숫자 · 한글은 경계
    ("acme", "ACMECOOLING", None),                          # 뒤에 영문자가 붙으면 다른 낱말
    ("acme", "PACMEX", None), ("acme", "2ACME", None),
    ("sk", "TASK", None), ("sk", "SKY", None), ("sk", "SK2", "X"), ("sk", "SK하이닉스", "X"),
])
def test_short_name_boundary_only_on_alphanumeric_ends(key, customer, expected):
    assert short_name([(key, "X")], customer) == expected


# ---- 최종 고침 C2-3: 새 줄의 약칭이 다른 회사 것이면 그 약칭으로 줄을 쓰지 않는다 ----
def test_save_address_refuses_a_short_name_of_another_company(tmp_path):
    from workroom.customers import ShortTaken
    path = table(tmp_path / CUSTOMER_FILE, [["ACME", "ACME", "ACME COOLING CO., LTD", "1, Test-ro,", "Seoul", None]])
    before = path.read_bytes()
    with pytest.raises(ShortTaken) as e:
        save_address(path, "베타상사", "BETA TRADING CO., LTD", "5, Test-ro,", "Daegu", "확인 필요", "ACME")
    assert e.value.short == "ACME" and e.value.owner == "ACME COOLING CO., LTD"
    assert "약칭 ACME 이 다른 회사에 이미 있습니다" in str(e.value)
    assert path.read_bytes() == before and not (tmp_path / "백업").exists()
    with pytest.raises(ShortTaken):          # 영어 이름만 저장할 때도(영문 상호를 모르면 같은 회사인지 알 수 없다)
        save_address(path, "베타상사", "", "", "", "영어 이름만", "ACME")
    assert path.read_bytes() == before
    assert find_address(path, "베타상사") is None


def test_save_address_same_company_under_its_own_short_is_still_saved(tmp_path):
    path = table(tmp_path / CUSTOMER_FILE, [["ACME", "ACME", "ACME COOLING CO., LTD", "1, Test-ro,", "Seoul", None]])
    assert save_address(path, "에이씨엠이냉각", "Acme Cooling Co., Ltd.", "1, Test-ro,", "Seoul", "확인 필요", "ACME") == "ACME"
    assert find_address(path, "에이씨엠이냉각").name == "ACME COOLING CO., LTD"


def test_remember_address_reports_short_taken_as_check_needed(work):
    _, data, _ = work
    table(data / CUSTOMER_FILE, [["ACME", "ACME", "ACME COOLING CO., LTD", "1, Test-ro,", "Seoul", None]])
    before = (data / CUSTOMER_FILE).read_bytes()
    ex = ex_good(customer="베타상사", extra=with_address(고객영문명="ACME Co., Ltd.", 고객영문주소1="5, Test-ro,",
                                                       고객영문주소2="Daegu", 주소출처="주소변환"))
    notes = remember_address(data, ex)
    assert (data / CUSTOMER_FILE).read_bytes() == before
    assert len(notes) == 1 and notes[0].startswith("확인필요:") and "약칭 ACME 이 다른 회사에 이미 있습니다" in notes[0], notes
    address, notes = resolve_address(data, data / "CIDN양식.xlsx", ex)    # CI · DN 은 이 PO 의 주소(다른 회사 주소 아님)
    assert address == "ACME Co., Ltd.\n5, Test-ro,\nDaegu\nSouth Korea"
    assert any(n.startswith("확인필요:") and "다른 회사" in n for n in notes), notes
    assert find_address(data / CUSTOMER_FILE, "베타상사") is None
    only_name = ex_good(customer="베타상사", extra=with_address(고객영문명="ACME Co., Ltd."))
    notes = remember_address(data, only_name)
    assert (data / CUSTOMER_FILE).read_bytes() == before
    assert any(n.startswith("확인필요:") and "다른 회사" in n for n in notes), notes


def test_process_reports_short_taken_and_does_not_borrow_the_address(work):
    from workroom.process import process_one
    repo, data, _ = work
    table(data / CUSTOMER_FILE, [["ACME", "ACME", "ACME COOLING CO., LTD", "1, Test-ro,", "Seoul", None]])
    _, js = put_po(data, 고객명="베타상사", 고객영문명="ACME Co., Ltd.", 고객영문주소1="5, Test-ro,", 고객영문주소2="Daegu",
                   주소출처="주소변환")
    outcome = process_one(repo, js, NOW)        # C3: 새 고객 약칭이 다른 회사 것이면 PO 를 만들지 않는다
    assert outcome.status == "확인필요" and any("다른 회사" in r for r in outcome.reasons), outcome.reasons
    assert find_address(data / CUSTOMER_FILE, "베타상사") is None


# ---- 검증2 T3: 24.14 이전에 정리한 한글 고객 PO 의 CI · DN 이 고객표에 한글 약칭 줄을 만들지 않는다 ----
def test_old_korean_po_ci_path_never_saves_a_korean_short(work):
    _, data, template = work
    before = rows_of(data / CUSTOMER_FILE)
    ex = ex_good(customer="(주)베타 산업", extra=with_address(고객영문주소1="3, Test-ro,", 고객영문주소2="Busan", 주소출처="주소변환"))
    block, notes = resolve_address(data, template, ex)
    assert rows_of(data / CUSTOMER_FILE) == before                  # 한글 약칭 줄을 만들지 않았다
    assert block is not None and "3, Test-ro," in block             # 이번 서류의 주소는 PO 에서 읽은 대로 쓴다
    assert any("영어" in n and "고객표" in n for n in notes), notes
    assert not any("닫아 두면" in n for n in notes), notes          # 「엑셀에 열려 있음」 안내로 잘못 말하지 않는다
