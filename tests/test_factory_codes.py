import openpyxl
import pytest

from workroom.factory_codes import (CUSTOMER_COLUMN, FACTORY_COLUMN, FACTORY_FILE, SPEC_COLUMN, FactoryCode,
                                    FactoryError, customers_for, factory_for, load_factory, spec_key,
                                    write_example_factory)
from workroom.init_data import init_workroom


def make(tmp_path, rows, header=(CUSTOMER_COLUMN, FACTORY_COLUMN, SPEC_COLUMN)):
    path = tmp_path / FACTORY_FILE
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(list(header))
    for row in rows:
        ws.append(list(row))
    wb.save(path)
    return path


def test_load_factory_matches_model_code_form(tmp_path):
    table = load_factory(make(tmp_path, [("MODEL-01234567", "ACMEMODEL1-00000001", "ACMEMODEL1/A")]))
    found = factory_for(table, "01234567")
    assert found.factory == "ACMEMODEL1-00000001"
    assert found == FactoryCode("MODEL-01234567", "ACMEMODEL1-00000001", "ACMEMODEL1/A")
    assert factory_for(table, "99999999") is None


def test_load_factory_conflict_raises(tmp_path):
    path = make(tmp_path, [("01234567", "ACMEMODEL1-00000001", ""), ("MODEL-01234567", "ACMEMODEL1-00000002", "")])
    with pytest.raises(FactoryError, match="다른 공장 코드"):
        load_factory(path)


def test_load_factory_same_factory_twice_ok_and_blank_skipped(tmp_path):
    path = make(tmp_path, [("01234567", "ACMEMODEL1-00000001", ""), ("MODEL-01234567", "acmemodel1-00000001", ""),
                           ("11111111", "", "x")])
    table = load_factory(path)
    assert len(table) == 1


def test_load_factory_missing_file_is_empty(tmp_path):
    assert load_factory(tmp_path / FACTORY_FILE) == {}


def test_load_factory_needs_first_two_columns(tmp_path):
    with pytest.raises(FactoryError, match="Item Code"):
        load_factory(make(tmp_path, [("a", "b")], header=("가", "나")))


def test_spec_key_ignores_backslash_and_spaces():
    assert spec_key("\\ACMEMODEL1/A/B/ 0001") == spec_key("ACMEMODEL1/A/B/0001")
    assert spec_key(" acme/a ") == "ACME/A"


def test_customers_for_ignores_case_and_spaces(tmp_path):
    table = load_factory(make(tmp_path, [("01234567", "ACMEMODEL1-00000001", ""),
                                         ("22222222", "ACMEMODEL1-00000001", ""),
                                         ("33333333", "OTHER-1", "")]))
    found = customers_for(table, " acmemodel1-00000001 ")
    assert sorted(f.customer for f in found) == ["01234567", "22222222"]


def test_example_factory_loads(tmp_path):
    write_example_factory(tmp_path / FACTORY_FILE)
    table = load_factory(tmp_path / FACTORY_FILE)
    assert factory_for(table, "01234567").spec == "ACMEMODEL1/A/B/C"


def test_init_writes_example_factory(tmp_path):
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    assert (data / FACTORY_FILE).exists()
    before = (data / FACTORY_FILE).read_bytes()
    init_workroom(repo, data)
    assert (data / FACTORY_FILE).read_bytes() == before


def test_load_factory_same_factory_different_spec_raises(tmp_path):
    path = make(tmp_path, [("01234567", "ACMEMODEL1-00000001", "ACMEMODEL1/A"),
                           ("MODEL-01234567", "ACMEMODEL1-00000001", "ACMEMODEL1/B")])
    with pytest.raises(FactoryError, match="사양 코드"):
        load_factory(path)


def test_load_factory_duplicate_adopts_later_spec_when_first_empty(tmp_path):
    path = make(tmp_path, [("01234567", "ACMEMODEL1-00000001", ""),
                           ("MODEL-01234567", "ACMEMODEL1-00000001", "ACMEMODEL1/A")])
    assert factory_for(load_factory(path), "01234567").spec == "ACMEMODEL1/A"


# ---- 작업 9: 캡처로 공장코드 넣기(add_codes) ----
from datetime import datetime

from workroom.factory_codes import add_codes, parse_factory_entry

ADD_NOW = datetime(2026, 11, 16, 9, 30, 0)


@pytest.mark.parametrize("text, expected", [
    ("01234567=ACMEMODEL1-00000001", ("01234567", "ACMEMODEL1-00000001", "")),
    ("VTS-MFD-12=ACMEMODEL2-00000002:ACMEMODEL2/X", ("VTS-MFD-12", "ACMEMODEL2-00000002", "ACMEMODEL2/X")),
    (" 01234567 = ACME-1 : A/B/C ", ("01234567", "ACME-1", "A/B/C")),
])
def test_parse_factory_entry(text, expected):
    assert parse_factory_entry(text) == expected


@pytest.mark.parametrize("text", ["01234567", "=ACME-1", "01234567=", "01234567=:A"])
def test_parse_factory_entry_rejects(text):
    with pytest.raises(FactoryError, match="고객코드=공장코드"):
        parse_factory_entry(text)



@pytest.mark.parametrize("text", ["01234567=ACMEMODEL1-00000001:ACMEMODEL1/A공장", "01234567=공장ACMEMODEL1-00000001",
                                  "01234567=ACMEMODEL1-0000000１"])
def test_parse_factory_entry_rejects_korean_or_wide_letters(text):
    """캡처 여러 장을 읽다 옆 캡처의 한글이 붙는 실수(2026-11-21 시험): 공장 · 사양 코드에 한글 · 전각 글자면 넣지 않는다."""
    with pytest.raises(FactoryError, match="글자 확인"):
        parse_factory_entry(text)


def test_factory_add_with_korean_spec_changes_nothing(tmp_path, capsys):
    from tests.test_cli import run, setup
    from workroom.factory_codes import FACTORY_FILE
    repo, data = setup(tmp_path, capsys)
    before = (data / FACTORY_FILE).read_bytes()
    code, out = run(capsys, "--repo", str(repo), "factory-add", "02345678=ACMEMODEL9-00000009:ACMEMODEL9/A공장",
                    "--source", "캡처")
    assert code == 1 and "글자 확인" in out and (data / FACTORY_FILE).read_bytes() == before

def test_add_codes_adds_new_and_keeps_existing(tmp_path):
    path = make(tmp_path, [("01234567", "ACMEMODEL1-00000001", "ACMEMODEL1/A")])
    report = add_codes(path, [("MODEL-01234567", "ACMEMODEL1-00000001", ""),
                              ("00123456", "ACMEMODEL2-00000002", "ACMEMODEL2/X")],
                       "캡처", ADD_NOW, tmp_path / "백업")
    assert report.added == ["00123456"]
    assert report.same == ["MODEL-01234567"]
    assert report.different == []
    assert report.backup is not None and report.backup.exists()
    table = load_factory(path)
    assert table["01234567"].factory == "ACMEMODEL1-00000001"          # 바뀌지 않음
    assert table["00123456"] == FactoryCode("00123456", "ACMEMODEL2-00000002", "ACMEMODEL2/X")
    ws = openpyxl.load_workbook(path).worksheets[0]
    assert ws["B3"].value == "00123456" and ws["B3"].number_format == "@"   # 앞자리 0 이 지켜진다(Item Code 칸)
    assert ws["D3"].number_format == "@" and ws["C3"].value == "ACMEMODEL2"   # Factory Code 칸 · Factory Item 은 저절로
    assert "캡처" in " ".join(str(c.value) for c in ws[3])


def test_add_codes_nothing_new_writes_nothing(tmp_path):
    path = make(tmp_path, [("01234567", "ACMEMODEL1-00000001", "")])
    before = path.read_bytes()
    report = add_codes(path, [("01234567", "acmemodel1-00000001", "")], "캡처", ADD_NOW, tmp_path / "백업")
    assert report.added == [] and report.same == ["01234567"] and report.backup is None
    assert path.read_bytes() == before


def test_add_codes_different_spec_is_reported_not_changed(tmp_path):
    path = make(tmp_path, [("01234567", "ACMEMODEL1-00000001", "ACMEMODEL1/A")])
    report = add_codes(path, [("01234567", "ACMEMODEL1-00000001", "ACMEMODEL1/B")], "캡처", ADD_NOW, tmp_path / "백업")
    assert report.added == [] and len(report.different) == 1
    assert load_factory(path)["01234567"].spec == "ACMEMODEL1/A"


def test_add_codes_duplicate_entry_raises(tmp_path):
    path = make(tmp_path, [])
    with pytest.raises(FactoryError, match="두 번"):
        add_codes(path, [("01234567", "A-1", ""), ("MODEL-01234567", "A-1", "")], "캡처", ADD_NOW, tmp_path / "백업")


def test_add_codes_locked_writes_nothing(tmp_path, monkeypatch):
    path = make(tmp_path, [])
    before = path.read_bytes()
    monkeypatch.setattr("workroom.excel_out.is_locked", lambda p: True)
    with pytest.raises(FactoryError, match="열려 있습니다"):
        add_codes(path, [("01234567", "A-1", "")], "캡처", ADD_NOW, tmp_path / "백업")
    assert path.read_bytes() == before and not (tmp_path / "백업").exists()


def test_spec_key_ignores_option_number_order_and_trailing_slash():
    """11-29 실제 서류: TP 와 공장 CI 가 끝의 추가 사양 번호를 다른 순서로 적고, CI 는 끝에 '/' 를 붙이기도 한다."""
    assert spec_key("ACME1/A/B/X/000300/000100/000200") == spec_key("\\ACME1/A/B/X/000100/000200/000300/")
    assert spec_key("ACME1/A/B/") == "ACME1/A/B"
    assert spec_key("ACME1/B/A") != spec_key("ACME1/A/B")              # 자리마다 뜻이 다른 글자는 순서를 지킨다
    assert spec_key("ACME1/3/1") != spec_key("ACME1/1/3")              # 한 자리 숫자도 자리 글자다
    assert spec_key("ACME1/A/000200/B/000100") == "ACME1/A/000200/B/000100"   # 끝에 이어진 번호 묶음만 차례를 맞춘다
    assert spec_key("000200/000100") == "000200/000100"                # 맨 앞은 모델 이름
    # 6자리가 아닌 숫자는 자리 글자일 수 있다 — 순서를 지킨다(다른 사양을 같다고 보면 틀린 PO 에 TP 가 들어간다)
    assert spec_key("ACME1/A/0400/0230") != spec_key("ACME1/A/0230/0400")
    assert spec_key("ACME1/A/04000/02300") != spec_key("ACME1/A/02300/04000")
    assert spec_key("ACME1/A/0400000/0230000") != spec_key("ACME1/A/0230000/0400000")
    assert spec_key("") == "" and spec_key(None) == ""


def test_unconfirmed_rows_lists_auto_added_lines(tmp_path):
    """11-29: 시험 때 캡처로 넣은 가짜 값이 「확인 필요」인 채 실제 표에 남아 있었다 — 점검이 그런 줄을 보여 준다."""
    import openpyxl
    from workroom.factory_codes import unconfirmed_rows
    path = tmp_path / "공장코드.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Item Code", "Factory Code", "Spec Code", "품명", "출처", "넣은 날", "확인", "메모"])
    ws.append(["01234567", "ACMEMODEL1-00000001", "ACMEMODEL1/A", None, "캡처", "2026-11-17", "자동 입력(캡처) 2026-11-17, 확인 필요", None])
    ws.append(["01234568", "ACMEMODEL2-00000002", None, None, "사이트(크롬확장)", "2026-11-18", "자동 입력(사이트(크롬확장)) 2026-11-18, 확인 필요", None])
    ws.append(["01234569", "ACMEMODEL3-00000003", None, None, "캡처", "2026-11-17", None, None])          # 사람이 확인하고 지운 줄
    ws.append(["01234570", "ACMEMODEL4-00000004", None, None, None, None, "가짜 예시입니다. 지우고 실제 코드를 적으세요", None])
    wb.save(path)
    assert unconfirmed_rows(path) == [("01234567", "ACMEMODEL1-00000001", "캡처", "2026-11-17"),
                                      ("01234568", "ACMEMODEL2-00000002", "사이트(크롬확장)", "2026-11-18")]
    assert unconfirmed_rows(tmp_path / "없음.xlsx") == []
