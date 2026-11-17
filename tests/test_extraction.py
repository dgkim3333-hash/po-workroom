import copy
import json
from datetime import date
from decimal import Decimal

import pytest

from workroom.extraction import SCHEMA_EXAMPLE, Extraction, ExtractionError, Unreadable, load_extraction


def write_json(tmp_path, data=None, **overrides):
    body = copy.deepcopy(SCHEMA_EXAMPLE if data is None else data)
    body.update(overrides)
    path = tmp_path / "x.json"
    path.write_text(json.dumps(body, ensure_ascii=False), encoding="utf-8")
    return path


def test_valid_extraction_loads(tmp_path):
    ex = load_extraction(write_json(tmp_path))
    assert isinstance(ex, Extraction)
    assert ex.po_no == "PO-1001"
    assert ex.lines[0].amount == Decimal("177750.00")
    assert ex.lines[0].no == 1
    assert ex.date == date(2026, 11, 3)
    assert ex.total == Decimal("177750.00")
    assert ex.others == []


def test_others_parsed(tmp_path):
    ex = load_extraction(write_json(tmp_path, 기타금액=[{"이름": "Freight", "금액": "120.00"}]))
    assert ex.others == [("Freight", Decimal("120.00"))]


def test_unreadable_returns_reason(tmp_path):
    data = {"원본파일": "a.pdf", "원본지문": "a" * 64, "읽기상태": "읽지 못함", "읽지못한이유": "스캔 그림 PDF"}
    result = load_extraction(write_json(tmp_path, data))
    assert isinstance(result, Unreadable)
    assert result.reason == "스캔 그림 PDF"
    assert result.source == "a.pdf"


def test_missing_required_field_names_field(tmp_path):
    data = copy.deepcopy(SCHEMA_EXAMPLE)
    del data["고객명"]
    with pytest.raises(ExtractionError, match="고객명"):
        load_extraction(write_json(tmp_path, data))


def test_bad_amount_names_line(tmp_path):
    data = copy.deepcopy(SCHEMA_EXAMPLE)
    data["품목"].append({"파트넘버": "B", "품명": "b", "수량": "1", "단가": "1", "금액": "1.234,50"})
    with pytest.raises(ExtractionError, match="2번째 품목"):
        load_extraction(write_json(tmp_path, data))


def test_bad_iso_date_rejected(tmp_path):
    with pytest.raises(ExtractionError, match="발주일"):
        load_extraction(write_json(tmp_path, 발주일="2026-13-01"))


def test_empty_iso_date_allowed(tmp_path):
    ex = load_extraction(write_json(tmp_path, 발주일=""))
    assert ex.date is None
    assert ex.date_text == "Nov 3, 2026"


def test_zero_qty_rejected(tmp_path):
    data = copy.deepcopy(SCHEMA_EXAMPLE)
    data["품목"][0]["수량"] = "0"
    with pytest.raises(ExtractionError, match="수량이 0"):
        load_extraction(write_json(tmp_path, data))


def test_no_lines_rejected(tmp_path):
    with pytest.raises(ExtractionError, match="품목"):
        load_extraction(write_json(tmp_path, 품목=[]))


def test_bad_fingerprint_rejected(tmp_path):
    with pytest.raises(ExtractionError, match="원본지문"):
        load_extraction(write_json(tmp_path, 원본지문="a" * 63))


def test_bad_state_rejected(tmp_path):
    with pytest.raises(ExtractionError, match="읽기상태"):
        load_extraction(write_json(tmp_path, 읽기상태="몰라"))


def test_not_json_rejected(tmp_path):
    path = tmp_path / "x.json"
    path.write_text("{ 깨짐", encoding="utf-8")
    with pytest.raises(ExtractionError, match="JSON"):
        load_extraction(path)


def test_extra_fields_kept(tmp_path):
    ex = load_extraction(write_json(tmp_path, 납기="2026-12-01", 담당="Kim"))
    assert ex.extra["납기"] == "2026-12-01"
    assert ex.extra["담당"] == "Kim"


def euro(**overrides):
    data = copy.deepcopy(SCHEMA_EXAMPLE)
    data.update(숫자표기="1.234,56", 통화="EUR", PO합계="3.000,00",
                품목=[{"파트넘버": "A", "품명": "a", "수량": "2", "단가": "1.500,00", "금액": "3.000,00"}])
    data.update(overrides)
    return data


def test_european_style_parsed(tmp_path):
    ex = load_extraction(write_json(tmp_path, euro()))
    assert ex.lines[0].price == Decimal("1500.00") and ex.total == Decimal("3000.00")


def test_ambiguous_dot_thousands_rejected(tmp_path):
    data = copy.deepcopy(SCHEMA_EXAMPLE)
    data.update(PO합계="3.000", 품목=[{"파트넘버": "A", "품명": "a", "수량": "2", "단가": "1.500", "금액": "3.000"}])
    with pytest.raises(ExtractionError, match="애매"):
        load_extraction(write_json(tmp_path, data))


def test_us_three_decimals_with_other_forms_ok(tmp_path):
    data = copy.deepcopy(SCHEMA_EXAMPLE)
    data.update(PO합계="1,503.75", 품목=[{"파트넘버": "A", "품명": "a", "수량": "2", "단가": "1.250", "금액": "2.50"},
                                         {"파트넘버": "B", "품명": "b", "수량": "1", "단가": "1,501.25", "금액": "1,501.25"}])
    ex = load_extraction(write_json(tmp_path, data))
    assert ex.lines[0].price == Decimal("1.250")


def test_ambiguous_comma_thousands_in_eu_rejected(tmp_path):
    with pytest.raises(ExtractionError, match="애매"):
        load_extraction(write_json(tmp_path, euro(PO합계="3,000", 품목=[
            {"파트넘버": "A", "품명": "a", "수량": "2", "단가": "1,500", "금액": "3,000"}])))


def test_missing_number_style_rejected(tmp_path):
    data = copy.deepcopy(SCHEMA_EXAMPLE)
    del data["숫자표기"]
    with pytest.raises(ExtractionError, match="숫자표기"):
        load_extraction(write_json(tmp_path, data))


# --- 현장(파일 이름에서 뽑은 현장 이름 → T&C PJT/USD 첫 줄)

def test_site_is_read_as_written(tmp_path):
    ex = load_extraction(write_json(tmp_path, 현장=" ACME 시험센터 "))
    assert ex.extra["현장"] == "ACME 시험센터"          # 앞뒤 공백만 지우고 글자는 그대로


def test_site_missing_is_empty(tmp_path):
    old = {k: v for k, v in SCHEMA_EXAMPLE.items() if k != "현장"}   # 현장 칸이 없던 예전 추출 파일
    assert load_extraction(write_json(tmp_path, old)).extra["현장"] == ""
