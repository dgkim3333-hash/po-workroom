import pytest

from workroom.config import (
    DEFAULT_SETTINGS_YAML, SETTINGS_FILE, ConfigError, Column, check_data_folder, data_folder, load_settings,
)


def write_settings(tmp_path, text):
    (tmp_path / SETTINGS_FILE).write_text(text, encoding="utf-8")
    return tmp_path


def test_rejects_onedrive_path():
    with pytest.raises(ConfigError, match="OneDrive"):
        check_data_folder(__import__("pathlib").Path(r"C:\Users\x\OneDrive\PO"))


def test_rejects_network_path():
    with pytest.raises(ConfigError, match="네트워크"):
        check_data_folder(__import__("pathlib").Path(r"\\server\share\PO"))


def test_rejects_relative_path():
    with pytest.raises(ConfigError, match="전체 경로"):
        check_data_folder(__import__("pathlib").Path("PO작업실"))


def test_accepts_local_path(tmp_path):
    check_data_folder(tmp_path / "PO작업실")


def test_data_folder_needs_init(tmp_path):
    with pytest.raises(ConfigError, match="init"):
        data_folder(tmp_path)


def test_data_folder_reads_location(tmp_path):
    (tmp_path / "작업실위치.txt").write_text(str(tmp_path / "data") + "\n", encoding="utf-8")
    assert data_folder(tmp_path) == tmp_path / "data"


def test_default_settings_load(tmp_path):
    s = load_settings(write_settings(tmp_path, DEFAULT_SETTINGS_YAML))
    assert s.file1.file_name == "PO_{PO번호}.xlsx"
    assert s.file2.file_name == "PO_{PO번호}_마크업.xlsx"
    assert s.file1.sheet == "PO"
    assert Column("Part No", "파트넘버") in s.file1.columns
    assert s.ledger_po.file_name == "누적장부_PO값.xlsx"
    assert s.ledger_markup.file_name == "누적장부_마크업값.xlsx"
    assert Column("Markup %", "마크업%") in s.ledger_markup.columns
    assert Column("Markup %", "마크업%") not in s.ledger_po.columns
    assert s.ledger_po.columns[0] == Column("Processed At", "처리일시")


def test_missing_settings_file(tmp_path):
    with pytest.raises(ConfigError, match=SETTINGS_FILE):
        load_settings(tmp_path)


def test_settings_unknown_source_rejected(tmp_path):
    text = DEFAULT_SETTINGS_YAML.replace("값: 품명", "값: 설명", 1)
    with pytest.raises(ConfigError, match="설명"):
        load_settings(write_settings(tmp_path, text))


def test_settings_file_name_needs_po_no(tmp_path):
    text = DEFAULT_SETTINGS_YAML.replace('"PO_{PO번호}.xlsx"', '"PO.xlsx"', 1)
    with pytest.raises(ConfigError, match="PO번호"):
        load_settings(write_settings(tmp_path, text))


def test_settings_needs_desc_and_amount_columns(tmp_path):
    text = DEFAULT_SETTINGS_YAML.replace("    - {이름: Amount, 값: 금액}\n", "", 1)
    with pytest.raises(ConfigError, match="금액"):
        load_settings(write_settings(tmp_path, text))


def test_fixed_value_column(tmp_path):
    text = DEFAULT_SETTINGS_YAML.replace("    - {이름: Currency, 값: 통화}\n",
                                         "    - {이름: Currency, 값: 통화}\n    - {이름: Branch, 값: \"고정:KR\"}\n", 1)
    s = load_settings(write_settings(tmp_path, text))
    assert Column("Branch", "고정:KR") in s.file1.columns


def test_reserved_header_rejected(tmp_path):
    text = DEFAULT_SETTINGS_YAML.replace("{이름: Currency, 값: 통화}", "{이름: 원본지문, 값: 통화}", 1)
    with pytest.raises(ConfigError, match="원본지문"):
        load_settings(write_settings(tmp_path, text))


def test_broken_yaml(tmp_path):
    with pytest.raises(ConfigError, match=SETTINGS_FILE):
        load_settings(write_settings(tmp_path, "파일1: [깨짐"))
