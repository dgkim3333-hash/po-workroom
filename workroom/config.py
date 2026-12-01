"""데이터 폴더 위치와 작업실설정.yaml(결과 파일 · 장부의 열 모양)."""
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path

import yaml

LOCATION_FILE = "작업실위치.txt"  # 저장소 루트. 데이터 폴더 경로 한 줄(git 에 올리지 않음)
SETTINGS_FILE = "작업실설정.yaml"  # 데이터 폴더 맨 위
PO_IN = "PO입력"            # 고객 PO PDF
TP_IN = "Approved TP"      # 공장 approved TP PDF
FACTORY_IN = "Factory CIDN"  # 공장 CI · DN · PL PDF
TC_OUT = "T&C출력"          # T&C 묶음 (추가결과를 켜면 파일 1 · 2 · 누적장부도 여기)
KEYIN_OUT = "키인파일출력"
CIDN_OUT = "Factory CIDN출력"      # 공식 고객 CI · DN · PL(공장 서류로 · 손으로) + Factory CIDN누적(설계 「두 폴더」 2026-12-02)
PO_CIDN_OUT = "고객PO기반 CIDN출력"   # 고객 PO 만으로 만든, 회사 안에서 쓰는 고객 CI · DN + 고객PO기반 CIDN누적
CIDN_LEGACY = "CIDN출력"           # 2026-12-02 전에 만든 고객 CI · DN. 새로 쓰지 않고 찾을 때만 본다
ACCUM_DIR = "PO누적"
OLD_IN = "입력"            # 옛 폴더. 만들지도 지우지도 않는다
OLD_OUT = "출력"           # 옛 폴더. 새 결과는 쓰지 않고, 옛 결과를 찾을 때만 본다
SUBFOLDERS = [PO_IN, TP_IN, FACTORY_IN, TC_OUT, KEYIN_OUT, CIDN_OUT, PO_CIDN_OUT, ACCUM_DIR, "확인필요", "추출", "고객메모", "백업",
              "T&C이력"]   # T&C이력: 친구가 복사해 둔 T&C 이력 파일(예전 PO 찾기, 읽기만)


def made_path(data: Path, name: str) -> Path:
    """이미 만든 공식 고객 CI · DN · PL 파일의 자리: Factory CIDN출력 에 있으면 그곳, 없고 예전 CIDN출력 에 있으면 그곳.
    어디에도 없으면 Factory CIDN출력 의 자리(새로 만들 자리)."""
    new = Path(data) / CIDN_OUT / name
    old = Path(data) / CIDN_LEGACY / name
    return old if (not new.exists() and old.exists()) else new


def with_old_copy(path: Path, data: Path) -> list[Path]:
    """새 폴더의 결과 파일 경로 하나와, 같은 이름이 옛 출력 폴더에 있을 때 그 경로(새 것이 먼저). 옛 결과를 찾을 때 쓴다."""
    old = Path(data) / OLD_OUT / Path(path).name
    return [Path(path)] + ([old] if old.exists() else [])
FINGERPRINT_HEADER = "원본지문"  # 장부 맨 끝에 프로그램이 붙이는 열. 설정에서 쓸 수 없다
SOURCES = {
    "PO번호", "발주일", "고객명", "통화", "줄번호", "파트넘버", "품명", "수량", "단가", "금액",
    "마크업%", "처리일시", "원본파일", "납기", "납품처", "담당", "빈칸",
}
FIXED_PREFIX = "고정:"
TC_SECTION = "TC묶음"
EXTRAS_KEY = "추가결과"   # 켬 이면 파일 1 · 파일 2 · 누적장부 두 개도 만든다
ON_WORDS, OFF_WORDS = {"켬", "on", "true", "yes"}, {"끔", "off", "false", "no"}
CIDN_SECTION = "CIDN"
SECTIONS = {"file1": "파일1", "file2": "파일2", "ledger_po": "장부_PO값", "ledger_markup": "장부_마크업값"}


class ConfigError(Exception):
    """설정 · 데이터 폴더 문제. 메시지는 사용자에게 그대로 보인다."""


@dataclass(frozen=True)
class Column:
    header: str
    source: str


@dataclass
class OutputSpec:
    file_name: str
    sheet: str
    columns: list[Column]


@dataclass
class TcSpec:
    """T&C 묶음(T&C 이력 엑셀에 붙여 넣을 한 묶음) 파일."""
    file_name: str = "T&C_{PO번호}.xlsx"
    sheet: str = "T&C"
    rate: Decimal = Decimal("0.0006921")   # 달러 환산(Revenue Base 합계 × 환율). T&C 엑셀 A1 칸과 같은 값


@dataclass
class CidnSpec:
    """고객 CI · DN: 데이터 폴더에 둔 회사 양식 엑셀을 복사해 채운다."""
    template: str = "CIDN양식.xlsx"
    file_name: str = "CIDN_{PO번호}.xlsx"
    vat: Decimal = Decimal("10")   # 부가세율(%)


@dataclass
class Settings:
    file1: OutputSpec
    file2: OutputSpec
    ledger_po: OutputSpec
    ledger_markup: OutputSpec
    tc: TcSpec
    cidn: CidnSpec
    extras: bool = False   # 파일 1 · 파일 2 · 누적장부 두 개도 만드는가


_FILE_COLUMNS = """\
    - {이름: PO No, 값: PO번호}
    - {이름: Order Date, 값: 발주일}
    - {이름: Customer, 값: 고객명}
    - {이름: Line, 값: 줄번호}
    - {이름: Part No, 값: 파트넘버}
    - {이름: Description, 값: 품명}
    - {이름: Qty, 값: 수량}
    - {이름: Unit Price, 값: 단가}
    - {이름: Amount, 값: 금액}
    - {이름: Currency, 값: 통화}
"""
_BOOK_HEAD = """\
    - {이름: Processed At, 값: 처리일시}
    - {이름: Source File, 값: 원본파일}
"""

DEFAULT_SETTINGS_YAML = f"""\
# PO 작업실 설정. 결과 파일 · 장부의 파일 이름 · 시트 이름 · 열(이름과 들어갈 값)을 정한다.
# 값에 쓸 수 있는 것: PO번호 발주일 고객명 통화 줄번호 파트넘버 품명 수량 단가 금액 마크업% 처리일시 원본파일
#                     납기 납품처 담당 빈칸, 또는 "고정:글자"(모든 줄에 같은 글자).
# 파일 2 와 마크업 값 장부에서 단가 · 금액은 마크업을 뺀 값이다.
# 파일 1 · 2 이름에는 {{PO번호}} 가 꼭 있어야 하고, 품명 · 금액 열이 꼭 있어야 한다(Installation fee · Total Amount 행).

# 기본으로 만드는 것은 T&C 묶음과 키인 파일이다(고객 CI · DN 은 출하 때 따로 만든다). 파일 1 · 파일 2 · 누적장부 두 개도 만들려면 켬 으로 바꾼다.
추가결과: 끔

파일1:
  파일명: "PO_{{PO번호}}.xlsx"
  시트: PO
  열:
{_FILE_COLUMNS}
파일2:
  파일명: "PO_{{PO번호}}_마크업.xlsx"
  시트: PO
  열:
{_FILE_COLUMNS}
장부_PO값:
  파일명: "누적장부_PO값.xlsx"
  시트: 품목
  열:
{_BOOK_HEAD}{_FILE_COLUMNS}
장부_마크업값:
  파일명: "누적장부_마크업값.xlsx"
  시트: 품목
  열:
{_BOOK_HEAD}{_FILE_COLUMNS}    - {{이름: Markup %, 값: 마크업%}}

# T&C 묶음: T&C 이력 엑셀 끝에 붙여 넣을 한 묶음(머리글 + 품목 + TOTAL). 환율은 T&C 엑셀 A1 칸의 값.
TC묶음:
  파일명: "T&C_{{PO번호}}.xlsx"
  시트: "T&C"
  환율: "0.0006921"

# 고객 CI · DN: 데이터 폴더에 둔 회사 양식 엑셀(입력 시트 Customer PO, 출력 시트 CI · DN)을 복사해 채운다.
CIDN:
  양식: "CIDN양식.xlsx"
  파일명: "CIDN_{{PO번호}}.xlsx"
  부가세율: "10"
"""


def check_data_folder(path: Path) -> None:
    """데이터 폴더로 쓸 수 있는지. OneDrive · 네트워크 · 상대 경로는 거절한다."""
    text = str(path)
    if text.startswith("\\\\") or text.startswith("//"):
        raise ConfigError(f"네트워크 폴더는 쓸 수 없습니다: {text}. 이 PC 의 로컬 폴더(예: C:\\PO작업실)를 고르세요")
    if "onedrive" in text.casefold():
        raise ConfigError(f"OneDrive 폴더는 쓸 수 없습니다: {text}. 동기화되지 않는 로컬 폴더(예: C:\\PO작업실)를 고르세요")
    if not Path(path).is_absolute():
        raise ConfigError(f"데이터 폴더는 전체 경로로 적어야 합니다(예: C:\\PO작업실): {text}")


def data_folder(repo: Path) -> Path:
    """작업실위치.txt 에 적힌 데이터 폴더."""
    location = Path(repo) / LOCATION_FILE
    try:
        raw = location.read_bytes()
    except FileNotFoundError:
        raise ConfigError("데이터 폴더가 정해지지 않았습니다. 먼저 설치(uv run python -m workroom init)를 하세요") from None
    try:
        text = raw.decode("utf-8-sig").strip()
    except UnicodeDecodeError:   # 메모장에서 「ANSI」로 저장한 파일(검증2 M2)
        try:
            text = raw.decode("cp949").strip()
        except UnicodeDecodeError:
            raise ConfigError(f"{LOCATION_FILE} 의 글자를 읽지 못했습니다. 메모장에서 열어 「UTF-8」로 저장하거나 "
                              "설치(init)를 다시 하세요") from None
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    if not lines:
        raise ConfigError(f"{LOCATION_FILE} 가 비어 있습니다. 설치(init)를 다시 하세요")
    if len(lines) > 1:
        raise ConfigError(f"{LOCATION_FILE} 에는 자료 폴더 경로 한 줄만 적어야 합니다(지금 {len(lines)}줄). "
                          "메모 줄을 지우거나 설치(init)를 다시 하세요")
    text = lines[0]
    if len(text) >= 2 and text[0] == text[-1] and text[0] in "\"'":   # 탐색기 「경로로 복사」는 따옴표로 감싼다(검증6)
        text = text[1:-1].strip()
    return Path(text)


def _spec(raw, section: str, is_file: bool) -> OutputSpec:
    if not isinstance(raw, dict):
        raise ConfigError(f"{SETTINGS_FILE} 의 '{section}' 가 없거나 모양이 틀렸습니다")
    file_name = str(raw.get("파일명") or "").strip()
    sheet = str(raw.get("시트") or "").strip()
    columns_raw = raw.get("열")
    if not file_name.lower().endswith(".xlsx"):
        raise ConfigError(f"{SETTINGS_FILE} '{section}' 파일명은 .xlsx 로 끝나야 합니다: '{file_name}'")
    if is_file and "{PO번호}" not in file_name:
        raise ConfigError(f"{SETTINGS_FILE} '{section}' 파일명에 {{PO번호}} 가 있어야 합니다(PO 마다 다른 파일)")
    if not sheet or len(sheet) > 31 or any(ch in sheet for ch in '[]:*?/\\'):
        raise ConfigError(f"{SETTINGS_FILE} '{section}' 시트 이름이 비었거나 엑셀에서 쓸 수 없습니다: '{sheet}'")
    if not isinstance(columns_raw, list) or not columns_raw:
        raise ConfigError(f"{SETTINGS_FILE} '{section}' 에 열이 없습니다")
    columns, seen = [], set()
    for i, item in enumerate(columns_raw, start=1):
        if not isinstance(item, dict):
            raise ConfigError(f"{SETTINGS_FILE} '{section}' {i}번째 열 모양이 틀렸습니다")
        header = str(item.get("이름") or "").strip()
        source = str(item.get("값") or "").strip()
        if not header:
            raise ConfigError(f"{SETTINGS_FILE} '{section}' {i}번째 열에 이름이 없습니다")
        if header == FINGERPRINT_HEADER:
            raise ConfigError(f"{SETTINGS_FILE} '{section}': 열 이름 '{FINGERPRINT_HEADER}' 는 프로그램이 쓰므로 쓸 수 없습니다")
        if header in seen:
            raise ConfigError(f"{SETTINGS_FILE} '{section}': 열 이름 '{header}' 가 두 번 있습니다")
        if source not in SOURCES and not source.startswith(FIXED_PREFIX):
            raise ConfigError(f"{SETTINGS_FILE} '{section}' 열 '{header}' 의 값 '{source}' 는 쓸 수 없습니다")
        seen.add(header)
        columns.append(Column(header, source))
    if is_file:
        sources = {c.source for c in columns}
        for need in ("품명", "금액"):
            if need not in sources:
                raise ConfigError(f"{SETTINGS_FILE} '{section}' 에 값이 '{need}' 인 열이 있어야 합니다"
                                  "(Installation fee · Total Amount 행을 쓰는 곳)")
    return OutputSpec(file_name, sheet, columns)


def _switch(value, default: bool, where: str) -> bool:
    """켬 · 끔(또는 true · false). 적혀 있지 않으면 기본값."""
    if value is None:
        return default
    if isinstance(value, bool):
        return value
    word = str(value).strip().casefold()
    if word in ON_WORDS:
        return True
    if word in OFF_WORDS:
        return False
    raise ConfigError(f"{SETTINGS_FILE} 의 '{where}' 는 켬 또는 끔 이어야 합니다: '{value}'")


def _tc_spec(raw) -> TcSpec:
    """TC묶음 구역. 옛 설정 파일처럼 구역이 없으면 기본값을 쓴다."""
    if raw is None:
        return TcSpec()
    if not isinstance(raw, dict):
        raise ConfigError(f"{SETTINGS_FILE} 의 '{TC_SECTION}' 모양이 틀렸습니다")
    default = TcSpec()
    file_name = str(raw.get("파일명") or default.file_name).strip()
    sheet = str(raw.get("시트") or default.sheet).strip()
    if not file_name.lower().endswith(".xlsx") or "{PO번호}" not in file_name:
        raise ConfigError(f"{SETTINGS_FILE} '{TC_SECTION}' 파일명은 {{PO번호}} 가 들어가고 .xlsx 로 끝나야 합니다: '{file_name}'")
    if not sheet or len(sheet) > 31 or any(ch in sheet for ch in '[]:*?/\\'):
        raise ConfigError(f"{SETTINGS_FILE} '{TC_SECTION}' 시트 이름이 비었거나 엑셀에서 쓸 수 없습니다: '{sheet}'")
    text = str(raw.get("환율") if raw.get("환율") is not None else default.rate).strip()
    try:
        rate = Decimal(text)
    except InvalidOperation:
        rate = None
    if rate is None or not rate.is_finite() or rate <= 0:
        raise ConfigError(f"{SETTINGS_FILE} '{TC_SECTION}' 환율 '{text}' 이 0 보다 큰 숫자가 아닙니다(예: \"0.0006921\")")
    return TcSpec(file_name, sheet, rate)


def _cidn_spec(raw) -> CidnSpec:
    """CIDN 구역. 없으면 기본값."""
    if raw is None:
        return CidnSpec()
    if not isinstance(raw, dict):
        raise ConfigError(f"{SETTINGS_FILE} 의 '{CIDN_SECTION}' 모양이 틀렸습니다")
    default = CidnSpec()
    template = str(raw.get("양식") or default.template).strip()
    file_name = str(raw.get("파일명") or default.file_name).strip()
    if not template.lower().endswith(".xlsx"):
        raise ConfigError(f"{SETTINGS_FILE} '{CIDN_SECTION}' 양식은 .xlsx 파일 이름이어야 합니다: '{template}'")
    if not file_name.lower().endswith(".xlsx") or "{PO번호}" not in file_name:
        raise ConfigError(f"{SETTINGS_FILE} '{CIDN_SECTION}' 파일명은 {{PO번호}} 가 들어가고 .xlsx 로 끝나야 합니다: '{file_name}'")
    text = str(raw.get("부가세율") if raw.get("부가세율") is not None else default.vat).strip()
    try:
        vat = Decimal(text)
    except InvalidOperation:
        vat = None
    if vat is None or not vat.is_finite() or vat < 0 or vat > 100:
        raise ConfigError(f"{SETTINGS_FILE} '{CIDN_SECTION}' 부가세율 '{text}' 이 0~100 사이 숫자가 아닙니다(예: \"10\")")
    return CidnSpec(template, file_name, vat)   # 옛 설정 파일의 「자동:」 줄은 읽고 무시한다


def load_settings(data: Path) -> Settings:
    path = Path(data) / SETTINGS_FILE
    try:
        raw = yaml.safe_load(path.read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        raise ConfigError(f"{SETTINGS_FILE} 가 없습니다: {path}. 설치(init)를 다시 하세요") from None
    except yaml.YAMLError as e:
        raise ConfigError(f"{SETTINGS_FILE} 를 읽지 못했습니다(모양이 깨짐): {e}") from None
    if not isinstance(raw, dict):
        raise ConfigError(f"{SETTINGS_FILE} 모양이 틀렸습니다")
    specs = {
        attr: _spec(raw.get(section), section, attr in ("file1", "file2"))
        for attr, section in SECTIONS.items()
    }
    return Settings(**specs, tc=_tc_spec(raw.get(TC_SECTION)), cidn=_cidn_spec(raw.get(CIDN_SECTION)),
                    extras=_switch(raw.get(EXTRAS_KEY), False, EXTRAS_KEY))
