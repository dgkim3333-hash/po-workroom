"""일을 시작하기 전에 엑셀에 열린 파일을 알려 준다(설계 24.5).

열린 파일이 있으면 PDF 를 다 읽은 뒤 저장하는 순간에야 「보류」로 멈춘다. 그 전에, 대기목록을 줄 때 맨 위에 한 줄로 알린다.
"""
from pathlib import Path

from workroom.config import ACCUM_DIR, CIDN_LEGACY, CIDN_OUT, KEYIN_OUT, PO_CIDN_OUT, SETTINGS_FILE, TC_OUT
from workroom.excel_out import ReadOnlyFileError, is_locked

OPEN_PREFIX = "열린 파일:"

# 일마다 프로그램이 고치거나 읽는 파일(데이터 폴더 기준). 끝이 /*.xlsx 면 그 폴더의 엑셀 모두.
WATCH = {
    "po": ["처리기록.csv", "마크업표.xlsx", "고객표.xlsx", "공장코드.xlsx", SETTINGS_FILE, f"{ACCUM_DIR}/PO누적.xlsx",
           "TP기록.csv", f"{TC_OUT}/누적장부_PO값.xlsx", f"{TC_OUT}/누적장부_마크업값.xlsx"],
    "tp": ["TP기록.csv", f"{ACCUM_DIR}/PO누적.xlsx", f"{KEYIN_OUT}/*.xlsx"],
    "factory": ["공장서류기록.csv", "출하기록.csv", "처리기록.csv", f"{ACCUM_DIR}/PO누적.xlsx", "고객표.xlsx", "CIDN양식.xlsx",
                SETTINGS_FILE, f"{CIDN_OUT}/*.xlsx", f"{CIDN_LEGACY}/*.xlsx"],
    "po-cidn": ["고객PO기반기록.csv", "고객표.xlsx", "CIDN양식.xlsx", SETTINGS_FILE, f"{PO_CIDN_OUT}/*.xlsx"],
}


def open_files(data: Path, kind: str) -> list[str]:
    """그 일(po · tp · factory)에 쓰는 파일 가운데 엑셀 등에 열려 있는 것의 이름(폴더/파일). 없으면 빈 목록."""
    data = Path(data)
    found: list[str] = []
    for pattern in WATCH[kind]:
        folder, _, name = pattern.rpartition("/")
        base = data / folder if folder else data
        paths = sorted(base.glob(name)) if "*" in name else [base / name]
        for path in paths:
            if path.name.startswith("~$"):
                continue
            name = f"{folder}/{path.name}" if folder else path.name
            try:
                if is_locked(path):
                    found.append(name)
            except ReadOnlyFileError:
                found.append(f"{name}(읽기 전용 — 파일 속성에서 해제)")
    return found


def open_files_line(data: Path, kind: str) -> str | None:
    """열린 파일이 있으면 대기목록 맨 위에 찍을 한 줄. 없으면 None."""
    names = open_files(data, kind)
    if not names:
        return None
    return f"{OPEN_PREFIX} {', '.join(names)} — 엑셀(또는 그 파일을 연 프로그램)에서 닫은 뒤 다시 말씀해 주세요. 열려 있으면 저장할 때 멈춥니다"
