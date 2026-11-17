"""프로그램 정보: 어느 판인지(코드 지문), 자료 폴더, 설정. 작업지시서에 붙여 대표가 같은 판에서 확인하게 한다."""
import hashlib
from datetime import date
from pathlib import Path

CODE_FOLDER = "workroom"
CODE_SUFFIXES = {".py", ".ps1"}


def program_print(base: Path) -> str:
    """workroom 폴더의 코드로 만든 지문 12자리. 줄 끝(CRLF · LF) 차이는 무시한다."""
    digest = hashlib.sha256()
    folder = Path(base) / CODE_FOLDER
    files = sorted(p for p in folder.rglob("*") if p.is_file() and p.suffix in CODE_SUFFIXES and "__pycache__" not in p.parts)
    for path in files:
        digest.update(path.relative_to(folder).as_posix().encode("utf-8") + b"\0")
        digest.update(path.read_bytes().replace(b"\r\n", b"\n") + b"\0")
    return digest.hexdigest()[:12]


def report(repo: Path, today: date) -> list[str]:
    """about 명령이 찍는 줄들. 회사 자료의 내용은 넣지 않는다(개수와 상태만)."""
    from workroom.cidn import excel_available
    from workroom.config import ConfigError, data_folder, load_settings
    from workroom.customers import CUSTOMER_FILE, CustomerError, load_customers
    from workroom.factory_codes import FACTORY_FILE, FactoryError, load_factory
    from workroom.markup import MARKUP_FILE, MarkupError, load_markup
    from workroom.po_ledger import LedgerError, read_ledger
    from workroom.records import pending

    code_base = Path(__file__).resolve().parent.parent
    lines = [f"프로그램 지문: {program_print(code_base)}",
             f"엑셀: {'있음' if excel_available() else '없음'}"]
    try:
        data = data_folder(repo)
    except ConfigError as e:
        return lines + [f"자료 폴더: {e}"]
    lines.append(f"자료 폴더: {data}")
    try:
        settings = load_settings(data)
        lines.append(f"설정: 추가결과 {'켬' if settings.extras else '끔'} "
                     f"· 부가세율 {format(settings.cidn.vat, 'f')}% · 양식 {'있음' if (data / settings.cidn.template).is_file() else '없음'}")
    except ConfigError as e:
        lines.append(f"설정: {e}")
    try:
        lines.append(f"마크업표: 파트 {len(load_markup(data / MARKUP_FILE))}개")
    except MarkupError as e:
        lines.append(f"마크업표: {e}")
    try:
        lines.append(f"고객표: 약칭 {len({short for _, short in load_customers(data / CUSTOMER_FILE)})}곳")
    except CustomerError as e:
        lines.append(f"고객표: {e}")
    try:
        lines.append(f"공장코드: 품목 {len(load_factory(data / FACTORY_FILE))}개")
    except FactoryError as e:
        lines.append(f"공장코드: {e}")
    try:
        rows = read_ledger(data)
        lines.append(f"PO누적: PO {len({r.po_no for r in rows})}건 · 품목 {len(rows)}줄")
    except LedgerError as e:
        lines.append(f"PO누적: {e}")
    try:
        lines.append(f"PO입력 폴더: 대기 {len(pending(data, today))}건")
    except OSError as e:
        lines.append(f"PO입력 폴더: 읽지 못함({e})")
    return lines
