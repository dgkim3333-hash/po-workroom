"""품목(Item) 찾기: 이미 정리한 PO 들에서 품목코드 → 품목 짝을 모은다(설계 「코드 이름」 4절 · 2026-12-02 품명 칸 추가).

읽기만 한다. 공장코드표의 Item 칸에 적는 일은 factory_codes.note_items 가 한다(빈 칸일 때만 · 다른 값이 있으면 바꾸지 않음).
"""
from pathlib import Path

from workroom.extraction import Unreadable, load_extraction
from workroom.markup import item_from, item_prefix
from workroom.po_ledger import read_ledger
from workroom.records import SUCCESS, latest_by_fingerprint

EXTRACT_FOLDER = "추출"


def known_items(data: Path) -> list[tuple[str, str]]:
    """(품목, 품목코드 글)들. 근거: ① PO누적에 「품목-품목코드」로 적힌 줄 ② 지금 성공 상태인 PO 의 읽어 둔 내용(품목코드 칸 · 품명 칸).

    취소했거나 확인필요로 남은 PO 의 읽어 둔 내용은 근거로 쓰지 않는다. 읽을 수 없는 파일은 건너뛴다.
    """
    data = Path(data)
    pairs: list[tuple[str, str]] = []
    try:
        for row in read_ledger(data):
            if item_prefix(row.part):
                pairs.append((item_prefix(row.part), row.part))
    except Exception:
        pass
    try:
        good = {print_ for print_, row in latest_by_fingerprint(data).items() if row.get("상태") == SUCCESS}
    except Exception:
        good = set()
    folder = data / EXTRACT_FOLDER
    for path in sorted(folder.glob("*.json")) if folder.is_dir() else []:
        try:
            ex = load_extraction(path)
        except Exception:
            continue                                   # PO 의 읽은 내용이 아니거나(공장 서류 · TP) 모양이 틀린 파일
        if isinstance(ex, Unreadable) or ex.fingerprint not in good:
            continue
        for line in ex.lines:
            item = item_from(line.part, line.desc)
            if item:
                pairs.append((item, line.part))
    return pairs
