"""코드 이름(설계 「코드 이름」 2026-12-02 대표 결정). 표의 칸은 영어 이름, 글 속에서는 한국어 짧은 이름.

| 표의 칸            | 글 속에서    | 예                  |
|--------------------|--------------|---------------------|
| Item               | 품목         | ACMEITEM0X          |
| Item Code          | 품목코드     | 0120A001            |
| Factory Item       | 공장 품목    | ACMEA               |
| Factory Code       | 공장코드     | ACMEA-00000001      |
| Spec Code          | 사양 코드    | ACMEA/X/1           |
| Factory PO Number  | 공장 PO 번호 | 140000000001        |

2026-12-02 전에 만든 파일에는 옛 칸 이름이 있다. 읽을 때는 canon 으로 새 이름으로 보고, 프로그램이 그 파일을 쓸 때 새 이름으로 바꾼다.
"""
ITEM = "Item"
ITEM_CODE = "Item Code"
FACTORY_ITEM = "Factory Item"
FACTORY_CODE = "Factory Code"
SPEC_CODE = "Spec Code"
FACTORY_PO = "Factory PO Number"

# 옛 칸 이름 → 새 이름
OLD_NAMES = {
    "고객 품목코드": ITEM_CODE,
    "공장 품목코드": FACTORY_CODE,
    "공장 사양 코드": SPEC_CODE,
    "공장 주문번호": FACTORY_PO,
    "품목코드": ITEM_CODE,            # 2026-12-02 에 잠깐 쓴 누적 파일의 칸 이름
}


def canon(name) -> str:
    """칸 이름을 지금 이름으로(앞뒤 빈칸을 떼고, 옛 이름이면 새 이름). 그 밖의 이름은 그대로."""
    text = str(name).strip() if name is not None else ""
    return OLD_NAMES.get(text, text)


def factory_item(factory_code) -> str:
    """공장코드의 `-` 앞부분(공장 품목). `-` 가 없거나 비었으면 빈 글자."""
    text = str(factory_code).strip() if factory_code is not None else ""
    head, sep, _ = text.partition("-")
    return head.strip() if sep and head.strip() else ""
