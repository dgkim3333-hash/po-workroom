"""가짜 ACME PO PDF 5개(개발 · 인수 시험용). 실제 회사 · 고객 정보는 없다.

양식이 서로 다른 PO 3개(하나는 마크업표 예시에 없는 파트가 있어 확인필요) + 합계가 틀린 PO 1개 + Freight 가 있는 PO 1개.
금액은 소수 자리가 섞이게 한다.
"""
from decimal import Decimal
from pathlib import Path

# 파일 이름 → 처리했을 때 기대하는 결과
EXPECTED = {
    "ACME_Cooling_PO-2001.pdf": "성공",
    "ACME_Datacenter_ADC-77-0412.pdf": "확인필요",   # 마크업표 예시에 없는 파트가 하나 있다
    "ACME_Labs_LAB-2026-015.pdf": "성공",
    "ACME_Cooling_PO-2002_합계틀림.pdf": "확인필요",
    "ACME_Cooling_PO-2003_운임.pdf": "확인필요",
}


def _money(value: Decimal) -> str:
    whole, _, frac = format(value, "f").partition(".")
    text = f"{int(whole):,}"
    return f"{text}.{frac}" if frac else text


def _lines(items):
    """(파트, 품명, 수량, 단가) → (파트, 품명, 수량, 단가, 금액). 금액은 정확한 곱."""
    return [(p, d, Decimal(q), Decimal(u), Decimal(q) * Decimal(u)) for p, d, q, u in items]


def _require_reportlab():
    try:
        from reportlab.lib.pagesizes import A4  # noqa: F401
        from reportlab.pdfgen import canvas  # noqa: F401
    except ImportError:
        raise SystemExit("samples 는 개발용입니다(uv sync --group dev)") from None


def _classic(path: Path, po: str, date: str, lines, total: Decimal, others=()):
    """① 머리 정보 위, 표, 합계 아래."""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    c = canvas.Canvas(str(path), pagesize=A4)
    c.setFont("Helvetica-Bold", 16)
    c.drawString(50, 800, "ACME Cooling Co. - PURCHASE ORDER")
    c.setFont("Helvetica", 10)
    c.drawString(50, 780, f"PO Number: {po}")
    c.drawString(50, 766, f"PO Date: {date}")
    c.drawString(50, 752, "Currency: USD")
    y = 720
    for x, title in zip((50, 170, 330, 390, 470), ("Part No.", "Description", "Qty", "Unit Price", "Amount")):
        c.drawString(x, y, title)
    for part, desc, qty, unit, amount in lines:
        y -= 16
        c.drawString(50, y, part)
        c.drawString(170, y, desc)
        c.drawRightString(360, y, _money(qty))
        c.drawRightString(450, y, _money(unit))
        c.drawRightString(540, y, _money(amount))
    for name, amount in others:
        y -= 16
        c.drawString(170, y, name)
        c.drawRightString(540, y, _money(amount))
    y -= 24
    c.setFont("Helvetica-Bold", 11)
    c.drawString(390, y, "TOTAL")
    c.drawRightString(540, y, f"USD {_money(total)}")
    c.save()


def _boxed_two_pages(path: Path):
    """② 머리 정보가 오른쪽 상자, 품목 표가 2쪽에 걸침."""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    parts = [("VTS-QD-DN25", "Quick disconnect DN25", "6", "1040"), ("VTS-SENS-LEAK", "Leak sensor", "2", "475.25"),
             ("VTS-MFD-12", "Manifold 12 port", "1", "1234.5"), ("ACME-NEW-01", "Mounting kit", "3", "88.10")]
    items = _lines([parts[i % len(parts)] for i in range(56)])
    total = sum(a for *_, a in items)
    c = canvas.Canvas(str(path), pagesize=A4)
    c.setFont("Helvetica-Bold", 14)
    c.drawString(40, 805, "ACME DATACENTER SERVICES")
    c.rect(360, 735, 200, 75)
    c.setFont("Helvetica", 9)
    for i, text in enumerate(("Order No: ADC-77-0412", "Order Date: 2026-11-05", "Buyer: Purchasing Dept.",
                              "Ship To: ACME DC-3", "Currency: US$")):
        c.drawString(368, 798 - i * 13, text)
    y, page = 700, 1
    header = ("#", "Item Code", "Item", "Quantity", "Price/Unit", "Line Total")
    xs = (40, 60, 160, 340, 420, 540)

    def head(y):
        for x, title in zip(xs, header):
            (c.drawRightString if x in (340, 420, 540) else c.drawString)(x, y, title)

    head(y)
    for no, (part, desc, qty, unit, amount) in enumerate(items, start=1):
        y -= 14
        if y < 60:
            c.drawString(40, 40, f"Page {page} of 2 - continued")
            c.showPage()
            c.setFont("Helvetica", 9)
            page, y = 2, 790
            head(y)
            y -= 14
        c.drawString(40, y, str(no))
        c.drawString(60, y, part)
        c.drawString(160, y, desc)
        c.drawRightString(340, y, _money(qty))
        c.drawRightString(420, y, _money(unit))
        c.drawRightString(540, y, _money(amount))
    y -= 22
    c.setFont("Helvetica-Bold", 10)
    c.drawString(380, y, "Grand Total (US$)")
    c.drawRightString(540, y, _money(total))
    c.drawString(40, 40, f"Page {page} of 2")
    c.save()


def _wrapped(path: Path):
    """③ 품명이 두 줄로 감김, 날짜가 일/월 애매한 모양."""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    items = _lines([("VTS-CDU-300", "Coolant distribution unit|300 kW, redundant pumps", "1", "9875.00"),
                    ("VTS-CHL-500RT", "Chiller 500RT|with remote monitoring kit", "2", "15320.75"),
                    ("VTS-FLT-50", "Filter cartridge|50 micron", "12", "0.3745")])
    total = sum(a for *_, a in items)
    c = canvas.Canvas(str(path), pagesize=A4)
    c.setFont("Helvetica", 9)
    c.drawString(40, 810, "ACME Labs Inc.  |  Procurement")
    c.setFont("Helvetica-Bold", 13)
    c.drawString(40, 788, "Purchase Order LAB/2026/015")
    c.setFont("Helvetica", 9)
    c.drawString(40, 772, "Date: 03/11/2026      Terms: Net 30      Currency: USD")
    y = 740
    for x, title in zip((40, 140, 380, 450, 540), ("P/N", "Description", "Qty", "Unit", "Ext.")):
        (c.drawRightString if x >= 380 else c.drawString)(x, y, title)
    for part, desc, qty, unit, amount in items:
        first, second = desc.split("|")
        y -= 16
        c.drawString(40, y, part)
        c.drawString(140, y, first)
        c.drawRightString(380, y, _money(qty))
        c.drawRightString(450, y, _money(unit))
        c.drawRightString(540, y, _money(amount))
        y -= 12
        c.drawString(140, y, second)
    y -= 22
    c.drawString(400, y, "Order Total")
    c.drawRightString(540, y, _money(total))
    c.save()


def make_samples(out: Path) -> list[Path]:
    _require_reportlab()
    out = Path(out)
    out.mkdir(parents=True, exist_ok=True)
    names = list(EXPECTED)
    good = _lines([("VTS-CDU-300", "Coolant unit", "2", "9875.00"), ("VTS-FLT-50", "Filter cartridge", "12", "0.3745"),
                   ("VTS-MFD-12", "Manifold", "3", "1234.5")])
    good_total = sum(a for *_, a in good)
    _classic(out / names[0], "PO-2001", "Nov 3, 2026", good, good_total)
    _boxed_two_pages(out / names[1])
    _wrapped(out / names[2])
    _classic(out / names[3], "PO-2002", "Nov 4, 2026", good, good_total + Decimal("10"))
    _classic(out / names[4], "PO-2003", "Nov 4, 2026", good, good_total + Decimal("120.00"),
             others=[("Freight", Decimal("120.00"))])
    return [out / name for name in names]
