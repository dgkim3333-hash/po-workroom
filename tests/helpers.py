"""시험용 가짜 자료(ACME). 실제 회사 · 고객 정보는 쓰지 않는다."""
from datetime import date
from decimal import Decimal

from workroom.extraction import Extraction, Line
from workroom.markup import part_key

FP = "a" * 64


def D(text: str) -> Decimal:
    return Decimal(text)


def ex_good(**overrides) -> Extraction:
    data = dict(
        source="ACME_PO_1001.pdf", fingerprint=FP, po_no="PO-1001", date_text="Nov 3, 2026",
        date=date(2026, 11, 3), customer="ACME Cooling", currency="USD",
        lines=[Line(1, "VTS-CDU-300", "Coolant unit", D("18"), D("9875.00"), D("177750.00"))],
        total=D("177750.00"), others=[], extra={}, memo="",
    )
    data.update(overrides)
    return Extraction(**data)


def ex_four_lines(**overrides) -> Extraction:
    lines = [
        Line(1, "VTS-CDU-300", "Coolant unit", D("10"), D("9700"), D("97000")),
        Line(2, "VTS-MFD-12", "Manifold", D("4"), D("1850"), D("7400")),
        Line(3, "VTS-QD-DN25", "Quick disconnect", D("6"), D("1040"), D("6240")),
        Line(4, "VTS-SENS-LEAK", "Leak sensor", D("1"), D("950"), D("950")),
    ]
    return ex_good(lines=lines, total=D("111590"), **overrides)


def table_four() -> dict[str, Decimal]:
    return {part_key("VTS-CDU-300"): D("3"), part_key("VTS-MFD-12"): D("2"),
            part_key("VTS-QD-DN25"): D("3"), part_key("VTS-SENS-LEAK"): D("0")}
