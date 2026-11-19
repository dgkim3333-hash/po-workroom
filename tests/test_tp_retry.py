"""검증2 P4: PO누적 사양 코드가 비어 「아직 쓰지 않음」에 갇힌 TP 는, 사양 코드가 생기면(factory-add · 공장코드표 직접 고침)
다시 처리 없이 tp-pending · tp-apply · factory-add 때 다시 맞춰 들어간다. T&C 묶음(eOPF 등)은 건드리지 않는다."""
import openpyxl

from tests.test_cli import run
from tests.test_process import NOW as PO_NOW, put_po, work  # noqa: F401  (work 는 시험 도구)
from tests.test_tp import CODES, put_tp, tp_records
from workroom.factory_codes import FACTORY_FILE, add_codes
from workroom.keyin import KEYIN_SHEET
from workroom.po_ledger import read_ledger
from workroom.process import process_one
from workroom.tp import USED, WAIT

NO_SPEC = CODES[:3] + [(CODES[3][0], CODES[3][1], "")]          # VTS-SENS-LEAK 만 사양 코드 없이


def stuck(repo, data, capsys):
    """사양 코드 하나가 빈 채 PO 를 정리하고, TP 를 넣어 「아직 쓰지 않음」이 되게 한다."""
    add_codes(data / FACTORY_FILE, NO_SPEC, "시험", PO_NOW, data / "백업")
    assert process_one(repo, put_po(data)[1], PO_NOW).status == "성공"
    _, tpjs = put_tp(data)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert out.splitlines()[0] == "결과: 아직 쓰지 않음" and "공장 사양 코드가 없는" in out, out
    tc = data / "T&C출력" / "T&C_PO-1001.xlsx"
    return tpjs, tc, tc.read_bytes()


def put_spec_by_hand(data, spec="ACMEMODEL4/D"):
    wb = openpyxl.load_workbook(data / FACTORY_FILE)
    ws = wb.worksheets[0]
    header = [c.value for c in ws[1]]
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, header.index("고객 품목코드") + 1).value == "VTS-SENS-LEAK":
            ws.cell(r, header.index("공장 사양 코드") + 1).value = spec
    wb.save(data / FACTORY_FILE)


def tp_in(data):
    assert {r.tp for r in read_ledger(data)} == {"Q000001"}
    ws = openpyxl.load_workbook(data / "키인파일출력" / "키인_PO-1001.xlsx")[KEYIN_SHEET]
    assert ws["B5"].value and str(ws["B5"].value).startswith("Q000001")
    assert tp_records(data)[-1]["상태"] == USED and tp_records(data)[-1]["PO번호"] == "PO-1001"


def test_factory_add_with_spec_fills_the_blank_and_releases_the_tp(work, capsys):
    repo, data = work
    _, tc, tc_before = stuck(repo, data, capsys)
    code, out = run(capsys, "--repo", str(repo), "factory-add", "VTS-SENS-LEAK=ACMEMODEL4-00000004:ACMEMODEL4/D")
    assert code == 0, out
    assert "사양 코드" in out and "VTS-SENS-LEAK" in out
    assert "다시 맞춰 넣은 TP: Q000001 → PO PO-1001" in out, out
    assert [r.spec for r in read_ledger(data) if r.part == "VTS-SENS-LEAK"] == ["ACMEMODEL4/D"]
    tp_in(data)
    assert tc.read_bytes() == tc_before                       # T&C 묶음(eOPF · OSC · SALES)은 그대로


def test_hand_edited_factory_table_releases_the_tp_at_tp_pending(work, capsys):
    repo, data = work
    _, tc, tc_before = stuck(repo, data, capsys)
    put_spec_by_hand(data)
    code, out = run(capsys, "--repo", str(repo), "tp-pending")
    assert code == 0 and "다시 맞춰 넣은 TP: Q000001 → PO PO-1001" in out, out
    assert out.strip().splitlines()[-1] == "대기 0건"
    tp_in(data)
    assert tc.read_bytes() == tc_before


def test_hand_edited_factory_table_releases_the_tp_at_tp_apply(work, capsys):
    repo, data = work
    tpjs, tc, tc_before = stuck(repo, data, capsys)
    put_spec_by_hand(data)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(tpjs))
    assert out.splitlines()[0] == "결과: 넣음", out
    tp_in(data)
    assert tc.read_bytes() == tc_before


def test_waiting_tp_that_still_does_not_fit_is_not_recorded_again(work, capsys):
    repo, data = work
    stuck(repo, data, capsys)
    before = len(tp_records(data))
    code, out = run(capsys, "--repo", str(repo), "tp-pending")
    code, out = run(capsys, "--repo", str(repo), "tp-pending")
    assert len(tp_records(data)) == before and tp_records(data)[-1]["상태"] == WAIT
    assert "다시 맞춰" not in out
