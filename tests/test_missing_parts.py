"""마크업표에 없는 품목이 하나라도 있으면 결과를 만들지 않고 확인필요로 보낸다(0% 로 계산한 서류가 나가지 않게)."""
import json
from datetime import datetime

import openpyxl
import pytest

from tests.test_process import FOUR_LINES, put_po
from workroom.__main__ import main
from workroom.init_data import init_workroom
from workroom.markup import MARKUP_FILE
from workroom.process import process_one
from workroom.records import fingerprint, pending

NOW = datetime(2026, 11, 16, 9, 0, 5)


@pytest.fixture
def work(tmp_path):
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    return repo, data


def one_missing():
    return [dict(FOUR_LINES[0], 파트넘버="NEW-PART-9")] + FOUR_LINES[1:]


def all_missing():
    return [dict(line, 파트넘버=f"MODEL {i}") for i, line in enumerate(FOUR_LINES, start=1)]


def add_to_markup(data, part, rate):
    path = data / MARKUP_FILE
    wb = openpyxl.load_workbook(path)
    wb.active.append([part, rate])
    wb.save(path)


def test_one_missing_part_stops_the_po(work):
    repo, data = work
    _, js = put_po(data, 품목=one_missing())
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요"
    assert len(outcome.reasons) == 1
    reason = outcome.reasons[0]
    assert "NEW-PART-9" in reason and "마크업표" in reason and "1개" in reason and "0" in reason
    assert "모델명" not in reason                          # 일부만 없을 때는 모델명 이야기를 하지 않는다
    assert list((data / "T&C출력").iterdir()) == []
    note = (data / "확인필요" / "ACME_PO_1001.pdf.txt").read_text(encoding="utf-8-sig")
    assert "NEW-PART-9" in note


def test_all_parts_missing_points_at_the_part_number_column(work):
    repo, data = work
    _, js = put_po(data, 품목=all_missing())
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요"
    reason = outcome.reasons[0]
    assert "4개" in reason and "모두" in reason and "품목코드" in reason and "모델명" in reason


def test_part_registered_with_zero_is_not_missing(work):
    repo, data = work
    _, js = put_po(data)                                   # VTS-SENS-LEAK 는 예시 마크업표에 0 으로 있다
    assert process_one(repo, js, NOW).status == "성공"


def test_po_comes_back_by_itself_after_the_markup_table_is_fixed(work):
    repo, data = work
    pdf, js = put_po(data, 품목=one_missing())
    assert process_one(repo, js, NOW).status == "확인필요"
    assert pending(data, NOW.date()) == []                 # 같은 날에는 다시 뜨지 않다가
    add_to_markup(data, "NEW-PART-9", 3)
    assert [p.fingerprint for p in pending(data, NOW.date())] == [fingerprint(pdf)]   # 마크업표를 고치면 다시 뜬다
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons
    assert not (data / "확인필요" / "ACME_PO_1001.pdf.txt").exists()


def test_corrected_extraction_can_be_processed_right_away(work):
    repo, data = work
    _, js = put_po(data, 품목=all_missing())
    assert process_one(repo, js, NOW).status == "확인필요"
    body = json.loads(js.read_text(encoding="utf-8"))
    body["품목"] = FOUR_LINES                               # 모델명 대신 품목코드로 고쳐 적었다
    js.write_text(json.dumps(body, ensure_ascii=False), encoding="utf-8")
    assert process_one(repo, js, NOW).status == "성공"


def test_cli_reports_missing_parts_as_a_reason(work, capsys):
    repo, data = work
    _, js = put_po(data, 품목=one_missing())
    assert main(["--repo", str(repo), "process", str(js)]) == 0
    out = capsys.readouterr().out.splitlines()
    assert out[0] == "결과: 확인필요"
    assert any(line.startswith("사유:") and "NEW-PART-9" in line for line in out)
    assert not any("0% 로 계산" in line for line in out)
