import json
from datetime import datetime
from decimal import Decimal

import openpyxl
import pytest

from workroom.config import LOCATION_FILE
from workroom.customers import find_address
from workroom.init_data import init_workroom
from workroom.markup import MARKUP_FILE
from workroom.process import RUN_LOG, process_one, reprocess
from workroom.records import RECORD_FILE, fingerprint, latest_by_fingerprint, pending

NOW = datetime(2026, 11, 9, 16, 0, 5)

FOUR_LINES = [
    {"파트넘버": "VTS-CDU-300", "품명": "Coolant unit", "수량": "10", "단가": "9,700", "금액": "97,000"},
    {"파트넘버": "VTS-MFD-12", "품명": "Manifold", "수량": "4", "단가": "1,850", "금액": "7,400"},
    {"파트넘버": "VTS-QD-DN25", "품명": "Quick disconnect", "수량": "6", "단가": "1,040", "금액": "6,240"},
    {"파트넘버": "VTS-SENS-LEAK", "품명": "Leak sensor", "수량": "1", "단가": "950", "금액": "950"},
]


@pytest.fixture
def work(tmp_path):
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    settings = data / "작업실설정.yaml"      # 이 파일의 시험은 파일 1 · 파일 2 · 장부까지 본다
    settings.write_bytes(settings.read_bytes().replace("추가결과: 끔".encode(), "추가결과: 켬".encode()))
    return repo, data


def put_po(data, name="ACME_PO_1001.pdf", content=b"%PDF fake 1001", **overrides):
    pdf = data / "PO입력" / name
    pdf.write_bytes(content)
    body = {
        "원본파일": name, "원본지문": fingerprint(pdf), "읽기상태": "읽음", "읽지못한이유": "",
        "PO번호": "PO-1001", "발주일_원문": "Nov 3, 2026", "발주일": "2026-11-03", "고객명": "ACME Cooling",
        "통화": "USD", "숫자표기": "1,234.56", "품목": FOUR_LINES, "PO합계": "111,590", "기타금액": [], "메모": "",
    }
    body.update(overrides)
    js = data / "추출" / f"{name}.json"
    js.write_text(json.dumps(body, ensure_ascii=False), encoding="utf-8")
    return pdf, js


def outputs(data):
    return sorted(p.name for p in (data / "T&C출력").iterdir())


def rows_of(path):
    return list(openpyxl.load_workbook(path).active.iter_rows(values_only=True))


def test_process_success_writes_four_outputs(work):
    repo, data = work
    pdf, js = put_po(data)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons
    assert outputs(data) == ["PO_PO-1001.xlsx", "PO_PO-1001_마크업.xlsx", "T&C_PO-1001.xlsx", "누적장부_PO값.xlsx", "누적장부_마크업값.xlsx"]
    assert latest_by_fingerprint(data)[fingerprint(pdf)]["상태"] == "성공"
    markup_rows = rows_of(data / "T&C출력" / "PO_PO-1001_마크업.xlsx")
    assert markup_rows[-2][5] == "Installation fee"
    assert Decimal(str(markup_rows[-2][8])) == Decimal("3245.2")
    assert len(rows_of(data / "T&C출력" / "누적장부_마크업값.xlsx")) == 1 + 5
    assert len(rows_of(data / "T&C출력" / "누적장부_PO값.xlsx")) == 1 + 4
    assert pending(data, NOW.date()) == []


def test_process_check_failure_writes_reason_and_no_files(work):
    repo, data = work
    pdf, js = put_po(data, PO합계="111,591")
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요"
    assert outputs(data) == []
    note = (data / "확인필요" / "ACME_PO_1001.pdf.txt").read_text(encoding="utf-8-sig")
    assert "PO 합계" in note
    assert latest_by_fingerprint(data)[fingerprint(pdf)]["상태"] == "확인필요"


def test_process_unreadable(work):
    repo, data = work
    pdf, js = put_po(data, 읽기상태="읽지 못함", 읽지못한이유="스캔 그림 PDF")
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요" and "스캔" in outcome.reasons[0]
    assert outputs(data) == []


def test_process_broken_json(work):
    repo, data = work
    js = data / "추출" / "x.json"
    js.write_text("{깨짐", encoding="utf-8")
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요" and "JSON" in outcome.reasons[0]


def test_process_fingerprint_changed(work):
    repo, data = work
    pdf, js = put_po(data)
    pdf.write_bytes(b"%PDF changed")
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요" and "바뀌었" in outcome.reasons[0]


def test_process_missing_source(work):
    repo, data = work
    pdf, js = put_po(data)
    pdf.unlink()
    assert process_one(repo, js, NOW).status == "확인필요"


def test_process_bad_markup_holds(work):
    repo, data = work
    (data / MARKUP_FILE).write_text("not excel")
    pdf, js = put_po(data)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "보류" and "마크업표" in outcome.reasons[0]
    assert outputs(data) == []


def test_process_zero_parts_reported(work):
    repo, data = work
    lines = [dict(FOUR_LINES[0], 파트넘버="NEW-PART-9")] + FOUR_LINES[1:]
    pdf, js = put_po(data, 품목=lines)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요"          # 마크업표에 없는 품목이 있으면 만들지 않는다(tests/test_missing_parts.py)
    assert outcome.zero_parts == ["NEW-PART-9"]


def test_process_duplicate_po_number(work):
    repo, data = work
    _, js1 = put_po(data)
    assert process_one(repo, js1, NOW).status == "성공"
    _, js2 = put_po(data, name="ACME_PO_1001_rev.pdf", content=b"%PDF revised")
    outcome = process_one(repo, js2, NOW)
    assert outcome.status == "확인필요" and "다시 처리해 줘" in outcome.reasons[0]


def test_process_already_done_skips(work):
    repo, data = work
    _, js = put_po(data)
    process_one(repo, js, NOW)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "건너뜀"
    assert len(rows_of(data / "T&C출력" / "누적장부_PO값.xlsx")) == 1 + 4


def test_process_existing_output_file(work):
    repo, data = work
    (data / "T&C출력" / "PO_PO-1001.xlsx").write_bytes(b"old")
    _, js = put_po(data)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요" and "같은 이름" in outcome.reasons[0]


def test_locked_ledger_holds_without_partial_write(work):
    repo, data = work
    _, js1 = put_po(data)
    process_one(repo, js1, NOW)
    ledger = data / "T&C출력" / "누적장부_PO값.xlsx"
    _, js2 = put_po(data, name="ACME_PO_1002.pdf", content=b"%PDF 1002", PO번호="PO-1002")
    with open(ledger, "rb"):
        outcome = process_one(repo, js2, NOW)
    assert outcome.status == "보류" and "열려" in outcome.reasons[0]
    assert "PO_PO-1002.xlsx" not in outputs(data)
    assert len(rows_of(ledger)) == 1 + 4
    assert len(rows_of(data / "T&C출력" / "누적장부_마크업값.xlsx")) == 1 + 5
    assert [p.previous for p in pending(data, NOW.date())] == ["보류"]


def test_success_removes_old_check_note(work):
    repo, data = work
    (data / MARKUP_FILE).write_text("not excel")
    _, js = put_po(data, PO합계="1")
    from workroom.markup import write_example_markup
    (data / MARKUP_FILE).unlink()
    write_example_markup(data / MARKUP_FILE)
    assert process_one(repo, js, NOW).status == "확인필요"
    assert (data / "확인필요" / "ACME_PO_1001.pdf.txt").exists()
    _, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"
    assert not (data / "확인필요" / "ACME_PO_1001.pdf.txt").exists()


def test_run_log_line_appended(work):
    repo, data = work
    _, js = put_po(data)
    process_one(repo, js, NOW)
    raw = (data / RUN_LOG).read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf") and raw.endswith(b"\r\n")
    text = raw.decode("utf-8-sig")
    assert "성공" in text and "PO-1001" in text and "2026-11-09 16:00:05" in text


def test_reprocess_backs_up_and_cancels(work):
    repo, data = work
    pdf, js = put_po(data)
    process_one(repo, js, NOW)
    message = reprocess(repo, "PO-1001", NOW)
    assert "PO-1001" in message
    assert "PO_PO-1001.xlsx" not in outputs(data)
    assert len(rows_of(data / "T&C출력" / "누적장부_PO값.xlsx")) == 1
    assert len(list((data / "백업").iterdir())) == 5   # 장부 둘 + 키인 파일 + PO누적 + T&C 묶음(최종 고침 C-9)
    assert [p.fingerprint for p in pending(data, NOW.date())] == [fingerprint(pdf)]
    assert latest_by_fingerprint(data)[fingerprint(pdf)]["상태"] == "취소"


def test_reprocess_also_frees_duplicate(work):
    repo, data = work
    _, js1 = put_po(data)
    process_one(repo, js1, NOW)
    rev, js2 = put_po(data, name="ACME_PO_1001_rev.pdf", content=b"%PDF revised")
    process_one(repo, js2, NOW)
    reprocess(repo, "PO-1001", NOW)
    assert fingerprint(rev) in [p.fingerprint for p in pending(data, NOW.date())]


def test_reprocess_unknown_po(work):
    repo, _ = work
    assert "기록이 없습니다" in reprocess(repo, "PO-9", NOW)


def test_reprocess_locked_does_nothing(work):
    repo, data = work
    _, js = put_po(data)
    process_one(repo, js, NOW)
    with open(data / "T&C출력" / "누적장부_마크업값.xlsx", "rb"):
        message = reprocess(repo, "PO-1001", NOW)
    assert "열려" in message
    assert "PO_PO-1001.xlsx" in outputs(data)
    assert list((data / "백업").iterdir()) == []


def test_init_twice_keeps_data(tmp_path):
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    (data / MARKUP_FILE).write_bytes(b"friend markup")
    init_workroom(repo, data)
    assert (data / MARKUP_FILE).read_bytes() == b"friend markup"
    assert (repo / LOCATION_FILE).read_text(encoding="utf-8").strip() == str(data)


def test_init_writes_settings_local(tmp_path):
    repo, data = tmp_path / "repo", tmp_path / "data"
    (repo / ".claude").mkdir(parents=True)
    (repo / ".claude" / "settings.local.json").write_text(
        json.dumps({"permissions": {"allow": ["Bash(ls)"], "additionalDirectories": ["D:\\old"]}}), encoding="utf-8")
    init_workroom(repo, data)
    local = json.loads((repo / ".claude" / "settings.local.json").read_text(encoding="utf-8"))
    assert local["permissions"]["allow"] == ["Bash(ls)"]
    assert local["permissions"]["additionalDirectories"] == ["D:\\old", str(data)]
    init_workroom(repo, data)
    local = json.loads((repo / ".claude" / "settings.local.json").read_text(encoding="utf-8"))
    assert local["permissions"]["additionalDirectories"].count(str(data)) == 1


def test_record_file_locked_holds_before_writing(work):
    repo, data = work
    _, js1 = put_po(data)
    process_one(repo, js1, NOW)
    _, js2 = put_po(data, name="ACME_PO_1002.pdf", content=b"%PDF 1002", PO번호="PO-1002")
    with open(data / RECORD_FILE, "rb"):
        outcome = process_one(repo, js2, NOW)
    assert outcome.status == "보류" and RECORD_FILE in outcome.reasons[0]
    assert "PO_PO-1002.xlsx" not in outputs(data)
    assert len(rows_of(data / "T&C출력" / "누적장부_PO값.xlsx")) == 1 + 4


def test_record_file_locked_on_check_does_not_crash(work):
    repo, data = work
    _, js1 = put_po(data)
    process_one(repo, js1, NOW)
    _, js2 = put_po(data, name="ACME_PO_1002.pdf", content=b"%PDF 1002", PO번호="PO-1002", PO합계="1")
    with open(data / RECORD_FILE, "rb"):
        outcome = process_one(repo, js2, NOW)
    assert outcome.status == "보류"


def test_broken_ledger_checked_before_writing(work):
    repo, data = work
    (data / "T&C출력" / "누적장부_마크업값.xlsx").write_bytes(b"not a workbook")
    _, js = put_po(data)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요" and "누적장부_마크업값.xlsx" in outcome.reasons[0]
    assert outputs(data) == ["누적장부_마크업값.xlsx"]


def test_ledger_with_other_header_checked_before_writing(work):
    repo, data = work
    wb = openpyxl.Workbook()
    wb.active.title = "품목"
    wb.active.append(["Other"])
    wb.save(data / "T&C출력" / "누적장부_PO값.xlsx")
    _, js = put_po(data)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요" and "머리글" in outcome.reasons[0]
    assert "PO_PO-1001.xlsx" not in outputs(data)
    assert "누적장부_마크업값.xlsx" not in outputs(data)


def test_unexpected_write_error_rolls_back(work, monkeypatch):
    repo, data = work
    import workroom.process as proc
    real = proc.append_ledger
    calls = []

    def failing(path, *args, **kwargs):
        calls.append(path)
        if len(calls) == 2:
            raise ValueError("boom")
        return real(path, *args, **kwargs)

    monkeypatch.setattr(proc, "append_ledger", failing)
    _, js = put_po(data)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "보류"
    assert "PO_PO-1001.xlsx" not in outputs(data)
    assert len(rows_of(data / "T&C출력" / "누적장부_PO값.xlsx")) == 1


def test_rollback_failure_is_check_not_hold(work, monkeypatch):
    repo, data = work
    import workroom.process as proc
    real = proc.append_ledger
    calls = []

    def failing(path, *args, **kwargs):
        calls.append(path)
        if len(calls) == 2:
            raise ValueError("boom")
        return real(path, *args, **kwargs)

    def cannot_remove(*args, **kwargs):
        raise OSError("locked")

    monkeypatch.setattr(proc, "append_ledger", failing)
    monkeypatch.setattr(proc, "remove_ledger_rows", cannot_remove)
    _, js = put_po(data)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요" and "남았을 수" in " ".join(outcome.reasons)


def test_reprocess_record_locked_does_nothing(work):
    repo, data = work
    _, js = put_po(data)
    process_one(repo, js, NOW)
    with open(data / RECORD_FILE, "rb"):
        message = reprocess(repo, "PO-1001", NOW)
    assert "열려" in message
    assert "PO_PO-1001.xlsx" in outputs(data)


def test_duplicate_po_number_spacing_variant(work):
    repo, data = work
    _, js1 = put_po(data)
    assert process_one(repo, js1, NOW).status == "성공"
    _, js2 = put_po(data, name="ACME_PO_1001_resaved.pdf", content=b"%PDF resaved", PO번호="po 1001")
    outcome = process_one(repo, js2, NOW)
    assert outcome.status == "확인필요" and "PO-1001" in outcome.reasons[0]
    assert len(rows_of(data / "T&C출력" / "누적장부_PO값.xlsx")) == 1 + 4


def test_source_name_with_decomposed_hangul_is_found(work):
    """맥 · 메신저를 거친 파일은 한글 이름이 자모로 풀려(NFD) 저장된다. 추출 JSON 에 보통 한글(NFC)로 적어도 찾아야 한다."""
    import unicodedata
    repo, data = work
    nfc = "[가나다] 발주서.pdf"
    nfd = unicodedata.normalize("NFD", nfc)
    assert nfc != nfd
    pdf = data / "PO입력" / nfd
    pdf.write_bytes(b"%PDF nfd name")
    _, js = put_po(data, name="tmp.pdf", content=b"%PDF nfd name", 원본파일=nfc)
    (data / "PO입력" / "tmp.pdf").unlink()
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons


# --- T&C 묶음

def test_tc_block_written_with_short_name_and_formulas(work):
    repo, data = work
    _, js = put_po(data)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공" and not any("고객표" in n for n in outcome.notes)
    ws = openpyxl.load_workbook(data / "T&C출력" / "T&C_PO-1001.xlsx")["T&C"]
    assert ws["C2"].value == "ACME" and ws["D2"].value == "PO-1001"       # 고객표 예시: ACME
    assert ws["G2"].value == "VTS-CDU-300" and ws["I2"].value == 97000
    assert ws["K2"].value == "=I2*J2" and ws["I6"].value == "=SUM(I2:I5)"
    assert ws["B2"].value.date() == NOW.date()


def test_tc_block_unknown_customer_uses_po_name_and_notes(work):
    repo, data = work
    _, js = put_po(data, 고객명="Other Corp")
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공"
    assert any("고객표" in n for n in outcome.notes)
    ws = openpyxl.load_workbook(data / "T&C출력" / "T&C_PO-1001.xlsx")["T&C"]
    assert ws["C2"].value == "Other Corp"


def test_bad_customer_table_holds(work):
    repo, data = work
    (data / "고객표.xlsx").write_text("not excel")
    _, js = put_po(data)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "보류" and "고객표" in outcome.reasons[0]
    assert outputs(data) == []


def test_existing_tc_file_is_check(work):
    repo, data = work
    (data / "T&C출력" / "T&C_PO-1001.xlsx").write_bytes(b"old")
    _, js = put_po(data)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요" and "T&C_PO-1001.xlsx" in outcome.reasons[0]


def test_reprocess_removes_tc_file(work):
    repo, data = work
    _, js = put_po(data)
    process_one(repo, js, NOW)
    reprocess(repo, "PO-1001", NOW)
    assert "T&C_PO-1001.xlsx" not in outputs(data)


def test_init_creates_customer_table(work):
    _, data = work
    assert (data / "고객표.xlsx").exists()


def test_site_from_file_name_reported(work):
    repo, data = work
    pdf, js = put_po(data, name="ACME-1001-ACME 시험센터 냉각기 2대 증설.pdf", 현장="ACME 시험센터")
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons
    assert rows_of(data / "T&C출력" / "T&C_PO-1001.xlsx")[1][14] == "ACME 시험센터"
    assert any("PJT" in n and "ACME 시험센터" in n and "파일 이름" in n for n in outcome.notes)


def test_no_site_no_pjt_note(work):
    repo, data = work
    pdf, js = put_po(data)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons
    assert not any("PJT" in n for n in outcome.notes)


def test_process_saves_new_customer_address(work):                 # PO 정리 때 고객표에 저장 + 알림
    _, data = work
    repo = data.parent / "repo"
    pdf, js = put_po(data, 고객명="Gamma Corp", 고객영문명="GAMMA CORP", 고객영문주소1="9, Test-ro,", 고객영문주소2="Busan", 주소출처="주소변환")
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공"
    assert find_address(data / "고객표.xlsx", "Gamma Corp").line1 == "9, Test-ro,"
    assert any("고객표" in n and "확인" in n for n in outcome.notes)


def test_process_writes_keyin_and_notes_missing(work):
    repo, data = work
    _, js = put_po(data)
    outcome = process_one(repo, js, NOW)
    keyin = data / "키인파일출력" / "키인_PO-1001.xlsx"
    assert outcome.status == "성공" and keyin.exists() and keyin in outcome.files
    assert any("공장코드 없음" in n and "캡처" in n for n in outcome.notes)
    assert openpyxl.load_workbook(keyin)["키인"]["C8"].value == "공장코드 없음"


def test_broken_factory_file_holds_po(work):
    repo, data = work
    (data / "공장코드.xlsx").write_bytes(b"not excel")
    _, js = put_po(data)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "보류" and "공장코드.xlsx" in outcome.reasons[0]
    assert not (data / "키인파일출력" / "키인_PO-1001.xlsx").exists()


def test_reprocess_removes_keyin_with_backup(work):
    repo, data = work
    _, js = put_po(data)
    process_one(repo, js, NOW)
    keyin = data / "키인파일출력" / "키인_PO-1001.xlsx"
    assert keyin.exists()
    reprocess(repo, "PO-1001", NOW)
    assert not keyin.exists()
    assert any(p.name.startswith("키인_PO-1001_") for p in (data / "백업").iterdir())


def test_reprocess_keyin_locked_does_nothing(work):
    repo, data = work
    _, js = put_po(data)
    process_one(repo, js, NOW)
    keyin = data / "키인파일출력" / "키인_PO-1001.xlsx"
    with open(keyin, "rb"):
        message = reprocess(repo, "PO-1001", NOW)
    assert "열려" in message and keyin.exists()


def test_process_adds_ledger_rows(work):
    from workroom.po_ledger import read_ledger
    repo, data = work
    _, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"
    rows = read_ledger(data)
    assert len(rows) == 4
    assert [(r.po_no, r.part, r.ordered, r.left, r.status) for r in rows][:1] == [("PO-1001", "VTS-CDU-300", Decimal("10"), Decimal("10"), "진행 중")]
    assert rows[0].keyin == "키인_PO-1001.xlsx" and rows[0].customer == "ACME"


def test_reprocess_removes_po_rows(work):
    from workroom.po_ledger import read_ledger
    repo, data = work
    _, js = put_po(data)
    process_one(repo, js, NOW)
    assert len(read_ledger(data)) == 4
    reprocess(repo, "PO-1001", NOW)
    assert read_ledger(data) == []
    assert any(p.name.startswith("PO누적_") for p in (data / "백업").iterdir())


def test_reprocess_ledger_locked_does_nothing(work):
    repo, data = work
    _, js = put_po(data)
    process_one(repo, js, NOW)
    with open(data / "PO누적" / "PO누적.xlsx", "rb"):
        message = reprocess(repo, "PO-1001", NOW)
    assert "열려" in message and (data / "키인파일출력" / "키인_PO-1001.xlsx").exists()


def test_process_ledger_locked_holds_and_removes_outputs(work):
    from workroom.po_ledger import update_ledger
    repo, data = work
    update_ledger(data, NOW, lambda rows: rows)      # 빈 PO누적 을 만들어 둔다
    _, js = put_po(data)
    with open(data / "PO누적" / "PO누적.xlsx", "rb"):
        outcome = process_one(repo, js, NOW)
    assert outcome.status == "보류" and "닫" in outcome.reasons[0]
    assert not (data / "T&C출력" / "T&C_PO-1001.xlsx").exists()
    assert not (data / "키인파일출력" / "키인_PO-1001.xlsx").exists()


def test_later_write_failure_leaves_no_ledger_rows(work, monkeypatch):
    from workroom.po_ledger import read_ledger
    import workroom.process as proc
    repo, data = work
    real = proc.append_ledger
    calls = []

    def failing(path, *args, **kwargs):
        calls.append(path)
        if len(calls) == 2:
            raise ValueError("boom")
        return real(path, *args, **kwargs)

    monkeypatch.setattr(proc, "append_ledger", failing)
    _, js = put_po(data)
    assert process_one(repo, js, NOW).status == "보류"
    assert read_ledger(data) == []
    assert not (data / "키인파일출력" / "키인_PO-1001.xlsx").exists()


def test_reprocess_corrupt_accum_changes_nothing(work):
    repo, data = work
    _, js = put_po(data)
    process_one(repo, js, NOW)
    accum = data / "PO누적" / "PO누적.xlsx"
    accum.write_bytes(b"not excel")
    ledger = data / "T&C출력" / "누적장부_PO값.xlsx"
    before = (ledger.read_bytes(), (data / RECORD_FILE).read_bytes(), sorted(outputs(data)))
    message = reprocess(repo, "PO-1001", NOW)
    assert "PO누적" in message and "Traceback" not in message
    assert (ledger.read_bytes(), (data / RECORD_FILE).read_bytes(), sorted(outputs(data))) == before
    assert (data / "키인파일출력" / "키인_PO-1001.xlsx").exists()
    assert list((data / "백업").iterdir()) == []


# ---- 49-2: PO입력 폴더가 없으면 파이썬 오류 대신 읽을 수 있는 이유 ----
def test_missing_po_inbox_gives_a_readable_reason(work):
    repo, data = work
    pdf, js = put_po(data)
    import shutil
    shutil.rmtree(data / "PO입력")
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요" and "PO입력 폴더가 없습니다" in outcome.reasons[0], outcome.reasons


# ---- 최종 고침 C-8 · C-9: 다시 처리는 지우기 전에 장부를 모두 확인하고, T&C 묶음은 백업한다 ----
def test_reprocess_broken_extra_ledger_stops_before_changing_anything(work):
    from workroom.config import FINGERPRINT_HEADER
    from workroom.po_ledger import read_ledger
    repo, data = work
    pdf, js = put_po(data)
    process_one(repo, js, NOW)
    ledger = data / "T&C출력" / "누적장부_PO값.xlsx"
    wb = openpyxl.load_workbook(ledger)
    ws = wb.active
    for cell in ws[1]:
        if cell.value == FINGERPRINT_HEADER:
            cell.value = "다른 머리글"
    wb.save(ledger)
    message = reprocess(repo, "PO-1001", NOW)
    assert FINGERPRINT_HEADER in message and "아무것도 바꾸지 않았습니다" in message, message
    assert len(read_ledger(data)) == 4
    assert "T&C_PO-1001.xlsx" in outputs(data) and (data / "키인파일출력" / "키인_PO-1001.xlsx").exists()
    assert latest_by_fingerprint(data)[fingerprint(pdf)]["상태"] == "성공"
    assert list((data / "백업").iterdir()) == []


def test_reprocess_backs_up_the_tc_bundle_before_deleting_it(work):
    repo, data = work
    _, js = put_po(data)
    process_one(repo, js, NOW)
    before = (data / "T&C출력" / "T&C_PO-1001.xlsx").read_bytes()
    reprocess(repo, "PO-1001", NOW)
    copies = [p for p in (data / "백업").iterdir() if p.name.startswith("T&C_PO-1001_")]
    assert len(copies) == 1 and copies[0].read_bytes() == before
