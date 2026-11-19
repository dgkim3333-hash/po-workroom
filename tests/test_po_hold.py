"""검증2 P3 · P5 · P6: 정리한 PO 의 읽기용 사본 다시 만들기(po-copy), 확인필요 PO 를 따로 두기(po-hold), 운임 확인필요의 다음 걸음."""
import json
from datetime import timedelta

from tests.test_cli import run
from tests.test_process import NOW, put_po, work  # noqa: F401  (work 는 시험 도구)
from workroom.process import process_one
from workroom.records import fingerprint, latest_by_fingerprint, pending, work_names

TOMORROW = NOW + timedelta(days=1)


def bad_sum(data):
    """합계가 틀린 PO(확인필요)."""
    return put_po(data, name="ACME_PO_2002.pdf", content=b"%PDF fake 2002", PO번호="PO-2002", PO합계="999")


# ---- P3: po-copy ----
def test_po_copy_recreates_a_read_copy_of_a_processed_po(work, capsys):
    repo, data = work
    pdf, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"
    copy = work_names(data, fingerprint(pdf))[0]
    assert not copy.exists()                                   # 성공하면 읽기용 사본은 지워진다
    original = pdf.read_bytes()
    code, out = run(capsys, "--repo", str(repo), "po-copy", "PO-1001")
    assert code == 0, out
    assert f"읽을파일: {copy}" in out and copy.read_bytes() == original
    assert pdf.read_bytes() == original and pdf.exists()        # 원본은 그대로(복사만)
    code, out = run(capsys, "--repo", str(repo), "po-copy", "po 1001")   # 표기가 조금 달라도
    assert code == 0 and "읽을파일:" in out


def test_po_copy_unknown_po_says_so(work, capsys):
    repo, data = work
    code, out = run(capsys, "--repo", str(repo), "po-copy", "PO-9999")
    assert code == 1 and "PO-9999" in out and "기록이 없습니다" in out


def test_pending_cleans_read_copies_of_processed_pos(work, capsys):
    repo, data = work
    pdf, js = put_po(data)
    process_one(repo, js, NOW)
    run(capsys, "--repo", str(repo), "po-copy", "PO-1001")
    copy = work_names(data, fingerprint(pdf))[0]
    assert copy.exists()
    run(capsys, "--repo", str(repo), "pending")
    assert not copy.exists()                                   # 다음 PO 정리 때 정리된다


# ---- P5 · P6: po-hold ----
def test_check_po_comes_back_every_day_until_set_aside(work, capsys):
    repo, data = work
    pdf, js = bad_sum(data)
    assert process_one(repo, js, NOW).status == "확인필요"
    assert [p.path.name for p in pending(data, TOMORROW.date())] == ["ACME_PO_2002.pdf"]
    code, out = run(capsys, "--repo", str(repo), "po-hold", "ACME_PO_2002.pdf", "--note", "고객에게 수정본 요청")
    assert code == 0 and out.startswith("따로 둠:"), out
    assert pending(data, TOMORROW.date()) == []
    assert pending(data, (TOMORROW + timedelta(days=30)).date()) == []
    row = latest_by_fingerprint(data)[fingerprint(pdf)]
    assert row["상태"] == "따로 둠" and row["사유"] == "고객에게 수정본 요청" and row["PO번호"] == "PO-2002"
    assert pdf.exists()                                       # 원본은 옮기지 않는다


def test_po_hold_by_po_number_or_fingerprint_and_undo(work, capsys):
    repo, data = work
    pdf, js = bad_sum(data)
    process_one(repo, js, NOW)
    code, out = run(capsys, "--repo", str(repo), "po-hold", "PO-2002", "--note", "손으로 처리함")
    assert code == 0 and pending(data, TOMORROW.date()) == []
    code, out = run(capsys, "--repo", str(repo), "po-hold", fingerprint(pdf)[:16], "--undo")
    assert code == 0 and "되돌" in out, out
    assert [p.path.name for p in pending(data, NOW.date())] == ["ACME_PO_2002.pdf"]


def test_reprocess_brings_a_set_aside_po_back(work, capsys):
    repo, data = work
    pdf, js = bad_sum(data)
    process_one(repo, js, NOW)
    run(capsys, "--repo", str(repo), "po-hold", "PO-2002", "--note", "수정본 기다림")
    code, out = run(capsys, "--repo", str(repo), "reprocess", "PO-2002")
    assert code == 0 and "따로 둔" in out, out
    assert [p.path.name for p in pending(data, NOW.date())] == ["ACME_PO_2002.pdf"]


def test_po_hold_needs_a_reason_and_refuses_a_successful_po(work, capsys):
    repo, data = work
    pdf, js = put_po(data)
    process_one(repo, js, NOW)
    code, out = run(capsys, "--repo", str(repo), "po-hold", "ACME_PO_1001.pdf", "--note", "x")
    assert code == 1 and "이미 정리" in out
    bad, bjs = bad_sum(data)
    process_one(repo, bjs, NOW)
    code, out = run(capsys, "--repo", str(repo), "po-hold", "ACME_PO_2002.pdf")
    assert code == 1 and "이유" in out
    code, out = run(capsys, "--repo", str(repo), "po-hold", "없는파일.pdf", "--note", "x")
    assert code == 1 and "찾지 못했습니다" in out


def test_new_corrected_file_is_offered_even_after_hold(work, capsys):
    repo, data = work
    pdf, js = bad_sum(data)
    process_one(repo, js, NOW)
    run(capsys, "--repo", str(repo), "po-hold", "PO-2002", "--note", "수정본 기다림")
    (data / "PO입력" / "ACME_PO_2002_수정본.pdf").write_bytes(b"%PDF fake 2002 fixed")
    assert [p.path.name for p in pending(data, NOW.date())] == ["ACME_PO_2002_수정본.pdf"]


def test_check_result_tells_how_to_set_it_aside(work, capsys):
    repo, data = work
    _, js = bad_sum(data)
    code, out = run(capsys, "--repo", str(repo), "process", str(js))
    assert out.splitlines()[0] == "결과: 확인필요" and "po-hold" in out, out


def test_freight_check_says_what_to_do_next(work, capsys):
    repo, data = work
    _, js = put_po(data, PO합계="111,710", 기타금액=[{"이름": "Freight", "금액": "120"}])
    code, out = run(capsys, "--repo", str(repo), "process", str(js))
    assert out.splitlines()[0] == "결과: 확인필요"
    assert "손으로 처리하세요" not in out
    assert "운송 코드" in out and "TRN" in out and "PO 정리해 줘" in out and "po-hold" in out, out


def test_process_output_says_how_many_ledger_rows_and_how_to_find_factory_codes(work, capsys):
    """검증2 M1 · M2: PO누적에 더한 줄 수를 출력에 적고, 공장코드 없음은 사이트 찾기 → 캡처 순서로 안내한다."""
    repo, data = work
    _, js = put_po(data)
    code, out = run(capsys, "--repo", str(repo), "process", str(js))
    assert out.splitlines()[0] == "결과: 성공", out
    assert "PO누적.xlsx 에 이 PO 의 품목 4줄을 더했습니다" in out
    assert "공장코드 사이트에서 찾아 줘" in out and "캡처" in out


def test_po_hold_by_po_number_of_a_done_po_says_already_done(work, capsys):
    """검증2 E2 M-2."""
    repo, data = work
    _, js = put_po(data)
    process_one(repo, js, NOW)
    code, out = run(capsys, "--repo", str(repo), "po-hold", "PO-1001", "--note", "x")
    assert code == 1 and "이미 정리" in out and "찾지 못했습니다" not in out, out


def test_po_copy_matches_by_fingerprint_not_name(work, capsys):
    """검증2 E2 M-3: 같은 이름의 다른 파일이 PO입력 에 있어도 기록된 지문의 원본을 복사한다."""
    repo, data = work
    pdf, js = put_po(data)
    process_one(repo, js, NOW)
    original = pdf.read_bytes()
    pdf.rename(data / "PO입력" / "renamed.pdf")
    (data / "PO입력" / "ACME_PO_1001.pdf").write_bytes(b"%PDF a different file")
    code, out = run(capsys, "--repo", str(repo), "po-copy", "PO-1001")
    assert code == 0, out
    copy = work_names(data, fingerprint(data / "PO입력" / "renamed.pdf"))[0]
    assert copy.read_bytes() == original
