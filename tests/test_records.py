from datetime import date

from workroom.config import SETTINGS_FILE, SUBFOLDERS
from workroom.markup import MARKUP_FILE
from workroom.records import (
    RECORD_FILE, append_record, context_prints, fingerprint, latest_by_fingerprint, pending, safe_name, success_by_po,
)

TODAY = date(2026, 11, 9)


def make_data(tmp_path):
    for name in SUBFOLDERS:
        (tmp_path / name).mkdir()
    (tmp_path / SETTINGS_FILE).write_text("설정 v1", encoding="utf-8")
    (tmp_path / MARKUP_FILE).write_bytes(b"markup v1")
    return tmp_path


def put_pdf(data, name, content=b"%PDF-1.4 fake"):
    path = data / "PO입력" / name
    path.write_bytes(content)
    return path


def record(data, path, status, when="2026-11-09 16:00:00", po="PO-1", customer="ACME Cooling", **prints):
    row = {"처리일시": when, "원본파일": path.name, "원본지문": fingerprint(path), "상태": status,
           "PO번호": po, "고객명": customer, "사유": ""}
    row.update(context_prints(data, customer))
    row.update(prints)
    append_record(data, row)


def test_pending_new_files(tmp_path):
    data = make_data(tmp_path)
    put_pdf(data, "a.pdf", b"a")
    put_pdf(data, "b.PDF", b"b")
    (data / "PO입력" / "note.txt").write_text("x")
    names = sorted(p.path.name for p in pending(data, TODAY))
    assert names == ["a.pdf", "b.PDF"]
    assert all(p.previous == "" for p in pending(data, TODAY))


def test_pending_skips_subfolders(tmp_path):
    data = make_data(tmp_path)
    (data / "PO입력" / "옛것").mkdir()
    (data / "PO입력" / "옛것" / "c.pdf").write_bytes(b"c")
    assert pending(data, TODAY) == []


def test_pending_skips_success(tmp_path):
    data = make_data(tmp_path)
    path = put_pdf(data, "a.pdf")
    record(data, path, "성공")
    assert pending(data, TODAY) == []


def test_pending_skips_same_content_other_name(tmp_path):
    data = make_data(tmp_path)
    put_pdf(data, "a.pdf", b"same")
    put_pdf(data, "a 복사본.pdf", b"same")
    assert len(pending(data, TODAY)) == 1


def test_pending_skips_success_copy_with_other_name(tmp_path):
    data = make_data(tmp_path)
    record(data, put_pdf(data, "a.pdf", b"same"), "성공")
    put_pdf(data, "다시받음.pdf", b"same")
    assert pending(data, TODAY) == []


def test_pending_includes_hold_and_cancel(tmp_path):
    data = make_data(tmp_path)
    a, b = put_pdf(data, "a.pdf", b"a"), put_pdf(data, "b.pdf", b"b")
    record(data, a, "보류")
    record(data, b, "성공")
    record(data, b, "취소")
    previous = {p.path.name: p.previous for p in pending(data, TODAY)}
    assert previous == {"a.pdf": "보류", "b.pdf": "취소"}


def test_pending_no_retry_same_day_same_context(tmp_path):
    data = make_data(tmp_path)
    record(data, put_pdf(data, "a.pdf"), "확인필요")
    assert pending(data, TODAY) == []


def test_pending_retry_next_day(tmp_path):
    data = make_data(tmp_path)
    record(data, put_pdf(data, "a.pdf"), "확인필요", when="2026-11-08 16:00:00")
    assert [p.previous for p in pending(data, TODAY)] == ["확인필요"]


def test_pending_retry_after_markup_change(tmp_path):
    data = make_data(tmp_path)
    record(data, put_pdf(data, "a.pdf"), "확인필요")
    (data / MARKUP_FILE).write_bytes(b"markup v2")
    assert len(pending(data, TODAY)) == 1


def test_pending_retry_after_settings_change(tmp_path):
    data = make_data(tmp_path)
    record(data, put_pdf(data, "a.pdf"), "확인필요")
    (data / SETTINGS_FILE).write_text("설정 v2", encoding="utf-8")
    assert len(pending(data, TODAY)) == 1


def test_pending_retry_after_memo_change(tmp_path):
    data = make_data(tmp_path)
    record(data, put_pdf(data, "a.pdf"), "확인필요", customer="ACME Cooling")
    (data / "고객메모" / "ACME Cooling.md").write_text("합계는 오른쪽 아래", encoding="utf-8")
    assert len(pending(data, TODAY)) == 1


def test_latest_record_wins(tmp_path):
    data = make_data(tmp_path)
    path = put_pdf(data, "a.pdf")
    record(data, path, "확인필요")
    record(data, path, "성공")
    assert latest_by_fingerprint(data)[fingerprint(path)]["상태"] == "성공"


def test_success_by_po(tmp_path):
    data = make_data(tmp_path)
    a, b = put_pdf(data, "a.pdf", b"a"), put_pdf(data, "b.pdf", b"b")
    record(data, a, "성공", po="PO-7")
    record(data, b, "성공", po="PO-8")
    rows = success_by_po(data, "PO-7")
    assert [r["원본파일"] for r in rows] == ["a.pdf"]
    record(data, a, "취소", po="PO-7")
    assert success_by_po(data, "PO-7") == []


def test_record_csv_bom_and_crlf(tmp_path):
    data = make_data(tmp_path)
    path = put_pdf(data, "a.pdf")
    record(data, path, "성공")
    record(data, path, "취소")
    raw = (data / RECORD_FILE).read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf")
    assert raw.count(b"\xef\xbb\xbf") == 1
    assert raw.count(b"\r\n") == 3 and b"\n" not in raw.replace(b"\r\n", b"")


def test_safe_name():
    assert safe_name('A/B:C*D?"E<F>G|H') == "A_B_C_D__E_F_G_H"
    assert safe_name("ACME Inc. ") == "ACME Inc"
    assert safe_name("") == "_"


def test_init_makes_new_folders(tmp_path):
    from workroom.init_data import init_workroom
    (tmp_path / "repo").mkdir()
    init_workroom(tmp_path / "repo", tmp_path / "data")
    for name in ("PO입력", "Approved TP", "Factory CIDN", "T&C출력", "키인파일출력", "Factory CIDN출력", "PO누적"):
        assert (tmp_path / "data" / name).is_dir()
    assert not (tmp_path / "data" / "입력").exists() and not (tmp_path / "data" / "출력").exists()


def test_pending_reads_po_inbox_only(tmp_path):
    from workroom.records import old_inbox_pdfs
    data = tmp_path / "data"
    (data / "PO입력").mkdir(parents=True)
    (data / "입력").mkdir()
    (data / "PO입력" / "a.pdf").write_bytes(b"a")
    (data / "입력" / "b.pdf").write_bytes(b"b")
    assert [p.path.name for p in pending(data, date(2026, 11, 16))] == ["a.pdf"]
    assert [p.name for p in old_inbox_pdfs(data)] == ["b.pdf"]
    assert old_inbox_pdfs(tmp_path / "없음") == []


def test_pending_without_po_inbox_is_empty(tmp_path):
    (tmp_path / "data").mkdir()
    assert pending(tmp_path / "data", date(2026, 11, 16)) == []
