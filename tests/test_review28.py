"""2026-12-02 검증(다른 눈의 검토)에서 나온 것 — 고객 CI · DN 두 폴더 · 누적 파일. 시험을 먼저 쓰고 고쳤다."""
import json
from decimal import Decimal
from pathlib import Path

import pytest

from tests.test_cli import run
from tests.test_ledger_sync import fake_excel_cidn, processed
from tests.test_process import put_po, work  # noqa: F401  (work 는 시험 도구)
from workroom.cidn import SHIP_FILE, CidnError, make_cidn
from workroom.cidn_accum import FACTORY, PO_BASED, AccumError, read_accum
from workroom.po_cidn import RECORD_FILE
from workroom.po_ledger import read_ledger

D = Decimal
OUT = "고객PO기반 CIDN출력"
ONE = [{"파트넘버": "AAA-1", "품명": "Thing", "수량": "3", "단가": "1,000", "금액": "3,000"}]
TWO = [{"파트넘버": "BBB-2", "품명": "Other", "수량": "5", "단가": "2,000", "금액": "10,000"}]


def names(data, folder=OUT):
    return sorted(p.name for p in (data / folder).iterdir() if p.name.startswith("CIDN_"))


def po(data, name, number, lines=ONE, total="3,000"):
    return put_po(data, name=name, content=f"%PDF {name}".encode(), PO번호=number, 품목=lines, PO합계=total)[1]


def first(capsys, repo, *args):
    code, out = run(capsys, "--repo", str(repo), *args)
    return code, out.splitlines()[0] if out.strip() else "", out


# ---- 1. 파일 이름이 같아지는 다른 PO번호 ----
def test_two_po_numbers_with_the_same_file_name_do_not_displace_each_other(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    assert first(capsys, repo, "po-cidn", str(po(data, "a.pdf", "A/1")))[1] == "결과: 만듦"
    b = po(data, "b.pdf", "A:1", TWO, "10,000")
    for extra in ((), ("--again",)):
        code, head, out = first(capsys, repo, "po-cidn", str(b), *extra)
        assert head == "결과: 확인필요" and "A/1" in out and "파일 이름" in out, out
    assert [(r.po_no, r.part) for r in read_accum(data, PO_BASED)] == [("A/1", "AAA-1")]
    assert names(data) == ["CIDN_A_1.pdf", "CIDN_A_1.xlsx"] and not list((data / "백업").glob("CIDN_A_1*"))


# ---- 2. 다시 읽어 PO번호가 바뀐 PO 를 다시 만들기 ----
def test_again_after_the_po_number_was_corrected_replaces_the_old_document(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    js = po(data, "a.pdf", "PO-1OO1")
    first(capsys, repo, "po-cidn", str(js))
    body = json.loads(js.read_text(encoding="utf-8"))
    body["PO번호"] = "PO-1001"
    js.write_text(json.dumps(body, ensure_ascii=False), encoding="utf-8")
    code, head, out = first(capsys, repo, "po-cidn", str(js), "--again")
    assert head == "결과: 만듦" and "PO-1OO1" in out, out
    assert [(r.po_no, r.file) for r in read_accum(data, PO_BASED)] == [("PO-1001", "CIDN_PO-1001.xlsx")]
    assert names(data) == ["CIDN_PO-1001.pdf", "CIDN_PO-1001.xlsx"]
    assert len(list((data / "백업").glob("CIDN_PO-1OO1_*.xlsx"))) == 1
    assert first(capsys, repo, "po-cidn-cancel", "PO-1001")[0] == 0 and read_accum(data, PO_BASED) == []


# ---- 3. 다시 만들다 엑셀이 실패하면 예전 것이 그대로 남는다 ----
def test_again_that_fails_in_excel_keeps_the_old_document(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    js = po(data, "a.pdf", "PO-1001")
    first(capsys, repo, "po-cidn", str(js))
    old = {p.name: p.read_bytes() for p in (data / OUT).iterdir() if p.name.startswith("CIDN_")}
    monkeypatch.setattr("workroom.cidn.run_excel_job", lambda job: (False, "엑셀이 멈춤"))
    code, head, out = first(capsys, repo, "po-cidn", str(js), "--again")
    assert head == "결과: 확인필요" and "예전 파일은 그대로" in out, out
    assert {p.name: p.read_bytes() for p in (data / OUT).iterdir() if p.name.startswith("CIDN_")} == old
    assert [(r.po_no, r.file) for r in read_accum(data, PO_BASED)] == [("PO-1001", "CIDN_PO-1001.xlsx")]
    assert first(capsys, repo, "po-cidn", str(js))[1] == "결과: 건너뜀"


# ---- 5. 취소: 열려 있는 파일이 있으면 아무것도 옮기지 않는다 ----
def test_po_cidn_cancel_with_an_open_pdf_moves_nothing(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    js = po(data, "a.pdf", "PO-1001")
    first(capsys, repo, "po-cidn", str(js))
    monkeypatch.setattr("workroom.po_cidn.is_locked", lambda p: Path(p).suffix == ".pdf")
    code, head, out = first(capsys, repo, "po-cidn-cancel", "PO-1001")
    assert code == 1 and "CIDN_PO-1001.pdf" in out and "열려" in out, out
    assert names(data) == ["CIDN_PO-1001.pdf", "CIDN_PO-1001.xlsx"] and len(read_accum(data, PO_BASED)) == 1
    code, head, out = first(capsys, repo, "po-cidn", str(js), "--again")
    assert head == "결과: 확인필요" and "열려" in out and names(data) == ["CIDN_PO-1001.pdf", "CIDN_PO-1001.xlsx"], out


# ---- 8 · 9. 기록 파일이 열려 있을 때 · 품목이 10줄을 넘을 때 ----
def test_open_record_file_holds_before_anything_is_made(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    js = po(data, "a.pdf", "PO-1001")
    monkeypatch.setattr("workroom.po_cidn.is_locked", lambda p: Path(p).name == RECORD_FILE)
    code, head, out = first(capsys, repo, "po-cidn", str(js))
    assert head == "결과: 보류" and RECORD_FILE in out and names(data) == [] and read_accum(data, PO_BASED) == [], out


def test_more_than_ten_lines_is_explained_without_saying_split(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    lines = [{"파트넘버": f"AAA-{i}", "품명": "Thing", "수량": "1", "단가": "1,000", "금액": "1,000"} for i in range(11)]
    code, head, out = first(capsys, repo, "po-cidn", str(po(data, "a.pdf", "PO-1001", lines, "11,000")))
    assert head == "결과: 확인필요" and "11줄" in out and "나눠서" not in out and "대표에게" in out, out


def test_pending_warns_about_open_files_first(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    first(capsys, repo, "po-cidn", str(po(data, "a.pdf", "PO-1001")))
    po(data, "b.pdf", "PO-1002")
    monkeypatch.setattr("workroom.locks.is_locked", lambda p: Path(p).name == PO_BASED.file)
    code, out = run(capsys, "--repo", str(repo), "po-cidn-pending")
    assert out.splitlines()[0].startswith("열린 파일:") and PO_BASED.file in out.splitlines()[0] and out.strip().endswith("대기 1건"), out


# ---- 4. 공식 쪽: 만들다 멈춘 회차의 누적 줄이 남지 않는다 ----
def crash_after_accum(monkeypatch):
    def boom(*a, **k):
        raise RuntimeError("꺼짐")
    monkeypatch.setattr("workroom.cidn._append_shipments", boom)


def test_cancel_after_an_interrupted_round_drops_its_accum_lines_and_files(work, capsys, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    from tests.test_ledger_sync import NOW
    make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(6)}, NOW)
    with monkeypatch.context() as mp:
        crash_after_accum(mp)
        with pytest.raises(RuntimeError):
            make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(4)}, NOW)
    assert sorted(r.round_no for r in read_accum(data, FACTORY)) == [1, 2]            # 멈춘 2회차의 줄이 남아 있다
    code, head, out = first(capsys, repo, "cidn-cancel", "PO-1001")                   # 1회차 취소
    assert code == 0 and "1회차" in out, out
    assert read_accum(data, FACTORY) == [] and names(data, "Factory CIDN출력") == []
    assert len(list((data / "백업").glob("CIDN_PO-1001_2_*.xlsx"))) == 1                # 멈춘 회차의 파일은 백업으로
    make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(10)}, NOW)
    assert [(r.round_no, r.qty) for r in read_accum(data, FACTORY)] == [(1, D(10))]


def test_next_round_after_an_interrupted_one_replaces_its_lines(work, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    from tests.test_ledger_sync import NOW
    with monkeypatch.context() as mp:
        crash_after_accum(mp)
        with pytest.raises(RuntimeError):
            make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(4)}, NOW)
    make_cidn(repo, "PO-1001", {"VTS-MFD-12": D(1)}, NOW)                             # 다른 수량으로 다시
    assert [(r.round_no, r.part, r.qty) for r in read_accum(data, FACTORY)] == [(1, "VTS-MFD-12", D(1))]
    assert [r.shipped for r in read_ledger(data) if r.part == "VTS-CDU-300"] == [D(0)]


# ---- 6. 누적 파일 오류는 화면에 글로 나오고, 취소는 아무것도 바꾸기 전에 멈춘다 ----
def test_accum_failure_during_cancel_changes_nothing_and_shows_no_traceback(work, capsys, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    from tests.test_ledger_sync import NOW
    make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(6)}, NOW)
    ship = (data / SHIP_FILE).read_bytes()

    def late(*a, **k):
        raise AccumError("Factory CIDN누적.xlsx 가 엑셀에 열려 있습니다. 닫고 다시 말씀해 주세요")
    monkeypatch.setattr("workroom.cidn.remove_rows", late)
    code, head, out = first(capsys, repo, "cidn-cancel", "PO-1001")
    assert code == 1 and "열려" in out and "Traceback" not in out, out
    assert names(data, "Factory CIDN출력") == ["CIDN_PO-1001.pdf", "CIDN_PO-1001.xlsx"] and (data / SHIP_FILE).read_bytes() == ship
    assert len(read_accum(data, FACTORY)) == 1


def test_accum_error_anywhere_is_printed_not_raised(work, capsys, monkeypatch):
    repo, data = work

    def late(*a, **k):
        raise AccumError("누적 파일을 쓸 수 없습니다")
    monkeypatch.setattr("workroom.po_cidn.pending", late)
    code, out = run(capsys, "--repo", str(repo), "po-cidn-pending")
    assert code == 1 and "누적 파일을 쓸 수 없습니다" in out


def test_make_cidn_error_type_is_still_cidn_error_when_the_accum_is_open(work, monkeypatch):
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    from tests.test_ledger_sync import NOW
    monkeypatch.setattr("workroom.cidn_accum.is_locked", lambda p: Path(p).name == FACTORY.file)
    with pytest.raises(CidnError):
        make_cidn(repo, "PO-1001", None, NOW)


# ---- 일부러 망가뜨려 보기에서 시험이 잡지 못한 네 곳 ----
def test_removing_nothing_does_not_rewrite_the_accum_file(tmp_path):
    from datetime import date, datetime
    from workroom.cidn_accum import AccumRow, accum_path, add_rows, remove_rows
    now = datetime(2026, 12, 2, 10, 0, 0)
    add_rows(tmp_path, FACTORY, now, [AccumRow(date(2026, 12, 2), "ACME", "PO-1", 1, "A-1", "Thing", D(1), D(10), D(10), "CIDN_PO-1.xlsx")])
    before = accum_path(tmp_path, FACTORY).read_bytes()
    assert remove_rows(tmp_path, FACTORY, now, "PO-9", 1) == 0
    assert accum_path(tmp_path, FACTORY).read_bytes() == before and not (tmp_path / "백업").exists()


def test_made_path_finds_documents_in_the_old_folder(tmp_path):
    from workroom.config import made_path
    (tmp_path / "CIDN출력").mkdir()
    (tmp_path / "CIDN출력" / "CIDN_PO-1.xlsx").write_bytes(b"old")
    assert made_path(tmp_path, "CIDN_PO-1.xlsx") == tmp_path / "CIDN출력" / "CIDN_PO-1.xlsx"
    assert made_path(tmp_path, "CIDN_PO-2.xlsx") == tmp_path / "Factory CIDN출력" / "CIDN_PO-2.xlsx"      # 없으면 새로 만들 자리
    (tmp_path / "Factory CIDN출력").mkdir()
    (tmp_path / "Factory CIDN출력" / "CIDN_PO-1.xlsx").write_bytes(b"new")
    assert made_path(tmp_path, "CIDN_PO-1.xlsx") == tmp_path / "Factory CIDN출력" / "CIDN_PO-1.xlsx"      # 둘 다 있으면 새 폴더


def test_round_state_reads_a_round_file_kept_in_the_old_folder(work, monkeypatch):
    """예전 폴더에 있는 회차 파일을 못 찾으면 「읽지 못함」으로 보고 멈춘다. 찾아야 한다."""
    from tests.test_ledger_sync import NOW
    from workroom import cidn
    repo, data = processed(work)
    fake_excel_cidn(monkeypatch, data)
    make_cidn(repo, "PO-1001", {"VTS-CDU-300": D(6)}, NOW)
    (data / "CIDN출력").mkdir()
    seen = []
    for path in list((data / "Factory CIDN출력").glob("CIDN_PO-1001.*")):
        path.rename(data / "CIDN출력" / path.name)
    monkeypatch.setattr(cidn, "round_lines_in_file", lambda p: seen.append(Path(p)) or {"vts-cdu-300": D(6)})
    rows = [r for r in cidn._ship_rows(data) if r.get("PO번호") == "PO-1001"]
    assert cidn.round_file_state(data, rows) == cidn.SAME
    assert seen == [data / "CIDN출력" / "CIDN_PO-1001.xlsx"]


def test_open_accum_file_stops_before_excel_runs(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    calls = []
    monkeypatch.setattr("workroom.cidn.run_excel_job", lambda job: calls.append(job) or (True, ""))
    monkeypatch.setattr("workroom.cidn_accum.is_locked", lambda p: Path(p).name == PO_BASED.file)
    code, head, out = first(capsys, repo, "po-cidn", str(po(data, "a.pdf", "PO-1001")))
    assert head == "결과: 보류" and "아무것도 만들지 않았습니다" in out and calls == [], out


def test_the_replaced_file_is_no_longer_called_made(work, capsys, monkeypatch):
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    a = po(data, "a.pdf", "PO-1001")
    first(capsys, repo, "po-cidn", str(a))
    b = po(data, "b.pdf", "PO-1001", TWO, "10,000")
    assert first(capsys, repo, "po-cidn", str(b), "--again")[1] == "결과: 만듦"
    code, head, out = first(capsys, repo, "po-cidn", str(a))          # 먼저 파일로 다시: 「이미 만들었다」가 아니라 바뀌었다고 알린다
    assert head == "결과: 확인필요" and "b.pdf" in out, out
    assert [(r.part, r.qty) for r in read_accum(data, PO_BASED)] == [("BBB-2", D(5))]


# ---- 친구처럼 해 보기에서 나온 것 ----
def test_accum_customer_is_not_a_short_name_that_only_partly_matches(work, capsys, monkeypatch):
    """프로그램이 「일부만 맞아 그 약칭을 쓰지 않았다」고 알린 고객을 누적 파일에 그 약칭으로 적지 않는다."""
    repo, data = work
    fake_excel_cidn(monkeypatch, data)
    js = put_po(data, name="lab.pdf", content=b"%PDF lab", PO번호="LAB-1", 고객명="ACME Labs Inc.", 고객영문명="ACME Labs Inc.", 품목=ONE,
                PO합계="3,000")[1]
    code, head, out = first(capsys, repo, "po-cidn", str(js))
    assert head == "결과: 만듦", out
    customers = {r.customer for r in read_accum(data, PO_BASED)}
    assert customers != {"ACME"} and all("LABS" in c.upper() for c in customers), customers
    js2 = put_po(data, name="acme.pdf", content=b"%PDF acme", PO번호="PO-7", 품목=ONE, PO합계="3,000")[1]     # 고객표에 딱 맞는 고객은 약칭으로
    first(capsys, repo, "po-cidn", str(js2))
    assert {r.customer for r in read_accum(data, PO_BASED) if r.po_no == "PO-7"} == {"ACME"}


def test_mail_read_takes_every_with_even_when_the_option_is_repeated(tmp_path, capsys, monkeypatch):
    from tests.test_mail_desk import eml, put
    from workroom.mail import INBOX, mail_root
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    (data / "PO입력").mkdir(parents=True)
    (repo / "작업실위치.txt").write_text(str(data), encoding="utf-8")
    monkeypatch.setenv("PO_WORKROOM_MAIL_TEMP", str(tmp_path / "temp"))
    (mail_root(data) / INBOX).mkdir(parents=True)
    put(data, "c.eml", eml(3, subject="RE: PO ACME-1001 delivery", reply_to=1, body="Third."))
    put(data, "a.eml", eml(1, body="First."), taken="2026-12-01")
    put(data, "b.eml", eml(2, subject="RE: PO ACME-1001 delivery", reply_to=1, body="Second."), taken="2026-12-01")
    for args in (("--with", "2026-12-01/a.eml", "--with", "2026-12-01/b.eml"), ("--with", "2026-12-01/a.eml", "2026-12-01/b.eml")):
        code, out = run(capsys, "--repo", str(repo), "mail-read", "c.eml", *args)
        assert code == 0 and "First." in out and "Second." in out and "Third." in out, out


def test_po_pending_tells_when_a_never_processed_po_was_already_read(work, capsys):
    repo, data = work
    pdf, js = put_po(data)
    (data / "PO입력" / "second.pdf").write_bytes(b"%PDF second")
    code, out = run(capsys, "--repo", str(repo), "pending")
    rows = {r["원본파일"]: r for r in json.loads("\n".join(l for l in out.splitlines() if not l.startswith(("대기", "알림", "열린"))))}
    assert rows[pdf.name]["읽은내용있음"] is False          # put_po 의 추출 JSON 은 옛 이름(<PDF>.json)이라 추출파일 자리와 다르다
    Path(rows[pdf.name]["추출파일"]).write_bytes(js.read_bytes())
    code, out = run(capsys, "--repo", str(repo), "pending")
    rows = {r["원본파일"]: r for r in json.loads("\n".join(l for l in out.splitlines() if not l.startswith(("대기", "알림", "열린"))))}
    assert rows[pdf.name]["읽은내용있음"] is True and rows["second.pdf"]["읽은내용있음"] is False


# ---- 두 번째 검토(메일 · 예전 출하분)에서 나온 것 ----
@pytest.fixture
def mailbox(tmp_path, monkeypatch):
    from workroom.mail import INBOX, mail_root
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    (data / "PO입력").mkdir(parents=True)
    (repo / "작업실위치.txt").write_text(str(data), encoding="utf-8")
    monkeypatch.setenv("PO_WORKROOM_MAIL_TEMP", str(tmp_path / "temp"))
    (mail_root(data) / INBOX).mkdir(parents=True)
    return repo, data, tmp_path / "temp" / "po-workroom-mail"


def test_listing_does_not_unpack_attachments_of_old_mails(mailbox, capsys, monkeypatch):
    """가져온메일이 쌓여도 목록은 느려지지 않는다: 예전 메일의 첨부를 임시 폴더에 쓰지 않는다."""
    from tests.test_mail_desk import eml, put
    from workroom.mail import store
    repo, data, temp = mailbox
    put(data, "new.eml", eml(2, subject="RE: PO ACME-1001 delivery", reply_to=1, attach=("new.txt", "n" * 5000)))
    put(data, "old.eml", eml(1, attach=("PO ACME-1001 spec.txt", "o" * 5000)), taken="2026-12-01")
    written = []
    real = store._write_file
    monkeypatch.setattr(store, "_write_file", lambda path, raw: written.append(len(raw)) or real(path, raw))
    code, out = run(capsys, "--repo", str(repo), "mail-read", "--list")
    body = json.loads(out.splitlines()[1])
    assert [m["파일"] for m in body["예전"]] == ["2026-12-01/old.eml"] and sum(written) == 0, (out, written)


def test_two_different_mails_with_the_same_id_are_told_not_dropped_silently(mailbox, capsys):
    from tests.test_mail_desk import eml, put
    from workroom.mail import INBOX, mail_root
    repo, data, temp = mailbox
    put(data, "a.eml", eml(1, subject="First", body="one"))
    put(data, "b.eml", eml(1, subject="Second", body="two"))
    code, out = run(capsys, "--repo", str(repo), "mail-read", "--list")
    body = json.loads(out.splitlines()[1])
    assert [m["파일"] for m in body["메일"]] == ["a.eml"] and body["같은메일"] == ["b.eml (= a.eml)"], out
    assert "같은 메일로 본 파일 1개" in out.splitlines()[0]
    code, out = run(capsys, "--repo", str(repo), "mail-read")
    assert "같은 메일로 보고 건너뜀: b.eml (= a.eml)" in out
    code, out = run(capsys, "--repo", str(repo), "mail-away")       # 읽어 보여 주지 않은 파일은 치우지 않는다
    assert out.splitlines()[0].startswith("결과: 옮김 1통") and "b.eml" in out and "같은 메일" in out, out
    assert [p.name for p in (mail_root(data) / INBOX).iterdir() if p.is_file()] == ["b.eml"]


def test_temp_folder_that_cannot_be_removed_does_not_break_the_next_read(mailbox, capsys, monkeypatch):
    from tests.test_mail_desk import eml, put
    from workroom.mail import desk
    repo, data, temp = mailbox
    put(data, "a.eml", eml(1, attach=("spec.txt", "x")))
    run(capsys, "--repo", str(repo), "mail-read")
    monkeypatch.setattr(desk.shutil, "rmtree", lambda *a, **k: None)          # 첨부가 다른 프로그램에 열려 있어 못 지움
    code, out = run(capsys, "--repo", str(repo), "mail-read", "--full")
    assert code == 0 and "제목: PO ACME-1001 delivery" in out, out
    code, out = run(capsys, "--repo", str(repo), "mail-away")
    assert code == 0 and "임시 폴더" in out and "지우지 못했습니다" in out, out


def test_mail_clear_deletes_nothing_when_a_folder_is_in_use(mailbox, capsys, monkeypatch):
    import os
    from workroom.mail import ISSUES, RECORD, STORE, mail_root
    repo, data, temp = mailbox
    root = mail_root(data)
    for rel in (f"{STORE}/m0/meta.json", f"{STORE}/m1/meta.json", f"{ISSUES}/a.json", RECORD):
        (root / rel).parent.mkdir(parents=True, exist_ok=True)
        (root / rel).write_bytes(b"x")
    before = sorted(str(p.relative_to(root)) for p in root.rglob("*"))
    real = os.rename

    def rename(src, dst):
        if Path(src).name == ISSUES:
            raise PermissionError(13, "다른 프로세스가 쓰는 중", str(src))
        return real(src, dst)
    monkeypatch.setattr(os, "rename", rename)
    code, out = run(capsys, "--repo", str(repo), "mail-clear", "--yes")
    assert code == 1 and "아무것도 지우지 않았습니다" in out and ISSUES in out, out
    assert sorted(str(p.relative_to(root)) for p in root.rglob("*")) == before


def test_fold_hint_in_mail_read_does_not_point_at_the_removed_store(mailbox, capsys):
    from tests.test_mail_desk import eml, put
    repo, data, temp = mailbox
    quoted = "My answer is below.\n\n" + "\n".join(["-----Original Message-----", "From: Buyer <buyer@acme.example>", "Sent: Monday",
                                                    "Subject: PO ACME-1001"] + [f"> line {i}" for i in range(40)])
    put(data, "a.eml", eml(1, body=quoted))
    code, out = run(capsys, "--repo", str(repo), "mail-read")
    assert "접음" in out and "메일함" not in out and "--full" in out, out


def test_earlier_log_resaved_by_excel_stops_instead_of_counting_nothing(tmp_path):
    from tests.test_earlier_shipped import BOM, CRLF, HEAD
    from workroom.earlier import EARLIER_DIR, EARLIER_FILE, earlier
    from workroom.records import RecordFileError
    (tmp_path / EARLIER_DIR).mkdir()
    line = "2026-11-29 10:00,ACME,4.50012E+11,1,0120A001,ACMEA-00000001,10,6,1.40781E+11,새 줄,2026-03-20"
    (tmp_path / EARLIER_DIR / EARLIER_FILE).write_bytes((BOM + HEAD + CRLF + line + CRLF).encode("utf-8"))
    with pytest.raises(RecordFileError, match="엑셀"):
        earlier(tmp_path, "450012345678")


def test_po_pending_never_says_already_read_for_a_po_that_came_back(work, capsys):
    """확인필요로 다시 나온 PO 는 추출 JSON 이 있어도 처음부터 다시 읽는다(틀리게 읽었을 수 있다)."""
    from workroom.process import process_one
    from tests.test_process import NOW
    repo, data = work
    lines = [{"파트넘버": "NOT-IN-MARKUP", "품명": "x", "수량": "1", "단가": "10", "금액": "10"}]
    pdf, js = put_po(data, 품목=lines, PO합계="10")
    code, out = run(capsys, "--repo", str(repo), "pending")
    row = json.loads("\n".join(l for l in out.splitlines() if not l.startswith(("대기", "알림", "열린"))))[0]
    Path(row["추출파일"]).write_bytes(js.read_bytes())
    assert process_one(repo, Path(row["추출파일"]), NOW).status == "확인필요"
    from datetime import timedelta
    import workroom.__main__ as cli
    code, out = run(capsys, "--repo", str(repo), "pending")
    rows = json.loads("\n".join(l for l in out.splitlines() if not l.startswith(("대기", "알림", "열린"))))
    assert [(r["이전상태"], r["읽은내용있음"]) for r in rows] in ([], [("확인필요", False)]), rows
    assert cli._already_read(Path(row["추출파일"]), type("P", (), {"previous": "확인필요", "fingerprint": row["지문"]})()) is False
    assert cli._already_read(Path(row["추출파일"]), type("P", (), {"previous": "", "fingerprint": row["지문"]})()) is True
