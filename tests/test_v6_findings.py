"""새 검증(변형 관계 시험 · 설계서만 보고 다시 만든 계산기 대조 · 동시 실행 · 환경 흔들기, 2026-11-25)에서 찾은 구멍을 지키는 시험.

가짜 자료(ACME)만 쓴다.
"""
from datetime import datetime
from types import SimpleNamespace

import pytest

from tests.test_markup import make_markup
from tests.test_process import put_po, work  # noqa: F401  (work 는 시험 도구)
from workroom.markup import MarkupError, _rate, load_markup, parse_entry


# ---- 마크업 율 칸의 콤마: 짐작하지 않고 거절 ----
# 율은 0~10 이라 콤마가 천 단위일 수 없다. 전에는 콤마를 지워 '0,5%' 를 5%(10배)로 읽었다.
@pytest.mark.parametrize("text", ["0,5%", "1,0", "2,5", "0,75%"])
def test_markup_rate_with_a_comma_is_refused_not_guessed(text):
    with pytest.raises(ValueError, match="콤마"):
        _rate(SimpleNamespace(value=text, number_format="General"))


def test_markup_table_with_a_comma_rate_stops_with_a_plain_reason(tmp_path):
    with pytest.raises(MarkupError, match="0.5%"):
        load_markup(make_markup(tmp_path, [("A", "0,5%")]))


@pytest.mark.parametrize("text", ["A=0,5%", "A=1,0"])
def test_markup_add_entry_with_a_comma_rate_is_refused(text):
    with pytest.raises(MarkupError, match="콤마"):
        parse_entry(text)


# ---- TP 먼저 + 똑같은 PO 둘 ----
# TP 를 먼저 받으면 먼저 정리한 PO 에 들어간다. 그 뒤 똑같이 맞는 PO 를 정리할 때 말없이 넘어가지 않고 알린다
# (TP 를 나중에 받으면 「맞는 PO 가 둘 이상」으로 아무 데도 넣지 않는 것과 같은 판단을 사람이 하게).
def test_second_identical_po_is_told_the_tp_already_went_to_the_first(work, capsys):
    from tests.test_cli import run
    from tests.test_tp import put_codes, put_tp
    from workroom.po_ledger import read_ledger
    from workroom.process import process_one
    repo, data = work
    put_codes(data)
    _, js = put_tp(data)
    code, out = run(capsys, "--repo", str(repo), "tp-apply", str(js))
    assert out.splitlines()[0] == "결과: 아직 쓰지 않음", out
    first = process_one(repo, put_po(data)[1], datetime(2026, 11, 16, 11, 0, 0))
    assert first.status == "성공", first.reasons
    second = process_one(repo, put_po(data, "ACME_PO_1002.pdf", b"%PDF fake 1002", PO번호="PO-1002")[1],
                         datetime(2026, 11, 16, 11, 5, 0))
    assert second.status == "성공", second.reasons
    assert {(r.po_no, r.tp) for r in read_ledger(data)} == {("PO-1001", "Q000001"), ("PO-1002", "")}
    warn = [n for n in second.notes if "Q000001" in n]
    assert warn and "PO-1001" in warn[0] and "확인" in warn[0], second.notes


def test_po_that_does_not_match_a_used_tp_gets_no_tp_warning(work, capsys):
    from tests.test_cli import run
    from tests.test_process import FOUR_LINES
    from tests.test_tp import put_codes, put_tp
    from workroom.process import process_one
    repo, data = work
    put_codes(data)
    _, js = put_tp(data)
    run(capsys, "--repo", str(repo), "tp-apply", str(js))
    assert process_one(repo, put_po(data)[1], datetime(2026, 11, 16, 11, 0, 0)).status == "성공"
    other = [dict(line, 수량="3", 금액=str(3 * int(line["단가"].replace(",", "")))) if i == 0 else line
             for i, line in enumerate(FOUR_LINES)]
    total = sum(int(line["금액"].replace(",", "")) for line in other)
    second = process_one(repo, put_po(data, "ACME_PO_1002.pdf", b"%PDF fake 1002", PO번호="PO-1002", 품목=other,
                                      PO합계=f"{total:,}")[1], datetime(2026, 11, 16, 11, 5, 0))
    assert second.status == "성공", second.reasons
    assert not [n for n in second.notes if "Q000001" in n], second.notes


# ---- 엑셀로 열었다 저장한 출하기록.csv: 앞 0 이 빠지거나 날짜로 바뀐 품목 · PO번호 ----
# 전에는 그 줄을 모르는 품목으로 보아 이미 나간 수량을 빼지 않고 다시 출하(주문 10 에 13 출하)했고, ledger-sync 는 PO누적 출하를 0 으로 되돌렸다.
ZERO_LINES = [{"파트넘버": "001234", "품명": "Thing A", "수량": "10", "단가": "100", "금액": "1,000"},
              {"파트넘버": "1-2", "품명": "Thing B", "수량": "4", "단가": "50", "금액": "200"}]


def _zero_world(tmp_path, capsys, monkeypatch):
    import csv
    import io
    from tests.test_cidn import make_template
    from tests.test_crash_safety import fake_excel
    from tests.test_process import NOW
    from tests.test_tp import put_codes
    from workroom.__main__ import main
    from workroom.init_data import init_workroom
    from workroom.process import process_one
    fake_excel(monkeypatch)
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    put_codes(data)
    make_template(data / "CIDN양식.xlsx")
    assert main(["--repo", str(repo), "markup-add", "001234=5", "1-2=5"]) == 0
    assert process_one(repo, put_po(data, "Z.pdf", b"%PDF zero", PO번호="0045001", 품목=ZERO_LINES, PO합계="1,200")[1],
                       NOW).status == "성공"
    assert main(["--repo", str(repo), "cidn", "0045001", "--qty", "001234=3"]) == 0
    capsys.readouterr()

    def resave(change):
        path = data / "출하기록.csv"
        rows = list(csv.reader(io.StringIO(path.read_bytes().decode("utf-8-sig"), newline="")))
        head = rows[0]
        rows = [head] + [change(dict(zip(head, r))) for r in rows[1:]]
        buf = io.StringIO()
        csv.writer(buf, lineterminator="\r\n").writerows([r if isinstance(r, list) else [r[h] for h in head] for r in rows])
        path.write_bytes(b"\xef\xbb\xbf" + buf.getvalue().encode("utf-8"))
    return repo, data, main, resave


@pytest.mark.parametrize("bad", ["1234", "2026-01-02"])
def test_cidn_stops_when_the_shipment_record_lost_a_parts_leading_zero(tmp_path, capsys, monkeypatch, bad):
    from workroom.po_ledger import read_ledger
    repo, data, main, resave = _zero_world(tmp_path, capsys, monkeypatch)
    resave(lambda r: dict(r, 파트넘버=bad))
    before = sorted(p.name for p in (data / "Factory CIDN출력").iterdir())
    assert main(["--repo", str(repo), "cidn", "0045001"]) == 1
    out = capsys.readouterr().out
    assert "출하기록.csv" in out and bad in out and "0" in out, out
    assert sorted(p.name for p in (data / "Factory CIDN출력").iterdir()) == before
    assert {r.part: r.shipped for r in read_ledger(data)}["001234"] == 3


def test_ledger_sync_stops_instead_of_zeroing_when_the_po_number_lost_its_leading_zeros(tmp_path, capsys, monkeypatch):
    from workroom.po_ledger import read_ledger
    repo, data, main, resave = _zero_world(tmp_path, capsys, monkeypatch)
    resave(lambda r: dict(r, PO번호="45001"))
    assert main(["--repo", str(repo), "ledger-sync", "0045001"]) == 1
    out = capsys.readouterr().out
    assert "출하기록.csv" in out and "45001" in out, out
    assert {r.part: r.shipped for r in read_ledger(data)}["001234"] == 3
    assert main(["--repo", str(repo), "cidn", "0045001"]) == 1
    assert "45001" in capsys.readouterr().out


# ---- 작은 기록 csv(공장코드못찾음 · 사이트방식기록)도 큰 기록과 같게 ----
def _notfound_rows(data):
    import csv
    import io
    from workroom.factory_history import NOTFOUND_FILE
    return list(csv.DictReader(io.StringIO((data / NOTFOUND_FILE).read_bytes().decode("utf-8-sig"), newline="")))


def test_notfound_record_without_final_newline_keeps_both_rows(tmp_path):
    from workroom.factory_history import NOTFOUND_FILE, add_notfound, read_notfound
    (tmp_path / NOTFOUND_FILE).write_bytes("\ufeff날짜,고객품목코드,이유\r\n2026-11-20 10:00,AAA-1,없음".encode("utf-8"))
    add_notfound(tmp_path, ["BBB-2"], "없음", datetime(2026, 11, 25, 9, 0))
    assert [r["고객품목코드"] for r in _notfound_rows(tmp_path)] == ["AAA-1", "BBB-2"]
    assert len(read_notfound(tmp_path)) == 2


def test_site_method_record_without_final_newline_is_really_recorded(tmp_path):
    from workroom import site_method as sm
    (tmp_path / sm.RECORD_FILE).write_bytes("\ufeff기록일시,방식,상태,이유\r\n2026-11-20 10:00,크롬확장,됨,".encode("utf-8"))
    sm.record(tmp_path, sm.PLAYWRIGHT, sm.FAILED, "회사가 막음", datetime(2026, 11, 25, 9, 0))
    assert sm.states(tmp_path)[sm.PLAYWRIGHT].state == sm.FAILED
    assert sm.states(tmp_path)[sm.CHROME].state == sm.WORKS


@pytest.mark.parametrize("enc", ["cp949", "utf-16"])
def test_small_records_saved_in_another_encoding_stop_with_a_plain_reason(tmp_path, capsys, enc):
    from workroom.__main__ import main
    from workroom.config import LOCATION_FILE
    from workroom.factory_history import NOTFOUND_FILE
    from workroom.init_data import init_workroom
    from workroom import site_method as sm
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    (data / NOTFOUND_FILE).write_bytes("날짜,고객품목코드,이유\r\n2026-11-20 10:00,AAA-1,없음\r\n".encode(enc))
    (data / sm.RECORD_FILE).write_bytes("기록일시,방식,상태,이유\r\n2026-11-20 10:00,크롬확장,됨,\r\n".encode(enc))
    for args in (["factory-notfound", "BBB-2", "--reason", "없음"], ["site-method"],
                 ["site-method-record", "playwright", "안", "됨", "--reason", "막힘"]):
        assert main(["--repo", str(repo), *args]) == 1, args
        out = capsys.readouterr().out
        assert "Traceback" not in out and "글자가 깨졌습니다" in out, (args, out)
    assert (repo / LOCATION_FILE).exists()


# ---- 디스크 가득 · 쓰기 거부: 영어 오류 화면 대신 쉬운 안내 ----
def test_disk_full_while_writing_is_a_plain_message(tmp_path, capsys, monkeypatch):
    import errno
    from workroom.__main__ import main
    from workroom.init_data import init_workroom
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)

    def full(*a, **k):
        raise OSError(errno.ENOSPC, "No space left on device", str(data / "마크업표.xlsx"))
    monkeypatch.setattr("workroom.markup.add_parts", full)
    code = main(["--repo", str(repo), "markup-add", "A-1=3"])
    out = capsys.readouterr().out
    assert code == 1 and "마크업표.xlsx" in out and "다시" in out, out


# ---- 작업실위치.txt: 「경로로 복사」의 따옴표 · 메모 줄 ----
def test_location_with_quotes_from_copy_as_path_is_read(tmp_path):
    from workroom.config import LOCATION_FILE, data_folder
    (tmp_path / LOCATION_FILE).write_text('"C:\\PO작업실"\r\n', encoding="utf-8")
    assert str(data_folder(tmp_path)) == "C:\\PO작업실"


def test_location_with_two_lines_is_a_plain_error(tmp_path):
    from workroom.config import LOCATION_FILE, ConfigError, data_folder
    (tmp_path / LOCATION_FILE).write_text("메모: 자료 폴더\r\nC:\\PO작업실\r\n", encoding="utf-8")
    with pytest.raises(ConfigError, match="한 줄"):
        data_folder(tmp_path)


# ---- 진짜 동시 실행(검증6) ----
# A. Windows 는 지워지는 중인 표시 파일을 만들려 하면 FileExistsError 가 아니라 PermissionError 를 낸다 — 잠깐 뒤 다시 잡는다.
def test_lock_retries_when_windows_says_the_lock_file_is_being_deleted(tmp_path, monkeypatch):
    import os
    from tests.test_worklock import Clock
    from workroom import worklock
    clock = Clock()
    real_open, tries = os.open, []

    def open_(path, flags, *a):
        if str(path).endswith(worklock.LOCK_NAME) and len(tries) < 3:
            tries.append(1)
            raise PermissionError(13, "Permission denied", str(path))
        return real_open(path, flags, *a)
    monkeypatch.setattr(worklock.os, "open", open_)
    with worklock.data_lock(tmp_path, "process", alive=lambda pid: True, now=clock.now, sleep=clock.sleep):
        assert (tmp_path / worklock.LOCK_NAME).exists()
    assert len(tries) == 3 and not (tmp_path / worklock.LOCK_NAME).exists()


def test_lock_in_a_folder_that_never_lets_us_write_stops_instead_of_spinning(tmp_path, monkeypatch):
    from tests.test_worklock import Clock
    from workroom import worklock
    clock = Clock()

    def never(path, flags, *a):
        raise PermissionError(13, "Permission denied", str(path))
    monkeypatch.setattr(worklock.os, "open", never)
    with pytest.raises(PermissionError):
        with worklock.data_lock(tmp_path, "process", alive=lambda pid: True, now=clock.now, sleep=clock.sleep):
            pass


# B. 기다린 뒤 오류로 끝난 명령: 스킬이 첫 줄을 결과로 읽으므로 오류 글이 먼저, 「알림」은 끝에.
def test_waiting_note_comes_after_the_error_message(tmp_path, capsys, monkeypatch):
    import json
    import time
    from tests.test_cli import setup
    from workroom import worklock
    from workroom.__main__ import main
    repo, data = setup(tmp_path, capsys)
    lock = data / worklock.LOCK_NAME
    lock.write_text(json.dumps({"pid": 4321, "명령": "cidn", "시작": time.time()}), encoding="utf-8")
    monkeypatch.setattr(worklock, "_alive", lambda pid: True)
    slept = []

    def sleep(seconds):
        slept.append(seconds)
        lock.unlink(missing_ok=True)
    monkeypatch.setattr(worklock.time, "sleep", sleep)
    code = main(["--repo", str(repo), "cidn", "PO-9999"])
    lines = capsys.readouterr().out.strip().splitlines()
    assert code == 1 and slept
    assert not lines[0].startswith("알림"), lines
    assert lines[-1].startswith("알림: 다른 일(cidn)"), lines


# C. 메일 설정 · 메일 가져오기는 메일 명령끼리 차례를 지킨다(동시에 하면 한쪽 기억이 빠지거나 메일기록이 겹쳤다).
#    PO 명령의 차례(자료 폴더 표시)는 막지 않는다 — 메일 폴더 안의 표시를 쓴다.
@pytest.mark.parametrize("command", ["mail-take", "mail-find", "mail-note", "mail-company", "mail-me", "mail-domain", "mail-done"])
def test_mail_writing_commands_take_the_mail_folder_turn(command):
    from workroom import worklock
    assert command in worklock.MAIL_LOCK and command not in worklock.NO_LOCK


def test_mail_command_waits_for_another_mail_command_but_not_for_po_work(tmp_path, capsys, monkeypatch):
    import json
    import time
    from tests.test_cli import setup
    from workroom import worklock
    from workroom.__main__ import main
    from workroom.mail import MAIL_DIR
    repo, data = setup(tmp_path, capsys)
    (data / MAIL_DIR).mkdir(exist_ok=True)
    monkeypatch.setattr(worklock, "_alive", lambda pid: True)
    monkeypatch.setattr(worklock, "WAIT_SECONDS", 0)
    (data / worklock.LOCK_NAME).write_text(json.dumps({"pid": 4321, "명령": "process", "시작": time.time()}), encoding="utf-8")
    code = main(["--repo", str(repo), "mail-me", "me@acme.example"])
    out = capsys.readouterr().out
    assert "다른 일" not in out, out                     # PO 일이 도는 중이어도 메일 설정은 한다
    (data / worklock.LOCK_NAME).unlink()
    (data / MAIL_DIR / worklock.LOCK_NAME).write_text(json.dumps({"pid": 4321, "명령": "mail-take", "시작": time.time()}),
                                                     encoding="utf-8")
    code = main(["--repo", str(repo), "mail-domain", "acme.example"])
    out = capsys.readouterr().out
    assert code == 1 and "다른 일(mail-take)" in out, out
