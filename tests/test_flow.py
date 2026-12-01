"""실행 한 번에 PO 한 건 끝내기: T&C 묶음 → 남은 수량 전부로 CI · DN."""
from datetime import datetime

import pytest

from tests.helpers import D
from tests.test_cidn import make_template
from tests.test_process import put_po
from workroom.cidn import shipped_so_far
from workroom.config import SETTINGS_FILE, load_settings
from workroom.flow import run_one
from workroom.init_data import init_workroom
from workroom.process import process_one, reprocess
from workroom.records import fingerprint, pending

NOW = datetime(2026, 11, 15, 16, 0, 5)


@pytest.fixture
def work(tmp_path):
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    return repo, data


def outputs(data):
    return sorted(p.name for folder in ("T&C출력", "Factory CIDN출력") for p in (data / folder).iterdir())


def set_option(data, old, new):
    path = data / SETTINGS_FILE
    text = path.read_text(encoding="utf-8")
    assert old in text
    path.write_text(text.replace(old, new), encoding="utf-8")


# ---- 기본은 T&C 묶음만(파일 1 · 파일 2 · 장부는 켰을 때만) ----

def test_default_settings_turn_extras_off(work):
    _, data = work
    assert load_settings(data).extras is False


def test_process_writes_only_the_tc_block_by_default(work):
    repo, data = work
    _, js = put_po(data)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "성공", outcome.reasons
    assert outputs(data) == ["T&C_PO-1001.xlsx"]
    assert [p.name for p in outcome.files] == ["T&C_PO-1001.xlsx", "키인_PO-1001.xlsx"]


def test_extras_come_back_when_switched_on(work):
    repo, data = work
    set_option(data, "추가결과: 끔", "추가결과: 켬")
    _, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"
    assert outputs(data) == ["PO_PO-1001.xlsx", "PO_PO-1001_마크업.xlsx", "T&C_PO-1001.xlsx",
                             "누적장부_PO값.xlsx", "누적장부_마크업값.xlsx"]


def test_old_settings_file_without_the_new_lines_still_loads(work):
    _, data = work
    set_option(data, "추가결과: 끔" + chr(10), "")
    assert load_settings(data).extras is False


def test_bad_switch_value_is_reported(work):
    from workroom.config import ConfigError
    _, data = work
    set_option(data, "추가결과: 끔", "추가결과: 아마도")
    with pytest.raises(ConfigError, match="추가결과"):
        load_settings(data)


# ---- 한 번에: PO 정리는 T&C 묶음만(CI · DN 은 따로) ----

def test_run_one_makes_no_cidn(work):
    repo, data = work
    make_template(data / "CIDN양식.xlsx")
    _, js = put_po(data)
    flow = run_one(repo, js, NOW)
    assert flow.outcome.status == "성공" and not list((data / "Factory CIDN출력").iterdir())
    assert outputs(data) == ["T&C_PO-1001.xlsx"]
    assert not (data / "확인필요" / "CIDN_PO-1001.txt").exists()
    assert pending(data, NOW.date()) == []


def test_run_one_when_the_po_failed(work):
    repo, data = work
    _, js = put_po(data, PO합계="999")
    flow = run_one(repo, js, NOW)
    assert flow.outcome.status == "확인필요"
    assert not (data / "확인필요" / "CIDN_PO-1001.txt").exists()


def test_old_settings_with_cidn_auto_still_load(work):
    _, data = work
    text = (data / SETTINGS_FILE).read_text(encoding="utf-8")
    assert "자동" not in text                       # 새 설정 파일에는 「자동」 줄이 없다
    set_option(data, "  부가세율:", "  자동: 켬" + chr(10) + "  부가세율:")
    assert load_settings(data).cidn.template == "CIDN양식.xlsx"
    set_option(data, "  자동: 켬", "  자동: 끔")
    assert load_settings(data).cidn.template == "CIDN양식.xlsx"


# ---- 출하 서류(CI · DN)가 있는 PO 는 다시 처리하지 않는다(설계 23.8) ----

def _shipped(data):
    """CI · DN 을 한 번 만든 뒤의 모습(파일 두 개와 출하기록 한 줄)."""
    from workroom.cidn import SHIP_FILE
    (data / SHIP_FILE).write_bytes(
        "﻿일시,PO번호,회차,파트넘버,수량,파일\r\n2026-11-15 16:00:05,PO-1001,1,VTS-CDU-300,10,CIDN_PO-1001.xlsx\r\n"
        "2026-11-15 16:00:05,PO-7,1,B-1,9,CIDN_PO-7.xlsx\r\n".encode("utf-8"))
    for name in ("CIDN_PO-1001.xlsx", "CIDN_PO-1001.pdf", "CIDN_PO-7.xlsx"):
        (data / "Factory CIDN출력" / name).write_bytes(b"x")


def test_reprocess_refuses_a_po_that_already_shipped_and_changes_nothing(work):
    from workroom.cidn import SHIP_FILE
    from workroom.po_ledger import ledger_path
    from workroom.records import RECORD_FILE
    repo, data = work
    _, js = put_po(data)
    process_one(repo, js, NOW)
    _shipped(data)
    before = {p: p.read_bytes() for p in (data / SHIP_FILE, ledger_path(data), data / RECORD_FILE)}
    message = reprocess(repo, "PO-1001", NOW)
    assert message == ("이 PO 는 이미 출하 서류(CI · DN)가 있습니다. 먼저 「CI DN 취소해 줘」(cidn-cancel)로 회차를 모두 취소한 뒤 "
                       "다시 처리하세요")
    assert {p: p.read_bytes() for p in before} == before
    assert sorted(p.name for p in (data / "Factory CIDN출력").iterdir()) == ["CIDN_PO-1001.pdf", "CIDN_PO-1001.xlsx", "CIDN_PO-7.xlsx"]
    assert "T&C_PO-1001.xlsx" in [p.name for p in (data / "T&C출력").iterdir()]
    assert (data / "키인파일출력" / "키인_PO-1001.xlsx").exists() and pending(data, NOW.date()) == []
    assert not (data / "백업").exists() or not any(p.name.startswith("출하기록_") for p in (data / "백업").iterdir())


def test_reprocess_works_again_after_all_rounds_are_cancelled(work):
    from workroom.cidn import cancel_last_cidn
    repo, data = work
    pdf, js = put_po(data)
    process_one(repo, js, NOW)
    _shipped(data)
    cancel_last_cidn(repo, "PO-1001", NOW)
    message = reprocess(repo, "PO-1001", NOW)
    assert "다시 처리할 준비" in message
    assert shipped_so_far(data, "PO-7") == ({"b-1": D("9")}, 1)
    assert [p.fingerprint for p in pending(data, NOW.date())] == [fingerprint(pdf)]


# ---- 명령 ----

def test_cli_process_prints_no_cidn_lines(work, capsys):
    from workroom.__main__ import main
    repo, data = work
    make_template(data / "CIDN양식.xlsx")
    _, js = put_po(data)
    code = main(["--repo", str(repo), "process", str(js)])
    out = capsys.readouterr().out.splitlines()
    assert code == 0 and out[0] == "결과: 성공"
    assert not any("CI · DN" in line for line in out)
