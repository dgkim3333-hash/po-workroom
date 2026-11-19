"""사이트 보는 방식(크롬 확장 → playwright → 화면 캡처)과 「안 됨」 기록."""
from datetime import datetime

import pytest

from workroom import site_method as sm

NOW = datetime(2026, 11, 18, 10, 0)


def test_no_record_means_chrome_first(tmp_path):
    assert sm.current(tmp_path) == sm.CHROME
    assert sm.ORDER == (sm.CHROME, sm.PLAYWRIGHT, sm.CAPTURE)


def test_names_people_say_are_understood():
    assert sm.method_name("Claude in Chrome") == sm.CHROME
    assert sm.method_name("크롬") == sm.CHROME
    assert sm.method_name("크롬 확장") == sm.CHROME
    assert sm.method_name("Playwright") == sm.PLAYWRIGHT
    assert sm.method_name("화면 캡쳐") == sm.CAPTURE
    with pytest.raises(sm.SiteMethodError):
        sm.method_name("엣지")


def test_failed_chrome_moves_to_playwright_then_capture(tmp_path):
    sm.record(tmp_path, sm.CHROME, sm.FAILED, "회사가 확장 설치를 막음", NOW)
    assert sm.current(tmp_path) == sm.PLAYWRIGHT
    sm.record(tmp_path, sm.PLAYWRIGHT, sm.FAILED, "사이트 글자를 읽을 수 없음", NOW)
    assert sm.current(tmp_path) == sm.CAPTURE


def test_failure_needs_a_reason(tmp_path):
    with pytest.raises(sm.SiteMethodError):
        sm.record(tmp_path, sm.CHROME, sm.FAILED, "  ", NOW)
    assert not (tmp_path / sm.RECORD_FILE).exists()


def test_capture_can_never_fail(tmp_path):
    with pytest.raises(sm.SiteMethodError):
        sm.record(tmp_path, sm.CAPTURE, sm.FAILED, "이유", NOW)


def test_works_record_keeps_order(tmp_path):
    sm.record(tmp_path, sm.PLAYWRIGHT, sm.WORKS, "", NOW)
    assert sm.current(tmp_path) == sm.CHROME          # 크롬이 「안 됨」이 아니면 여전히 크롬이 먼저
    sm.record(tmp_path, sm.CHROME, sm.FAILED, "검색창에 입력이 안 됨", NOW)
    assert sm.current(tmp_path) == sm.PLAYWRIGHT


def test_record_file_is_csv_with_bom_and_latest_wins(tmp_path):
    sm.record(tmp_path, sm.CHROME, sm.WORKS, "", NOW)
    sm.record(tmp_path, sm.CHROME, sm.FAILED, "회사가 확장 설치를 막음", datetime(2026, 11, 19, 9, 0))
    raw = (tmp_path / sm.RECORD_FILE).read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf") and raw.count(b"\xef\xbb\xbf") == 1
    latest = sm.states(tmp_path)[sm.CHROME]
    assert latest.state == sm.FAILED and latest.reason == "회사가 확장 설치를 막음" and latest.when.startswith("2026-11-19")


def test_cli_prints_current_method(tmp_path, monkeypatch, capsys):
    from workroom import __main__ as cli
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    assert cli.main(["site-method-record", "크롬", "안 됨", "--reason", "회사가 확장 설치를 막음"]) == 0
    assert cli.main(["site-method"]) == 0
    out = capsys.readouterr().out
    assert "지금 쓸 방식: playwright" in out
    assert "크롬확장: 안 됨" in out and "회사가 확장 설치를 막음" in out


def test_cli_refuses_failure_without_reason(tmp_path, monkeypatch, capsys):
    from workroom import __main__ as cli
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    assert cli.main(["site-method-record", "playwright", "안 됨"]) == 1
    assert "이유" in capsys.readouterr().out


def test_wait_is_random_between_10_and_15_seconds():
    slept = []
    for _ in range(200):
        seconds = sm.pause(sleep=slept.append)
        assert 10 <= seconds <= 15
    assert slept and all(10 <= s <= 15 for s in slept)
    assert len({round(s) for s in slept}) > 1          # 늘 같은 값이 아니다


def test_cli_site_wait_prints_seconds(monkeypatch, capsys):
    from workroom import __main__ as cli
    monkeypatch.setattr(sm.time, "sleep", lambda s: None)
    assert cli.main(["site-wait"]) == 0
    out = capsys.readouterr().out
    assert "초 기다렸습니다" in out


def test_works_after_failed_is_refused_and_failed_stays(tmp_path):
    """설계 24.15: 「안 됨」은 되살리지 않는다 — 뒤의 「됨」은 거절하고, csv 에 손으로 「됨」을 더해도 「안 됨」이 이긴다."""
    sm.record(tmp_path, sm.CHROME, sm.FAILED, "회사가 확장 설치를 막음", NOW)
    with pytest.raises(sm.SiteMethodError) as e:
        sm.record(tmp_path, sm.CHROME, sm.WORKS, "", datetime(2026, 11, 19, 9, 0))
    assert "되살리" in str(e.value) and "대표" in str(e.value)
    assert sm.current(tmp_path) == sm.PLAYWRIGHT
    with open(tmp_path / sm.RECORD_FILE, "ab") as f:          # 거절을 거치지 않은 「됨」 줄(손으로 더함)
        f.write("2026-11-19 10:00,크롬확장,됨,\r\n".encode("utf-8"))
    assert sm.states(tmp_path)[sm.CHROME].state == sm.FAILED
    assert sm.current(tmp_path) == sm.PLAYWRIGHT


def test_cli_refuses_works_after_failed(tmp_path, monkeypatch, capsys):
    from workroom import __main__ as cli
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    assert cli.main(["site-method-record", "크롬", "안 됨", "--reason", "회사가 확장 설치를 막음"]) == 0
    capsys.readouterr()
    assert cli.main(["site-method-record", "크롬", "됨"]) == 1
    out = capsys.readouterr().out
    assert "되살리" in out and "기록했습니다" not in out
