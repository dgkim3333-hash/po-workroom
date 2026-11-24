"""두 Code 세션(예: 공장코드 조회 · PO 정리)이 같은 자료 폴더를 동시에 저장하지 않게 하는 차례 지키기(설계 24.17)."""
import json
import os

import pytest

from tests.test_cli import run, setup
from workroom import worklock
from workroom.worklock import LOCK_NAME, Busy, data_lock


class Clock:
    def __init__(self):
        self.t = 1_000.0
        self.slept = 0.0

    def now(self):
        return self.t

    def sleep(self, seconds):
        self.t += seconds
        self.slept += seconds


def hold(data, pid, started, command="process"):
    (data / LOCK_NAME).write_text(json.dumps({"pid": pid, "명령": command, "시작": started}), encoding="utf-8")


def test_lock_is_made_and_removed(tmp_path):
    with data_lock(tmp_path, "factory-add"):
        body = json.loads((tmp_path / LOCK_NAME).read_text(encoding="utf-8"))
        assert body["pid"] == os.getpid() and body["명령"] == "factory-add"
    assert not (tmp_path / LOCK_NAME).exists()


def test_lock_is_removed_after_an_error(tmp_path):
    with pytest.raises(RuntimeError):
        with data_lock(tmp_path, "process"):
            raise RuntimeError("중간에 실패")
    assert not (tmp_path / LOCK_NAME).exists()


def test_waits_for_a_running_command_then_gives_up(tmp_path):
    clock = Clock()
    hold(tmp_path, 4321, clock.now(), "cidn")
    with pytest.raises(Busy, match="cidn"):
        with data_lock(tmp_path, "factory-add", wait_seconds=30, alive=lambda pid: True, now=clock.now, sleep=clock.sleep):
            pass
    assert clock.slept >= 30 and json.loads((tmp_path / LOCK_NAME).read_text(encoding="utf-8"))["pid"] == 4321


def test_goes_on_when_the_other_command_finishes(tmp_path):
    clock = Clock()
    hold(tmp_path, 4321, clock.now())

    def sleep(seconds):
        clock.sleep(seconds)
        if clock.slept >= 3:
            (tmp_path / LOCK_NAME).unlink(missing_ok=True)       # 다른 세션이 끝남
    with data_lock(tmp_path, "factory-add", wait_seconds=30, alive=lambda pid: True, now=clock.now, sleep=sleep):
        assert json.loads((tmp_path / LOCK_NAME).read_text(encoding="utf-8"))["명령"] == "factory-add"
    assert 3 <= clock.slept < 30


def test_takes_over_a_lock_left_by_a_dead_program(tmp_path):
    clock = Clock()
    hold(tmp_path, 4321, clock.now())
    with data_lock(tmp_path, "process", alive=lambda pid: False, now=clock.now, sleep=clock.sleep):
        assert json.loads((tmp_path / LOCK_NAME).read_text(encoding="utf-8"))["pid"] == os.getpid()
    assert clock.slept == 0


def test_takes_over_a_very_old_lock(tmp_path):
    clock = Clock()
    hold(tmp_path, 4321, clock.now() - worklock.STALE_SECONDS - 1)
    with data_lock(tmp_path, "process", alive=lambda pid: True, now=clock.now, sleep=clock.sleep):
        pass
    assert clock.slept == 0


def test_writing_command_waits_its_turn_and_changes_nothing(tmp_path, capsys, monkeypatch):
    repo, data = setup(tmp_path, capsys)
    hold(data, 4321, worklock.time.time(), "process")
    monkeypatch.setattr(worklock, "_alive", lambda pid: True)
    monkeypatch.setattr(worklock, "WAIT_SECONDS", 0)
    code, out = run(capsys, "--repo", str(repo), "factory-notfound", "02345678", "--reason", "회사 시스템에 없음")
    assert code == 1 and "다른 일" in out and "process" in out
    assert not (data / "공장코드못찾음.csv").exists()


def test_reading_and_waiting_commands_do_not_take_the_lock(tmp_path, capsys, monkeypatch):
    repo, data = setup(tmp_path, capsys)
    hold(data, 4321, worklock.time.time(), "process")
    monkeypatch.setattr(worklock, "_alive", lambda pid: True)
    monkeypatch.setattr(worklock, "WAIT_SECONDS", 0)
    code, out = run(capsys, "--repo", str(repo), "about")
    assert code == 0 and "다른 일" not in out
    assert "site-wait" in worklock.NO_LOCK and "init" in worklock.NO_LOCK and "process" not in worklock.NO_LOCK


def test_takes_over_a_lock_left_by_this_same_program(tmp_path):
    """명령마다 새 프로그램으로 돌므로 내 번호가 적힌 표시는 앞 명령(같은 프로그램 안에서 멈춘 것)이 남긴 것 — 바로 치운다.
    (중간에 꺼짐 시험이 표시를 지우는 순간에 멈춰도 다음 명령이 180초를 기다리지 않게)"""
    clock = Clock()
    hold(tmp_path, os.getpid(), clock.now(), "factory-apply")
    with data_lock(tmp_path, "factory-apply", alive=lambda pid: True, now=clock.now, sleep=clock.sleep):
        pass
    assert clock.slept == 0


def test_a_young_empty_lock_is_waited_for_not_removed(tmp_path):
    """앞 명령이 표시를 막 만들고 아직 내용을 쓰기 전(빈 파일)이면 깨진 것으로 보고 지우지 않고 기다린다."""
    clock = Clock()
    (tmp_path / LOCK_NAME).write_text("", encoding="utf-8")
    with pytest.raises(Busy):
        with data_lock(tmp_path, "factory-add", wait_seconds=3, alive=lambda pid: True, now=clock.now, sleep=clock.sleep):
            pass
    assert (tmp_path / LOCK_NAME).exists() and clock.slept >= 3


def test_an_old_broken_lock_is_taken_over(tmp_path):
    path = tmp_path / LOCK_NAME
    path.write_text("깨진 글", encoding="utf-8")
    old = worklock.time.time() - worklock.YOUNG_SECONDS - 5
    os.utime(path, (old, old))
    with data_lock(tmp_path, "process", alive=lambda pid: True):
        pass
    assert not path.exists()


def test_removing_a_stale_lock_that_windows_holds_open_waits_and_retries(tmp_path, monkeypatch):
    """Windows 에서 다른 프로그램이 표시 파일을 막 열어 둔 순간 지우면 PermissionError — 잠깐 뒤 다시 본다(오류로 끝나지 않음)."""
    clock = Clock()
    hold(tmp_path, 4321, clock.now())
    real_unlink = worklock.Path.unlink
    tries = []

    def unlink(self, missing_ok=False):
        tries.append(self.name)
        if len(tries) == 1:
            raise PermissionError(32, "다른 프로세스가 사용 중")
        return real_unlink(self, missing_ok=missing_ok)
    monkeypatch.setattr(worklock.Path, "unlink", unlink)
    with data_lock(tmp_path, "process", alive=lambda pid: False, now=clock.now, sleep=clock.sleep):
        assert json.loads((tmp_path / LOCK_NAME).read_text(encoding="utf-8"))["pid"] == os.getpid()
    assert clock.slept >= 1


def test_release_ignores_a_windows_sharing_error(tmp_path, monkeypatch):
    """끝나고 표시를 지울 때 다른 창이 그 파일을 막 읽는 중이면 지우기에 실패할 수 있다 — 일은 끝났으므로 오류로 만들지 않는다
    (남은 표시는 이 프로그램이 꺼진 뒤 다음 명령이 치운다)."""
    def unlink(self, missing_ok=False):
        raise PermissionError(32, "다른 프로세스가 사용 중")
    with data_lock(tmp_path, "process", sleep=lambda s: None):
        monkeypatch.setattr(worklock.Path, "unlink", unlink)


def test_the_waiting_note_comes_after_the_result_lines(tmp_path, capsys):
    """스킬은 출력 첫 줄(결과: … · 열린 파일: …)을 읽으므로, 기다렸다는 알림은 명령의 출력 뒤에 붙는다."""
    clock = Clock()
    hold(tmp_path, 4321, clock.now(), "cidn")

    def sleep(seconds):
        clock.sleep(seconds)
        if clock.slept >= 2:
            (tmp_path / LOCK_NAME).unlink(missing_ok=True)
    with data_lock(tmp_path, "process", alive=lambda pid: True, now=clock.now, sleep=sleep):
        print("결과: 성공")
    lines = capsys.readouterr().out.strip().splitlines()
    assert lines[0] == "결과: 성공"
    assert lines[-1].startswith("알림: 다른 일(cidn)이 자료 폴더에 저장하는 중이라") and "기다렸다가 했습니다" in lines[-1]


def test_wait_is_shorter_than_claude_tool_timeout():
    """Claude 의 명령 도구는 보통 120초에서 끊는다 — 그 전에 기다림을 끝내고 쉬운 말로 알린다."""
    assert worklock.WAIT_SECONDS <= 90
