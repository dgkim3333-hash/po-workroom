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


def test_a_broken_lock_file_is_taken_over(tmp_path):
    (tmp_path / LOCK_NAME).write_text("깨진 글", encoding="utf-8")
    with data_lock(tmp_path, "process", alive=lambda pid: True):
        pass
    assert not (tmp_path / LOCK_NAME).exists()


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
