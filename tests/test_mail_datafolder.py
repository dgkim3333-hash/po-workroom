"""검증2 고침 G3: 자료 폴더가 없거나(옮겨짐 · 이름 바뀜) 작업실 자료 폴더로 보이지 않으면 메일 명령은
아무것도 만들지 않고 멈춘다(3-fault F6). 가짜 자료만 쓴다. Outlook 은 가짜."""
import json

import pytest

from workroom import __main__ as cli
from workroom.mail import outlook

MESSAGE = "를 찾을 수 없습니다. 작업실위치.txt 를 확인하거나 대표에게 알려 주세요"

COMMANDS = [
    ["mail-take"],
    ["mail-find", "--po", "PO-1"],
    ["mail-find", "--po", "PO-1", "--outlook"],
    ["mail-show", "20261110-0900-abcdef12"],
    ["mail-note", "NOTE"],
    ["mail-issue-of", "--po", "PO-1"],
    ["mail-today"],
    ["mail-done", "ACME-PO-1"],
    ["mail-me", "me@acme.example"],
    ["mail-domain", "acme.example"],
    ["mail-company", "ACME", "acme.example"],
]


def _tree(path):
    return sorted(str(p.relative_to(path)) for p in path.rglob("*")) if path.exists() else None


@pytest.fixture
def no_outlook(monkeypatch):
    def refuse(factory=None):
        raise AssertionError("자료 폴더가 없으면 Outlook 에 연결하지 않아야 합니다")
    monkeypatch.setattr(outlook, "connect", refuse)


@pytest.mark.parametrize("kind", ["missing", "empty", "other"])
@pytest.mark.parametrize("argv", COMMANDS, ids=lambda a: " ".join(a))
def test_mail_commands_refuse_without_data_folder(tmp_path, monkeypatch, capsys, no_outlook, argv, kind):
    data = tmp_path / "PO작업실"
    if kind != "missing":
        data.mkdir()
    if kind == "other":      # 다른 폴더(작업실 자료 폴더가 아님)를 가리킴
        (data / "사진.jpg").write_bytes(b"x")
    note = tmp_path / "note.json"
    note.write_text(json.dumps({"이슈ID": "ACME-PO-1"}), encoding="utf-8")
    argv = [str(note) if a == "NOTE" else a for a in argv]
    before = _tree(data)
    monkeypatch.setattr(cli, "data_folder", lambda repo: data)
    assert cli.main(argv) == 1
    out = capsys.readouterr().out
    assert f"자료 폴더({data}){MESSAGE}" in out, out
    assert _tree(data) == before          # 아무것도 만들지 않음


def test_mail_check_does_not_touch_data_folder(tmp_path, monkeypatch, capsys):
    data = tmp_path / "PO작업실"
    monkeypatch.setattr(cli, "data_folder", lambda repo: data)

    class NS:
        def GetDefaultFolder(self, n):
            raise RuntimeError("막힘")
    monkeypatch.setattr(outlook, "connect", lambda factory=None: NS())
    assert cli.main(["mail-check"]) == 1
    assert "메일입력" in capsys.readouterr().out and not data.exists()


@pytest.mark.parametrize("mark", ["작업실설정.yaml", "PO입력", "PO누적", "메일"])
def test_initialized_data_folder_gets_mail_folders_on_first_use(tmp_path, monkeypatch, capsys, mark):
    data = tmp_path / "PO작업실"
    data.mkdir()
    if mark.endswith(".yaml"):
        (data / mark).write_text("", encoding="utf-8")
    else:
        (data / mark).mkdir()
    monkeypatch.setattr(cli, "data_folder", lambda repo: data)
    assert cli.main(["mail-me", "me@acme.example"]) == 0
    assert (data / "메일" / "메일입력").is_dir() and (data / "메일" / "메일설정.yaml").is_file()
