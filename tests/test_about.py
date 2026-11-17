"""about: 작업지시서에 붙일 프로그램 정보(어느 판인지, 자료 폴더, 설정)."""
from pathlib import Path

from workroom.__main__ import main
from workroom.about import program_print
from workroom.init_data import init_workroom

ROOT = Path(__file__).resolve().parent.parent


def fake_program(folder, body=b"print('a')\n"):
    code = folder / "workroom"
    code.mkdir(parents=True)
    (code / "a.py").write_bytes(body)
    (code / "b.ps1").write_bytes(b"Write-Output 1\r\n")
    return folder


def test_print_is_short_and_stable(tmp_path):
    one = program_print(fake_program(tmp_path / "one"))
    assert len(one) == 12 and all(c in "0123456789abcdef" for c in one)
    assert program_print(tmp_path / "one") == one


def test_print_ignores_line_endings_but_not_content(tmp_path):
    lf = program_print(fake_program(tmp_path / "lf", b"x = 1\ny = 2\n"))
    crlf = program_print(fake_program(tmp_path / "crlf", b"x = 1\r\ny = 2\r\n"))     # 내려받은 판은 줄 끝이 다를 수 있다
    other = program_print(fake_program(tmp_path / "other", b"x = 1\ny = 3\n"))
    assert lf == crlf and lf != other


def test_print_ignores_cache_folders(tmp_path):
    base = fake_program(tmp_path / "p")
    before = program_print(base)
    cache = base / "workroom" / "__pycache__"
    cache.mkdir()
    (cache / "a.cpython-313.pyc").write_bytes(b"junk")
    assert program_print(base) == before


def test_cli_about_reports_the_setup(tmp_path, capsys):
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    assert main(["--repo", str(repo), "about"]) == 0
    out = capsys.readouterr().out
    assert f"프로그램 지문: {program_print(ROOT)}" in out
    assert str(data) in out
    assert "추가결과 끔" in out and "CI · DN 자동" not in out
    assert "마크업표: 파트 8개" in out
    assert "대기 0건" in out
    assert "PO입력 폴더: 대기 0건" in out
    assert "공장코드: " in out and "PO누적: " in out


def test_cli_about_before_install(tmp_path, capsys):
    assert main(["--repo", str(tmp_path), "about"]) == 0
    out = capsys.readouterr().out
    assert "프로그램 지문" in out and "정해지지 않았습니다" in out
