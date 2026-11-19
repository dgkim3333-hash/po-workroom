import shutil
import subprocess
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
SCRIPT = ROOT / "install.ps1"


def test_install_script_steps():
    text = SCRIPT.read_text(encoding="utf-8")
    assert "uv sync" in text
    assert "workroom init" in text
    assert "dgkim3333-hash/po-workroom" in text and "REPLACE_ME" not in text
    assert "작업실위치.txt" in text      # 보존한다고 적혀 있음
    assert "settings.local.json" in text
    for folder in ("'workroom'", "'tests'"):
        assert folder in text            # 업데이트 때 옛 코드 폴더를 지우고 새로 넣음


def test_install_script_has_no_bom():
    assert not SCRIPT.read_bytes().startswith(b"\xef\xbb\xbf")


@pytest.mark.skipif(shutil.which("powershell") is None, reason="Windows PowerShell 없음")
def test_install_script_parses():
    command = (
        "$e=$null; $t=[IO.File]::ReadAllText('" + str(SCRIPT) + "',[Text.Encoding]::UTF8); "
        "[void][System.Management.Automation.Language.Parser]::ParseInput($t,[ref]$null,[ref]$e); "
        "if ($e.Count) { $e | ForEach-Object { $_.Message }; exit 1 }"
    )
    result = subprocess.run(["powershell", "-NoProfile", "-Command", command], capture_output=True, text=True)
    assert result.returncode == 0, result.stdout + result.stderr


def test_readme_install_line():
    text = (ROOT / "README.md").read_text(encoding="utf-8")
    assert "install.ps1" in text and "scriptblock" in text


def test_install_script_update_keeps_data_and_skips_first_time_steps():
    """업데이트(작업실위치.txt 가 있음): 지금 쓰는 자료 폴더를 그대로 쓰고, 키 · PC 준비 · 처음 안내를 건너뛴다(설계 24.8)."""
    text = SCRIPT.read_text(encoding="utf-8")
    assert "$isUpdate = Test-Path -LiteralPath $locationFile" in text
    assert "$PSBoundParameters.ContainsKey('Data')" in text           # -Data 를 안 주면 저장된 자료 폴더
    assert "if (-not $isUpdate) {" in text and "workroom pc-setup" in text
    first_pc_setup = text.index("& uv run python -m workroom pc-setup")
    assert text.rfind("if (-not $isUpdate) {", 0, first_pc_setup) != -1   # pc-setup 은 처음 설치 때만
    assert "업데이트가 끝났습니다" in text and "그대로입니다" in text
    update_end = text.index("    return\n}", text.index("업데이트가 끝났습니다"))
    assert text.index("「Claude 지침」 칸") > update_end                     # 처음 설치 안내는 업데이트 때 보이지 않는다
    # 자료 폴더는 init 말고는 건드리지 않는다
    assert "Remove-Item -LiteralPath $Data" not in text and "Join-Path $Data" not in text


@pytest.mark.skipif(shutil.which("powershell") is None, reason="Windows PowerShell 없음")
def test_program_print_reads_utf8_output_on_windows_powershell(tmp_path):
    """업데이트 때 「프로그램: 이전 → 새」 줄: PowerShell 5.1(코드 페이지 949)이 파이썬의 UTF-8 출력을 깨뜨리지 않고 읽는다(검증2 I1)."""
    import re
    import sys
    text = SCRIPT.read_text(encoding="utf-8")
    function = re.search(r"^function Get-ProgramPrint.*?^}\n", text, re.S | re.M).group(0)
    folder = tmp_path / "설치 폴더"
    subprocess.run([sys.executable, "-m", "venv", "--without-pip", str(folder / ".venv")], check=True)
    (folder / "workroom").mkdir()
    (folder / "workroom" / "__init__.py").write_text("", encoding="utf-8")
    (folder / "workroom" / "__main__.py").write_text(
        "import sys\nsys.stdout.reconfigure(encoding='utf-8')\nprint('프로그램 지문: 125368512fbe')\nprint('엑셀: 있음')\n",
        encoding="utf-8")
    out = tmp_path / "out.txt"
    script = tmp_path / "t.ps1"
    script.write_bytes(("﻿" + function + f"\n$r = Get-ProgramPrint '{folder}'\n"
                        f"[IO.File]::WriteAllText('{out}', \"[$r]\" + [Console]::OutputEncoding.CodePage, "
                        "[Text.Encoding]::UTF8)\n").encode("utf-8"))
    before = subprocess.run(["powershell", "-NoProfile", "-Command", "[Console]::OutputEncoding.CodePage"],
                            capture_output=True, text=True).stdout.strip()
    result = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script)],
                            capture_output=True, text=True)
    assert result.returncode == 0, result.stdout + result.stderr
    got = out.read_text(encoding="utf-8-sig")
    assert got.startswith("[125368512fbe]"), got
    assert got.endswith(before)       # 콘솔 출력 인코딩은 원래대로 되돌린다
