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
    assert text.index("「지침」 칸") > update_end                     # 처음 설치 안내는 업데이트 때 보이지 않는다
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


def test_install_script_uses_system_certs_and_python_313():
    """11-28 친구 PC: 회사 보안 인증서(UnknownIssuer) · uv 가 고른 3.15 에 pyyaml 꾸러미가 없어 멈춤 — 설치 한 줄만으로 넘어가게."""
    text = SCRIPT.read_text(encoding="utf-8")
    sync = text.index("& uv sync")
    for name in ("UV_SYSTEM_CERTS", "UV_NATIVE_TLS"):          # 새 uv · 예전 uv 의 이름 둘 다
        assert f"$env:{name} = '1'" in text[:sync], name
        assert f"if (-not $env:{name})" in text[:sync], name   # 사용자가 이미 정해 둔 값은 건드리지 않는다
    assert (ROOT / ".python-version").read_text(encoding="utf-8").strip() == "3.13"
    if not (ROOT / ".git").exists():
        return                                                     # zip 으로 받은 폴더: 파일이 들어 있으면 된 것이다
    ignored = subprocess.run(["git", "check-ignore", "-q", ".python-version"], cwd=ROOT).returncode
    assert ignored == 1                                        # git 에 들어가야 zip 으로 받는 PC 에도 간다


def test_install_script_cleanup_never_stops_the_install():
    """11-28 친구 PC: 사용자 이름에 점이 있어 임시 폴더가 줄인 이름(ABCDEF~1.XYZ)이면 Remove-Item -Recurse 가 설치를 멈췄다."""
    text = SCRIPT.read_text(encoding="utf-8")
    # 하나씩 따로 지운다 — 한 줄로 지우면 앞의 것이 실패할 때 뒤의 것이 남는다
    assert "foreach ($junk in @($zip, $unpack)) { try { Remove-Item -LiteralPath $junk -Recurse -Force -ErrorAction Stop } catch { } }" in text
    # 뒤에 도는 uv 도 긴 이름의 임시 폴더를 쓴다(이 창에서만)
    assert "if ($workTemp -ne $env:TEMP) { $env:TEMP = $workTemp; $env:TMP = $workTemp }" in text
    assert text.index("$env:TEMP = $workTemp") < text.index("& uv sync")
    assert "Join-Path $env:TEMP" not in text                   # 임시 폴더는 Get-WorkTemp 로만
    assert text.count("Join-Path $workTemp") == 2


@pytest.mark.skipif(shutil.which("powershell") is None, reason="Windows PowerShell 없음")
def test_work_temp_avoids_short_names(tmp_path):
    import re
    text = SCRIPT.read_text(encoding="utf-8")
    assert "function Get-WorkTemp(" in text
    function = re.search(r"^function Get-WorkTemp.*?^}\n", text, re.S | re.M).group(0)
    local = tmp_path / "Local"
    (local / "Temp").mkdir(parents=True)
    plain = tmp_path / "plain"
    plain.mkdir()
    out = tmp_path / "out.txt"
    script = tmp_path / "t.ps1"
    short = r"C:\Users\ABCDEF~1.XYZ\AppData\Local\Temp"
    script.write_bytes(("﻿" + function + f"""
$r = @()
$r += Get-WorkTemp '{short}' '{local}'
$r += Get-WorkTemp '{plain}' '{local}'
$r += Get-WorkTemp '{short}' '{tmp_path / "없는 폴더"}'
[IO.File]::WriteAllLines('{out}', $r, [Text.Encoding]::UTF8)
""").encode("utf-8"))
    result = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script)],
                            capture_output=True, text=True)
    assert result.returncode == 0, result.stdout + result.stderr
    got = out.read_text(encoding="utf-8-sig").splitlines()
    assert got == [str(local / "Temp"), str(plain), short]     # 줄인 이름이면 긴 이름 폴더로, 그 폴더가 없으면 그대로
