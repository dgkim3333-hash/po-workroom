"""검증2 고침 H2 의 작은 것들: 작업실위치.txt 인코딩 · 잘린 엑셀 · 한국어 명령 오류 · tc-fill --replace 백업 · 아주 큰 수."""
import json
from datetime import datetime

import openpyxl
import pytest

from tests.test_process import FOUR_LINES, put_po, work  # noqa: F401  (work 는 시험 도구)
from workroom.__main__ import main
from workroom.config import LOCATION_FILE, ConfigError, data_folder
from workroom.process import process_one
from workroom.tc_block import TcFillError, fill_refs

NOW = datetime(2026, 11, 19, 10, 0, 0)


# ---- 작업실위치.txt 가 ANSI(cp949)로 저장됨(M2) ----
def test_location_file_saved_as_ansi_is_read(tmp_path):
    (tmp_path / LOCATION_FILE).write_bytes("C:\\PO작업실_시험".encode("cp949"))
    assert str(data_folder(tmp_path)) == "C:\\PO작업실_시험"


def test_location_file_utf8_with_bom_still_read(tmp_path):
    (tmp_path / LOCATION_FILE).write_bytes(b"\xef\xbb\xbf" + "C:\\PO작업실".encode("utf-8"))
    assert str(data_folder(tmp_path)) == "C:\\PO작업실"


def test_location_file_unreadable_bytes_give_plain_error(tmp_path, capsys):
    (tmp_path / LOCATION_FILE).write_bytes(b"C:\\\xff\xfe\xff")
    with pytest.raises(ConfigError, match="글자를 읽지 못했습니다"):
        data_folder(tmp_path)
    assert main(["--repo", str(tmp_path), "pending"]) == 1
    assert "글자를 읽지 못했습니다" in capsys.readouterr().out


# ---- 잘린 · 망가진 키인 · T&C 엑셀(M13) ----
def test_truncated_tc_bundle_in_tc_fill_names_the_file(work, capsys):
    repo, data = work
    _, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"
    tc = data / "T&C출력" / "T&C_PO-1001.xlsx"
    tc.write_bytes(tc.read_bytes()[: tc.stat().st_size // 2])
    before = tc.read_bytes()
    with pytest.raises(TcFillError, match="T&C_PO-1001.xlsx 를 열지 못했습니다"):
        fill_refs(tc, "T&C", eopf="ACME-OPF-1")
    code = main(["--repo", str(repo), "tc-fill", "PO-1001", "--eopf", "ACME-OPF-1"])
    out = capsys.readouterr().out
    assert code == 1 and "T&C_PO-1001.xlsx 를 열지 못했습니다" in out and "Traceback" not in out
    assert tc.read_bytes() == before


@pytest.mark.parametrize("size", ["half", "zero"])
def test_truncated_keyin_file_gives_plain_message_with_name(work, capsys, size):
    repo, data = work
    _, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"
    keyin = data / "키인파일출력" / "키인_PO-1001.xlsx"
    keyin.write_bytes(keyin.read_bytes()[: keyin.stat().st_size // 2] if size == "half" else b"")
    code = main(["--repo", str(repo), "keyin-customer"])
    out = capsys.readouterr().out
    assert code == 1, out
    assert "엑셀 파일 키인_PO-1001.xlsx 이 망가져" in out and "Traceback" not in out
    assert "아무것도 바꾸지 않고" not in out


# ---- 명령 줄 오류는 쉬운 한국어 + 그 명령의 사용법(M7) ----
@pytest.mark.parametrize("argv,word", [
    (["process"], "꼭 적어야 할 값이 빠졌습니다"),
    (["process", "a.json", "b.json"], "모르는 값이 있습니다: b.json"),
    (["no-such-command"], "없는 명령"),
    (["mail-find", "--limit", "abc"], "--limit 에는 숫자를 적어야 합니다: 'abc'"),
    (["tc-fill", "PO-1", "--eopf"], "--eopf 다음에 값을 하나 적어야 합니다"),
])
def test_argument_errors_are_korean_with_usage(capsys, argv, word):
    with pytest.raises(SystemExit) as stop:
        main(argv)
    assert stop.value.code == 2
    err = capsys.readouterr().err
    assert word in err, err
    assert "사용법: workroom" in err and "usage:" not in err and "error:" not in err


def test_emoji_and_unicode_arguments_do_not_crash(work, capsys):
    repo, _ = work
    assert main(["--repo", str(repo), "reprocess", "😀-PO-①"]) == 0
    assert "처리된 기록이 없습니다" in capsys.readouterr().out
    assert main(["--repo", str(repo), "customer-address", "에이씨엠이 😀"]) == 0


# ---- tc-fill --replace 는 덮어쓰기 전 사본을 남긴다(V1) ----
def test_tc_fill_replace_backs_up_before_overwriting(work, capsys):
    repo, data = work
    _, js = put_po(data)
    assert process_one(repo, js, NOW).status == "성공"
    assert main(["--repo", str(repo), "tc-fill", "PO-1001", "--eopf", "ACME-OPF-0001"]) == 0
    assert not list((data / "백업").glob("T&C_PO-1001_*.xlsx"))          # 빈 칸을 채울 때는 사본이 필요 없다
    capsys.readouterr()
    assert main(["--repo", str(repo), "tc-fill", "PO-1001", "--eopf", "ACME-OPF-0002", "--replace"]) == 0
    out = capsys.readouterr().out
    copies = list((data / "백업").glob("T&C_PO-1001_*.xlsx"))
    assert len(copies) == 1 and "ACME-OPF-0001" in out and copies[0].name in out
    assert openpyxl.load_workbook(copies[0])["T&C"]["P2"].value == "ACME-OPF-0001"    # 사본에는 바꾸기 전 값
    assert openpyxl.load_workbook(data / "T&C출력" / "T&C_PO-1001.xlsx")["T&C"]["P2"].value == "ACME-OPF-0002"


# ---- 유효 60자리를 넘는 수는 오류 화면 대신 확인필요(D6) ----
def test_huge_numbers_make_po_check_not_crash(work):
    repo, data = work
    big = "7" * 31
    lines = [{"파트넘버": "VTS-CDU-300", "품명": "Coolant unit", "수량": big, "단가": big, "금액": big}]
    _, js = put_po(data, 품목=lines, PO합계=big)
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요"
    assert any("60자리" in r for r in outcome.reasons), outcome.reasons
    assert not (data / "T&C출력" / "T&C_PO-1001.xlsx").exists()


def test_zero_comma_amount_stops_po_with_reason(work):
    """0,500 처럼 천 단위인지 소수인지 모를 금액은 짐작하지 않고 그 PO 를 멈춘다(D1)."""
    repo, data = work
    lines = [dict(FOUR_LINES[0], 수량="1", 단가="0,500", 금액="0,500")]
    _, js = put_po(data, 품목=lines, PO합계="0,500")
    outcome = process_one(repo, js, NOW)
    assert outcome.status == "확인필요"
    assert "천 단위 표시인지 소수점인지" in outcome.reasons[0], outcome.reasons
    assert not (data / "T&C출력" / "T&C_PO-1001.xlsx").exists()


def test_broken_excel_name_only_from_the_place_that_opened_it():
    """메모리 사본(BytesIO)으로 열었거나 이름을 확실히 모르면 이름을 짐작하지 않는다."""
    import io
    import zipfile
    from workroom.__main__ import _broken_excel_name

    def opener():
        path = "엉뚱한_이름.xlsx"   # noqa: F841  (연 곳이 아닌 변수 이름은 믿지 않는다)
        zipfile.ZipFile(io.BytesIO(b"not a zip"))
    with pytest.raises(zipfile.BadZipFile) as caught:
        opener()
    assert _broken_excel_name(caught.value) == ""


# ---- cidn: 같은 품목 두 번(M9) · 마저 만든 회차 안내(H2-3) ----
@pytest.mark.parametrize("second", ["VTS-MFD-12=2", "vts-mfd-12=1", " VTS-MFD-12 =2"])
def test_cidn_same_item_twice_is_refused(tmp_path, capsys, monkeypatch, second):
    from tests.test_crash_safety import _golden, rounds_of
    from tests.test_cli import run
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    capsys.readouterr()
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1", second)
    assert code == 1 and "품목코드 VTS-MFD-12 를 두 번 적었습니다" in out, out
    assert rounds_of(data, "PO-1001") == ["1"]                 # 새 회차를 만들지 않음


def test_cidn_finishing_a_stopped_round_says_so_on_first_line(tmp_path, capsys, monkeypatch):
    from tests.test_crash_safety import Crash, _golden
    from tests.test_cli import run
    repo, data = _golden(tmp_path, capsys, monkeypatch)
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr("workroom.cidn.resync_po", lambda *a, **k: (_ for _ in ()).throw(Crash("PO누적 직전")))
        with pytest.raises(Crash):
            run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1")
    capsys.readouterr()
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1")
    first = out.splitlines()[0]
    assert code == 0 and first.startswith("멈췄던 2회차를 마저 만들었습니다"), out
    assert "CI · DN 을 만들었습니다" not in out
    code, out = run(capsys, "--repo", str(repo), "cidn", "PO-1001", "--qty", "VTS-MFD-12=1")
    assert out.splitlines()[0].startswith("CI · DN 을 만들었습니다") and "(3회차)" in out, out
