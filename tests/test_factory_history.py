"""T&C 이력의 고객 품목코드를 10개씩 보여 주고 캡처로 공장코드 넣기(설계 24.16). 가짜 ACME 자료만 쓴다."""
import csv
from datetime import datetime

from tests.test_cli import run
from tests.test_process import work  # noqa: F401  (pytest fixture)
from tests.test_tc_history import HEAD, put_history
from workroom.factory_codes import FACTORY_FILE, add_codes
from workroom.factory_history import NOTFOUND_FILE, clean_code, history_codes, read_notfound
from workroom.tc_history import read_history

NOW = datetime(2026, 11, 21, 9, 0, 0)


def line(date, customer, po, part, qty=1, amount=1000):
    return ["", date, customer, po, "LARGE UPS", None, part, "", amount, 0.03, None, None, qty, None,
            None, None, None, None]


def more(part, qty=1, amount=1000):
    return line(None, None, None, part, qty, amount)


def rows():
    return [
        HEAD,
        line(datetime(2026, 3, 26), "ACME", "ACME-PO-1", "0123ABCD"),
        more("02345678--PANEL BOX"),
        more("LPP-WIT-EXP"),
        more(3456789),
        line(datetime(2026, 4, 9), "ACME TWO", "ACME-PO-2", "0999ZZZZ"),
        more("0123abcd"),
    ]


def repo_with(work, rows_=None, known=()):  # noqa: F811
    repo, data = work
    put_history(data, rows_ or rows())
    if known:
        add_codes(data / FACTORY_FILE, [(c, "ACMEMODEL-" + c, "") for c in known], "시험", NOW, data / "백업")
    return repo, data


def test_clean_code_takes_code_part_and_keeps_case():
    assert clean_code("0123ABCD", False) == ("0123ABCD", "")
    assert clean_code("01234567--PANEL BOX", False) == ("01234567", "")
    assert clean_code("ACMEMODEL1-0123A45B", False) == ("0123A45B", "")
    assert clean_code("LPP-WIT-EXP", False)[0] == ""
    assert clean_code("F0158303> F0159088", False)[0] == ""
    code, why = clean_code("1234567", True)
    assert code == "" and "01234567" in why and "앞자리 0" in why


def test_history_codes_recent_first_skip_known_and_count_odd(work):  # noqa: F811
    repo, data = repo_with(work, known=["0999ZZZZ"])
    from workroom.factory_codes import load_factory
    todo, odd, known, skipped = history_codes(read_history(data / "T&C이력" / "T&C.xlsx"),
                                              load_factory(data / FACTORY_FILE), set())
    assert [c.code for c in todo] == ["0123ABCD", "02345678"]
    assert todo[0].po_count == 2 and str(todo[0].last) == "2026-04-09" and todo[0].customer == "ACME TWO"
    assert known == 1 and skipped == 0
    assert sorted(c.code for c in odd) == ["3456789", "LPP-WIT-EXP"]


def test_factory_history_cli_shows_batch(work, capsys):  # noqa: F811
    repo, data = repo_with(work, known=["0999ZZZZ"])
    code, out = run(capsys, "--repo", str(repo), "factory-history")
    lines = out.strip().splitlines()
    assert code == 0
    assert lines[0] == "결과: 공장코드를 찾을 품목 2개 · 이번 2개 (T&C이력 파일: T&C.xlsx)"
    assert lines[1] == "빠진 것: 공장코드표에 있음 1개 · 못 찾음으로 기록 0개 · 모양이 애매함 2개(factory-history --odd 로 봄)"
    assert lines[2] == "0123ABCD | 마지막 2026-04-09 | ACME TWO | PO 2건"
    assert lines[3] == "02345678 | 마지막 2026-03-26 | ACME | PO 1건"


def test_factory_history_count_limits_batch(work, capsys):  # noqa: F811
    many = [HEAD, line(datetime(2026, 5, 1), "ACME", "ACME-PO-9", "0000000A")]
    many += [more(f"000000{i:02d}") for i in range(12)]
    repo, data = repo_with(work, many)
    code, out = run(capsys, "--repo", str(repo), "factory-history")
    lines = out.strip().splitlines()
    assert lines[0].startswith("결과: 공장코드를 찾을 품목 13개 · 이번 10개") and len(lines) == 12
    code, out = run(capsys, "--repo", str(repo), "factory-history", "--count", "3")
    assert "이번 3개" in out and len(out.strip().splitlines()) == 5


def test_factory_history_odd_list(work, capsys):  # noqa: F811
    repo, data = repo_with(work)
    code, out = run(capsys, "--repo", str(repo), "factory-history", "--odd")
    lines = out.strip().splitlines()
    assert code == 0 and lines[0] == "결과: 모양이 애매한 품목 2개 (T&C이력 파일: T&C.xlsx)"
    assert any(l.startswith("LPP-WIT-EXP | 8자리 품목코드 모양이 아님 | 마지막 2026-03-26 | ACME") for l in lines)
    assert any(l.startswith("3456789 | ") and "03456789" in l for l in lines)


def test_factory_history_disappears_after_factory_add(work, capsys):  # noqa: F811
    repo, data = repo_with(work)
    run(capsys, "--repo", str(repo), "factory-add", "0123abcd=ACMEMODEL1-00000001", "--source", "캡처")
    code, out = run(capsys, "--repo", str(repo), "factory-history")
    assert "0123ABCD" not in out and "찾을 품목 2개" in out


def test_factory_notfound_records_and_skips(work, capsys):  # noqa: F811
    repo, data = repo_with(work)
    code, out = run(capsys, "--repo", str(repo), "factory-notfound", "02345678", "--reason", "회사 시스템에 없음")
    assert code == 0 and "02345678" in out and "기록했습니다" in out
    with open(data / NOTFOUND_FILE, encoding="utf-8-sig", newline="") as f:
        got = list(csv.DictReader(f))
    assert got[0]["고객품목코드"] == "02345678" and got[0]["이유"] == "회사 시스템에 없음" and got[0]["날짜"]
    assert read_notfound(data) == {"02345678"}
    code, out = run(capsys, "--repo", str(repo), "factory-history")
    assert "02345678" not in out and "못 찾음으로 기록 1개" in out
    code, out = run(capsys, "--repo", str(repo), "factory-notfound", "02345678", "--reason", "다시")
    assert code == 0 and "이미 기록돼 있습니다" in out
    with open(data / NOTFOUND_FILE, encoding="utf-8-sig", newline="") as f:
        assert len(list(csv.DictReader(f))) == 1


def test_factory_notfound_needs_reason(work, capsys):  # noqa: F811
    repo, data = repo_with(work)
    code, out = run(capsys, "--repo", str(repo), "factory-notfound", "02345678", "--reason", " ")
    assert code == 1 and "이유" in out and not (data / NOTFOUND_FILE).exists()


def test_factory_history_without_file(work, capsys):  # noqa: F811
    repo, data = work
    code, out = run(capsys, "--repo", str(repo), "factory-history")
    assert code == 0 and out.startswith("결과: T&C 이력 파일이 없습니다")



def test_numeric_cell_code_leaves_the_odd_list_once_its_zero_filled_code_is_handled(work):  # noqa: F811
    """숫자 칸이라 앞자리 0 이 빠진 3456789 는, 스킬대로 03456789 을 넣거나 못 찾음으로 기록하면 애매한 목록에서 빠진다."""
    from workroom.factory_codes import load_factory
    repo, data = repo_with(work, known=["03456789"])
    pos = read_history(data / "T&C이력" / "T&C.xlsx")
    todo, odd, known, skipped = history_codes(pos, load_factory(data / FACTORY_FILE), set())
    assert [c.code for c in odd] == ["LPP-WIT-EXP"] and known == 1
    todo, odd, known, skipped = history_codes(pos, {}, {"03456789"})
    assert [c.code for c in odd] == ["LPP-WIT-EXP"] and skipped == 1


def test_an_eight_letter_word_is_not_an_item_code():
    """숫자가 하나도 없는 8글자 영어 낱말(서비스 줄 설명 등)은 품목코드가 아니다(11-24 실제 이력 대조)."""
    assert clean_code("SERVICES for site", False)[0] == ""
    assert clean_code("PACKAGES", False)[0] == ""
    assert clean_code("0411ABCD", False) == ("0411ABCD", "")
