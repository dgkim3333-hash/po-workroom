"""고객이 붙인 PDF 이름을 Claude 가 손으로 옮겨 적지 않게 한다.

대기목록이 지문으로 된 「읽을파일」(PDF 사본) · 「추출파일」(JSON 자리)을 경로째로 알려 주고,
프로그램은 추출 파일을 이름이 아니라 안에 적힌 지문으로 찾는다.
"""
import json
from datetime import datetime

import pytest

from tests.test_cidn import make_template
from tests.test_process import put_po
from workroom.__main__ import main
from workroom.cidn import _find_extraction, excel_available, make_cidn
from workroom.flow import run_one
from workroom.init_data import init_workroom
from workroom.process import process_one
from workroom.records import fingerprint, latest_by_fingerprint, pending, work_names

NOW = datetime(2026, 11, 16, 9, 0, 5)
ODD_NAME = "[에이씨엠이] 에이씨엠이 STOCK 발주서.pdf"      # 대괄호 + 한글 + 빈칸


@pytest.fixture
def work(tmp_path):
    repo, data = tmp_path / "repo", tmp_path / "data"
    repo.mkdir()
    init_workroom(repo, data)
    return repo, data


def pending_json(repo, capsys):
    assert main(["--repo", str(repo), "pending"]) == 0
    out = capsys.readouterr().out
    return json.loads(out[:out.rindex("대기")])


def test_work_names_use_the_fingerprint(work):
    _, data = work
    copy, js = work_names(data, "ab12" * 16)
    assert copy == data / "추출" / "읽기용" / "ab12ab12ab12ab12.pdf"
    assert js == data / "추출" / "ab12ab12ab12ab12.json"


def test_pending_hands_out_a_readable_copy_and_a_place_for_the_json(work, capsys):
    repo, data = work
    pdf, _ = put_po(data, name=ODD_NAME)
    item = pending_json(repo, capsys)[0]
    short = fingerprint(pdf)[:16]
    assert item["파일"] == str(pdf) and item["원본파일"] == ODD_NAME
    assert item["읽을파일"] == str(data / "추출" / "읽기용" / f"{short}.pdf")
    assert item["추출파일"] == str(data / "추출" / f"{short}.json")
    assert (data / "추출" / "읽기용" / f"{short}.pdf").read_bytes() == pdf.read_bytes()
    assert pdf.exists()                                   # 원본은 옮기지 않는다
    assert pending_json(repo, capsys)[0]["읽을파일"] == item["읽을파일"]   # 다시 물어도 같다


def test_pending_copy_follows_a_changed_pdf(work, capsys):
    repo, data = work
    pdf, _ = put_po(data, name=ODD_NAME)
    first = pending_json(repo, capsys)[0]["읽을파일"]
    pdf.write_bytes(b"%PDF changed")
    second = pending_json(repo, capsys)[0]["읽을파일"]
    assert first != second and open(second, "rb").read() == b"%PDF changed"


def write_named(data, pdf, old_json):
    """추출 내용을 지문 이름의 파일에 옮겨 적는다(스킬이 하는 일)."""
    _, target = work_names(data, fingerprint(pdf))
    target.write_bytes(old_json.read_bytes())
    old_json.unlink()
    return target


def test_extraction_is_found_by_its_fingerprint_not_its_name(work):
    repo, data = work
    pdf, old = put_po(data, name=ODD_NAME)
    target = write_named(data, pdf, old)
    assert process_one(repo, target, NOW).status == "성공"
    assert _find_extraction(data, ODD_NAME, fingerprint(pdf)) == target
    assert _find_extraction(data, ODD_NAME, "f" * 64) is None


def test_extraction_with_the_old_name_is_still_found(work):
    repo, data = work
    pdf, old = put_po(data)                               # 옛 이름: <PDF 이름>.json
    assert _find_extraction(data, pdf.name, fingerprint(pdf)) == old


def test_source_pdf_is_found_even_when_the_json_spells_its_name_differently(work):
    repo, data = work
    pdf, old = put_po(data, name=ODD_NAME)
    body = json.loads(old.read_text(encoding="utf-8"))
    body["원본파일"] = "에이씨엠이 발주서.pdf"            # 옮겨 적다가 이름이 달라졌다
    old.write_text(json.dumps(body, ensure_ascii=False), encoding="utf-8")
    outcome = process_one(repo, old, NOW)
    assert outcome.status == "성공", outcome.reasons
    assert latest_by_fingerprint(data)[fingerprint(pdf)]["원본파일"] == ODD_NAME


def test_reading_copy_is_removed_after_success_and_kept_after_a_problem(work, capsys):
    repo, data = work
    pdf, old = put_po(data, name=ODD_NAME)
    copy = pending_json(repo, capsys)[0]["읽을파일"]
    bad, bad_json = put_po(data, name="ACME_bad.pdf", content=b"%PDF bad", PO번호="PO-9", PO합계="1")
    bad_copy = [i for i in pending_json(repo, capsys) if i["원본파일"] == "ACME_bad.pdf"][0]["읽을파일"]
    assert process_one(repo, write_named(data, pdf, old), NOW).status == "성공"
    assert process_one(repo, bad_json, NOW).status == "확인필요"
    assert not open_exists(copy) and open_exists(bad_copy)
    assert [p.path.name for p in pending(data, NOW.date())] == []     # 같은 날 확인필요는 다시 안 뜬다


def open_exists(path):
    from pathlib import Path
    return Path(path).exists()


@pytest.mark.skipif(not excel_available(), reason="엑셀이 없는 PC")
def test_one_run_makes_cidn_from_a_fingerprint_named_json(work):
    repo, data = work
    make_template(data / "CIDN양식.xlsx")
    pdf, old = put_po(data, name=ODD_NAME)
    js = write_named(data, pdf, old)
    assert run_one(repo, js, NOW).outcome.status == "성공"
    assert make_cidn(repo, "PO-1001", None, NOW, extraction=js).round_no == 1
