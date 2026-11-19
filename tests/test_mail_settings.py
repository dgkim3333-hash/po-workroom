"""메일 자료 폴더 · 메일설정.yaml 시험(가짜 이름 ACME 만 씀)."""
import pytest

from workroom.mail import INBOX, ISSUES, MAIL_DIR, SETTINGS, STORE, TODAY, mail_root
from workroom.mail.settings import add_company, ensure_mail_folders, load_mail_settings


@pytest.fixture(autouse=True)
def _looks_like_data_folder(tmp_path):
    """tmp_path 를 설치한 자료 폴더처럼(검증2 G3: 메일 명령은 작업실 자료 폴더에서만 메일 폴더를 만든다)."""
    (tmp_path / "PO입력").mkdir(exist_ok=True)


def test_init_makes_mail_folders_and_default_settings(tmp_path):
    ensure_mail_folders(tmp_path)
    root = mail_root(tmp_path)
    assert root == tmp_path / MAIL_DIR
    for name in (INBOX, STORE, ISSUES, TODAY):
        assert (root / name).is_dir()
    assert (root / SETTINGS).is_file()
    s = load_mail_settings(tmp_path)
    assert s.stages == ["시스템 입력", "공장 승인", "납기 회신", "고객 문의 대기"]
    assert s.factory_days == 2
    assert s.customer_days == 3
    assert "공장 승인" in s.evidence


def test_settings_keep_user_edits(tmp_path):
    ensure_mail_folders(tmp_path)
    path = mail_root(tmp_path) / SETTINGS
    path.write_text(path.read_text(encoding="utf-8").replace("내 주소: []", "내 주소: [me@acme.example]"), encoding="utf-8")
    assert load_mail_settings(tmp_path).my_addresses == ["me@acme.example"]
    ensure_mail_folders(tmp_path)  # 두 번째 호출이 덮어쓰지 않음
    assert load_mail_settings(tmp_path).my_addresses == ["me@acme.example"]


def test_load_without_file_gives_defaults(tmp_path):
    s = load_mail_settings(tmp_path)
    assert s.my_addresses == [] and s.companies == {} and s.factory_days == 2


def test_add_company_is_case_insensitive_and_backs_up(tmp_path):
    ensure_mail_folders(tmp_path)
    assert add_company(tmp_path, "ACME", "@ACME.example") is True
    assert add_company(tmp_path, "ACME", "acme.example") is False
    assert load_mail_settings(tmp_path).companies["ACME"] == ["acme.example"]
    backups = list((tmp_path / "백업").glob("메일설정_*.yaml"))
    assert len(backups) == 1


# ---- 최종 고침 B: 설정 튼튼하게(I-4) · 공장 목록(M-5) ----
import pytest

from workroom import __main__ as cli
from workroom.mail import SETTINGS as _SETTINGS
from workroom.mail.settings import MailSettingsError, add_company_domain, add_my_address


def _write(tmp_path, text):
    ensure_mail_folders(tmp_path)
    (mail_root(tmp_path) / _SETTINGS).write_text(text, encoding="utf-8")


def test_scalar_where_list_expected_becomes_list(tmp_path):
    _write(tmp_path, "내 주소: me@acme.example\n회사 도메인: acme.example\n회사:\n  BETA: beta.example\n공장: BETA\n")
    s = load_mail_settings(tmp_path)
    assert s.my_addresses == ["me@acme.example"]
    assert s.company_domains == ["acme.example"]
    assert s.companies == {"BETA": ["beta.example"]}
    assert s.factories == ["BETA"]
    assert s.warnings == []


def test_address_without_at_is_warned_not_used(tmp_path):
    _write(tmp_path, "내 주소: [me@acme.example, 홍길동]\n")
    s = load_mail_settings(tmp_path)
    assert s.my_addresses == ["me@acme.example"]
    assert len(s.warnings) == 1 and "홍길동" in s.warnings[0] and "@" in s.warnings[0]


def test_yaml_syntax_error_is_plain_korean(tmp_path):
    _write(tmp_path, "내 주소: [me@acme.example\n회사: {\n")
    with pytest.raises(MailSettingsError) as e:
        load_mail_settings(tmp_path)
    assert "메일설정.yaml" in str(e.value) and "고친 뒤" in str(e.value)


def test_bad_integer_is_plain_korean(tmp_path):
    _write(tmp_path, "공장 follow-up 영업일: 이틀\n")
    with pytest.raises(MailSettingsError) as e:
        load_mail_settings(tmp_path)
    assert "공장 follow-up 영업일" in str(e.value) and "숫자" in str(e.value)


def test_cli_bad_settings_prints_message_not_traceback(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    _write(tmp_path, "고객 follow-up 영업일: 셋\n")
    code = cli.main(["mail-find", "--po", "1"])
    out = capsys.readouterr().out
    assert code == 1 and "고객 follow-up 영업일" in out and "Traceback" not in out


def test_add_my_address_and_domain_idempotent_with_backup(tmp_path):
    ensure_mail_folders(tmp_path)
    assert add_my_address(tmp_path, " Me@ACME.example ") is True
    assert add_my_address(tmp_path, "me@acme.example") is False
    assert add_company_domain(tmp_path, "@ACME.example") is True
    assert add_company_domain(tmp_path, "acme.example") is False
    s = load_mail_settings(tmp_path)
    assert s.my_addresses == ["Me@ACME.example"] and s.company_domains == ["acme.example"]
    assert len(list((tmp_path / "백업").glob("메일설정_*.yaml"))) == 2
    with pytest.raises(MailSettingsError):
        add_my_address(tmp_path, "홍길동")


def test_cli_mail_me_and_mail_domain(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    assert cli.main(["mail-me", "me@acme.example"]) == 0
    assert capsys.readouterr().out.strip() == "기억했습니다"
    assert cli.main(["mail-me", "me@acme.example"]) == 0
    assert capsys.readouterr().out.strip() == "이미 있습니다"
    assert cli.main(["mail-domain", "acme.example"]) == 0
    assert capsys.readouterr().out.strip() == "기억했습니다"
    assert cli.main(["mail-me", "홍길동"]) == 1
    assert "@" in capsys.readouterr().out


def test_mail_company_factory_flag(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    assert cli.main(["mail-company", "Alpha", "alpha.example", "--factory"]) == 0
    assert capsys.readouterr().out.strip() == "기억했습니다"
    s = load_mail_settings(tmp_path)
    assert s.companies == {"Alpha": ["alpha.example"]} and s.factories == ["Alpha"]
    assert cli.main(["mail-company", "Alpha", "alpha.example", "--factory"]) == 0
    assert capsys.readouterr().out.strip() == "이미 있습니다"
    # 이미 아는 도메인이라도 공장 표시만 더할 수 있다
    assert cli.main(["mail-company", "BETA", "beta.example"]) == 0
    capsys.readouterr()
    assert cli.main(["mail-company", "BETA", "beta.example", "--factory"]) == 0
    assert capsys.readouterr().out.strip() == "기억했습니다"
    assert load_mail_settings(tmp_path).factories == ["Alpha", "BETA"]


# ---- 최종 고침 B2: 다른 회사의 도메인 · 원자 쓰기 · 모르는 칸 · 증거 · 한국어 오류 ----
def test_factory_flag_on_domain_owned_by_other_company(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(cli, "data_folder", lambda repo: tmp_path)
    assert cli.main(["mail-company", "Alpha", "alpha.example"]) == 0
    capsys.readouterr()
    assert cli.main(["mail-company", "알파공업", "alpha.example", "--factory"]) == 0
    out = capsys.readouterr().out.strip()
    assert "Alpha" in out and "공장" in out
    s = load_mail_settings(tmp_path)
    assert s.factories == ["Alpha"] and s.companies == {"Alpha": ["alpha.example"]}


def test_save_keeps_unknown_keys_and_bad_evidence_atomically(tmp_path, monkeypatch):
    _write(tmp_path, "내 주소: []\n메모: 나중에 볼 것\n증거: 공장 메일\n")
    s = load_mail_settings(tmp_path)
    assert any("증거" in w for w in s.warnings)
    import workroom.mail.settings as st
    calls = []
    real = st.os.replace
    monkeypatch.setattr(st.os, "replace", lambda a, b: (calls.append((a, b)), real(a, b)))
    assert add_my_address(tmp_path, "me@acme.example") is True
    assert calls and str(calls[0][1]).endswith("메일설정.yaml")
    import yaml
    raw = yaml.safe_load((mail_root(tmp_path) / _SETTINGS).read_text(encoding="utf-8"))
    assert raw["메모"] == "나중에 볼 것" and raw["증거"] == "공장 메일" and raw["내 주소"] == ["me@acme.example"]
    assert not list(mail_root(tmp_path).glob("*.tmp"))


def test_unreadable_settings_message_is_korean(tmp_path, monkeypatch):
    _write(tmp_path, "내 주소: []\n")
    from pathlib import Path

    def boom(self, *a, **k):
        raise PermissionError(13, "Permission denied")
    monkeypatch.setattr(Path, "read_text", boom)
    with pytest.raises(MailSettingsError) as e:
        load_mail_settings(tmp_path)
    assert "Permission" not in str(e.value) and "읽지 못했습니다" in str(e.value)
