"""메일 자료 폴더 · 메일설정.yaml 시험(가짜 이름 ACME 만 씀)."""
from workroom.mail import INBOX, ISSUES, MAIL_DIR, SETTINGS, STORE, TODAY, mail_root
from workroom.mail.settings import add_company, ensure_mail_folders, load_mail_settings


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
