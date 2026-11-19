"""메일설정.yaml 읽기 · 쓰기와 메일 폴더 준비."""
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import yaml

from workroom.backup import backup_copy
from workroom.mail import INBOX, ISSUES, SETTINGS, STORE, TODAY, mail_root

DEFAULT_STAGES = ["시스템 입력", "공장 승인", "납기 회신", "고객 문의 대기"]
DEFAULT_EVIDENCE = {
    "시스템 입력": "회사 시스템에 입력했다는 메일 · 화면 캡처",
    "공장 승인": "공장의 order confirmation · acknowledgement 메일",
    "납기 회신": "고객에게 납기를 알려 준 메일",
    "고객 문의 대기": "고객이 답을 기다리는 문의 메일",
}
DEFAULT_FACTORY_DAYS = 2
DEFAULT_CUSTOMER_DAYS = 3


@dataclass
class MailSettings:
    my_addresses: list[str] = field(default_factory=list)
    company_domains: list[str] = field(default_factory=list)
    companies: dict[str, list[str]] = field(default_factory=dict)
    stages: list[str] = field(default_factory=lambda: list(DEFAULT_STAGES))
    evidence: dict[str, str] = field(default_factory=lambda: dict(DEFAULT_EVIDENCE))
    factory_days: int = DEFAULT_FACTORY_DAYS
    customer_days: int = DEFAULT_CUSTOMER_DAYS


def _dump(value) -> str:
    return yaml.safe_dump(value, allow_unicode=True, default_flow_style=None, sort_keys=False).rstrip("\n")


def render_settings(s: MailSettings) -> str:
    """설명 주석을 단 설정 글을 만든다."""
    parts = [
        "# 메일 데스크 설정. 직접 고쳐도 됩니다.",
        "# 내 주소: 내가 보낸 메일을 가르는 주소 (예: me@acme.example)",
        _dump({"내 주소": s.my_addresses}),
        "# 회사 도메인: 우리 회사 메일 주소 뒷부분 (예: acme.example)",
        _dump({"회사 도메인": s.company_domains}),
        "# 회사: 거래처 이름과 그 메일 도메인 (공장 · 고객 구분 없이)",
        _dump({"회사": s.companies}) if s.companies else "회사: {}",
        "# 단계: 이슈가 거치는 단계 이름(순서대로)",
        _dump({"단계": s.stages}),
        "# 증거: 각 단계가 끝났다고 볼 메일의 모양",
        _dump({"증거": s.evidence}),
        "# 공장 follow-up 영업일: 공장에 보내고 답이 없을 때 다시 챙길 때까지의 영업일",
        f"공장 follow-up 영업일: {s.factory_days}",
        "# 고객 follow-up 영업일: 고객에 보내고 답이 없을 때 다시 챙길 때까지의 영업일",
        f"고객 follow-up 영업일: {s.customer_days}",
    ]
    return "\n".join(parts) + "\n"


def _settings_path(data: Path) -> Path:
    return mail_root(data) / SETTINGS


def load_mail_settings(data: Path) -> MailSettings:
    """메일설정.yaml 을 읽는다. 파일이 없거나 비어 있으면 기본값."""
    path = _settings_path(data)
    raw = {}
    if path.exists():
        loaded = yaml.safe_load(path.read_text(encoding="utf-8-sig"))
        raw = loaded if isinstance(loaded, dict) else {}
    s = MailSettings()
    s.my_addresses = [str(a) for a in raw.get("내 주소") or []]
    s.company_domains = [str(d) for d in raw.get("회사 도메인") or []]
    s.companies = {str(k): [str(d) for d in (v or [])] for k, v in (raw.get("회사") or {}).items()}
    if raw.get("단계"):
        s.stages = [str(x) for x in raw["단계"]]
    if raw.get("증거"):
        s.evidence = {str(k): str(v) for k, v in raw["증거"].items()}
    s.factory_days = int(raw.get("공장 follow-up 영업일", DEFAULT_FACTORY_DAYS))
    s.customer_days = int(raw.get("고객 follow-up 영업일", DEFAULT_CUSTOMER_DAYS))
    return s


def _clean_domain(domain: str) -> str:
    return domain.strip().lstrip("@").strip().lower()


def add_company(data: Path, name: str, domain: str) -> bool:
    """회사에 도메인을 더한다. 이미 있으면 False. 쓰기 전 백업 폴더에 사본을 남긴다."""
    data = Path(data)
    domain = _clean_domain(domain)
    s = load_mail_settings(data)
    known = {d.lower() for ds in s.companies.values() for d in ds}
    if domain in known:
        return False
    path = _settings_path(data)
    if path.exists():
        backup_copy(path, data / "백업", datetime.now())
    s.companies.setdefault(name, []).append(domain)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(render_settings(s), encoding="utf-8")
    return True


def ensure_mail_folders(data: Path) -> None:
    """메일 폴더와 기본 설정 파일을 만든다(이미 있으면 그대로)."""
    root = mail_root(data)
    for name in (INBOX, STORE, ISSUES, TODAY):
        (root / name).mkdir(parents=True, exist_ok=True)
    path = _settings_path(data)
    if not path.exists():
        path.write_text(render_settings(MailSettings()), encoding="utf-8")
