"""메일설정.yaml 읽기 · 쓰기와 메일 폴더 준비."""
import os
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


KNOWN_KEYS = ("내 주소", "회사 도메인", "회사", "공장", "단계", "증거", "공장 follow-up 영업일", "고객 follow-up 영업일")


class MailSettingsError(Exception):
    """메일설정.yaml 을 읽거나 고칠 수 없을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass
class MailSettings:
    my_addresses: list[str] = field(default_factory=list)
    company_domains: list[str] = field(default_factory=list)
    companies: dict[str, list[str]] = field(default_factory=dict)
    factories: list[str] = field(default_factory=list)   # 공장인 회사 이름(회사 칸의 이름과 같게)
    stages: list[str] = field(default_factory=lambda: list(DEFAULT_STAGES))
    evidence: dict[str, str] = field(default_factory=lambda: dict(DEFAULT_EVIDENCE))
    factory_days: int = DEFAULT_FACTORY_DAYS
    customer_days: int = DEFAULT_CUSTOMER_DAYS
    warnings: list[str] = field(default_factory=list)    # 읽으며 쓰지 않은 값(파일에는 다시 쓰지 않음)
    extra: dict = field(default_factory=dict)            # 프로그램이 모르는 칸 · 모양이 달라 못 쓴 증거(다시 쓸 때 그대로 둠)


def _dump(value) -> str:
    text = yaml.safe_dump(value, allow_unicode=True, default_flow_style=None, sort_keys=False)
    if text.startswith("{"):     # 값이 글자 하나뿐인 칸은 「이름: 값」 줄로(한 줄 사전이 되면 뒤 줄과 섞인다)
        text = yaml.safe_dump(value, allow_unicode=True, default_flow_style=False, sort_keys=False)
    return text.rstrip("\n")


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
        "# 공장: 위 「회사」 중 공장인 회사 이름 (이름에 「공장」 · factory 가 있으면 적지 않아도 공장으로 봄)",
        _dump({"공장": s.factories}),
        "# 단계: 이슈가 거치는 단계 이름(순서대로)",
        _dump({"단계": s.stages}),
        "# 증거: 각 단계가 끝났다고 볼 메일의 모양",
        _dump({"증거": s.extra["증거"] if "증거" in s.extra else s.evidence}),
        "# 공장 follow-up 영업일: 공장에 보내고 답이 없을 때 다시 챙길 때까지의 영업일",
        f"공장 follow-up 영업일: {s.factory_days}",
        "# 고객 follow-up 영업일: 고객에 보내고 답이 없을 때 다시 챙길 때까지의 영업일",
        f"고객 follow-up 영업일: {s.customer_days}",
    ]
    others = {k: v for k, v in s.extra.items() if k not in KNOWN_KEYS}
    if others:
        parts += ["# 프로그램이 모르는 칸(그대로 둡니다)", _dump(others)]
    return "\n".join(parts) + "\n"


def _settings_path(data: Path) -> Path:
    return mail_root(data) / SETTINGS


def _as_list(value) -> list:
    """목록 자리에 값 하나만 적었으면 [그 값]."""
    if value is None:
        return []
    if isinstance(value, (list, tuple)):
        return [v for v in value if v is not None]
    return [value]


def _texts(value) -> list[str]:
    return [t for t in (str(v).strip() for v in _as_list(value)) if t]


def _days(raw: dict, key: str, default: int) -> int:
    value = raw.get(key)
    if value is None or value == "":
        return default
    try:
        if isinstance(value, bool):
            raise ValueError
        days = int(str(value).strip())
        if days < 0:
            raise ValueError
    except ValueError:
        raise MailSettingsError(f"메일설정.yaml 의 「{key}」 는 0 이상의 숫자여야 합니다(지금 값: {value}). "
                                "메모장에서 고친 뒤 다시 하세요") from None
    return days


def load_mail_settings(data: Path) -> MailSettings:
    """메일설정.yaml 을 읽는다. 파일이 없거나 비어 있으면 기본값. 고칠 수 없는 모양이면 MailSettingsError."""
    path = _settings_path(data)
    raw = {}
    if path.exists():
        try:
            loaded = yaml.safe_load(path.read_text(encoding="utf-8-sig"))
        except yaml.YAMLError as e:
            mark = getattr(e, "problem_mark", None)
            where = f" {mark.line + 1}번째 줄 근처" if mark is not None else ""
            raise MailSettingsError(f"메일설정.yaml 의 모양이 잘못되었습니다{where}. 메모장에서 고친 뒤 다시 하세요"
                                    f"(괄호 · 콜론 · 들여쓰기를 확인, 파일: {path})") from None
        except UnicodeDecodeError:
            raise MailSettingsError("메일설정.yaml 을 읽지 못했습니다(글자 모양이 UTF-8 이 아닙니다). "
                                    "메모장에서 UTF-8 로 다시 저장하세요") from None
        except OSError:
            raise MailSettingsError("메일설정.yaml 을 읽지 못했습니다(다른 프로그램이 잡고 있거나 권한이 없을 수 있습니다). "
                                    f"파일: {path}") from None
        if loaded is not None and not isinstance(loaded, dict):
            raise MailSettingsError("메일설정.yaml 은 「이름: 값」 줄로 되어 있어야 합니다. 메모장에서 고친 뒤 다시 하세요")
        raw = loaded or {}
    s = MailSettings()
    s.extra = {k: v for k, v in raw.items() if k not in KNOWN_KEYS}
    addrs = _texts(raw.get("내 주소"))
    s.my_addresses = [a for a in addrs if "@" in a]
    bad = [a for a in addrs if "@" not in a]
    if bad:
        s.warnings.append(f"메일설정.yaml 「내 주소」 에 @ 가 없는 값은 쓰지 않았습니다: {', '.join(bad)}")
    s.company_domains = _texts(raw.get("회사 도메인"))
    companies = raw.get("회사")
    if companies not in (None, "") and not isinstance(companies, dict):
        raise MailSettingsError("메일설정.yaml 의 「회사」 는 「회사 이름: [도메인, …]」 모양이어야 합니다. "
                                "메모장에서 고친 뒤 다시 하세요")
    s.companies = {str(k).strip(): _texts(v) for k, v in (companies or {}).items()}
    s.factories = _texts(raw.get("공장"))
    stages = _texts(raw.get("단계"))
    if stages:
        s.stages = stages
    evidence = raw.get("증거")
    if isinstance(evidence, dict) and evidence:
        s.evidence = {str(k): str(v) for k, v in evidence.items()}
    elif evidence:      # 지우지 않고 그대로 두며 알린다(이번에는 기본값으로 읽음)
        s.extra["증거"] = evidence
        s.warnings.append("메일설정.yaml 「증거」 가 「단계 이름: 설명」 모양이 아니어서 이번에는 기본값으로 읽었습니다"
                          "(파일의 값은 그대로 둠 · 메모장에서 고치세요)")
    s.factory_days = _days(raw, "공장 follow-up 영업일", DEFAULT_FACTORY_DAYS)
    s.customer_days = _days(raw, "고객 follow-up 영업일", DEFAULT_CUSTOMER_DAYS)
    return s


def _clean_domain(domain: str) -> str:
    domain = domain.strip().lower()
    if "@" in domain:
        domain = domain.rpartition("@")[2]
    return domain.strip()


def _save(data: Path, s: MailSettings) -> None:
    """쓰기 전 백업 폴더에 사본을 남기고, 임시 파일에 다 쓴 뒤 바꿔 끼운다(쓰다 실패해도 지금 파일은 그대로)."""
    path = _settings_path(data)
    tmp = path.with_name(path.name + ".tmp")
    try:
        if path.exists():
            backup_copy(path, data / "백업", datetime.now())
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp.write_text(render_settings(s), encoding="utf-8")
        os.replace(tmp, path)
    except OSError:
        tmp.unlink(missing_ok=True)
        raise MailSettingsError("메일설정.yaml 을 쓰지 못했습니다(다른 프로그램이 잡고 있거나 권한이 없을 수 있습니다). "
                                "파일은 그대로입니다") from None


def add_company_detail(data: Path, name: str, domain: str, factory: bool = False) -> tuple[bool, str]:
    """회사에 도메인을 더한다(factory 면 공장 목록에도). (바뀌었는가, 그 도메인의 회사 이름).
    도메인이 이미 다른 회사 것이면 그 회사를 그대로 쓴다(factory 면 그 회사를 공장으로). 쓰기 전 백업."""
    data = Path(data)
    name, domain = name.strip(), _clean_domain(domain)
    if not name or not domain:
        raise MailSettingsError("회사 이름과 도메인을 모두 적어 주세요(예: ACME acme.example)")
    s = load_mail_settings(data)
    owner = next((comp for comp, ds in s.companies.items() if domain in {d.lower() for d in ds}), None)
    changed = False
    if owner is None:
        s.companies.setdefault(name, []).append(domain)
        owner = name
        changed = True
    if factory and owner not in s.factories:
        s.factories.append(owner)
        changed = True
    if changed:
        _save(data, s)
    return changed, owner


def add_company(data: Path, name: str, domain: str, factory: bool = False) -> bool:
    """add_company_detail 의 「바뀌었는가」 만."""
    return add_company_detail(data, name, domain, factory)[0]


def add_my_address(data: Path, address: str) -> bool:
    """내 주소를 더한다. 이미 있으면(대소문자 무시) False. @ 가 없으면 MailSettingsError."""
    data = Path(data)
    address = address.strip()
    if "@" not in address or address.startswith("@") or address.endswith("@"):
        raise MailSettingsError(f"메일 주소 모양이 아닙니다(@ 가 있어야 합니다): {address}")
    s = load_mail_settings(data)
    if address.lower() in {a.lower() for a in s.my_addresses}:
        return False
    s.my_addresses.append(address)
    _save(data, s)
    return True


def add_company_domain(data: Path, domain: str) -> bool:
    """우리 회사 도메인을 더한다. 이미 있으면 False."""
    data = Path(data)
    domain = _clean_domain(domain)
    if not domain:
        raise MailSettingsError("도메인을 적어 주세요(예: acme.example)")
    s = load_mail_settings(data)
    if domain in {d.lower() for d in s.company_domains}:
        return False
    s.company_domains.append(domain)
    _save(data, s)
    return True


class DataFolderError(MailSettingsError):
    """자료 폴더가 없거나 작업실 자료 폴더로 보이지 않을 때. 아무것도 만들지 않는다."""


# 설치(init)한 자료 폴더에 있는 것들. 하나라도 있으면 작업실 자료 폴더로 본다
_DATA_MARKS = ("작업실설정.yaml", "PO입력", "Approved TP", "Factory CIDN", "T&C출력", "키인파일출력", "CIDN출력",
               "PO누적", "확인필요", "추출", "마크업표.xlsx", "고객표.xlsx", "메일")


def require_data_folder(data: Path) -> None:
    """자료 폴더가 있고 작업실 자료 폴더로 보이는지. 아니면 DataFolderError(옮겨졌거나 작업실위치.txt 가 틀림)."""
    data = Path(data)
    try:
        ok = data.is_dir() and any((data / mark).exists() for mark in _DATA_MARKS)
    except OSError:
        ok = False
    if not ok:
        raise DataFolderError(f"자료 폴더({data})를 찾을 수 없습니다. 작업실위치.txt 를 확인하거나 대표에게 알려 주세요")


def ensure_mail_folders(data: Path) -> None:
    """메일 폴더와 기본 설정 파일을 만든다(이미 있으면 그대로).
    자료 폴더 자체가 없거나 작업실 자료 폴더로 보이지 않으면 아무것도 만들지 않고 DataFolderError."""
    require_data_folder(data)
    root = mail_root(data)
    for name in (INBOX, STORE, ISSUES, TODAY):
        (root / name).mkdir(parents=True, exist_ok=True)
    path = _settings_path(data)
    if not path.exists():
        path.write_text(render_settings(MailSettings()), encoding="utf-8")


def ensure_inbox(data: Path, settings: bool = True) -> None:
    """메일입력 폴더와 기본 설정 파일만 만든다(읽고 설명만 하는 방식 — 메일함 · 이슈 · 오늘의업무 폴더는 만들지 않는다, 2026-12-02).
    자료 폴더가 없거나 작업실 자료 폴더로 보이지 않으면 아무것도 만들지 않고 DataFolderError."""
    require_data_folder(data)
    (mail_root(data) / INBOX).mkdir(parents=True, exist_ok=True)
    path = _settings_path(data)
    if settings and not path.exists():      # 읽기만 하는 명령은 설정 파일도 만들지 않는다(settings=False)
        path.write_text(render_settings(MailSettings()), encoding="utf-8")
