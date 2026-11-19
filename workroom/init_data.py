"""데이터 폴더 준비(설치 때 한 번, 다시 해도 기존 자료는 그대로)."""
import json
from pathlib import Path

from workroom.config import DEFAULT_SETTINGS_YAML, LOCATION_FILE, SETTINGS_FILE, SUBFOLDERS, check_data_folder
from workroom.customers import CUSTOMER_FILE, write_example_customers
from workroom.factory_codes import FACTORY_FILE, write_example_factory
from workroom.mail.settings import ensure_mail_folders
from workroom.markup import MARKUP_FILE, write_example_markup

LOCAL_SETTINGS = Path(".claude") / "settings.local.json"


def _allow_folder(repo: Path, data: Path) -> None:
    """Claude 가 데이터 폴더의 PDF 를 읽고 추출 JSON 을 쓸 수 있게 settings.local.json 에 폴더를 더한다."""
    path = repo / LOCAL_SETTINGS
    settings = {}
    if path.exists():
        try:
            settings = json.loads(path.read_text(encoding="utf-8-sig"))
        except ValueError:
            settings = {}
    if not isinstance(settings, dict):
        settings = {}
    permissions = settings.setdefault("permissions", {})
    folders = permissions.setdefault("additionalDirectories", [])
    if str(data) not in folders:
        folders.append(str(data))
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(settings, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def init_workroom(repo: Path, data: Path) -> str:
    """하위 폴더 · 기본 설정 · 예시 마크업표(없을 때만) · 작업실위치.txt · 허용 폴더."""
    repo, data = Path(repo), Path(data)
    check_data_folder(data)
    data.mkdir(parents=True, exist_ok=True)
    for name in SUBFOLDERS:
        (data / name).mkdir(exist_ok=True)
    notes = []
    if not (data / SETTINGS_FILE).exists():
        (data / SETTINGS_FILE).write_text(DEFAULT_SETTINGS_YAML, encoding="utf-8")
        notes.append(f"기본 {SETTINGS_FILE} 를 만들었습니다")
    if not (data / MARKUP_FILE).exists():
        write_example_markup(data / MARKUP_FILE)
        notes.append(f"{MARKUP_FILE} 를 가짜 예시로 만들었습니다. 파트넘버 · 마크업% 를 직접 채우세요: {data / MARKUP_FILE}")
    if not (data / CUSTOMER_FILE).exists():
        write_example_customers(data / CUSTOMER_FILE)
        notes.append(f"{CUSTOMER_FILE} 를 가짜 예시로 만들었습니다. 고객 약칭을 직접 채우세요: {data / CUSTOMER_FILE}")
    if not (data / FACTORY_FILE).exists():
        write_example_factory(data / FACTORY_FILE)
        notes.append(f"{FACTORY_FILE} 를 가짜 예시로 만들었습니다. 고객 품목코드 · 공장 품목코드를 직접 채우세요: {data / FACTORY_FILE}")
    ensure_mail_folders(data)
    (repo / LOCATION_FILE).write_text(str(data) + "\n", encoding="utf-8")
    _allow_folder(repo, data)
    return "\n".join([f"작업실 준비: {data}"] + notes)
