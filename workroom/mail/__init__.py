"""메일 데스크: 메일 자료 폴더 이름과 위치."""
from pathlib import Path

MAIL_DIR = "메일"
INBOX = "메일입력"
TAKEN = "가져온메일"
STORE = "메일함"
ISSUES = "이슈"
TODAY = "오늘의업무"
RECORD = "메일기록.csv"
SETTINGS = "메일설정.yaml"
OUTLOOK_STATE = "메일가져오기.json"


def mail_root(data: Path) -> Path:
    """자료 폴더 안의 메일 폴더."""
    return Path(data) / MAIL_DIR
