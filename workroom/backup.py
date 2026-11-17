r"""표를 고치기 전 사본(`백업\<이름>_YYYYMMDD_HHMMSS<확장자>`).

한 명령 안에서 같은 시각으로 여러 번 고쳐도 앞의 사본을 덮어쓰지 않게, 이름이 이미 있으면 _2, _3 … 을 붙인다.
"""
import shutil
from datetime import datetime
from pathlib import Path


def backup_copy(path: Path, folder: Path, now: datetime) -> Path:
    """path 를 folder 에 복사하고 사본의 경로를 돌려준다."""
    path, folder = Path(path), Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    base = f"{path.stem}_{now:%Y%m%d_%H%M%S}"
    target = folder / f"{base}{path.suffix}"
    n = 2
    while target.exists():
        target = folder / f"{base}_{n}{path.suffix}"
        n += 1
    shutil.copy2(path, target)
    return target
