"""실행 한 번에 PO 한 건을 끝낸다: T&C 묶음(process) 만 만든다.

CI · DN 은 PO 를 정리할 때 만들지 않는다. 필요하면 「CI DN 만들어 줘」(cidn 명령)로 따로 만든다.
"""
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from workroom.process import Outcome, process_one


@dataclass
class FlowResult:
    outcome: Outcome


def run_one(repo: Path, extraction_path: Path, now: datetime) -> FlowResult:
    return FlowResult(process_one(repo, extraction_path, now))
