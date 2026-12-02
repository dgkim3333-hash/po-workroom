"""PO 작업실 명령. 쓰는 법: uv run python -m workroom <명령>

  init --data <폴더>      데이터 폴더 준비(설치 때)
  pending                 처리할 PDF 목록(JSON: 읽을파일 · 추출파일 경로 포함) + 「대기 n건」
  process <추출JSON>       PO 한 건 처리. 첫 줄 「결과: 성공|확인필요|보류|건너뜀」
  reprocess <PO번호>       그 PO 를 다시 처리하게 정리
  po-copy <PO번호>        정리한 PO 의 읽기용 사본을 원본에서 복사해 다시 만들고 경로를 알려 줌(새 고객 PO 익히기용 · 원본은 그대로)
  po-hold <원본파일|지문|PO번호> --note 이유 [--undo]   확인필요 PO 를 따로 둠(날마다 다시 읽지 않음) · --undo 면 되돌림
  tp-pending              읽을 Approved TP PDF 목록(JSON: 읽을파일 · 추출파일 경로 포함) + 「대기 n건」
  tp-apply <TP추출JSON> [--allow-expired]   TP 한 건을 키인 파일 · PO누적에 넣기(유효기간 지난 TP 는 사용자 확인 뒤 --allow-expired). 첫 줄 「결과: 넣음|아직 쓰지 않음|확인필요|건너뜀」
  factory-pending         읽을 공장 CI · DN · PL PDF 목록(JSON: 읽을파일 · 추출파일 경로 포함) + 「대기 n건」
  factory-apply <공장서류추출JSON> ... [--po PO번호]   이번에 들어온 공장 서류 모두로 고객 CI · DN 을 만들고 PO누적을 고침. 첫 줄 「결과: 만듦|일부만 만듦|확인필요|건너뜀」(--po: PO 가 둘 이상이라 멈췄을 때 사용자가 고른 PO)
  factory-done <공장서류추출JSON 또는 PDF> ... [--note 글]   공장 서류로 못 만들어 cidn 으로 손으로 만든 서류를 「손으로 처리함」으로 기록(다시 쓰지 않음)
  ledger-sync <PO번호>     PO누적의 출하 · 남은 수량 · 상태를 출하기록대로 다시 맞춤
  check-markup            마크업표 점검
  check-factory           공장코드표 점검
  markup-add 코드=율[:분류] ... [--source 출처]   마크업표에 없는 품목을 새 줄로 넣기(있는 값은 바꾸지 않음, 넣기 전 백업)
  factory-add 품목코드=공장코드[:사양코드] ... [--source 출처]   공장코드표에 없는 품목을 넣고 키인 파일 · PO누적의 빈 칸도 채우기(있는 값은 바꾸지 않음, 백업 후)
  factory-items           공장코드표의 빈 Item 칸을 지금까지 정리한 PO 에 적힌 품목으로 채움(품목코드 칸에 붙어 온 것 · 품명 칸의 첫 낱말). 적혀 있는 Item 은 바꾸지 않음(백업 뒤)
  factory-drop <품목코드> ...   공장코드표에서 그 품목코드의 줄을 지움(백업 뒤 · 사용자가 「지워」라고 한 줄만 — check-factory 의 「지울 수 있는 줄」). 그 공장코드가 PO누적에 적힌 PO 를 알려 줌
  factory-missing         키인 파일 · PO누적에서 「공장코드 없음」인 품목코드 목록(품목마다 한 줄 · 어느 PO 인지)
  factory-history [--count 10] [--odd]   T&C이력 파일의 품목코드 중 공장코드표에 없는 것(최근 PO 순 · 이번 묶음). --odd 면 모양이 애매해 뺀 것
  factory-notfound <품목코드> ... --reason 이유   회사 시스템에 없다고 사용자가 말한 코드를 공장코드못찾음.csv 에 기록(factory-history 에서 뺌)
  po-cidn-pending         PO입력 의 PDF 가운데 아직 고객PO기반 CI · DN 을 만들지 않은 것(JSON: 읽을파일 · 추출파일 · 읽은내용있음) + 「대기 n건」
  po-cidn <추출JSON> [--again]   고객 PO 만으로 고객 CI · DN 을 만듦(회사 안에서 쓰는 서류 · PO 전체 수량 · 고객PO기반 CIDN출력 + 고객PO기반 CIDN누적). 첫 줄 「결과: 만듦|건너뜀|확인필요|보류」. PO누적 · 출하기록은 건드리지 않음
  po-cidn-cancel <PO번호>  그 PO 의 고객PO기반 CI · DN 을 취소(파일은 백업 폴더로 · 누적의 줄을 뺌)
  cidn-cancel <PO번호>     마지막 회차 CI · DN 취소(주소 등을 고쳐 다시 만들 때)
  tc-fill <PO번호> [--eopf 값] [--osc 값] [--sales 값] [--replace]   T&C 묶음의 빈칸 채우기(주문을 등록한 뒤)
  about                   프로그램 정보(어느 판인지 · 자료 폴더 · 설정). 작업지시서에 붙인다
  memo-path <고객명>       그 고객의 고객메모 파일 경로
  history-find <공장서류추출JSON> ...   PO누적에 없는 공장 서류의 PO 를 T&C이력 폴더의 T&C 파일에서 찾기(후보만 보여 줌). 공장코드표에 없는 공장코드가 있으면 품목 수 · 수량이 꼭 같은 PO 를 「추정 후보」로 냄
  history-register <PO번호>   T&C 이력의 그 PO 를 PO누적에 올리기(T&C 묶음 · 키인 파일 없음). 그 뒤 공장 서류를 다시 넣으면 고객 CI · DN 을 만든다
  history-customers       T&C이력 파일의 고객 이름 목록(PO 수 · 마지막 날짜). 처음 보는 고객의 영어 이름을 고를 때
  freight-code <고객명> [코드]   그 고객이 고른 운임 코드와 마크업표의 운송 코드 목록 / 코드를 주면 고객메모에 기억
  customers-import <CIDN파일> [--short "영문 상호=약칭" ...] [--write]   CIDN 숨은 시트(Sheet1)로 고객표 만들기·더하기(--write 없으면 미리보기)
  customer-address <고객명>  그 고객의 영문 주소가 이미 있는지(주소 있음 … / 비슷한 이름 …(일부만 맞음 · 확인) / 주소 없음)
  keyin-paste [PO번호]       키인 파일의 품목마다 품목코드 · 공장코드 · 사양 코드를 적어 냄(읽기만 · 복사 상자용. PO번호가 없으면 가장 최근에 정리한 PO)
  factory-order <PO번호> <공장주문번호>   주문을 넣은 뒤 알게 된 공장 PO 번호(공장 서류의 Customer PO Number)를 PO누적의 그 PO 에 적음. 그 번호의 공장 서류가 오면 묻지 않고 그 PO 로 만든다(다른 번호가 있으면 바꾸지 않음)
  keyin-customer [--write]   이미 만든 키인 파일의 「고객」 칸을 같은 PO 의 T&C 묶음 고객 이름과 견줌(--write 면 다른 것만 백업 후 고침)
  customers-list          고객표의 약칭 · 영문 상호 · 주소 1 목록(처음 보는 고객이 이미 있는 회사인지 볼 때)
  customer-link <약칭> <고객명>   그 고객명을 고객표의 그 약칭 줄에 잇기(백업 후)
  cidn <PO번호> [--qty 품목코드=수량 ...]   고객 CI · DN 엑셀과 PDF(수량을 안 적으면 남은 수량 전부)
  site-method             회사 사이트를 볼 방식(크롬확장 → playwright → 화면캡처 중 「안 됨」이 아닌 첫 방식)과 기록
  site-method-record <방식> <됨|안 됨> [--reason 이유]   사용자가 말한 대로 방식의 결과를 기록(「안 됨」은 이유 필수 · 다시 권하지 않음)
  site-wait               회사 사이트에서 품목 하나를 조회한 뒤 10~15초 무작위로 쉬기
  mail-read --list        메일입력 폴더의 메일 목록 · 읽지 못한 파일 · 가져온메일의 같은 대화 예전 메일(JSON 한 줄). 자료 폴더에 쓰지 않음
  mail-read [파일 ...] [--with 가져온메일 아래 경로 ...] [--full]   그 메일(이름이 없으면 메일입력 전부)을 읽을 글로 보여 줌(mail-show 와 같은 모양 · 첨부는 PC 임시 폴더). 보관함 · 이슈 · 메일기록에 쓰지 않음
  mail-away [파일 ...]     분석한 메일을 메일입력\\가져온메일\\날짜 로 옮기고 임시 폴더를 지움(이름이 없으면 읽을 수 있는 것 모두)
  mail-clear [--yes]      예전 방식이 쌓아 둔 메일함 · 이슈 · 오늘의업무 · 메일기록 · 메일가져오기를 보여 줌(--yes 면 지움 · 되돌릴 수 없음)
  mail-take               (예전 방식) 메일입력 폴더의 .eml · .msg 를 보관함에 가져오고 원본은 가져온메일 폴더로 옮김. 첫 줄 「결과: 가져옴 n통(새 a · 이미 있던 b)」 + JSON 한 줄(메일 · 관련 · 읽지못함 · 못옮김)
  mail-find [--po 번호 ...] [--word 낱말 ...] [--from 이름·주소 ...] [--company 회사 ...] [--since YYYY-MM-DD] [--until YYYY-MM-DD] [--limit 30] [--outlook]
                          보관함(--outlook 이면 클래식 Outlook 읽기만)에서 조건으로 메일 찾기(항목끼리 AND · 한 항목 안 여러 값 OR). 첫 줄 「결과: 찾음 n통(맞은 것 m통 중 최근 n통)」 + JSON 한 줄. --outlook 은 날짜가 없으면 같은 조건의 「지난번 이후」(지난번에 다 보관했을 때) 아니면 90일 전부터 읽고, JSON 「조건」에 「시작 기준」 · 「시작」을 적음
  mail-show <메일ID ...> [--full]   보관함 메일의 머리 · 본문 · 첨부 글을 Claude 가 읽을 글로 보여 줌. 맨 앞과 맨 끝에 「## 프로그램이 센 것」 JSON 한 줄(기다림 · follow-up · PO번호 · 빠진 첨부 후보).
                          본문은 「----- 본문 시작 -----」 · 「----- 본문 끝 -----」 사이, 이전 메일 인용은 한 줄로 접음(--full 이면 다 보임)
  mail-note <이슈JSON파일>  Claude 가 쓴 이슈 메모의 모양을 검사해 이슈 폴더에 저장(이전 판은 지난판으로). 첫 줄 「결과: 저장함 이슈\\<ID>.json」 또는 「결과: 저장하지 않음」 + 문제 줄들
  mail-issue-of <메일ID ...> [--po PO번호 ...]   같은 메일 · 같은 PO 를 가진 가장 최근 이슈 메모 경로(없으면 「없음」). 다시 정리할 때 이전 메모를 읽으려고
  mail-today              저장된 이슈 메모 + PO누적을 모아 오늘의업무\\업무정리_날짜.xlsx 로 만듦(열려 있으면 안 씀). 첫 줄 「결과: 만듦 경로」 + 「오늘 할 일 n건」 + 오늘에 가까운 것부터 5건(이슈 · 번호)
  mail-check              클래식 Outlook 에 읽기만 연결해 계정 수 · 받은편지함 · 보낸편지함 개수와 가장 최근 시각을 보여 줌
  mail-company <회사 이름> <도메인> [--factory]   그 회사의 메일 도메인을 메일설정.yaml 에 기억(--factory 면 공장으로도 기억). 「기억했습니다 / 이미 있습니다」
  mail-me <주소>           내 메일 주소를 메일설정.yaml 의 「내 주소」 에 기억(우리 차례를 세는 데 씀)
  mail-domain <도메인>     우리 회사 메일 도메인을 메일설정.yaml 의 「회사 도메인」 에 기억
  mail-done <이슈ID> [번호 ...]   그 이슈의 다음 할 일(1 · 2 …) · follow-up(F1 · F2 …)을 끝남으로 표시(번호 없으면 전부). 오늘 할 일에 다시 안 나옴
  pc-setup                PC 준비(기본 MCP 서버 · 전역 지침 · 붙여 넣을 Claude 지침)
  samples --out <폴더>     가짜 ACME PO PDF 만들기(개발용)
"""
import argparse
import json
import re
import sys
import zipfile
from datetime import datetime
from pathlib import Path

from workroom.cidn_accum import AccumError
from workroom.config import ConfigError, data_folder
from workroom.cidn import CidnError
from workroom.customers import CustomerError
from workroom.factory_codes import FACTORY_FILE, FactoryError, load_factory
from workroom.markup import MARKUP_FILE, MarkupError, load_markup
from workroom.excel_out import LedgerError as BookLedgerError
from workroom.extraction import ExtractionError
from workroom.keyin import KeyinError
from workroom.worklock import Busy
from workroom.mail.issue import IssueError
from workroom.mail.settings import MailSettingsError
from workroom.mail.store import StoreError
from workroom.mail.today import TodayError
from workroom.factory_docs import FactoryDocError
from workroom.po_ledger import LedgerError
from workroom.tp import TpError
from workroom.tc_block import TcFillError
from openpyxl.utils.exceptions import InvalidFileException

REPO = Path(__file__).resolve().parent.parent

# argparse 의 영어 오류 문구 → 쉬운 한국어(검증2 M7). 모르는 문구는 원문을 그대로 붙인다
_ARG_MESSAGES = [
    (re.compile(r"the following arguments are required: (.+)"), "꼭 적어야 할 값이 빠졌습니다: {0}"),
    (re.compile(r"unrecognized arguments: (.+)"), "모르는 값이 있습니다: {0}"),
    (re.compile(r"argument (\S+): invalid choice: '?([^'(]*)'? \(choose from .*\)"), "없는 명령(또는 고를 수 없는 값)입니다: {1}"),
    (re.compile(r"invalid choice: '?([^'(]*)'? \(choose from .*\)"), "없는 명령(또는 고를 수 없는 값)입니다: {0}"),
    (re.compile(r"argument (\S+): invalid int value: '?([^']*)'?"), "{0} 에는 숫자를 적어야 합니다: '{1}'"),
    (re.compile(r"argument (\S+): expected one argument"), "{0} 다음에 값을 하나 적어야 합니다"),
    (re.compile(r"argument (\S+): expected at least one argument"), "{0} 다음에 값을 하나 이상 적어야 합니다"),
    (re.compile(r"argument (\S+): not allowed with argument (\S+)"), "{0} 와 {1} 는 함께 쓸 수 없습니다"),
    (re.compile(r"argument (\S+): ignored explicit argument '?([^']*)'?"), "{0} 에는 값을 붙이지 않습니다: '{1}'"),
]


def _korean_arg_message(message: str) -> str:
    for pattern, text in _ARG_MESSAGES:
        found = pattern.search(message)
        if found:
            return text.format(*found.groups())
    return f"명령을 읽지 못했습니다({message})"


class _KoreanParser(argparse.ArgumentParser):
    """명령 줄이 틀렸을 때 영어 대신 쉬운 한국어 한 줄과 그 명령의 사용법을 보인다(코드 2)."""

    def error(self, message):   # noqa: D401
        usage = self.format_usage().strip()
        usage = re.sub(r"^usage:\s*", "", usage)
        self.exit(2, f"명령 오류: {_korean_arg_message(message)}\n사용법: {usage}\n")


def _broken_excel_name(error: BaseException) -> str:
    """잘리거나 망가진 엑셀을 열다 난 오류에서 그 파일 이름을 찾는다. 모르면 빈 글자.

    파일을 실제로 연 곳(zipfile.ZipFile 의 file · openpyxl load_workbook 의 filename)에 적힌 경로만 믿는다.
    """
    name = ""
    tb = error.__traceback__
    while tb is not None:
        frame = tb.tb_frame
        module = Path(frame.f_code.co_filename)
        if module.name == "zipfile.py" or "zipfile" in module.parts or "openpyxl" in module.parts:
            for key in ("file", "filename"):
                value = frame.f_locals.get(key)
                if isinstance(value, (str, Path)) and str(value).lower().endswith((".xlsx", ".xlsm")):
                    name = Path(value).name
        tb = tb.tb_next
    return name


def _parser() -> argparse.ArgumentParser:
    parser = _KoreanParser(prog="workroom", description="PO 작업실")
    parser.add_argument("--repo", default=str(REPO), help=argparse.SUPPRESS)
    sub = parser.add_subparsers(dest="command", required=True)
    init = sub.add_parser("init")
    init.add_argument("--data", required=True)
    sub.add_parser("pending")
    process = sub.add_parser("process")
    process.add_argument("extraction")
    reprocess = sub.add_parser("reprocess")
    reprocess.add_argument("po_no")
    pcopy = sub.add_parser("po-copy")
    pcopy.add_argument("po_no")
    phold = sub.add_parser("po-hold")
    phold.add_argument("key")
    phold.add_argument("--note", default="")
    phold.add_argument("--undo", action="store_true")
    sub.add_parser("tp-pending")
    tpa = sub.add_parser("tp-apply")
    tpa.add_argument("extraction")
    tpa.add_argument("--allow-expired", action="store_true")
    sub.add_parser("factory-pending")
    fa = sub.add_parser("factory-apply")
    fa.add_argument("extractions", nargs="+")
    fa.add_argument("--po", default="")     # PO 가 둘 이상이라 멈춘 서류를 사용자가 고른 PO 로 다시
    fa.add_argument("--match", action="store_true")   # 공장코드표에 없는 품목을, 사용자가 확인한 PO(--po)에 단서로 맞춰 만든다(설계 25절)
    fa.add_argument("--pair", action="append", default=[], metavar="공장품목코드=줄번호")
    fd = sub.add_parser("factory-done")
    fd.add_argument("paths", nargs="+")
    fd.add_argument("--note", default="")
    sync = sub.add_parser("ledger-sync")
    sync.add_argument("po_no")
    sub.add_parser("check-markup")
    sub.add_parser("check-factory")
    add = sub.add_parser("markup-add")
    add.add_argument("entries", nargs="+", metavar="코드=율[:분류]")
    add.add_argument("--source", default="직접 입력")
    sub.add_parser("factory-missing")
    fh = sub.add_parser("factory-history")
    fh.add_argument("--count", type=int, default=10)
    fh.add_argument("--odd", action="store_true")
    fnf = sub.add_parser("factory-notfound")
    fnf.add_argument("codes", nargs="+", metavar="품목코드")
    fnf.add_argument("--reason", required=True)
    sub.add_parser("mail-take")
    mr = sub.add_parser("mail-read")
    mr.add_argument("files", nargs="*")
    mr.add_argument("--with", dest="with_", nargs="*", action="extend", default=[])   # 여러 번 써도 모두 읽는다
    mr.add_argument("--list", action="store_true")
    mr.add_argument("--full", action="store_true")
    ma = sub.add_parser("mail-away")
    ma.add_argument("files", nargs="*")
    mcl = sub.add_parser("mail-clear")
    mcl.add_argument("--yes", action="store_true")
    mf = sub.add_parser("mail-find")
    mf.add_argument("--po", action="append", default=[])
    mf.add_argument("--word", action="append", default=[])
    mf.add_argument("--from", dest="sender", action="append", default=[])
    mf.add_argument("--company", action="append", default=[])
    mf.add_argument("--since")
    mf.add_argument("--until")
    mf.add_argument("--limit", type=int, default=30)
    mf.add_argument("--outlook", action="store_true")
    ms = sub.add_parser("mail-show")
    ms.add_argument("ids", nargs="+")
    ms.add_argument("--full", action="store_true")
    mn = sub.add_parser("mail-note")
    mn.add_argument("file")
    mi = sub.add_parser("mail-issue-of")
    mi.add_argument("ids", nargs="*")
    mi.add_argument("--po", nargs="*", default=[])
    sub.add_parser("mail-check")
    sub.add_parser("mail-today")
    mc = sub.add_parser("mail-company")
    mc.add_argument("name")
    mc.add_argument("domain")
    mc.add_argument("--factory", action="store_true")
    mme = sub.add_parser("mail-me")
    mme.add_argument("address")
    mdo = sub.add_parser("mail-domain")
    mdo.add_argument("domain")
    mdone = sub.add_parser("mail-done")
    mdone.add_argument("issue_id")
    mdone.add_argument("numbers", nargs="*")
    sub.add_parser("site-method")
    smr = sub.add_parser("site-method-record")
    smr.add_argument("method")
    smr.add_argument("state", nargs="+")
    smr.add_argument("--reason", default="")
    sub.add_parser("site-wait")
    fadd = sub.add_parser("factory-add")
    fadd.add_argument("entries", nargs="+", metavar="품목코드=공장코드[:사양코드]")
    fadd.add_argument("--source", default="직접 입력")
    cidn = sub.add_parser("cidn")
    cidn.add_argument("po_no")
    cidn.add_argument("--qty", nargs="*", default=None, metavar="품목코드=수량")
    sub.add_parser("factory-items")
    fdrop = sub.add_parser("factory-drop")
    fdrop.add_argument("codes", nargs="+", metavar="품목코드")
    sub.add_parser("po-cidn-pending")
    pc = sub.add_parser("po-cidn")
    pc.add_argument("extraction")
    pc.add_argument("--again", action="store_true")
    pcc = sub.add_parser("po-cidn-cancel")
    pcc.add_argument("po_no")
    cancel = sub.add_parser("cidn-cancel")
    cancel.add_argument("po_no")
    fill = sub.add_parser("tc-fill")
    fill.add_argument("po_no")
    fill.add_argument("--eopf")
    fill.add_argument("--osc")
    fill.add_argument("--sales")
    fill.add_argument("--replace", action="store_true")
    sub.add_parser("about")
    memo = sub.add_parser("memo-path")
    memo.add_argument("customer")
    hfind = sub.add_parser("history-find")
    hfind.add_argument("extractions", nargs="+")
    hreg = sub.add_parser("history-register")
    hreg.add_argument("po_no")
    sub.add_parser("history-customers")
    freight = sub.add_parser("freight-code")
    freight.add_argument("customer")
    freight.add_argument("code", nargs="?")
    address = sub.add_parser("customer-address")
    address.add_argument("customer")
    sub.add_parser("customers-list")
    kp = sub.add_parser("keyin-paste")
    kp.add_argument("po_no", nargs="?", metavar="PO번호")
    fo = sub.add_parser("factory-order")
    fo.add_argument("po_no", metavar="PO번호")
    fo.add_argument("order", metavar="공장주문번호")
    kc = sub.add_parser("keyin-customer")
    kc.add_argument("--write", action="store_true")
    link = sub.add_parser("customer-link")
    link.add_argument("short")
    link.add_argument("customer")
    imp = sub.add_parser("customers-import")
    imp.add_argument("cidn_file")
    imp.add_argument("--short", action="append", default=[], metavar="영문 상호=약칭")
    imp.add_argument("--write", action="store_true")
    setup = sub.add_parser("pc-setup")
    setup.add_argument("--only", nargs="+", default=None, metavar="서버이름")
    samples = sub.add_parser("samples")
    samples.add_argument("--out", required=True)
    return parser


def _money(value) -> str:
    """천 단위 콤마. 소수 자리는 있는 그대로(반올림 없음)."""
    whole, _, frac = format(value, "f").partition(".")
    return f"{int(whole):,}" + (f".{frac}" if frac else "")


def _factory_missing(repo: Path) -> int:
    from workroom.config import KEYIN_OUT
    from workroom.keyin import read_keyin
    from workroom.markup import item_code
    from workroom.po_ledger import read_ledger
    data = data_folder(repo)
    found: dict[str, tuple[str, list[str]]] = {}     # item_code → (보이는 코드, PO번호들)

    def note(part: str, po_no: str) -> None:
        key = item_code(part)
        shown, pos = found.setdefault(key, (str(part).strip(), []))
        if po_no and po_no not in pos:
            pos.append(po_no)
    keyin_dir = data / KEYIN_OUT
    for path in sorted(keyin_dir.glob("키인_*.xlsx")) if keyin_dir.is_dir() else []:
        try:
            keyin = read_keyin(path)
        except Exception:
            continue                           # 읽을 수 없는 키인 파일은 건너뛴다
        for row in keyin.rows:
            if not row.factory and str(row.part).strip():
                note(row.part, keyin.po_no)
    for row in read_ledger(data):
        if not row.factory and str(row.part).strip():
            note(row.part, row.po_no)
    print(f"공장코드 없음 {len(found)}개")
    for shown, pos in found.values():
        print(f"{shown} | PO {', '.join(pos)}")
    return 0


def _keyin_paste(repo: Path, po_no: "str | None") -> int:
    """키인 파일의 품목마다 품목코드 · 공장코드 · 사양 코드를 적어 낸다(읽기만 — 복사 상자용)."""
    from workroom.config import KEYIN_OUT
    from workroom.keyin_paste import keyin_files, paste_lines, short_list, unreadable_note
    from workroom.records import SUCCESS, po_key, read_records
    data = data_folder(repo)
    done: dict[str, str] = {}
    try:
        for row in read_records(data):
            if row.get("상태") == SUCCESS and row.get("PO번호"):
                key = po_key(row["PO번호"])
                done[key] = max(done.get(key, ""), row.get("처리일시", ""))
    except Exception:
        done = {}                                   # 처리기록을 못 읽으면 파일을 고친 시각으로만 고른다
    files, unreadable = keyin_files(data / KEYIN_OUT, done)
    tail = f" {unreadable_note(unreadable)}." if unreadable else ""
    if not files:
        print(f"키인 파일이 없습니다({KEYIN_OUT} 폴더). 먼저 「PO 정리해 줘」로 PO 를 정리하세요.{tail}")
        return 1
    shown = files[0]
    if po_no:
        want = po_no.strip().casefold()
        shown = next((f for f in files if f.po_no.casefold() == want), None)
        if shown is None:
            print(f"PO번호 {po_no.strip()} 의 키인 파일이 없습니다. 있는 PO: {short_list([f.po_no for f in files])}.{tail}")
            return 1
    try:
        table = load_factory(data / FACTORY_FILE)
    except Exception:
        table = None                                # 표를 못 읽으면 견주지 않는다(점검은 check-factory 가 한다)
    for line in paste_lines(shown, [f.po_no for f in files if f is not shown], unreadable, table):
        print(line)
    return 0


def _factory_history(repo: Path, args) -> int:
    from workroom.factory_codes import FactoryError
    from workroom.factory_history import BATCH, history_codes, read_notfound
    from workroom.tc_history import HISTORY_DIR, HistoryError, latest_history_file, read_history
    data = data_folder(repo)
    path = latest_history_file(data)
    if path is None:
        print(f"결과: T&C 이력 파일이 없습니다. 회사 공용 폴더의 T&C 이력 파일을 {data / HISTORY_DIR} 에 복사해 넣으세요")
        return 0
    try:
        todo, odd, known, skipped = history_codes(read_history(path), load_factory(data / FACTORY_FILE), read_notfound(data))
    except (HistoryError, FactoryError) as e:
        print(f"결과: 읽지 못했습니다: {e}")
        return 1

    def show(item) -> str:
        parts = [item.code] + ([item.reason] if item.reason else [])
        parts += [f"마지막 {item.last or '-'}", item.customer, f"PO {item.po_count}건"]
        return " | ".join(parts)
    if args.odd:
        print(f"결과: 모양이 애매한 품목 {len(odd)}개 (T&C이력 파일: {path.name})")
        for item in odd:
            print(show(item))
        return 0
    count = args.count if args.count and args.count > 0 else BATCH
    batch = todo[:count]
    print(f"결과: 공장코드를 찾을 품목 {len(todo)}개 · 이번 {len(batch)}개 (T&C이력 파일: {path.name})")
    print(f"빠진 것: 공장코드표에 있음 {known}개 · 못 찾음으로 기록 {skipped}개 · "
          f"모양이 애매함 {len(odd)}개(factory-history --odd 로 봄)")
    for item in batch:
        print(show(item))
    return 0


def _factory_add(repo: Path, args, now: datetime) -> int:
    from workroom import excel_out
    from workroom.config import ACCUM_DIR, KEYIN_OUT
    from workroom.factory_codes import add_codes, parse_factory_entry
    from workroom.keyin import fill_factory, read_keyin
    from workroom.markup import item_code
    from workroom.po_ledger import ACCUM_FILE, ledger_path, read_ledger, update_ledger
    data = data_folder(repo)
    entries = [parse_factory_entry(text) for text in args.entries]
    keys = {item_code(customer) for customer, _, _ in entries}
    factory_path = data / FACTORY_FILE
    before = load_factory(factory_path)       # 고쳐야 할 표면 여기서 멈춘다
    # ① 고칠 파일이 하나라도 엑셀에 열려 있으면 아무것도 바꾸지 않는다
    will_change: list[Path] = []
    spec_keys = {item_code(customer) for customer, _, spec in entries if spec}   # 사양 칸만 빈 줄도 채운다(검증2 P4 · E2)
    if any(key not in before or (key in spec_keys and not before[key].spec) for key in keys):
        will_change.append(factory_path)

    def touched(row) -> bool:
        key = item_code(row.part)
        return key in keys and (not row.factory or (key in spec_keys and not str(row.spec or "").strip()))
    keyin_files = []
    keyin_dir = data / KEYIN_OUT
    for path in sorted(keyin_dir.glob("키인_*.xlsx")) if keyin_dir.is_dir() else []:
        try:
            rows = read_keyin(path).rows
        except Exception:
            continue                           # 읽을 수 없는 키인 파일은 건드리지 않는다
        if any(touched(row) for row in rows):
            keyin_files.append(path)
    will_change += keyin_files
    ledger_file = ledger_path(data)
    if ledger_file.exists() and any(touched(row) for row in read_ledger(data)):
        will_change.append(ledger_file)
    # 넣은 뒤 표 전체로 빈 사양 칸을 채울 곳(tp.fill_blank_specs 와 같은 계산, 검증2 E3)
    from dataclasses import replace as _replace
    from workroom.factory_codes import FactoryCode
    from workroom.tp import spec_fill_targets
    after = dict(before)
    for customer, factory, spec in entries:
        key = item_code(customer)
        if key not in after:
            after[key] = FactoryCode(customer, factory, spec)
        elif spec and not after[key].spec and "".join(after[key].factory.split()).upper() == "".join(factory.split()).upper():
            after[key] = _replace(after[key], spec=spec)
    ledger_needs, spec_keyins = spec_fill_targets(data, after)
    will_change += [path for path in ([ledger_file] if ledger_needs else []) + spec_keyins if path not in will_change]
    locked = [path.name for path in will_change if excel_out.is_locked(path)]
    if locked:
        print("엑셀에 열려 있는 파일이 있어 아무것도 바꾸지 않았습니다: " + ", ".join(locked) + ". 닫고 다시 하세요")
        return 1
    # ② 공장코드표
    report = add_codes(factory_path, entries, args.source, now, data / "백업")
    table = load_factory(factory_path)
    shown = {customer: (factory + (f" / {spec}" if spec else "")) for customer, factory, spec in entries}
    if report.added:
        print(f"넣음 {len(report.added)}개: " + ", ".join(f"{c} ({shown[c]})" for c in report.added))
        print(f"백업: 백업\\{report.backup.name}" if report.backup else "백업: 없음(새로 만든 표)")
        print("넣은 줄의 확인 칸에 표시를 남겼습니다. 값이 맞으면 공장코드표에서 그 칸을 지우세요")
    else:
        print("새로 넣은 품목이 없습니다")
    if report.filled:
        print("공장코드표의 빈 사양 코드를 채움: " + ", ".join(f"{c} ({shown[c]})" for c in report.filled))
    if report.same:
        print("이미 있어 그대로 둠: " + ", ".join(report.same))
    if report.different:
        print("이미 있는데 값이 다릅니다. 바꾸지 않았습니다: " + ", ".join(report.different)
              + f". 표의 값이 틀렸으면 {FACTORY_FILE} 를 엑셀에서 직접 고치세요")
    # ③ 키인 파일
    fixed = []
    for path in keyin_files:
        parts = fill_factory(path, table, data / "백업", now)
        if parts:
            fixed.append(f"{path.name} ({', '.join(parts)})")
    if fixed:
        print("키인 파일을 고쳤습니다: " + ", ".join(fixed))
    # ④ PO누적
    if ledger_file in will_change:
        from workroom.factory_codes import factory_for
        count = 0

        def fill(rows):
            nonlocal count
            for row in rows:
                found = factory_for(table, row.part) if not row.factory else None
                if found is not None:
                    row.factory, row.spec = found.factory, found.spec
                    count += 1
            return rows

        update_ledger(data, now, fill)
        print(f"{ACCUM_FILE}: {count}줄의 공장코드 · 사양 코드를 채웠습니다")
    # ④-2 고객 PO 에 「품목-품목코드」로 적혀 온 품목(Item): 공장코드를 나중에 넣은 줄에도 적는다(PO누적에 적힌 글에서)
    try:
        from workroom.factory_codes import note_items
        from workroom.items import known_items       # PO누적의 글 + 정리한 PO 의 읽어 둔 내용(품명 칸)
        pairs = [(item, part) for item, part in known_items(data) if item_code(part) in keys]
        written: list[str] = []
        for line in note_items(factory_path, pairs, now, data / "백업", written):
            print(f"알림: {line}")
        if written:
            print(f"{FACTORY_FILE} 의 Item 칸에 품목을 적었습니다: {', '.join(written)}")
    except Exception:       # Item 칸은 덤이다. 못 적어도 공장코드 넣기는 끝난 것이다
        pass
    # ⑤ 사양 칸만 빈 줄을 채우고, 그래서 이제 맞는 기다리던 TP 를 넣는다(검증2 P4 — 다시 처리 없이, T&C 는 그대로)
    from workroom.tp import refresh_and_retry
    for line in refresh_and_retry(data, now):
        print(line)
    return 0


def _already_read(target: Path, p) -> bool:
    """한 번도 정리하지 않은 PO 인데 추출 JSON 이 이미 있고 쓸 수 있는가(「새 PO 로 CIDN 만들어 줘」 때 읽어 둔 것 — 다시 읽지 않아도 된다).
    확인필요 · 다시 처리 등으로 다시 나온 PO 는 늘 False(처음부터 다시 읽는다)."""
    from workroom.extraction import ExtractionError, Unreadable, load_extraction
    if p.previous or not Path(target).is_file():
        return False
    try:
        ex = load_extraction(target)
    except ExtractionError:
        return False
    return not isinstance(ex, Unreadable) and ex.fingerprint == p.fingerprint


def _run(args) -> int:
    repo = Path(args.repo)
    now = datetime.now().replace(microsecond=0)
    if args.command == "init":
        from workroom.init_data import init_workroom
        print(init_workroom(repo, Path(args.data)))
        return 0
    if args.command == "pending":
        from workroom.config import PO_IN
        from workroom.locks import open_files_line
        from workroom.records import clean_reading, old_inbox_pdfs, pending, prepare_reading
        data = data_folder(repo)
        clean_reading(data)                  # po-copy 로 다시 만든 사본 등, 정리된 PO 의 읽기용 사본은 지운다
        if (line := open_files_line(data, "po")):
            print(line)
        rows = []
        for p in pending(data, now.date()):
            copy, target = prepare_reading(data, p.path, p.fingerprint)   # 읽기 쉬운 이름의 사본과 추출 JSON 자리
            rows.append({"파일": str(p.path), "원본파일": p.path.name, "지문": p.fingerprint, "이전상태": p.previous,
                         "읽을파일": str(copy), "추출파일": str(target), "읽은내용있음": _already_read(target, p)})
        items = rows
        print(json.dumps(rows, ensure_ascii=False, indent=1))
        if not (data / PO_IN).is_dir():
            print(f"알림: {PO_IN} 폴더가 없습니다. init 을 다시 실행하세요")
        old = old_inbox_pdfs(data)
        if old:
            print(f"알림: 옛 입력 폴더에 PDF {len(old)}개가 있습니다. PO입력 으로 옮겨 주세요")
        print(f"대기 {len(items)}건")
        return 0
    if args.command == "process":
        from workroom.flow import run_one
        flow = run_one(repo, Path(args.extraction), now)
        outcome = flow.outcome
        print(f"결과: {outcome.status}")
        if outcome.po_no:
            print(f"PO번호: {outcome.po_no}")
        for reason in outcome.reasons:
            print(f"사유: {reason}")
        for note in outcome.notes:
            print(f"알림: {note}")
        if outcome.files:
            print("만든 파일: " + ", ".join(p.name for p in outcome.files))
        if outcome.status == "확인필요":
            print("알림: 고칠 수 없는 PO(고객에게 수정본을 받기로 함 · 손으로 처리함)는 "
                  "po-hold <원본파일|PO번호> --note 이유 로 따로 두면 날마다 다시 읽지 않습니다")
        return 0
    if args.command in ("po-copy", "po-hold"):
        from workroom.records import RecordError, read_copy, set_aside
        data = data_folder(repo)
        try:
            if args.command == "po-copy":
                copy, target, row = read_copy(data, args.po_no)
                print(f"읽을파일: {copy}")
                if target.exists():
                    print(f"추출파일: {target}")
                print(f"원본파일: {row.get('원본파일', '')} (PO번호 {row.get('PO번호', '')} · {row.get('상태', '')}). "
                      "원본은 그대로이고 이 사본은 다음 PO 정리 때 지웁니다")
            else:
                print(set_aside(data, args.key, args.note, now, args.undo))
        except RecordError as e:
            print(str(e))
            return 1
        except PermissionError:
            print("처리기록.csv 가 엑셀에 열려 있어 기록하지 못했습니다. 닫고 다시 하세요")
            return 1
        return 0
    if args.command == "tp-pending":
        from workroom.config import TP_IN
        from workroom.records import prepare_reading
        from workroom.locks import open_files_line
        from workroom.tp import pending_tps
        data = data_folder(repo)
        if (line := open_files_line(data, "tp")):
            print(line)
        from workroom.tp import refresh_and_retry
        for line in refresh_and_retry(data, now):    # 사양 코드가 생겨 이제 맞는 기다리던 TP 는 여기서 넣는다(검증2 P4)
            print(line)
        rows = []
        for p in pending_tps(data):
            copy, target = prepare_reading(data, p.path, p.fingerprint)
            rows.append({"파일": str(p.path), "원본파일": p.path.name, "지문": p.fingerprint, "이전상태": p.previous,
                         "읽을파일": str(copy), "추출파일": str(target)})
        print(json.dumps(rows, ensure_ascii=False, indent=1))
        if not (data / TP_IN).is_dir():
            print(f"알림: {TP_IN} 폴더가 없습니다. init 을 다시 실행하세요")
        print(f"대기 {len(rows)}건")
        return 0
    if args.command == "tp-apply":
        from workroom.records import drop_reading
        from workroom.tp import USED, apply_tp, fill_blank_specs, retry_waiting
        data = data_folder(repo)
        filled, spec_notes = fill_blank_specs(data, now)       # 공장코드표에 생긴 사양 코드를 먼저 PO누적에(검증2 P4)
        outcome = apply_tp(data, Path(args.extraction), now, args.allow_expired)
        print(f"결과: {outcome.state}")
        if outcome.q_no:
            print(f"Q 번호: {outcome.q_no}")
        if outcome.po_no:
            print(f"PO번호: {outcome.po_no}")
        if outcome.state == USED:
            print(f"키인 파일: {outcome.keyin} (PO누적의 TP 칸에도 {outcome.q_no} 를 넣었습니다. 이전 판은 백업 폴더)")
            print(f"근거: {outcome.reason}")
        elif outcome.reason:
            print(f"사유: {outcome.reason}")
        for note in outcome.notes or []:
            print(f"알림: {note}")
        if filled:
            print(f"알림: 사양 코드를 공장코드표에서 채웠습니다: {', '.join(filled)}")
        for note in spec_notes:
            print(f"알림: {note}")
        for line in retry_waiting(data, now, skip=outcome.fingerprint):
            print(line)
        if outcome.waiting is not None:
            print("TP 가 아직 없는 PO: " + (", ".join(outcome.waiting) if outcome.waiting else "없음"))
        if outcome.fingerprint:
            drop_reading(data, outcome.fingerprint)      # 다 쓴 읽기용 PDF 사본(추출 JSON 은 남긴다)
        return 0
    if args.command == "factory-pending":
        from workroom.config import FACTORY_IN
        from workroom.factory_docs import pending_factory
        from workroom.locks import open_files_line
        from workroom.records import prepare_reading
        data = data_folder(repo)
        if (line := open_files_line(data, "factory")):
            print(line)
        rows = []
        for p in pending_factory(data):
            copy, target = prepare_reading(data, p.path, p.fingerprint)
            rows.append({"파일": str(p.path), "원본파일": p.path.name, "지문": p.fingerprint, "이전상태": p.previous,
                         "읽을파일": str(copy), "추출파일": str(target)})
        print(json.dumps(rows, ensure_ascii=False, indent=1))
        if not (data / FACTORY_IN).is_dir():
            print(f"알림: {FACTORY_IN} 폴더가 없습니다. init 을 다시 실행하세요")
        print(f"대기 {len(rows)}건")
        return 0
    if args.command == "factory-apply":
        from workroom.factory_docs import apply_factory
        picks: dict[str, int] = {}
        for text in args.pair:
            code, sep, line = text.rpartition("=")
            if not sep or not code.strip() or not line.strip().isdigit():
                print(f"--pair 는 공장품목코드=줄번호 모양이어야 합니다: '{text}'")
                return 1
            picks[code.strip()] = int(line.strip())
        result = apply_factory(repo, [Path(p) for p in args.extractions], now, chosen=args.po.strip(), match=args.match,
                               picks=picks)
        print(f"결과: {result.state}")
        for made in result.made:
            print(f"PO번호: {made.po_no}")
            if made.pl_only:
                print(f"고객 PL: {made.pl_xlsx}, {made.pl_pdf} ({made.round_no}회차 CI · DN 의 PL, CI · DN · 남은 수량은 그대로)")
                continue
            print(f"만든 파일: {made.xlsx}, {made.pdf} ({made.round_no}회차)")
            if made.pl_xlsx:
                print(f"고객 PL: {made.pl_xlsx}, {made.pl_pdf}")
            if made.left:
                print("남은 수량: " + ", ".join(f"{part} {format(qty, 'f')}" for part, qty in made.left.items()))
            else:
                print("남은 수량: 없음(출하 완료)")
            for note in made.notes:
                print(f"알림: {note}")
        for what, reason in result.checks:
            print(f"확인필요: {what} — {reason}")
        for proposal in result.proposals:
            about = " · ".join(part for part in (f"공장 PO 번호 {proposal.factory_order}" if proposal.factory_order else "",
                                                 f"공장 주문일 {proposal.order_date}" if proposal.order_date else "") if part)
            print(f"제안: 공장 번호 {proposal.numbers}" + (f" ({about})" if about else "")
                  + f" — 공장코드표에 없는 품목 {len(proposal.codes)}가지")
            if not proposal.candidates:
                print("  후보 없음: 품목 수 · 수량 · 날짜가 모두 맞는 PO 가 없습니다")
            for number, one in enumerate(proposal.candidates, start=1):
                print(f"  후보 {number}: PO {one.po_no} | 발주일 {str(one.po_date)[:10] if one.po_date else '모름'} | {' · '.join(one.why)}")
                for pair in one.pairs:
                    print(f"    짝: {pair.code} | 수량 {format(pair.qty, 'f')} | {pair.line}번 {pair.part} | 남은 수량 "
                          f"{format(pair.left, 'f')} | {pair.how}"
                          + (f" · {pair.where}에는 {pair.old} — 이 PO 에만 {pair.code} 로 적습니다" if pair.old else ""))
                if one.problem:
                    print(f"    줄을 정해야 함: {one.problem}")
                    print(f"    사용자가 줄을 정하면: 같은 추출 파일들 + --po \"{one.po_no}\" --match --pair 공장품목코드=줄번호 …")
                else:
                    print(f"    사용자가 확인하면: 같은 추출 파일들 + --po \"{one.po_no}\" --match")
        for name in result.skipped:
            print(f"건너뜀: {name} (이미 만든 서류)")
        for note in result.notes:
            print(f"알림: {note}")
        return 0
    if args.command == "factory-done":
        from workroom.factory_docs import HAND, mark_by_hand
        done, skipped = mark_by_hand(repo, [Path(p) for p in args.paths], now, args.note.strip())
        print(f"결과: {HAND} {len(done)}건")
        for name in done:
            print(f"기록: {name} — 다시 넣어도 고객 CI · DN 을 또 만들지 않습니다")
        for text in skipped:
            print(f"건너뜀: {text}")
        return 0
    if args.command == "ledger-sync":
        from workroom.po_ledger import ACCUM_FILE, resync_po
        rows = resync_po(data_folder(repo), now, args.po_no)
        if not rows:
            print(f"결과: 바꾼 것 없음 — {ACCUM_FILE} 에 PO {args.po_no} 의 줄이 없습니다")
            return 0
        print(f"결과: {ACCUM_FILE} 의 PO {args.po_no} {len(rows)}줄을 출하기록대로 맞췄습니다(이전 판: 백업 폴더)")
        for row in rows:
            print(f"  {row.part}: 출하 {format(row.shipped, 'f')} · 남은 {format(row.left, 'f')} · {row.status}")
        return 0
    if args.command == "reprocess":
        from workroom.process import reprocess
        print(reprocess(repo, args.po_no, now))
        return 0
    if args.command == "check-markup":
        table = load_markup(data_folder(repo) / MARKUP_FILE)
        print(f"마크업표 정상: 파트 {len(table)}개")
        return 0
    if args.command == "check-factory":
        from collections import Counter
        from workroom.factory_codes import unconfirmed_rows
        table = load_factory(data_folder(repo) / FACTORY_FILE)
        print(f"공장코드표 정상: 품목 {len(table)}개")
        loose = unconfirmed_rows(data_folder(repo) / FACTORY_FILE)
        if loose:
            groups = Counter((source or "출처 없음", day or "날짜 없음") for _, _, source, day in loose)
            print(f"확인 필요로 남은 줄 {len(loose)}개(자동으로 넣은 뒤 사람이 아직 확인하지 않은 줄): "
                  + ", ".join(f"{source} · {day} · {n}줄" for (source, day), n in groups.items()))
            shown = ", ".join(f"{customer} → {factory}" for customer, factory, _, _ in loose[:10])
            print("  " + shown + (f" 외 {len(loose) - 10}개" if len(loose) > 10 else ""))
            print("  회사 시스템의 값과 같은지 확인한 줄은 엑셀에서 「확인」 칸의 글을 지우세요. 시험용으로 넣은 값이면 그 줄을 지우세요.")
        from workroom.factory_codes import droppable_rows, keeps_old_shape
        why = keeps_old_shape(data_folder(repo) / FACTORY_FILE)
        if why:         # 엑셀 기능이 있는 옛 모양 표: 칸을 끼워 넣으면 어긋나므로 모양을 바꾸지 않는다(읽고 쓰는 데는 문제없다)
            print(f"알림: {FACTORY_FILE} 에 {' · '.join(why)}이(가) 있어 표의 모양(머리글 · 칸 자리)은 그대로 두었습니다. Item · Factory Item "
                  "칸은 넣지 않습니다. 읽고 쓰는 데는 문제없습니다")
        fake = droppable_rows(data_folder(repo) / FACTORY_FILE)
        if fake:        # 출처가 캡처이고 아직 확인하지 않은 줄: 시험 때 넣은 가짜 값이면 지운다(사용자가 고른 것만 · factory-drop)
            print(f"지울 수 있는 줄 {len(fake)}개(출처가 「캡처」이고 아직 확인하지 않은 줄 — 시험용 가짜 값이면 지우세요. 진짜 값이면 "
                  "엑셀에서 「확인」 칸의 글을 지우세요):")
            for customer, factory, _, day in fake:
                print(f"  {customer} | {factory} | {day or '날짜 없음'}")
        from workroom.factory_codes import factory_for
        from workroom.po_ledger import read_ledger
        squash = lambda text: "".join(str(text or "").split()).upper()     # noqa: E731
        differ = [(row, factory_for(table, row.part)) for row in read_ledger(data_folder(repo))
                  if squash(row.factory) and factory_for(table, row.part) is not None
                  and squash(factory_for(table, row.part).factory) != squash(row.factory)]
        if differ:      # 설계 25.11: 공장 서류에 표와 다른 코드가 와서 그 PO 에만 적은 줄. 고치라는 뜻이 아니라 알리는 것
            print(f"PO누적의 공장 코드가 공장코드표와 다른 줄 {len(differ)}개(공장 서류에 표와 다른 코드가 온 주문 — 고칠 것은 없습니다. "
                  "이런 줄이 쌓이면 대표에게 알려 주세요):")
            for row, listed in differ[:20]:
                print(f"  PO {row.po_no} | {row.part} | 표 {listed.factory} | PO누적 {row.factory}")
            if len(differ) > 20:
                print(f"  외 {len(differ) - 20}줄")
        return 0
    if args.command == "factory-items":
        from workroom.factory_codes import keeps_old_shape, note_items
        from workroom.items import known_items
        data = data_folder(repo)
        load_factory(data / FACTORY_FILE)          # 고쳐야 할 표면 여기서 멈춘다
        written: list[str] = []
        told = note_items(data / FACTORY_FILE, known_items(data), now, data / "백업", written)
        if written:
            print(f"결과: {len(written)}줄의 Item 칸을 채웠습니다")
            print("  " + ", ".join(written))
            print(f"지금까지 정리한 PO 에 적힌 품목입니다. 고치기 전 표는 백업 폴더에 있습니다({FACTORY_FILE})")
        elif any("열려" in line or "쓰지 못했습니다" in line for line in told):
            print("결과: Item 칸을 채우지 못했습니다")
        else:
            print("결과: 채울 Item 칸이 없습니다")
        for line in told:
            print(f"알림: {line}")
        why = keeps_old_shape(data / FACTORY_FILE)
        if why:
            print(f"알림: {FACTORY_FILE} 에 {' · '.join(why)}이(가) 있어 표의 모양은 그대로 두었습니다. 그런 표에는 Item 칸을 넣지 않습니다")
        return 1 if (not written and any("열려" in line or "쓰지 못했습니다" in line for line in told)) else 0
    if args.command == "factory-drop":
        from workroom.factory_codes import drop_codes
        from workroom.markup import item_code
        from workroom.po_ledger import read_ledger
        data = data_folder(repo)
        gone = drop_codes(data / FACTORY_FILE, args.codes, now, data / "백업")
        print(f"결과: {len(gone)}줄을 지웠습니다")
        flat = lambda text: "".join(str(text or "").split()).upper()     # noqa: E731
        try:
            ledger = read_ledger(data)
        except LedgerError:
            ledger = []
        used = False
        for customer, factory in gone:
            pos = list(dict.fromkeys(row.po_no for row in ledger
                                     if item_code(row.part) == item_code(customer) and flat(row.factory) == flat(factory)))
            print(f"  {customer} | {factory}" + (f" — PO누적 · 키인 파일에 이 공장코드가 적힌 PO: {', '.join(pos)}" if pos else ""))
            used = used or bool(pos)
        print(f"지우기 전 표는 백업 폴더에 있습니다({FACTORY_FILE})")
        if used:
            print("알림: PO누적 · 키인 파일의 그 칸은 지우지 않았습니다. 그 PO 의 공장코드가 틀렸으면 「PO번호 ○○ 다시 처리해 줘」 뒤 "
                  "「PO 정리해 줘」로 다시 만드세요(출하 서류가 있는 PO 는 먼저 취소해야 합니다)")
        return 0
    if args.command == "markup-add":
        from workroom.markup import add_parts, parse_entry
        data = data_folder(repo)
        entries = [parse_entry(text) for text in args.entries]
        rates = {part: rate for part, rate, _ in entries}
        note = f"자동 입력({args.source}) {now:%Y-%m-%d}, 확인 필요"
        report = add_parts(data / MARKUP_FILE, entries, note, now, data / "백업")
        show = lambda part: f"{part} ({format(rates[part], 'f')}%)"
        if report.added:
            print(f"마크업표에 {len(report.added)}개를 넣었습니다: " + ", ".join(show(p) for p in report.added))
            print(f"백업: 백업\\{report.backup.name}")
            print("넣은 줄의 확인 칸에 표시를 남겼습니다. 값이 맞으면 마크업표에서 그 칸을 지우세요")
        else:
            print("새로 넣은 품목이 없습니다")
        if report.no_category:
            print("알림: FS Category 없이 넣었습니다: " + ", ".join(report.no_category)
                  + ". 분류를 알게 되면 마크업표에서 채우세요")
        if report.new_category:
            print("알림: 처음 보는 분류(오타?): " + ", ".join(report.new_category)
                  + ". 맞는 새 분류면 그대로 두고, 오타면 마크업표에서 고치세요")
        if report.same:
            print("이미 있어 그대로 둠: " + ", ".join(report.same))
        if report.different:
            print("이미 있는데 값이 다릅니다. 바꾸지 않았습니다: " + ", ".join(report.different)
                  + ". 표의 값이 틀렸으면 마크업표를 엑셀에서 직접 고치세요")
        return 0
    if args.command == "factory-add":
        return _factory_add(repo, args, now)
    if args.command == "cidn":
        from workroom.cidn import make_cidn
        from workroom.numbers import AmountError, parse_amount
        from workroom.cidn import shipped_so_far
        from workroom.markup import item_code
        quantities = None
        if args.qty is not None:
            quantities = {}
            seen: dict[str, str] = {}
            for item in args.qty:
                code, sep, qty = item.rpartition("=")
                code = code.strip()
                if sep and code and item_code(code) in seen:   # 앞 값을 조용히 버리지 않는다(검증2 M9)
                    print(f"품목코드 {seen[item_code(code)]} 를 두 번 적었습니다('{item}'). 한 품목은 한 번만 적어 주세요"
                          "(아무것도 만들지 않았습니다)")
                    return 1
                try:
                    quantities[code] = parse_amount(qty) if sep and code else None
                except AmountError:
                    quantities[code] = None
                if quantities[code] is None:
                    print(f"수량은 품목코드=수량 모양으로 적어야 합니다(예: --qty 01234567=6): '{item}'")
                    return 1
                seen[item_code(code)] = code
        rounds_before = shipped_so_far(data_folder(repo), args.po_no)[1]
        result = make_cidn(repo, args.po_no, quantities, now)
        plan = result.plan
        if result.round_no <= rounds_before:   # 새 회차가 아니라 앞 실행이 중간에 멈춘 회차를 마무리했다
            print(f"멈췄던 {result.round_no}회차를 마저 만들었습니다: {result.xlsx.name}, {result.pdf.name} ({result.round_no}회차) — 새 회차는 만들지 않았습니다")
        else:
            print(f"CI · DN 을 만들었습니다: {result.xlsx.name}, {result.pdf.name} ({result.round_no}회차)")
        print(f"품목 {len(plan.lines)}줄 · 공급가액 {_money(plan.subtotal)} · 부가세 {_money(plan.vat)} · 합계 {_money(plan.total)}")
        for line in plan.lines:
            print(f"  {line.part} × {format(line.qty, 'f')}")
        for note in result.notes:
            print(f"알림: {note}")
        return 0
    if args.command == "tc-fill":
        from workroom.config import load_settings, with_old_copy
        from workroom.process import RUN_LOG, _append_text, _stamp, output_paths
        from workroom.tc_block import fill_refs
        data = data_folder(repo)
        settings = load_settings(data)
        tc_file = output_paths(data, settings, args.po_no)[4]
        if not tc_file.exists() and len(with_old_copy(tc_file, data)) > 1:
            tc_file = with_old_copy(tc_file, data)[1]   # 옛 출력 폴더에 만든 T&C 묶음
        report = fill_refs(tc_file, settings.tc.sheet, args.eopf, args.osc, args.sales, args.replace,
                           backup_dir=data / "백업", now=now)
        if report.written:
            print(f"{tc_file.name} 에 넣었습니다: " + ", ".join(f"{k}={v}" for k, v in report.written.items()))
            if report.replaced:
                print("바꾸기 전 값: " + ", ".join(f"{k}={v}" for k, v in report.replaced.items())
                      + (f" (바꾸기 전 사본: 백업\\{report.backup.name})" if report.backup else ""))
            _append_text(data / RUN_LOG, f"{_stamp(now)} T&C칸 {args.po_no} " + " ".join(report.written))
        else:
            print(f"{tc_file.name}: 새로 넣은 칸이 없습니다")
        if report.kept:
            print("이미 다른 값이 있어 바꾸지 않았습니다: " + ", ".join(f"{k}(지금 값 {v})" for k, v in report.kept.items())
                  + ". 바꾸려면 같은 명령 끝에 --replace 를 붙이세요")
        return 0
    if args.command == "po-cidn-pending":
        from workroom import po_cidn
        from workroom.locks import open_files_line
        if (line := open_files_line(data_folder(repo), "po-cidn")):
            print(line)
        rows = po_cidn.pending(data_folder(repo))
        print(json.dumps(rows, ensure_ascii=False, indent=1))
        print(f"대기 {len(rows)}건")
        return 0
    if args.command == "po-cidn":
        from workroom.po_cidn import make as po_cidn_make
        outcome = po_cidn_make(repo, Path(args.extraction), now, again=args.again)
        print(f"결과: {outcome.status}")
        if outcome.po_no:
            print(f"PO번호: {outcome.po_no}")
        for line in outcome.lines:
            print(line)
        return 0
    if args.command == "po-cidn-cancel":
        from workroom.po_cidn import cancel as po_cidn_cancel
        print(po_cidn_cancel(repo, args.po_no, now))
        return 0
    if args.command == "cidn-cancel":
        from workroom.cidn import cancel_last_cidn
        print(cancel_last_cidn(repo, args.po_no, now))
        return 0
    if args.command == "customer-address":
        from workroom.customers import CUSTOMER_FILE, find_address, similar_name
        data = data_folder(repo)
        similar = similar_name(data / CUSTOMER_FILE, args.customer)
        if similar is not None and not similar.line1:    # 주소 없는 「비슷한 이름」 줄도 그냥 「주소 없음」이라 하지 않는다(E3 남은 것)
            print(f"비슷한 이름: 약칭 {similar.short}" + (f" · 영문 상호 {similar.name}" if similar.name else "")
                  + f"(주소 없음) — 고객표의 글자 '{similar.keyword}'에 일부만 맞습니다(다른 회사일 수 있음). "
                  f"같은 회사면 customer-link \"{similar.short}\" \"{args.customer}\", 아니면 새 고객(영어 이름을 정해 고객영문약칭 칸에)")
            return 0
        found = find_address(data / CUSTOMER_FILE, args.customer)
        if found is not None and found.similar:     # 짧은 글자에만 맞은 다른 회사일 수 있다 — 쓰기 전에 사용자에게 확인
            print("비슷한 이름: " + " / ".join(part for part in (found.name, found.line1, found.line2) if part)
                  + f" — 고객표의 글자 '{found.keyword}'(약칭 {found.short})에 일부만 맞습니다. 같은 회사인지 사용자에게 확인하세요. "
                  f"같은 회사면 customer-link \"{found.short}\" \"{args.customer}\", 다른 회사면 새 고객(영어 이름을 정해 고객영문약칭 칸에)")
            return 0
        if found is not None:
            print("주소 있음: " + " / ".join(part for part in (found.name, found.line1, found.line2) if part))
            return 0
        print("주소 없음")
        return 0
    if args.command == "factory-missing":
        return _factory_missing(repo)
    if args.command == "factory-history":
        return _factory_history(repo, args)
    if args.command == "factory-notfound":
        from workroom.factory_history import NotFoundError, add_notfound
        try:
            lines = add_notfound(data_folder(repo), args.codes, args.reason, now)
        except NotFoundError as e:
            print(f"결과: 기록하지 않았습니다. {e}")
            return 1
        print("결과: 기록함")
        for text in lines:
            print(text)
        return 0
    if args.command == "mail-take":
        from workroom.mail.parse import KST
        from workroom.mail.settings import MailSettingsError, ensure_mail_folders, load_mail_settings
        from workroom.mail.take import related_of, take_inbox
        data = data_folder(repo)
        ensure_mail_folders(data)
        try:            # 설정이 깨져 있어도 가져오기는 하고, 가져온 메일 ID 는 꼭 찍는다
            settings_problem = load_mail_settings(data).warnings
        except MailSettingsError as e:
            settings_problem = [str(e)]
        r = take_inbox(data, datetime.now(KST))
        if r.mail_ids:
            print(f"결과: 가져옴 {len(r.mail_ids)}통(새 {r.new} · 이미 있던 {r.already})")
        elif r.unreadable:
            print(f"결과: 가져온 메일 없음 · 읽지 못한 파일 {len(r.unreadable)}개")
        else:
            print("결과: 메일입력에 메일이 없습니다")
        out = {"메일": r.mail_ids, "읽지못함": [f"{n}: {why}" for n, why in r.unreadable], "못옮김": r.unmovable}
        try:
            out["관련"] = related_of(data, r.mail_ids)    # 같은 대화 · 같은 PO 의 예전 메일
        except MailSettingsError as e:
            out["관련"] = []
            settings_problem = settings_problem or [str(e)]
        if settings_problem:
            out["설정경고"] = settings_problem
        print(json.dumps(out, ensure_ascii=False))
        return 0
    if args.command == "mail-read":
        from workroom.mail import desk
        from workroom.mail.settings import ensure_inbox
        from workroom.mail.show import print_mails
        data = data_folder(repo)
        ensure_inbox(data, settings=False)
        if args.list:
            for line in desk.list_lines(data, desk.now_kst()):
                print(line)
            return 0
        root, ids, names, bad, same = desk.unpack_for_reading(data, args.files, args.with_, desk.now_kst())
        for name, why in bad:
            print(f"읽지 못한 파일: {name} — {why}")
        for name in same:
            print(f"같은 메일로 보고 건너뜀: {name} — 다른 메일이면 그 파일 이름을 정해 따로 읽으세요")
        return print_mails(root, data, ids, now.date(), args.full, sources=names)
    if args.command == "mail-away":
        from workroom.mail import desk
        from workroom.mail.settings import ensure_inbox
        data = data_folder(repo)
        ensure_inbox(data, settings=False)
        done = desk.put_away(data, args.files, desk.now_kst())
        moved = done["옮김"]
        print(f"결과: 옮김 {len(moved)}통(가져온메일 폴더로)" + (f" — {', '.join(moved)}" if moved else ""))
        if done["못옮김"]:
            print(f"못 옮김(다른 프로그램이 열고 있음): {', '.join(done['못옮김'])} — 닫은 뒤 다시 말씀해 주세요")
        if done["읽지못함"]:
            print(f"읽지 못해 메일입력에 그대로 둔 파일: {', '.join(done['읽지못함'])}")
        if done["같은메일"]:
            print(f"같은 메일로 보여 읽지 않은 파일은 메일입력에 그대로 두었습니다: {', '.join(done['같은메일'])} — "
                  "다른 메일이면 그 파일 이름을 정해 따로 읽으세요")
        if done["임시남음"]:
            print("임시 폴더를 다 지우지 못했습니다(꺼내 둔 첨부가 다른 프로그램에 열려 있음). 그 첨부를 닫으면 다음에 메일을 읽을 때 지워집니다")
        return 0
    if args.command == "mail-clear":
        from workroom.mail import desk
        from workroom.mail.settings import require_data_folder
        data = data_folder(repo)
        require_data_folder(data)
        for line in desk.clear_old(data, args.yes):
            print(line)
        return 0
    if args.command == "mail-company":
        from workroom.mail.settings import _clean_domain, add_company_detail, ensure_inbox
        data = data_folder(repo)
        ensure_inbox(data)
        changed, owner = add_company_detail(data, args.name, args.domain, factory=args.factory)
        if owner != args.name.strip():      # 그 도메인은 이미 다른 이름으로 기억된 회사
            where = f"도메인 {_clean_domain(args.domain)} 는 이미 「{owner}」 로 기억되어 있습니다"
            print(f"{where}. 「{owner}」 를 공장으로 기억했습니다" if changed else f"이미 있습니다({where})")
        else:
            print("기억했습니다" if changed else "이미 있습니다")
        return 0
    if args.command in ("mail-me", "mail-domain"):
        from workroom.mail.settings import add_company_domain, add_my_address, ensure_inbox
        data = data_folder(repo)
        ensure_inbox(data)
        added = add_my_address(data, args.address) if args.command == "mail-me" else add_company_domain(data, args.domain)
        print("기억했습니다" if added else "이미 있습니다")
        return 0
    if args.command == "mail-note":
        from workroom.mail.issue import IssueWriteError, check_issue, printable, save_issue
        from workroom.mail.parse import KST
        from workroom.mail.settings import ensure_mail_folders
        data = data_folder(repo)
        ensure_mail_folders(data)
        try:
            note = json.loads(Path(args.file).read_text(encoding="utf-8-sig"))
        except OSError as e:
            print(f"결과: 저장하지 않음\n파일을 읽지 못했습니다: {e}")
            return 1
        except RecursionError:
            print("결과: 저장하지 않음\nJSON 이 너무 깊게 겹쳐 있어 읽지 못했습니다")
            return 1
        except ValueError as e:
            print(f"결과: 저장하지 않음\nJSON 모양이 아닙니다: {e}")
            return 1
        problems = check_issue(data, note)
        if problems:
            print("결과: 저장하지 않음")
            for line in problems:
                print(printable(line))
            return 1
        try:
            saved = save_issue(data, note, datetime.now(KST))
        except IssueWriteError as e:   # 파일에 쓸 수 없는 글자
            print(f"결과: 저장하지 않음\n{e}")
            return 1
        except OSError as e:      # 다른 프로그램이 이슈 파일을 잡고 있음 · 권한 없음 등
            print(f"결과: 저장하지 않음\n이슈 메모를 쓰지 못했습니다(지금 판은 그대로): {e}")
            return 1
        print(f"결과: 저장함 이슈\\{saved.name}")
        return 0
    if args.command == "mail-done":
        from workroom.mail.issue import IssueWriteError, mark_done
        from workroom.mail.parse import KST
        from workroom.mail.settings import ensure_mail_folders
        data = data_folder(repo)
        ensure_mail_folders(data)
        try:
            _, done, already = mark_done(data, args.issue_id, args.numbers, datetime.now(KST))
        except IssueWriteError as e:   # 손으로 고친 메모에 파일에 쓸 수 없는 글자
            print(f"결과: 저장하지 않음\n{e}")
            return 1
        except OSError as e:
            print(f"결과: 저장하지 않음\n이슈 메모를 쓰지 못했습니다(지금 판은 그대로): {e}")
            return 1
        if done:
            print(f"결과: 끝남으로 표시함 {args.issue_id} {' · '.join(done)}")
        else:
            print(f"결과: 바꾼 것 없음 {args.issue_id}")
        if already:
            print(f"이미 끝남: {' · '.join(already)}")
        return 0
    if args.command == "mail-issue-of":
        from workroom.mail.issue import find_issue
        from workroom.mail.settings import ensure_mail_folders
        data = data_folder(repo)
        ensure_mail_folders(data)
        found = find_issue(data, args.ids, args.po)
        print(found["_경로"] if found else "없음")
        return 0
    if args.command == "mail-today":
        from workroom.mail.settings import ensure_mail_folders
        from workroom.mail.today import build_today, chat_lines, due_actions, now_kst
        data = data_folder(repo)
        ensure_mail_folders(data)
        now = now_kst()
        path = build_today(data, now.date(), now)
        due = due_actions(data, now.date())
        print(f"결과: 만듦 {path}")
        print(f"오늘 할 일 {len(due)}건")
        for line in chat_lines(due):     # 오늘에 가까운 것부터(엑셀은 오래 밀린 것부터)
            print(line)
        return 0
    if args.command == "mail-check":
        from workroom.mail import outlook
        try:
            for line in outlook.check(outlook.connect(), datetime.now()):
                print(line)
        except outlook.OutlookError as e:
            print(str(e))
            return 1
        return 0
    if args.command == "mail-show":
        from workroom.mail.settings import require_data_folder
        from workroom.mail.show import print_mails
        data = data_folder(repo)
        require_data_folder(data)   # 옮겨졌거나 없는 자료 폴더면 멈춤(아무것도 만들지 않음)
        return print_mails(data, data, args.ids, now.date(), args.full)
    if args.command == "mail-find":
        from workroom.mail.find import Criteria, find_in_store, related
        from workroom.mail.settings import ensure_mail_folders
        data = data_folder(repo)
        ensure_mail_folders(data)
        try:
            since = datetime.strptime(args.since, "%Y-%m-%d").date() if args.since else None
            until = datetime.strptime(args.until, "%Y-%m-%d").date() if args.until else None
        except ValueError:
            print("날짜는 YYYY-MM-DD 모양으로 쓰세요(예: 2026-11-10)")
            return 1
        crit = Criteria(po=args.po, words=args.word, sender=args.sender, company=args.company,
                        since=since, until=until, limit=args.limit)
        errors: list[str] = []
        skipped: list[str] = []
        basis = None
        if args.outlook:
            from workroom.mail import outlook
            basis = outlook.start_basis(data, crit, now)   # 찾기 전에 정한다(찾은 뒤에는 기록이 바뀜)
            try:
                ids, total = outlook.find_in_outlook(data, outlook.connect(), crit, now, errors, skipped)
            except outlook.OutlookError as e:
                print(str(e))
                return 1
        else:
            ids, total = find_in_store(data, crit)
        if ids:
            print(f"결과: 찾음 {len(ids)}통(맞은 것 {total}통 중 최근 {len(ids)}통)")
        else:
            print("결과: 찾은 메일이 없습니다")
        echo = {"po": crit.po, "word": crit.words, "from": crit.sender, "company": crit.company,
                "since": since.isoformat() if since else None,
                "until": until.isoformat() if until else None, "limit": crit.limit}
        if basis is not None:   # Outlook 을 어디부터 읽었나: 「지난번 이후」 · 「90일」 · 「날짜 지정」
            echo["시작 기준"] = basis[1]
            echo["시작"] = basis[0].strftime("%Y-%m-%d %H:%M")
        from workroom.mail.store import load_meta
        guessed = [i for i in ids if load_meta(data, i).get("보낸시각추정")]
        out = {"조건": echo, "메일": ids, "추정": guessed,
               "관련": related(data, ids, crit.po) if ids else []}
        if errors:
            out["읽지못함"] = errors
        from workroom.mail.outlook import FOLDER_TAG
        folder_notes = [s[len(FOLDER_TAG):] for s in skipped if s.startswith(FOLDER_TAG)]   # 열지 못한 폴더 · 60개 상한
        items_skipped = len(skipped) - len(folder_notes)
        if items_skipped:
            out["건너뜀"] = items_skipped
        if folder_notes:
            out["폴더경고"] = folder_notes
        if not ids and crit.company:      # 설정에 없는 회사 이름: Claude 가 도메인을 한 번 묻는다
            from workroom.mail.settings import load_mail_settings
            names = [n.lower() for n in load_mail_settings(data).companies]
            unknown = [q for q in crit.company if q.strip() and not any(q.strip().lower() in n for n in names)]
            if unknown:
                out["모르는 회사"] = unknown
        print(json.dumps(out, ensure_ascii=False))
        return 0
    if args.command in ("site-method", "site-method-record", "site-wait"):
        from workroom import site_method as sm
        if args.command == "site-wait":
            print(f"{sm.pause()}초 기다렸습니다")
            return 0
        data = data_folder(repo)
        if args.command == "site-method-record":
            try:
                sm.record(data, sm.method_name(args.method), sm.state_name(" ".join(args.state)), args.reason, datetime.now())
            except sm.SiteMethodError as e:
                print(str(e))
                return 1
            print(f"기록했습니다: {sm.method_name(args.method)} {sm.state_name(' '.join(args.state))}")
        for line in sm.report(data):
            print(line)
        return 0
    if args.command == "keyin-paste":
        return _keyin_paste(repo, args.po_no)
    if args.command == "factory-order":
        from workroom.po_ledger import set_factory_order
        print(set_factory_order(data_folder(repo), now, args.po_no, args.order))
        return 0
    if args.command == "keyin-customer":
        from workroom.keyin_sync import sync_customers
        rows = sync_customers(data_folder(repo), now, write=args.write)
        count = lambda status: sum(r.status == status for r in rows)
        if args.write:
            print(f"결과: 바꿈 {count('바꿈')}개 · 같음 {count('같음')}개 · 못 고침 {len(rows) - count('바꿈') - count('같음')}개")
        else:
            print(f"결과: 미리보기 — 바꿀 것 {count('바꿀 것')}개 · 같음 {count('같음')}개. 파일은 바꾸지 않았습니다. 고치려면 --write 를 붙이세요")
        print("PO번호 | 키인 고객 칸 | T&C 고객 이름 | 상태")
        for r in rows:
            print(f"{r.po_no} | {r.keyin_name} | {r.tc_name} | {r.status}")
        for r in rows:
            if r.status == "읽기 전용":
                print(f"{r.file}: 읽기 전용이라 고치지 못했습니다(파일 속성에서 읽기 전용을 끄세요)")
        if any(r.status == "엑셀에 열려 있음" for r in rows):
            print("엑셀에 열린 키인 파일은 고치지 않았습니다. 닫고 다시 하세요")
        if args.write and any(r.status in ("읽기 전용", "엑셀에 열려 있음") for r in rows):
            return 1
        return 0
    if args.command == "customers-list":
        from workroom.customers import CUSTOMER_FILE, list_customers
        rows = list_customers(data_folder(repo) / CUSTOMER_FILE)
        print("약칭 | 영문 상호 | 주소 1")
        for row in rows:
            print(f"{row.short} | {row.name} | {row.line1}")
        print(f"결과: 고객 {len(rows)}곳")
        return 0
    if args.command == "customer-link":
        from workroom.customers import CUSTOMER_FILE, link_name, plain_name
        data = data_folder(repo)
        keyword = plain_name(args.customer)
        link_name(data / CUSTOMER_FILE, args.short, keyword, now, data / "백업")
        print(f"결과: '{keyword}' 이(가) 고객표의 '{args.short}' 에 이어졌습니다. 다음부터 이 이름이면 그 주소를 씁니다")
        return 0
    if args.command == "customers-import":
        from workroom.customers import CUSTOMER_FILE, import_partners
        shorts = {}
        for item in args.short:
            name, sep, short = item.partition("=")
            if not sep or not name.strip() or not short.strip():
                raise CustomerError(f"--short 는 \"영문 상호=약칭\" 모양으로 적으세요: {item}")
            shorts[name.strip()] = short.strip()
        data = data_folder(repo)
        report = import_partners(data / CUSTOMER_FILE, Path(args.cidn_file), shorts, now, data / "백업", dry_run=not args.write)
        if args.write:
            print(f"결과: 고객표를 만들었습니다 (새로 {len(report.added)}개 · 이미 있고 같음 {len(report.same)}개 · "
                  f"이미 있는데 주소 다름 {len(report.different)}개 · 살린 줄 {len(report.kept)}개)")
            if report.backup:
                print(f"백업: 백업\\{report.backup.name}")
        else:
            print("결과: 미리보기")
            print("약칭 | 영문 상호 | 주소 1 | 주소 2 | 확인")
            for row in report.rows:
                print(" | ".join(row))
            print(f"새로 넣을 것 {len(report.added)}개 · 이미 있고 같음 {len(report.same)}개 · 이미 있는데 주소 다름 {len(report.different)}개"
                  f" · 살릴 줄 {len(report.kept)}개. 파일은 바꾸지 않았습니다. 넣으려면 --write 를 붙이세요")
        if report.different:
            print("이미 있는데 주소가 다릅니다. 바꾸지 않았습니다: " + ", ".join(report.different) + ". 고객표를 엑셀에서 직접 고치세요")
        if report.kept:
            print("예시가 아니라 살린 줄(약칭): " + ", ".join(report.kept))
        return 0
    if args.command == "about":
        from workroom.about import report
        for line in report(repo, now.date()):
            print(line)
        return 0
    if args.command == "history-customers":
        from workroom.tc_history import HISTORY_DIR, HistoryError, customer_names, latest_history_file, read_history
        data = data_folder(repo)
        path = latest_history_file(data)
        if path is None:
            print(f"결과: T&C 이력 파일이 없습니다. 회사 공용 폴더의 T&C 이력 파일을 {data / HISTORY_DIR} 에 복사해 넣으세요")
            return 0
        try:
            names = customer_names(read_history(path))
        except HistoryError as e:
            print(f"결과: T&C 이력을 읽지 못했습니다: {e}")
            return 1
        print(f"결과: 고객 이름 {len(names)}개 (T&C이력 파일: {path.name})")
        for item in names:
            print(f"{item.name} | PO {item.count}건 | 마지막 {item.last or '-'}")
        return 0
    if args.command == "history-find":
        from workroom.factory_codes import customers_for
        from workroom.markup import item_code as _item_code
        from workroom.factory_docs import FactoryDocError, group_docs, load_factory_doc
        from workroom.po_ledger import read_ledger
        from workroom.tc_history import (HISTORY_DIR, HistoryError, find_candidates, guess_candidates, latest_history_file,
                                         read_history, registered_keys, zero_warning)
        data = data_folder(repo)
        path = latest_history_file(data)
        if path is None:
            print(f"{HISTORY_DIR} 폴더에 T&C 파일이 없습니다. 회사 공용 폴더의 T&C 이력 파일을 {data / HISTORY_DIR} 에 복사해 넣으세요")
            return 1
        try:
            docs = [load_factory_doc(Path(p)) for p in args.extractions]
            shipments = group_docs(docs)
            factory = load_factory(data / FACTORY_FILE)
            pos = read_history(path)
        except (FactoryDocError, HistoryError) as e:
            print(f"찾지 못함: {e}")
            return 1
        print(f"T&C이력 파일: {path.name} (바뀐 날 {datetime.fromtimestamp(path.stat().st_mtime):%Y-%m-%d})")
        open_parts = {_item_code(row.part) for row in read_ledger(data) if row.left > 0}
        def flat(text) -> str:                 # 공장코드 · 공장 PO 번호 견주기: 빈칸 · 대소문자를 무시한다
            return "".join(str(text or "").split()).upper()

        needs: dict = {}
        unknown = []
        groups: dict[str, list] = {}           # 같은 공장 PO 번호끼리 한 묶음(번호가 없으면 공장 번호마다)
        for shipment in shipments:
            groups.setdefault(flat(shipment.factory_order) or f"\x00{shipment.number}", []).append(shipment)
        guesses: list[list] = []
        for group in groups.values():
            missing = [code for shipment in group for code in shipment.lines if not customers_for(factory, code)]
            if missing:                        # 모르는 코드가 하나라도 있으면 그 공장 PO 번호의 출하 전부를 함께 추정한다(검토 2026-12-02 A-1)
                unknown += missing
                guesses.append(group)
                continue
            for shipment in group:
                for code, qty in shipment.lines.items():
                    found = customers_for(factory, code)
                    key = tuple(entry.customer for entry in found)     # 공장코드 하나 → 품목코드(하나 또는 여럿)
                    needs[key] = needs.get(key, 0) + qty
        if unknown:
            # 설계 「T&C 이력으로 추정」(2026-12-02): 표에 없어도 멈추지 않고 품목 수 · 수량이 꼭 같은 PO 를 추정 후보로 낸다
            from workroom.markup import CODE_LENGTH
            from workroom.records import po_key as _po_key
            print(f"공장코드표에 없는 공장코드: {', '.join(dict.fromkeys(unknown))} — T&C 이력에서 수량 · 날짜로 추정합니다")
            registered = registered_keys(data)
            loose = [group for group in guesses if not flat(group[0].factory_order)]
            if len(loose) > 1:
                print(f"알림: 공장 PO 번호가 없는 서류가 {len(loose)}묶음입니다. 한 주문을 나눠 보낸 것이면 묶음마다 따로 추정한 후보가 "
                      "틀릴 수 있습니다 — 고객 · 날짜 · 품목을 꼭 확인하세요")
            for group in guesses:
                lines: dict = {}
                shown: dict[str, str] = {}
                for shipment in group:
                    for code, qty in shipment.lines.items():
                        name = shown.setdefault(flat(code), code)         # 같은 공장코드를 다르게 적은 것(대소문자 · 빈칸)은 한 품목
                        lines[name] = lines.get(name, 0) + qty
                known = {code: tuple(entry.customer for entry in customers_for(factory, code)) for code in lines
                         if customers_for(factory, code)}
                days = {shipment.order_date for shipment in group if shipment.order_date}
                order_day = days.pop() if len(days) == 1 else ""
                about = [f"품목 {len(lines)}가지", "수량 " + ", ".join(format(qty, "f") for qty in lines.values())]
                if group[0].factory_order.strip():
                    about.append(f"공장 PO 번호 {group[0].factory_order.strip()}")
                shipped = min((shipment.date for shipment in group if shipment.date), default="")
                # 공장 주문일을 모르면 출하일로 가른다: 출하한 뒤에 받은 PO 일 수는 없다(대표 PC 자료에서 틀린 후보가 나온 것을 막음)
                about.append(f"공장 주문일 {order_day}" if order_day else "공장 주문일 모름" + (f" · 출하일 {shipped}" if shipped else ""))
                print("추정: " + " · ".join(about) + f" (공장 번호 {', '.join(shipment.number for shipment in group)})")
                same = [(one.number, two.number) for i, one in enumerate(group) for two in group[i + 1:]
                        if {flat(code): qty for code, qty in one.lines.items()} == {flat(code): qty for code, qty in two.lines.items()}]
                if same:                       # 공장 CI 와 DN 의 번호를 다르게 읽으면 같은 출하가 둘로 세어져 수량이 두 배가 된다(A-3)
                    print(f"추정하지 않음: 공장 번호 {same[0][0]} 와 {same[0][1]} 의 품목 · 수량이 꼭 같습니다. 같은 출하의 CI 와 DN 을 번호가 다르게 "
                          "읽은 것이 아닌지 서류를 다시 보세요. 서로 다른 출하가 맞으면 PO번호를 알려 주세요")
                    continue
                bound = order_day or shipped
                every = guess_candidates(pos, lines, known, bound, registered)
                odd = [po for po in every if po.problems]
                zero = [po for po in every if not po.problems and any(line.numeric and len(line.part) != CODE_LENGTH for line in po.lines)]
                found, seen = [], set()
                for po in every:
                    if po in odd or po in zero or _po_key(po.po_no) in seen:
                        continue               # 같은 PO 가 T&C 파일의 두 시트에 있으면 한 번만 보여 준다
                    seen.add(_po_key(po.po_no))
                    found.append(po)
                if odd:
                    print("알림: 줄을 정확히 읽지 못한 PO 는 추정 후보에서 뺐습니다(품목 수 · 수량을 믿을 수 없음): "
                          + ", ".join(dict.fromkeys(po.po_no for po in odd)))
                if zero:
                    print("알림: 품목코드 칸이 숫자라 앞자리 0 이 빠졌을 수 있는 PO 는 추정 후보에서 뺐습니다: "
                          + ", ".join(dict.fromkeys(po.po_no for po in zero))
                          + " — 이 PO 가 맞으면 고객 PO PDF 를 PO입력 폴더에 넣고 「PO 정리해 줘」를 한 뒤 「공장 CI 왔어」를 다시 하세요")
                if bound:
                    late = [po for po in guess_candidates(pos, lines, known, "", registered) if po not in every]
                    if late:
                        print(f"알림: 품목 수 · 수량은 꼭 같지만 {'공장 주문일' if order_day else '출하일'}({bound})보다 뒤에 받은 PO 라 뺐습니다: "
                              + ", ".join(dict.fromkeys(f"{po.po_no}({po.date})" for po in late))
                              + ". T&C 이력의 날짜가 PO 받은 날이 아니면 PO번호를 알려 주세요")
                if not found:
                    print("추정 후보 없음: T&C 이력에 품목 수 · 수량이 꼭 같은 PO 가 없습니다. 일부만 출하한 것이면 PO번호를 알려 주세요")
                    continue
                if (note := zero_warning(found)):
                    print(note)
                for number, po in enumerate(found, start=1):
                    items = ", ".join(f"{line.part}×{line.qty}" for line in po.lines)
                    print(f"추정 후보 {number}: {po.po_no} | {po.customer} | {po.date or '날짜 없음'} | {po.site} | {po.eopf} | 품목 {items} | "
                          f"{po.sheet} {po.row}번째 줄")
                if len(found) > 1:
                    print(f"수량이 같은 PO 가 {len(found) - 1}건 더 있습니다(추정 후보가 모두 {len(found)}건). 맨 앞 후보부터 하나씩 확인하세요")
            if not needs:
                return 0
        needs = {codes: qty for codes, qty in needs.items() if not any(_item_code(c) in open_parts for c in codes)}
        if not needs:
            print("후보 없음: 이 공장 서류의 품목은 PO누적에 이미 남은 수량이 있습니다. 「공장 CI 왔어」로 그대로 만드세요")
            return 0
        candidates = find_candidates(pos, needs, registered_keys(data))
        print("찾은 품목: " + ", ".join(f"{' 또는 '.join(codes)} {qty}개" for codes, qty in needs.items()))
        if not candidates:
            print("후보 없음: T&C 이력에서 이 품목 · 수량을 모두 담은 PO 를 찾지 못했습니다. 최신 T&C 파일인지 확인하거나 손으로 처리하세요")
            return 0
        if (note := zero_warning(candidates)):
            print(note)
        for po in candidates:
            items = ", ".join(f"{line.part}×{line.qty}" for line in po.lines)
            print(f"후보: {po.po_no} | {po.customer} | {po.date or '날짜 없음'} | {po.site} | {po.eopf} | 품목 {items} | {po.sheet} {po.row}번째 줄")
        return 0
    if args.command == "history-register":
        from workroom.tc_history import HistoryError, register_po
        from workroom.po_ledger import LedgerError as AccumError
        try:
            message = register_po(data_folder(repo), args.po_no, now)
        except (HistoryError, AccumError) as e:
            print(f"결과: 등록하지 않음 — {e}")
            return 1
        print(f"결과: 등록 — {message}")
        print("다음: 「공장 CI 왔어」를 다시 하면 이 PO 로 고객 CI · DN · PL 을 만듭니다(공장코드표에 없는 품목이 있으면 같은 서류에 "
              "--po 를 붙여 짝을 먼저 보여 주고, 확인받은 뒤 --match 로 만듭니다)")
        return 0
    if args.command == "freight-code":
        from workroom.freight import FreightError, remember, remembered, transport_codes
        from workroom.markup import show_rate
        data = data_folder(repo)
        if args.code:
            try:
                code = remember(data, args.customer, args.code, now)
            except FreightError as e:
                print(f"결과: 기억하지 않음 — {e}")
                return 1
            print(f"결과: '{args.customer}' 의 운임 코드를 {code} 로 기억했습니다(고객메모). 다음부터 묻지 않고 이 코드로 넣습니다")
            return 0
        print(f"기억한 운임 코드: {remembered(data, args.customer) or '없음'}")
        try:
            codes = transport_codes(data / MARKUP_FILE)
        except MarkupError as e:
            print(f"운송 코드를 읽지 못했습니다: {e}")
            return 1
        if not codes:
            print(f"운송 코드 없음: {MARKUP_FILE} 에 코드에 TRN 이 든 품목이 없습니다")
        for t in codes:
            print(f"운송 코드: {t.code} | {show_rate(t.rate)}% | {t.category}".rstrip())
        return 0
    if args.command == "memo-path":
        from workroom.records import memo_path
        print(memo_path(data_folder(repo), args.customer))
        return 0
    if args.command == "pc-setup":
        import os
        from workroom.pcsetup import JUSO_KEY_FILE, KEY_LABEL, run
        only = set(args.only) if args.only else None
        try:
            key_file = data_folder(repo) / JUSO_KEY_FILE
        except ConfigError:
            key_file = None
        ask = [name for name in ("firecrawl", "juso-eng") if only is None or name in only]
        if key_file is not None and key_file.is_file() and "juso-eng" in ask:
            ask.remove("juso-eng")                          # 데이터 폴더에 적어 둔 주소 승인키를 쓴다
        keys = {}
        if ask and sys.stdin is not None and sys.stdin.isatty():   # 사람이 직접 실행할 때만 묻는다. 입력한 글자는 화면에 보이지 않는다
            import getpass
            print("키를 묻습니다. 붙여 넣고 Enter 를 누르세요(글자는 보이지 않습니다). 없으면 Enter 만 누릅니다.")
            for name in ask:
                keys[name] = getpass.getpass(f"  {KEY_LABEL[name]}: ")
        for line in run(repo, dict(os.environ), Path.home(), now, keys=keys, key_file=key_file, only=only):
            print(line)
        return 0
    if args.command == "samples":
        from workroom.samples import make_samples
        for path in make_samples(Path(args.out)):
            print(path)
        return 0
    return 2


def _run_in_turn(args) -> int:
    """자료 폴더를 고칠 수 있는 명령은 차례를 받아 하나씩 돈다(두 Code 창이 동시에 저장하지 않게, 설계 24.17)."""
    from workroom.mail import MAIL_DIR
    from workroom.worklock import MAIL_LOCK, NO_LOCK, data_lock
    if args.command in NO_LOCK:
        return _run(args)
    try:
        data = data_folder(Path(args.repo))
    except ConfigError:
        return _run(args)                      # 자료 폴더가 아직 없다 — 명령이 스스로 알린다
    if args.command in MAIL_LOCK:
        data = data / MAIL_DIR                 # 메일 명령끼리만 차례(PO 일을 막지 않음, 검증6)
    if not data.is_dir():
        return _run(args)                      # 메일 폴더가 없으면 메일 명령이 스스로 멈춘다(새로 만들지 않음)
    with data_lock(data, args.command):
        return _run(args)


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    args = _parser().parse_args(argv)
    try:
        return _main_errors(args)
    finally:
        _late_notes()


def _late_notes() -> None:
    """오류로 끝난 명령의 「기다렸다」 알림을 오류 글 뒤에 찍는다(검증6)."""
    from workroom import worklock
    while worklock.LATE:
        print(worklock.LATE.pop(0), flush=True)


def _main_errors(args) -> int:
    try:
        return _run_in_turn(args)
    except Busy as e:
        print(str(e))
        return 1
    except (ConfigError, MarkupError, FactoryError, FactoryDocError, LedgerError, CustomerError, CidnError, TcFillError, TpError,
            KeyinError, StoreError, TodayError, MailSettingsError, IssueError, AccumError,
            ExtractionError,        # 추출 파일 오류
            BookLedgerError) as e:  # 장부(파일 1 · 2 쪽) 오류
        print(str(e))
        return 1
    except (zipfile.BadZipFile, InvalidFileException) as e:   # 잘리거나 망가진 엑셀(키인 · T&C 등, 검증2 M13)
        name = _broken_excel_name(e)
        print(f"{'엑셀 파일 ' + name + ' 이' if name else '엑셀 파일 하나가'} 망가져(잘렸거나 엑셀 파일이 아님) 이 명령을 멈췄습니다. "
              "백업 폴더의 사본으로 바꾸거나 대표에게 알려 주세요")
        return 1
    except OSError as e:          # 디스크 가득 · 쓰기 권한 없음 · 다른 프로그램이 잡고 있음(검증6). 같은 명령을 다시 하면 이어서 한다
        where = f"({Path(e.filename).name}) " if getattr(e, "filename", None) else ""
        print(f"파일을 쓰거나 읽지 못해 멈췄습니다 {where}— 디스크 공간이 모자라거나, 파일이 다른 프로그램에 열려 있거나, "
              "쓸 권한이 없을 수 있습니다. 공간을 비우거나 파일을 닫은 뒤 같은 명령을 다시 해 주세요. 그래도 안 되면 대표에게 알려 주세요")
        return 1


if __name__ == "__main__":
    sys.exit(main())
