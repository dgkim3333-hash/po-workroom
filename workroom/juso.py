"""한글 주소를 공식 영문 주소로 바꾼다(주소기반산업지원서비스 영문주소 검색 API).

밖으로 나가는 것은 주소 글자와 승인키뿐이다. 결과가 한 곳으로 정해질 때만 돌려주고, 여러 곳이면 고르지 않는다.
오류 문장에 승인키를 넣지 않는다.
"""
import json
import re
import urllib.parse
import urllib.request
from dataclasses import dataclass
from typing import Callable

API = "https://business.juso.go.kr/addrlink/addrEngApi.do"
SOURCE = "주소기반산업지원서비스 영문주소 검색"
MAX_KEYWORD = 80
# 이 낱말이나 글자가 든 검색어는 사이트 보안 장비가 공격으로 보고 접속을 막을 수 있다(사이트 안내)
_RISKY_WORDS = {"or", "select", "insert", "delete", "update", "create", "drop", "exec", "union", "fetch", "declare", "truncate"}
_RISKY_CHARS = re.compile(r"[%=><\[\]]")
_BRACKETS = re.compile(r"\([^)]*\)|\[[^\]]*\]")
_ROAD_AND_NUMBER = re.compile(r"^(.*?\S(?:로|길))\s+(\d+(?:-\d+)?)(?=\s|,|$)")
_HANGUL = re.compile(r"[가-힣]")
_NUMBER_FIRST = re.compile(r"^(B?\d+(?:-\d+)?)\s+(.+)$")

Fetch = Callable[[dict], dict]


class JusoError(Exception):
    """영문 주소를 정하지 못했을 때. 메시지는 사용자에게 그대로 보인다."""


@dataclass
class EnglishAddress:
    road: str      # 공식 영문 도로명주소 한 줄
    korean: str    # 사이트가 찾은 한글 도로명주소
    zip_no: str
    line1: str     # 회사 주소표 모양으로 나눈 첫 줄
    line2: str
    detail: str    # 넣지 않은 상세 주소(동 · 층 · 호)


def has_hangul(text: str) -> bool:
    return bool(_HANGUL.search(text or ""))


def clean_keyword(text: str) -> str:
    """괄호 안 글자 · 위험한 글자와 낱말을 빼고 빈칸을 하나로 줄인다. 80자까지."""
    text = _RISKY_CHARS.sub(" ", _BRACKETS.sub(" ", text or ""))
    words = [word for word in text.split() if word.casefold() not in _RISKY_WORDS]
    return " ".join(words)[:MAX_KEYWORD].strip()


def short_keyword(text: str) -> str | None:
    """「…로(길) 번호」까지만. 그런 모양이 없으면 None."""
    match = _ROAD_AND_NUMBER.match(text)
    return f"{match.group(1)} {match.group(2)}" if match else None


def two_lines(road: str) -> tuple[str, str]:
    """영문 도로명주소 한 줄을 회사 주소표처럼 두 줄로. 조각이 4개 이상이면 끝의 2조각이 둘째 줄, 아니면 끝의 1조각."""
    parts = [part.strip() for part in road.split(",") if part.strip()]
    if len(parts) < 2:
        return road.strip(), ""
    first = _NUMBER_FIRST.match(parts[0])
    if first:
        parts[0] = f"{first.group(1)}, {first.group(2)}"
    tail = 2 if len(parts) >= 4 else 1
    return ", ".join(parts[:-tail]) + ",", ", ".join(parts[-tail:])


def _fetch(params: dict) -> dict:
    url = API + "?" + urllib.parse.urlencode(params)
    with urllib.request.urlopen(urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"}), timeout=15) as response:
        return json.loads(response.read().decode("utf-8"))


def _ask(keyword: str, key: str, fetch: Fetch) -> list[dict]:
    params = {"confmKey": key, "currentPage": "1", "countPerPage": "10", "keyword": keyword, "resultType": "json"}
    try:
        results = fetch(params)["results"]
        common = results["common"]
        code, message = str(common.get("errorCode", "")), str(common.get("errorMessage", ""))
    except Exception:
        raise JusoError("주소 사이트에 접속하지 못했습니다(인터넷 연결을 확인하세요)") from None
    if code == "E0001":
        raise JusoError("승인키가 맞지 않습니다(E0001). 영문주소 검색 API 용으로 받은 키인지 확인하세요")
    if code == "E0014":
        raise JusoError("승인키 기간이 끝났습니다(E0014). 승인키를 다시 받아 넣으세요")
    if code != "0":
        raise JusoError(f"주소 사이트가 검색을 받지 않았습니다({code}): {message}")
    return [row for row in (results.get("juso") or []) if row.get("roadAddr")]


def _squeeze(text: str) -> str:
    return re.sub(r"\s+", "", text or "")


def lookup(address: str, key: str, fetch: Fetch = _fetch) -> EnglishAddress:
    """한글 주소 한 곳의 공식 영문 주소. 정하지 못하면 JusoError."""
    if not (key or "").strip():
        raise JusoError("승인키가 없습니다. PC 준비(pc-setup)에서 주소 승인키를 넣으세요")
    if not has_hangul(address):
        raise JusoError("한글 주소가 아닙니다. 이미 영문이면 그대로 쓰세요")
    keyword = clean_keyword(address)
    short = short_keyword(keyword)
    rows = _ask(keyword, key.strip(), fetch)
    if not rows and short and short != keyword:
        rows = _ask(short, key.strip(), fetch)
    if not rows:
        raise JusoError(f"찾지 못했습니다: '{keyword}'. 도로명과 건물번호(예: 시험로 12)가 맞는지 확인하세요")
    places: dict[str, dict] = {}
    for row in rows:
        places.setdefault(row["roadAddr"], row)
    chosen = list(places.values())
    if len(chosen) > 1:
        written = _squeeze(keyword)
        matching = [row for row in chosen if _squeeze(row.get("korAddr", "")) and _squeeze(row["korAddr"]) in written]
        if len(matching) != 1:
            shown = " / ".join(row.get("korAddr", "") for row in chosen[:5])
            raise JusoError(f"여러 곳이 나와 고르지 않았습니다: {shown}. 시 · 구까지 넣은 주소로 다시 찾으세요")
        chosen = matching
    row = chosen[0]
    line1, line2 = two_lines(row["roadAddr"])
    detail = keyword[len(short):].strip(" ,") if short and keyword.startswith(short) else ""
    return EnglishAddress(row["roadAddr"], row.get("korAddr", ""), row.get("zipNo", ""), line1, line2, detail)
