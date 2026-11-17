"""한글 주소 → 공식 영문 주소(주소기반산업지원서비스 영문주소 검색 API). 시험에서는 가짜 응답을 쓴다."""
import pytest

from workroom import juso
from workroom.juso import JusoError

KEY = "test-key"


def reply(*rows, code="0", message="정상"):
    return {"results": {"common": {"errorCode": code, "errorMessage": message, "totalCount": str(len(rows))},
                        "juso": [dict(roadAddr=road, korAddr=kor, zipNo=zip_no) for road, kor, zip_no in rows] or None}}


class Fake:
    """검색어마다 정해 둔 응답을 돌려주고, 무엇을 물었는지 적어 둔다."""

    def __init__(self, answers):
        self.answers, self.asked = answers, []

    def __call__(self, params):
        self.asked.append(params)
        answer = self.answers.get(params["keyword"], reply())
        if isinstance(answer, Exception):
            raise answer
        return answer


SEOUL = ("209 Sejong-daero, Jongno-gu, Seoul", "서울특별시 종로구 세종대로 209", "03171")
SUWON = ("123 Test-ro, Gwonseon-gu, Suwon-si, Gyeonggi-do", "경기도 수원시 권선구 시험로 123", "16600")


# ---- 검색어 다듬기 ----

def test_keyword_drops_brackets_and_risky_characters():
    assert juso.clean_keyword("서울특별시 종로구 세종대로 209 (세종로)  [본관] 100%") == "서울특별시 종로구 세종대로 209 100"
    assert len(juso.clean_keyword("가" * 200)) == 80


def test_keyword_drops_words_the_site_treats_as_attacks():
    assert juso.clean_keyword("경기도 시험시 시험로 1 SELECT 타워 or 2층") == "경기도 시험시 시험로 1 타워 2층"


def test_short_keyword_stops_at_the_building_number():
    assert juso.short_keyword("서울특별시 종로구 세종대로 209 3층 301호") == "서울특별시 종로구 세종대로 209"
    assert juso.short_keyword("경기도 수원시 권선구 시험로12번길 34-5 에이동") == "경기도 수원시 권선구 시험로12번길 34-5"
    assert juso.short_keyword("종로구 어딘가") is None


# ---- 두 줄로 나누기(회사 주소표 모양) ----

@pytest.mark.parametrize("road, lines", [
    ("209 Sejong-daero, Jongno-gu, Seoul", ("209, Sejong-daero, Jongno-gu,", "Seoul")),
    ("123 Test-ro, Gwonseon-gu, Suwon-si, Gyeonggi-do", ("123, Test-ro, Gwonseon-gu,", "Suwon-si, Gyeonggi-do")),
    ("79-50 Test-gil, Naesu-eup, Cheongwon-gu, Cheongju-si, Chungcheongbuk-do",
     ("79-50, Test-gil, Naesu-eup, Cheongwon-gu,", "Cheongju-si, Chungcheongbuk-do")),
    ("Seoul", ("Seoul", "")),
])
def test_two_lines(road, lines):
    assert juso.two_lines(road) == lines


# ---- 찾기 ----

def test_lookup_returns_the_official_address():
    fake = Fake({"서울특별시 종로구 세종대로 209": reply(SEOUL)})
    found = juso.lookup("서울특별시 종로구 세종대로 209", KEY, fake)
    assert found.road == SEOUL[0] and found.korean == SEOUL[1] and found.zip_no == "03171"
    assert (found.line1, found.line2) == ("209, Sejong-daero, Jongno-gu,", "Seoul")
    assert found.detail == ""
    asked = fake.asked[0]
    assert asked["confmKey"] == KEY and asked["resultType"] == "json" and asked["currentPage"] == "1"


def test_lookup_tries_again_without_the_detail_part():
    fake = Fake({"서울특별시 종로구 세종대로 209": reply(SEOUL)})
    found = juso.lookup("서울특별시 종로구 세종대로 209 (세종로) 3층 301호", KEY, fake)
    assert [a["keyword"] for a in fake.asked] == ["서울특별시 종로구 세종대로 209 3층 301호", "서울특별시 종로구 세종대로 209"]
    assert found.road == SEOUL[0] and found.detail == "3층 301호"


def test_lookup_treats_repeated_rows_as_one_place():
    fake = Fake({"서울특별시 종로구 세종대로 209": reply(SEOUL, SEOUL)})
    assert juso.lookup("서울특별시 종로구 세종대로 209", KEY, fake).road == SEOUL[0]


def test_lookup_picks_the_row_that_matches_what_was_written():
    other = ("209 Sejong-daero, Test-gu, Busan", "부산광역시 시험구 세종대로 209", "40000")
    fake = Fake({"서울특별시 종로구 세종대로 209": reply(other, SEOUL)})
    assert juso.lookup("서울특별시 종로구 세종대로 209", KEY, fake).road == SEOUL[0]


def test_lookup_does_not_guess_between_several_places():
    other = ("209 Sejong-daero, Test-gu, Busan", "부산광역시 시험구 세종대로 209", "40000")
    fake = Fake({"세종대로 209": reply(other, SEOUL)})
    with pytest.raises(JusoError) as e:
        juso.lookup("세종대로 209", KEY, fake)
    assert "여러 곳" in str(e.value) and "부산광역시 시험구 세종대로 209" in str(e.value)


def test_lookup_reports_nothing_found():
    with pytest.raises(JusoError, match="찾지 못했습니다"):
        juso.lookup("경기도 시험시 없는로 999", KEY, Fake({}))


def test_lookup_explains_a_rejected_key():
    fake = Fake({"세종대로 209": reply(code="E0001", message="승인되지 않은 KEY 입니다.")})
    with pytest.raises(JusoError) as e:
        juso.lookup("세종대로 209", KEY, fake)
    assert "승인키" in str(e.value) and "E0001" in str(e.value)


def test_lookup_explains_an_expired_key():
    fake = Fake({"세종대로 209": reply(code="E0014", message="The authorization key preiod has expired.")})
    with pytest.raises(JusoError, match="기간"):
        juso.lookup("세종대로 209", KEY, fake)


def test_lookup_explains_a_connection_problem():
    with pytest.raises(JusoError, match="접속"):
        juso.lookup("세종대로 209", KEY, Fake({"세종대로 209": OSError("timed out")}))


def test_lookup_needs_a_key_and_a_korean_address():
    with pytest.raises(JusoError, match="승인키가 없습니다"):
        juso.lookup("세종대로 209", "  ", Fake({}))
    with pytest.raises(JusoError, match="한글"):
        juso.lookup("209 Sejong-daero, Jongno-gu, Seoul", KEY, Fake({}))
    with pytest.raises(JusoError, match="한글"):
        juso.lookup("", KEY, Fake({}))


def test_lookup_never_shows_the_key_in_an_error():
    with pytest.raises(JusoError) as e:
        juso.lookup("세종대로 209", "secret-key-123", Fake({"세종대로 209": OSError("bad url ...confmKey=secret-key-123")}))
    assert "secret-key-123" not in str(e.value)


# ---- MCP 서버 ----

def test_mcp_answer_is_ready_to_copy():
    from workroom import juso_mcp
    fake = Fake({"서울특별시 종로구 세종대로 209": reply(SEOUL)})
    text = juso_mcp.answer("서울특별시 종로구 세종대로 209 3층", KEY, fake)
    for part in ("209 Sejong-daero, Jongno-gu, Seoul", "주소 1: 209, Sejong-daero, Jongno-gu,", "주소 2: Seoul", "03171",
                 "서울특별시 종로구 세종대로 209", "3층", "주소기반산업지원서비스"):
        assert part in text


def test_mcp_answer_explains_failure_instead_of_guessing():
    from workroom import juso_mcp
    text = juso_mcp.answer("경기도 시험시 없는로 999", KEY, Fake({}))
    assert text.startswith("찾지 못했습니다") and "짐작" in text


def test_mcp_server_has_one_tool():
    import asyncio
    from workroom import juso_mcp
    tools = asyncio.run(juso_mcp.server.list_tools())
    assert [tool.name for tool in tools] == ["korean_address_to_english"]
