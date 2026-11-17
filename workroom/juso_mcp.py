"""주소변환 MCP 서버(juso-eng): 한글 주소를 넣으면 공식 영문 주소를 돌려주는 도구 하나.

Claude 데스크톱 앱 설정 파일(claude_desktop_config.json)에 등록해 쓴다. 승인키는 그 설정의 환경값 JUSO_KEY 로 받는다.
실행: uv run --directory <이 저장소> python -m workroom.juso_mcp
"""
import os

from mcp.server import MCPServer

from workroom.juso import SOURCE, Fetch, JusoError, _fetch, lookup

KEY_ENV = "JUSO_KEY"
server = MCPServer("juso-eng")


def answer(address: str, key: str, fetch: Fetch = _fetch) -> str:
    """도구가 돌려줄 글. 못 찾으면 이유와 「짐작하지 말 것」을 돌려준다."""
    try:
        found = lookup(address, key, fetch)
    except JusoError as e:
        return f"{e}\n이 주소를 짐작으로 영어로 옮기지 마세요. 못 찾았다고 사용자에게 알리고 주소 칸은 비워 두세요."
    lines = [
        f"영문 주소: {found.road}",
        f"주소 1: {found.line1}",
        f"주소 2: {found.line2}",
        f"우편번호: {found.zip_no}",
        f"찾은 한글 주소: {found.korean}",
    ]
    if found.detail:
        lines.append(f"넣지 않은 상세 주소: {found.detail} (동 · 층 · 호는 공식 변환에 없습니다. 필요하면 사용자에게 확인하세요)")
    lines.append(f"출처: {SOURCE}")
    return "\n".join(lines)


@server.tool()
def korean_address_to_english(address: str) -> str:
    """한글 도로명주소를 공식 영문 주소로 바꿉니다(Korean road address to official English address).

    한국 주소를 영어로 적어야 할 때 직접 옮기지 말고 이 도구를 쓰세요. 시 · 구 · 도로명 · 건물번호가 든 한글 주소를 넣습니다
    (예: 서울특별시 종로구 세종대로 209). 결과가 여러 곳이거나 없으면 그 이유를 돌려줍니다.
    """
    return answer(address, os.environ.get(KEY_ENV, ""))


if __name__ == "__main__":
    server.run()
