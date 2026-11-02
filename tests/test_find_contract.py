import json

import pytest

from word_mcp import inspect, server
from word_mcp.addressing import Match
from word_mcp.errors import InvalidArgument


def _match(text):
    return Match(
        token="t", text=text, paragraph_index=0, heading_path=None,
        style="Normal", container="body", snippet=text[:80],
    )


def test_limit_is_bounded_and_typed():
    assert inspect.check_find_limit(1) == 1
    assert inspect.check_find_limit(50) == 50
    for bad in (0, -1, 51, True, "20"):
        with pytest.raises(InvalidArgument):
            inspect.check_find_limit(bad)


def test_the_tool_schema_publishes_the_one_to_fifty_limit():
    """The schema is what an MCP client reads; an unbounded `integer` there
    contradicted the runtime check and the documented contract."""
    import asyncio

    tools = asyncio.run(server.mcp.list_tools())
    find = next(tool for tool in tools if tool.name == "find_text")
    limit = find.inputSchema["properties"]["limit"]
    assert limit["minimum"] == 1
    assert limit["maximum"] == 50


def test_the_mcp_boundary_rejects_limits_outside_one_to_fifty():
    """Exercise the real tool-call path, not just the handler function: the
    generated arguments model is what an MCP client goes through."""
    import asyncio

    from mcp.server.fastmcp.exceptions import ToolError

    for bad in (0, 51, -1):
        with pytest.raises(ToolError) as exc:
            asyncio.run(server.mcp.call_tool("find_text", {"text": "x", "limit": bad}))
        assert "less than or equal to 50" in str(exc.value) or (
            "greater than or equal to 1" in str(exc.value)
        )


def test_the_mcp_call_path_returns_the_effective_limit(monkeypatch):
    import asyncio
    import json

    monkeypatch.setattr(server, "SESSION", _ServerSession())
    monkeypatch.setattr(server.inspect, "find_all", lambda *a, **k: [_match("Total")])
    content, _structured = asyncio.run(
        server.mcp.call_tool("find_text", {"text": "Total", "limit": 50})
    )
    payload = json.loads(content[0].text)
    assert payload["limit"] == 50
    assert payload["matches"][0]["matched"] is True


def test_matched_honours_match_case():
    assert inspect.text_matches("Total", "total riders", False) is True
    assert inspect.text_matches("Total", "total riders", True) is False
    assert inspect.text_matches("Total", "Total riders", True) is True


class _ServerSession:
    def begin_call(self):
        pass

    def call_operation(self, fn):
        return fn()

    def invalidate_index(self):
        pass


def test_handler_reports_the_effective_limit(monkeypatch):
    monkeypatch.setattr(server, "SESSION", _ServerSession())
    monkeypatch.setattr(server.inspect, "find_all", lambda *a, **k: [_match("Total")])
    payload = json.loads(server.find_text("Total", limit=50))
    assert payload["limit"] == 50 and payload["limit_max"] == 50
    assert payload["matches"][0]["paragraph"] == 1
    assert payload["matches"][0]["matched"] is True


def test_handler_rejects_a_bad_limit_before_searching(monkeypatch):
    monkeypatch.setattr(server, "SESSION", _ServerSession())
    payload = json.loads(server.find_text("Total", limit=51))
    assert payload["error"]["code"] == "invalid_argument"
