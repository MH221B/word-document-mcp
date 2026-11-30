import json

import pytest

from word_mcp import dispatch, server
from word_mcp.errors import InvalidArgument


def test_bad_or_recursive_tool_rejects_all_before_execution():
    for name in ("batch_edit", "close_document", "undo_document", "unknown"):
        with pytest.raises(InvalidArgument):
            dispatch.prepare([{"tool": "document_outline"}, {"tool": name}], server.BATCH_TOOLS)


@pytest.mark.parametrize("calls", [[], [{}], [{"tool": "read_range", "arguments": []}],
                                  [{"tool": "find_text", "arguments": {"text": 3}}]],
                         ids=["empty", "missing-tool", "bad-args", "bad-type"])
def test_invalid_entries_fail_before_execution(calls):
    with pytest.raises(InvalidArgument):
        dispatch.prepare(calls, server.BATCH_TOOLS)


def test_cannot_bypass_confirmation_or_ignore_unknown_arguments():
    for args in (
        {"target": {}, "action": "delete", "confirm": "false"},
        {"target": {}, "action": "delete", "confirmm": True},
    ):
        with pytest.raises(InvalidArgument):
            dispatch.prepare([{"tool": "edit_text", "arguments": args}], server.BATCH_TOOLS)


def test_a_failure_reports_only_the_completed_prefix():
    prepared = dispatch.prepare([
        {"tool": "document_outline"},
        {"tool": "find_text", "arguments": {"text": "x"}},
        {"tool": "read_range", "arguments": {"target": {"text": "x"}}},
    ], server.BATCH_TOOLS)
    called = []

    def call(name, arguments):
        called.append(name)
        return json.dumps({"error": {"code": "target_not_found"}} if name == "find_text" else {"ok": name})

    out = dispatch.execute(prepared, call)
    assert called == ["document_outline", "find_text"]
    assert [item["tool"] for item in out["completed"]] == ["document_outline"]
    assert out["failed"]["index"] == 1
    assert out["atomic"] is False and out["continued_after_failure"] is False


def test_unexpected_failure_reports_unknown_outcome():
    prepared = dispatch.prepare([{"tool": "document_outline"}], server.BATCH_TOOLS)

    def broken(*args):
        raise RuntimeError("failure")

    assert dispatch.execute(prepared, broken)["failed"]["error"]["outcome"] == "unknown"


def test_whitelist_matches_registered_callables_and_forbids_lifecycle():
    assert set(server.BATCH_CALLABLES) == dispatch.BATCHABLE == set(server.BATCH_TOOLS)
    assert not dispatch.BATCHABLE.intersection({"batch_edit", "undo_document", "redo_document",
                                                "connect_document", "open_document", "replace_all"})


def test_batch_cap():
    with pytest.raises(InvalidArgument):
        dispatch.prepare([{"tool": "document_outline"}] * 26, server.BATCH_TOOLS)
