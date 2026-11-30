"""Word's shared undo and non-atomic batches on disposable documents only."""

import json

import pytest

from word_mcp import server

pytestmark = pytest.mark.integration


@pytest.fixture
def isolated(disposable, monkeypatch):
    monkeypatch.setattr(server, "SESSION", disposable)
    disposable.call_operation(server.HISTORY.clear)
    yield disposable
    disposable.call_operation(server.HISTORY.clear)


def call(tool, *args, **kwargs):
    result = json.loads(tool(*args, **kwargs))
    assert "error" not in result, result
    return result


def test_undo_redo_restores_content_and_invalidates_state(isolated):
    session = isolated
    original = session.call_operation(lambda: str(session.doc().Content.Text))
    first = call(server.edit_text, {"text": "Total riders"}, "replace", text="Cyclists")
    second = call(server.edit_text, {"text": "Cyclists"}, "replace", text="Passengers")
    assert first["undo_grouped"] and second["undo_grouped"]
    edited = session.call_operation(lambda: str(session.doc().Content.Text))
    token = call(server.find_text, "Passengers")["matches"][0]["token"]
    call(server.document_changes)
    undone = call(server.undo_document, 2)
    assert undone["undone"] == 2 and not undone["stopped_early"]
    assert session.call_operation(lambda: str(session.doc().Content.Text)) == original
    assert json.loads(server.read_range({"token": token}))["error"]["code"] == "stale_token"
    assert call(server.document_changes)["baseline"] == "established"
    token = call(server.find_text, "Total riders")["matches"][0]["token"]
    redone = call(server.redo_document, 2)
    assert redone["redone"] == 2 and not redone["stopped_early"]
    assert session.call_operation(lambda: str(session.doc().Content.Text)) == edited
    assert json.loads(server.read_range({"token": token}))["error"]["code"] == "stale_token"
    assert call(server.document_changes)["baseline"] == "established"
    assert session.call_operation(server.HISTORY.newest) is None


def test_batch_prevalidates_and_reports_partial_failure(isolated):
    original = isolated.call_operation(lambda: str(isolated.doc().Content.Text))
    edit = {"tool": "edit_text", "arguments": {
        "target": {"text": "Total riders"}, "action": "replace", "text": "Batch marker"
    }}
    invalid = json.loads(server.batch_edit([edit, {"tool": "close_document"}]))
    assert invalid["error"]["code"] == "invalid_argument"
    assert isolated.call_operation(lambda: str(isolated.doc().Content.Text)) == original
    bad_schema = json.loads(server.batch_edit([
        edit, {"tool": "edit_text", "arguments": {"target": {}, "action": "delete", "confirm": "false"}}
    ]))
    assert bad_schema["error"]["code"] == "invalid_argument"
    assert isolated.call_operation(lambda: str(isolated.doc().Content.Text)) == original
    result = call(server.batch_edit, [
        edit,
        {"tool": "edit_text", "arguments": {
            "target": {"text": "no such batch target"}, "action": "replace", "text": "never"
        }},
        {"tool": "edit_text", "arguments": {
            "target": {"text": "Batch marker"}, "action": "replace", "text": "not reached"
        }},
    ])
    assert [r["index"] for r in result["completed"]] == [0]
    assert result["failed"]["index"] == 1 and not result["atomic"]
    text = isolated.call_operation(lambda: str(isolated.doc().Content.Text))
    assert "Batch marker" in text and "not reached" not in text
