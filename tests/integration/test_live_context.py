"""Opt-in live tests for context reads, paragraph numbering and change reports.

Everything runs on a disposable copy inside the hidden Word instance owned by
conftest.py. The expected paragraph count comes from Word itself, not from a
tracked sample, and every direct COM access stays inside the worker.
"""

import json

import pytest

from word_mcp import context, server

pytestmark = pytest.mark.integration


def test_read_paragraphs_matches_word_and_context(disposable):
    session = disposable
    total = int(session.guard(lambda: session.doc().Paragraphs.Count))

    every = session.call_operation(
        lambda: context.read_paragraphs(session, 1, total, in_tables=True)
    )
    assert len(every["paragraphs"]) == total
    assert [row["index"] for row in every["paragraphs"]] == list(range(1, total + 1))

    outside = session.call_operation(lambda: context.read_paragraphs(session, 1, total))
    assert outside["skipped_table_paragraphs"] == total - len(outside["paragraphs"])
    assert len(outside["paragraphs"]) + outside["skipped_table_paragraphs"] == total

    styled = session.call_operation(
        lambda: context.read_paragraphs(session, 1, total, with_styles=True, in_tables=True)
    )
    assert all("style" in row for row in styled["paragraphs"])

    payload = session.call_operation(lambda: context.document_context(session))
    assert payload["paragraphs"] == {"count": total, "numbered_from": 1}
    assert payload["paragraph_numbers"] == sorted(payload["paragraph_numbers"])

    headings = session.call_operation(
        lambda: [
            str(p.Range.Text).strip()
            for p in session.doc().Paragraphs
            if int(p.OutlineLevel) < 10
        ]
    )
    assert headings == [heading["text"] for heading in payload["headings"]]


def test_context_windows_are_complete_and_nonduplicative(disposable):
    session = disposable
    full = session.call_operation(lambda: context.document_context(session))
    body = full["text"]
    assert body and full["total_characters"] == len(body)
    window = max(1, (len(body) + 1) // 2)

    first = session.call_operation(
        lambda: context.document_context(session, max_chars=window)
    )
    second = session.call_operation(
        lambda: context.document_context(session, max_chars=window, cursor=first["next_cursor"])
    )
    assert first["cursor"] == 0
    assert second["cursor"] == len(first["text"])
    assert first["text"] + second["text"] == body
    assert first["truncated"] is True
    assert second["truncated"] is False
    assert second["next_cursor"] == len(body)


def test_changes_report_manual_edits_and_ignore_agent_edits(disposable, monkeypatch):
    session = disposable
    session.call_operation(lambda: context.document_context(session))

    def manual_edit():
        session.doc().Content.InsertAfter("\rManual review marker")

    session.call_operation(manual_edit)
    manual = session.call_operation(lambda: context.document_changes(session))
    assert manual["baseline"] == "compared"
    assert manual["changes"], "an edit made outside the tools is reported"
    assert any(
        "Manual review marker" in text
        for change in manual["changes"]
        for text in change["after"]
    )

    # A context read re-establishes the baseline before the agent writes.
    session.call_operation(lambda: context.document_context(session))
    monkeypatch.setattr(server, "SESSION", session)
    result = json.loads(server.edit_text(
        {"text": "Total riders"}, "replace", text="Total riders: 42",
    ))
    assert "error" not in result
    agent = json.loads(server.document_changes())
    assert agent["baseline"] == "compared"
    assert agent["changes"] == [], "the agent's own edit moved the baseline"
