"""Opt-in live test for find_text's contract: limit, paragraph, whole word, case.

The disposable fixture opens a temp copy of samples/plain.docx in the hidden
Word instance owned by conftest.py. Expectations are derived from the live
document, so the drifted committed sample does not matter.
"""

import json

import pytest

from word_mcp import server

pytestmark = pytest.mark.integration


@pytest.fixture()
def live(disposable):
    # The tool layer owns its own session; pin the same document for it.
    server.connect_document(disposable.pinned().name)
    try:
        yield disposable
    finally:
        try:
            server.disconnect_document()
        except Exception:  # noqa: BLE001 - teardown must not mask a failure
            pass


def _add_paragraph(session, text: str) -> None:
    session.call_operation(lambda: session.doc().Content.InsertAfter("\r" + text))


def _paragraphs(session) -> list[str]:
    return session.call_operation(
        lambda: [str(p.Range.Text) for p in session.doc().Paragraphs]
    )


def _paragraph_number(session, needle: str) -> int:
    """1-based index of the paragraph holding the marker, derived from the doc."""
    for index, text in enumerate(_paragraphs(session), start=1):
        if needle in text:
            return index
    raise AssertionError(f"{needle!r} is not in the live document")


def _find(**kwargs) -> dict:
    return json.loads(server.find_text(**kwargs))


def test_limit_is_enforced_and_paragraph_is_one_based(live):
    session = live
    _add_paragraph(session, " ".join(["findlive"] * 7))
    expected = _paragraph_number(session, "findlive")

    payload = _find(text="findlive", limit=2)
    assert payload["limit"] == 2 and payload["limit_max"] == 50
    assert len(payload["matches"]) == 2, "limit bounds the results, it is not a hint"
    assert all(m["paragraph"] == expected for m in payload["matches"])
    assert all(m["matched"] is True for m in payload["matches"])

    refused = _find(text="findlive", limit=51)
    assert refused["error"]["code"] == "invalid_argument"
    assert _find(text="findlive", limit=0)["error"]["code"] == "invalid_argument"


def test_whole_word_and_match_case_follow_the_live_text(live):
    session = live
    _add_paragraph(session, "qcatq qxcatq")
    expected = _paragraph_number(session, "qcatq")
    body = session.call_operation(lambda: str(session.doc().Content.Text))
    assert "CAT" not in body, "this check needs a document without an uppercase CAT"

    loose = _find(text="cat", limit=50)
    assert [m["text"] for m in loose["matches"] if m["paragraph"] == expected] == ["cat", "cat"]

    whole = _find(text="cat", whole_word=True, limit=50)
    assert all(m["text"] == "cat" for m in whole["matches"]), "whole word means the token alone"
    assert expected not in [m["paragraph"] for m in whole["matches"]], \
        "a substring inside a word is not a whole-word match"

    exact = _find(text="CAT", match_case=True, limit=50)
    assert exact["matches"] == [], "a case-sensitive search must not match lowercase text"

    loose_case = _find(text="CAT", match_case=False, limit=50)
    assert [m["text"] for m in loose_case["matches"] if m["paragraph"] == expected] == ["cat", "cat"]
    assert all(m["matched"] is True for m in loose_case["matches"])
