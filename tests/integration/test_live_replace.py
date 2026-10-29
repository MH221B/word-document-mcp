"""Opt-in live test for bounded replace_all on a disposable document copy.

The disposable fixture opens a temp copy of samples/plain.docx in the hidden
Word instance owned by conftest.py, so no user document is opened, edited or
saved. The expectations are derived from the live document.
"""

import pytest

from word_mcp.operations import text as text_ops

pytestmark = pytest.mark.integration


@pytest.fixture()
def live(disposable):
    return disposable


def test_replace_all_replaces_every_match_in_one_paragraph(live):
    session = live
    word, pin = "needle", "pin"
    body = session.call_operation(lambda: str(session.doc().Content.Text))
    before = body.count(word)
    assert before == 0, "the disposable copy must not already contain the pattern"

    def add_paragraph():
        session.doc().Content.InsertAfter("\r" + " ".join([word] * 20))

    session.call_operation(add_paragraph)
    assert str(session.call_operation(lambda: session.doc().Content.Text)).count(word) == 20

    result = session.call_operation(lambda: text_ops.replace_all(
        session, word, pin, expect_matches=20,
    ))
    assert result["replaced"] == 20
    assert result["residual_matches"] == 0
    assert result["verified"] is True
    text = str(session.call_operation(lambda: session.doc().Content.Text))
    assert text.count(word) == 0 and text.count(pin) == 20
