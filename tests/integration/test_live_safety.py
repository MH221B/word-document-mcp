"""Opt-in safety tests for Task 2 (preconditions, content loss, stale revert).

The disposable fixture opens a temp copy of samples/plain.docx in the hidden
Word instance owned by conftest.py, so no user document is opened, edited or
saved. The copy is closed with SaveChanges=0 and discarded.
"""

import pytest

from word_mcp import inspect
from word_mcp.addressing import TargetSpec
from word_mcp.errors import ContentLossRefused, InvalidArgument, StaleToken
from word_mcp.history import ChangeStack
from word_mcp.operations import document as document_ops
from word_mcp.operations import structure as structure_ops
from word_mcp.operations import text as text_ops

pytestmark = pytest.mark.integration


@pytest.fixture()
def live(disposable):
    return disposable


def _count(session, collection: str) -> int:
    return session.call_operation(lambda: int(getattr(session.doc(), collection).Count))


def test_deleting_a_picture_paragraph_needs_confirmation(live):
    session = live
    stack = ChangeStack()

    def anchor_picture():
        paragraph = session.doc().InlineShapes(1).Range.Paragraphs(1).Range
        return inspect.anchor(session, paragraph, "body")

    match = session.call_operation(anchor_picture)
    images_before = _count(session, "InlineShapes")
    paragraphs_before = _count(session, "Paragraphs")
    assert images_before >= 1, "the sample carries a picture"

    with pytest.raises(ContentLossRefused) as refused:
        session.call_operation(lambda: text_ops.edit_text(
            session, stack, TargetSpec(token=match.token), inspect.resolve, action="delete",
        ))
    assert refused.value.code == "content_loss_refused"
    assert refused.value.details["images"] == 1
    assert _count(session, "InlineShapes") == images_before, "nothing was deleted"
    assert _count(session, "Paragraphs") == paragraphs_before
    assert stack.newest() is None, "a refused write records no change"

    result = session.call_operation(lambda: text_ops.edit_text(
        session, stack, TargetSpec(token=match.token), inspect.resolve, action="delete",
        confirm=True,
    ))
    assert result["removed"]["images"] == 1
    assert _count(session, "InlineShapes") == images_before - 1


def test_a_section_break_is_refused_even_with_confirm(live):
    session = live
    stack = ChangeStack()
    # Anchor a heading from the outline, so this does not depend on the sample's
    # exact paragraphs (the committed sample carries edits from earlier live runs).
    outline = session.call_operation(lambda: inspect.document_outline(session))
    heading = outline["headings"][0]
    session.call_operation(lambda: structure_ops.edit_page_layout(
        session, inspect.resolve, action="section_break",
        spec=TargetSpec(token=heading["token"]), columns=0,
    ))

    def find_break_paragraph():
        for paragraph in session.doc().Paragraphs:
            if "\x0c" in str(paragraph.Range.Text):
                return inspect.anchor(session, paragraph.Range, "body")
        return None

    match = session.call_operation(find_break_paragraph)
    assert match is not None, "the inserted section break is in a paragraph"
    breaks_before = str(session.call_operation(lambda: session.doc().Content.Text)).count("\x0c")

    with pytest.raises(ContentLossRefused) as refused:
        session.call_operation(lambda: text_ops.edit_text(
            session, stack, TargetSpec(token=match.token), inspect.resolve, action="delete",
            confirm=True,
        ))
    assert refused.value.code == "content_loss_refused"
    assert refused.value.details["section_breaks"] >= 1
    after = str(session.call_operation(lambda: session.doc().Content.Text)).count("\x0c")
    assert after == breaks_before, "the section break survives even a confirmed delete"
    assert stack.newest() is None


def test_revert_refuses_after_a_manual_edit(live):
    session = live
    stack = ChangeStack()
    inserted = session.call_operation(lambda: text_ops.edit_text(
        session, stack, TargetSpec(text="Total riders"), inspect.resolve,
        action="replace", text="Total riders of note",
    ))
    assert inserted["operation_id"] == 1

    def edit_by_hand():
        rng = inspect.resolve(session, TargetSpec(text="Total riders of note")).handle
        rng.Text = "Total riders of record"

    session.call_operation(edit_by_hand)
    with pytest.raises(StaleToken) as refused:
        session.call_operation(lambda: document_ops.revert_change(
            session, stack, inserted["operation_id"],
        ))
    assert refused.value.code == "stale_token"
    text = session.call_operation(lambda: str(session.doc().Content.Text))
    assert "Total riders of record" in text, "a refused revert leaves the newer text alone"
    assert stack.newest() is not None, "the change stays on the stack"


def test_off_worker_proxy_access_is_refused_live(live):
    """The rule Task 2.10 depends on, checked against a real pin."""
    session = live
    with pytest.raises(InvalidArgument) as refused:
        session.doc()
    assert refused.value.code == "invalid_argument"
    with pytest.raises(InvalidArgument) as refused:
        session.applications()
    assert refused.value.code == "invalid_argument"
