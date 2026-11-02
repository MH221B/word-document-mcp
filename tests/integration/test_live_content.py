"""Opt-in live tests: a content-control edit made by hand must not be served stale.

`edit_content_controls action="list"` reports indices, so it must never answer
from an inventory that no longer describes the document. The body length moves
when a control is added on this Word build, but the cache is not re-checked on
the list path, which is the regression these tests cover end to end.
"""

import pytest

from word_mcp import inspect
from word_mcp.operations import content as content_ops

pytestmark = pytest.mark.integration

WD_CONTENT_CONTROL_RICH_TEXT = 0


def on_worker(session, fn, *args, **kwargs):
    """Run an inspect or operation call where the proxies live: on the worker."""
    return session.call_operation(lambda: fn(session, *args, **kwargs))


def add_body_control(session) -> None:
    """Wrap the first body character in a rich-text control, as a hand edit would."""
    session.call_operation(
        lambda: session.doc().ContentControls.Add(
            WD_CONTENT_CONTROL_RICH_TEXT, session.doc().Range(0, 1)
        )
    )


def test_content_control_list_is_not_served_from_a_stale_inventory(disposable):
    inventory = on_worker(disposable, inspect.inspect_document)
    assert inventory["content_controls"] == []

    add_body_control(disposable)
    assert disposable.inventory() is inventory, "the inventory is still cached"

    listed = on_worker(
        disposable, content_ops.edit_content_controls, inspect.resolve, action="list"
    )

    assert len(listed["content_controls"]) == 1, "the hand-added control is listed"
    assert disposable.inventory() is None, "the stale inventory was dropped"


def test_inspect_document_re_reads_after_a_control_is_added(disposable):
    first = on_worker(disposable, inspect.inspect_document)
    add_body_control(disposable)

    second = on_worker(disposable, inspect.inspect_document)

    assert second is not first, "the edited control set is not served from cache"
    assert len(second["content_controls"]) == 1
