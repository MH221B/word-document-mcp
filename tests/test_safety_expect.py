import pytest

from word_mcp.errors import ContentLossRefused, ExpectMismatch
from word_mcp.operations import check_expect, inspect_removal


class _Coll:
    def __init__(self, count=0):
        self.Count = count


class _Rng:
    def __init__(self, text, **collections):
        self.Text = text
        for name, count in collections.items():
            setattr(self, name, _Coll(count))


class _Session:
    def guard(self, fn):
        return fn()


def test_expect_normalises_whitespace_and_quotes():
    rng = _Rng("Total  \u201criders\u201d\r")
    check_expect(_Session(), rng, 'Total "riders"')
    with pytest.raises(ExpectMismatch) as exc:
        check_expect(_Session(), rng, "Total horses")
    assert exc.value.details["actual"].startswith("Total")


def test_section_break_is_refused_even_with_confirm():
    rng = _Rng("before\x0cafter")
    with pytest.raises(ContentLossRefused) as exc:
        inspect_removal(_Session(), rng, confirm=True)
    assert exc.value.details["section_breaks"] == 1


def test_protected_objects_need_confirmation():
    rng = _Rng("text", InlineShapes=1, Comments=2)
    with pytest.raises(ContentLossRefused) as exc:
        inspect_removal(_Session(), rng, confirm=False)
    assert exc.value.details["images"] == 1
    assert exc.value.details["comments"] == 2
    summary = inspect_removal(_Session(), rng, confirm=True)
    assert summary["characters"] == 4


def test_plain_text_needs_no_confirmation():
    assert inspect_removal(_Session(), _Rng("plain\r"))["images"] == 0


def test_failed_undo_grouping_is_reported_not_hidden():
    """A write Word did not group must still say so in the response."""
    import json

    from word_mcp import server

    class _Stub:
        def begin_call(self):
            pass

        def call_operation(self, fn):
            return fn()

        def begin_change(self, effect="structure"):
            pass

        def begin_undo(self, label="word-mcp"):
            return True

        def end_undo(self, opened):
            return False

        def settle_index(self):
            pass

        def advance_context_baseline(self):
            pass

        def take_result_range(self):
            return None

        def invalidate_index(self):
            pass

    class _Monkey:
        SESSION = _Stub()

    original = server.SESSION
    server.SESSION = _Monkey.SESSION
    try:
        out = json.loads(server.mutate(lambda: {"operation_id": 1}))
    finally:
        server.SESSION = original
    assert out["undo_grouped"] is False, "an ungrouped write must be disclosed"
    assert out["operation_id"] == 1, "the write itself still succeeded"
