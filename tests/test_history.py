import pytest

from word_mcp.errors import InvalidArgument, WordMcpError
from word_mcp.history import ChangeStack


class FakeRange:
    def __init__(self, start, end):
        self.Start = start
        self.End = end


def test_records_newest_first_lookup_and_ids():
    stack = ChangeStack()
    first = stack.record("text", "insert", FakeRange(0, 5), text_before="")
    second = stack.record("text", "replace", FakeRange(5, 9), text_before="old")
    assert stack.newest().op_id == second.op_id
    assert stack.by_id(first.op_id).description == "insert"


def test_depth_is_bounded():
    stack = ChangeStack(depth=2)
    for i in range(5):
        stack.record("text", f"op{i}", FakeRange(i, i + 1))
    assert [c.description for c in stack._items] == ["op3", "op4"]


def test_unknown_id_is_rejected():
    stack = ChangeStack()
    stack.record("text", "insert", FakeRange(0, 1))
    with pytest.raises(InvalidArgument):
        stack.by_id(99)


def test_pop_on_empty_is_rejected():
    with pytest.raises(WordMcpError):
        ChangeStack().pop()


def test_only_newest_can_be_reverted():
    from word_mcp import history

    stack = ChangeStack()
    older = stack.record("text", "one", FakeRange(0, 1), text_before="a")
    stack.record("text", "two", FakeRange(2, 3), text_before="b")

    class Session:
        def doc(self):
            return None

        def guard(self, fn):
            return fn()

    with pytest.raises(InvalidArgument) as exc:
        history.revert(Session(), stack, older.op_id)
    assert "newest" in str(exc.value).lower()


def test_revert_refuses_when_the_live_text_moved_on():
    import pytest as _pytest

    from word_mcp.errors import StaleToken
    from word_mcp.history import Change, ChangeStack, revert

    class _Rng:
        Text = "edited by the user"

        @property
        def Duplicate(self):
            return self

    class _Session:
        def guard(self, fn):
            return fn()

        def doc(self):
            class _Doc:
                @staticmethod
                def Content():
                    return None
            return _Doc()

        def unpin(self):
            pass

    stack = ChangeStack()
    stack._items.append(
        Change(op_id=1, kind="text", description="replace", start=1, end=2,
               text_before="old", text_after="agent text")
    )
    # story_range needs a real doc; patch it so the test stays offline.
    import word_mcp.history as history

    original = history.story_range
    history.story_range = lambda doc, container: _Rng()
    try:
        with _pytest.raises(StaleToken):
            revert(_Session(), stack, 1)
    finally:
        history.story_range = original
