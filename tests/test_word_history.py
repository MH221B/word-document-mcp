import pytest
from types import SimpleNamespace

from word_mcp.errors import InvalidArgument, WordMcpError
from word_mcp.history import ChangeStack, word_redo, word_undo


class Session:
    def __init__(self, results):
        self.results = iter(results)
        self.index_cleared = False
        self.baseline_cleared = False

    def doc(self):
        return self

    def require_writable(self):
        pass

    def guard(self, fn):
        return fn()

    def Undo(self, steps):
        result = next(self.results)
        if isinstance(result, Exception):
            raise result
        return result

    Redo = Undo

    def invalidate_index(self):
        self.index_cleared = True

    def take_result_range(self):
        return None

    def reset_context_baseline(self):
        self.baseline_cleared = True


@pytest.mark.parametrize("steps", [0, 21, True, 1.5])
def test_steps_are_bounded_integer(steps):
    with pytest.raises(InvalidArgument):
        word_undo(Session([]), ChangeStack(), steps)


def test_false_stops_without_claiming_requested_steps(monkeypatch):
    cleared = []
    monkeypatch.setattr("word_mcp.inspect.TOKENS.clear", lambda: cleared.append(True))
    session = Session([True, False])
    result = word_undo(session, ChangeStack(), 3)
    assert result["undone"] == 1 and result["stopped_early"]
    assert cleared and session.index_cleared and session.baseline_cleared


def test_failure_clears_state_and_reports_completed_steps(monkeypatch):
    cleared = []
    monkeypatch.setattr("word_mcp.inspect.TOKENS.clear", lambda: cleared.append(True))
    session = Session([True, WordMcpError("failure")])
    stack = ChangeStack()
    stack.record("text", "edit", SimpleNamespace(Start=0, End=1))
    with pytest.raises(WordMcpError) as exc:
        word_redo(session, stack, 2)
    assert exc.value.details["completed_steps"] == 1
    assert exc.value.details["outcome"] == "unknown"
    assert cleared and session.index_cleared and session.baseline_cleared and stack.newest() is None


def test_unexpected_failure_reports_unknown_and_invalidates(monkeypatch):
    monkeypatch.setattr("word_mcp.inspect.TOKENS.clear", lambda: None)
    session = Session([RuntimeError("unexpected")])
    with pytest.raises(WordMcpError) as exc:
        word_undo(session, ChangeStack())
    assert exc.value.details["completed_steps"] == 0
    assert exc.value.details["outcome"] == "unknown"
    assert session.index_cleared and session.baseline_cleared
