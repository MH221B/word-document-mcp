import pytest

from word_mcp import inspect
from word_mcp.errors import ExpectMismatch, InvalidArgument
from word_mcp.operations import text as text_ops


class _Replacement:
    Text = ""


class _Find:
    def __init__(self):
        self.Replacement = _Replacement()
        self.executed = False

    def Execute(self, Replace=0):
        self.executed = True
        return True


class _Range:
    def __init__(self):
        self.Find = _Find()


class _Doc:
    def __init__(self):
        self.Content = _Range()


class _Session:
    def __init__(self, matches):
        self.matches = matches
        self.doc_obj = _Doc()

    def doc(self):
        return self.doc_obj

    def guard(self, fn):
        return fn()

    def require_writable(self):
        pass


def _match():
    return type("M", (), {"handle": object()})()


def test_replace_all_refuses_more_than_the_bound(monkeypatch):
    monkeypatch.setattr(inspect, "find_all", lambda *a, **k: [_match() for _ in range(3)])
    with pytest.raises(InvalidArgument):
        text_ops.replace_all(_Session([]), "x", "y", limit=2)


def test_replace_all_refuses_a_changed_match_count(monkeypatch):
    monkeypatch.setattr(inspect, "find_all", lambda *a, **k: [_match()])
    with pytest.raises(ExpectMismatch):
        text_ops.replace_all(_Session([]), "x", "y", expect_matches=2)


def test_replace_all_checks_removal_before_executing(monkeypatch):
    calls = []
    monkeypatch.setattr(inspect, "find_all", lambda *a, **k: [_match()])
    monkeypatch.setattr(
        "word_mcp.operations.inspect_removal", lambda *a, **k: calls.append("guard")
    )
    out = text_ops.replace_all(_Session([]), "x", "y")
    assert calls == ["guard"]
    assert out["replaced"] == 1
