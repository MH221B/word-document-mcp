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
        self.args = ()

    def Execute(self, *args, **kwargs):
        # Word's bindings accept the keyword form but silently ignore Replace on
        # this build; the operation must pass the documented positional order.
        self.executed = True
        self.args = args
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
    removals = []

    def fake_find_all(*args, **kwargs):
        calls.append(kwargs.get("mint_tokens"))
        return [_match()] if len(calls) == 1 else []

    monkeypatch.setattr(inspect, "find_all", fake_find_all)
    monkeypatch.setattr(
        "word_mcp.operations.inspect_removal", lambda *a, **k: removals.append("guard")
    )
    session = _Session([])
    out = text_ops.replace_all(session, "x", "y")
    assert removals == ["guard"]
    assert calls == [False, False], "counting passes must not mint tokens"
    # Positional Replace must be wdReplaceAll (2). Word ignores the keyword
    # form while returning True, which made replace_all a no-op reported as
    # success.
    assert session.doc_obj.Content.Find.args[-1] == 2
    assert out["matched"] == 1
    assert out["replaced"] == 1
    assert out["residual_matches"] == 0
    assert out["verified"] is True


def test_replace_all_does_not_claim_replacements_word_did_not_make(monkeypatch):
    """If nothing was replaced, every match is still residual; the old count
    reported the pre-replacement match count as `replaced`."""
    monkeypatch.setattr(inspect, "find_all", lambda *a, **k: [_match()])
    monkeypatch.setattr("word_mcp.operations.inspect_removal", lambda *a, **k: {})
    out = text_ops.replace_all(_Session([]), "x", "y")
    assert out["matched"] == 1
    assert out["replaced"] == 0
    assert out["residual_matches"] == 1
    assert out["verified"] is False
