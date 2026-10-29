import pytest

from word_mcp.context import document_changes, split_paragraphs
from word_mcp.errors import InvalidArgument


class _Info:
    path = "C:/docs/a.docx"


class _Session:
    def __init__(self, texts):
        self.texts = texts
        self._baseline = None

    def pinned(self):
        return _Info()

    def doc(self):
        raise NotImplementedError

    def guard(self, fn):
        raise NotImplementedError

    def context_baseline(self):
        return self._baseline

    def set_context_baseline(self, value):
        self._baseline = value


def test_split_handles_paragraph_cell_and_section_marks():
    assert split_paragraphs("a\rb\x07c\x0c") == ["a\r", "b\x07", "c\x0c"]
    assert split_paragraphs("") == []


def test_first_changes_call_establishes_a_baseline(monkeypatch):
    import word_mcp.context as context

    session = _Session(["one\r", "two\r"])
    monkeypatch.setattr(context, "_paragraph_texts", lambda s: s.texts)
    first = document_changes(session)
    assert first["baseline"] == "established" and first["changes"] == []
    session.texts = ["one\r", "two changed\r"]
    second = document_changes(session)
    assert second["baseline"] == "compared"
    assert second["changes"][0]["kind"] == "replace"
    assert second["changes"][0]["paragraphs_after"] == [2, 3]


def test_a_new_pin_resets_the_comparison(monkeypatch):
    import word_mcp.context as context

    class _Other(_Session):
        def pinned(self):
            return type("I", (), {"path": "C:/docs/b.docx"})()

    session = _Session(["one\r"])
    monkeypatch.setattr(context, "_paragraph_texts", lambda s: s.texts)
    document_changes(session)
    session.__class__ = _Other
    assert document_changes(session)["baseline"] == "established"


def test_read_paragraphs_rejects_a_bad_range(monkeypatch):
    import word_mcp.context as context

    class _Doc:
        class Paragraphs:
            Count = 2

    class _S(_Session):
        def doc(self):
            return _Doc()

        def guard(self, fn):
            return fn()

    with pytest.raises(InvalidArgument):
        context.read_paragraphs(_S([]), start=0)
    with pytest.raises(InvalidArgument):
        context.read_paragraphs(_S([]), start=2, end=1)
    with pytest.raises(InvalidArgument):
        context.read_paragraphs(_S([]), start=1, end=3)


def test_context_rejects_an_unknown_mode(monkeypatch):
    import word_mcp.context as context

    with pytest.raises(InvalidArgument):
        context.document_context(_Session(["x\r"]), mode="html")
