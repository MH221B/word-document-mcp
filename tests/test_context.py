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
    assert split_paragraphs("a\r\x07b\r\x07") == ["a\r\x07", "b\r\x07"]
    assert split_paragraphs("") == []


def test_context_bulk_reads_table_paragraphs_without_per_paragraph_com_calls(monkeypatch):
    from types import SimpleNamespace
    from word_mcp import context

    class Paragraphs:
        Count = 1000

        def __call__(self, index):
            raise AssertionError("unexpected per-paragraph COM read")

    class Session(_Session):
        def doc(self):
            return SimpleNamespace(
                Content=SimpleNamespace(Text="cell\r\x07" * 1000),
                Paragraphs=Paragraphs(),
                Saved=True,
            )

        def guard(self, fn):
            return fn()

        def index(self):
            return SimpleNamespace(
                headings=[], paragraph_starts=list(range(1000)), source="fake"
            )

        def pinned(self):
            return None

    monkeypatch.setattr(context, "headers_footers", lambda session: [])
    monkeypatch.setattr(context, "annotations_summary", lambda session: {})
    result = context.document_context(
        Session([]), max_chars=1000, include_tables=False, include_images=False
    )
    assert result["paragraphs"]["count"] == 1000
    assert result["text"].startswith("cell\n\ncell")


def test_mismatched_bulk_split_uses_exact_batched_word_paragraphs(monkeypatch):
    from types import SimpleNamespace
    from word_mcp import context, macroscan

    expected = ["before\r", "cell\r\x07", "after\r"]

    class Paragraphs:
        Count = len(expected)

        def __call__(self, index):
            raise AssertionError("slow paragraph-by-paragraph fallback")

    class Session:
        def doc(self):
            # Simulates a story whose plain text cannot be split into Word's
            # paragraph count; batched Word ranges are the authority.
            return SimpleNamespace(Content=SimpleNamespace(Text="before\r\r cell\r\x07after"),
                                   Paragraphs=Paragraphs())

        def guard(self, fn):
            return fn()

        def macro_available(self):
            return True

    monkeypatch.setattr(macroscan, "paragraph_texts", lambda session, doc: expected,
                        raising=False)
    assert context._paragraph_texts(Session()) == expected


@pytest.mark.parametrize("macro_available", [False, True])
def test_mismatched_batch_falls_back_to_word_ranges(monkeypatch, macro_available):
    from types import SimpleNamespace
    from word_mcp import context, macroscan

    expected = ["first\r", "second\r"]

    class Paragraphs:
        Count = len(expected)

        def __call__(self, index):
            return SimpleNamespace(Range=SimpleNamespace(Text=expected[index - 1]))

    class Session:
        def doc(self):
            return SimpleNamespace(Content=SimpleNamespace(Text="mismatch\r"),
                                   Paragraphs=Paragraphs())

        def guard(self, fn):
            return fn()

        def macro_available(self):
            return macro_available

    monkeypatch.setattr(macroscan, "paragraph_texts", lambda session, doc: ["short"])
    assert context._paragraph_texts(Session()) == expected


def test_warm_context_bounds_annotation_com_reads():
    from types import SimpleNamespace
    from word_mcp import context

    class Collection:
        Count = 100_000

        def __iter__(self):
            raise AssertionError("unbounded annotation enumeration")

        def __call__(self, index):
            assert index <= context.MAX_LISTED
            return SimpleNamespace(Author="A", Type=1, Done=False,
                                   Range=SimpleNamespace(Text="text"))

    class Session(_Session):
        def doc(self):
            annotations = Collection()
            return SimpleNamespace(
                Content=SimpleNamespace(Text="body\r"),
                Paragraphs=SimpleNamespace(Count=1),
                Sections=SimpleNamespace(Count=0),
                Comments=annotations, Revisions=annotations, Footnotes=annotations,
                Saved=True,
            )

        def guard(self, fn):
            return fn()

        def index(self):
            return SimpleNamespace(headings=[], paragraph_starts=[0], source="vba")

        def pinned(self):
            return None

    result = context.document_context(
        Session([]), max_chars=1000, include_tables=False, include_images=False
    )
    assert result["revisions"]["count"] == 100_000
    assert len(result["revisions"]["items"]) == context.MAX_LISTED
    assert result["comments"]["count"] == 100_000
    assert result["footnotes"]["count"] == 100_000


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
