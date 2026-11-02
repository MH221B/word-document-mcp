"""Text-edit validation must happen before the write, not after it.

`format_mode='explicit'` with no formatting used to insert or replace the text
and then raise `invalid_argument`, which `mutate` classifies as a pre-write
refusal. The document had changed, but the caller was told nothing was written.
"""

import pytest

from word_mcp.errors import InvalidArgument
from word_mcp.history import ChangeStack
from word_mcp.operations import text as text_ops


class _Font:
    def Reset(self):
        pass


class _ParagraphFormat:
    def Reset(self):
        pass


class _Style:
    NameLocal = "Normal"


class _Paragraph:
    def __init__(self, rng):
        self.Range = type(
            "ParagraphRange", (), {"Style": _Style()}
        )()


class _Paragraphs:
    def __init__(self, rng):
        self._range = rng

    def __call__(self, number):
        return _Paragraph(self._range)


class _Range:
    StoryType = 1  # wdMainTextStory

    def __init__(self, doc, start=0, end=None):
        self.doc = doc
        self.Start = start
        self.End = len(doc.text) if end is None else end

    @property
    def Text(self):
        return self.doc.text[self.Start:self.End]

    @Text.setter
    def Text(self, value):
        self.doc.text = self.doc.text[: self.Start] + value + self.doc.text[self.End:]
        self.End = self.Start + len(value)

    @property
    def Duplicate(self):
        return _Range(self.doc, self.Start, self.End)

    def Collapse(self, direction):
        point = self.Start if direction == 1 else self.End
        self.Start = self.End = point

    def InsertAfter(self, value):
        self.Text = value

    def InsertBefore(self, value):
        self.Text = value

    @property
    def Paragraphs(self):
        return _Paragraphs(self)

    @property
    def Font(self):
        return _Font()

    @property
    def ParagraphFormat(self):
        return _ParagraphFormat()

    InlineShapes = type("Collection", (), {"Count": 0})()
    ShapeRange = type("Collection", (), {"Count": 0})()
    Comments = type("Collection", (), {"Count": 0})()
    Tables = type("Collection", (), {"Count": 0})()
    Fields = type("Collection", (), {"Count": 0})()


class _Doc:
    TrackRevisions = False

    def __init__(self, text):
        self.text = text

    @property
    def Content(self):
        return _Range(self, 0, len(self.text))


class _Session:
    def __init__(self, doc):
        self._doc = doc

    def doc(self):
        return self._doc

    def guard(self, fn):
        return fn()

    def require_writable(self):
        pass

    def note_change(self, *args, **kwargs):
        pass

    def note_result_range(self, *args, **kwargs):
        pass


class _Match:
    container = "body"

    def __init__(self, doc):
        self.handle = _Range(doc)
        self.text = doc.text


@pytest.mark.parametrize(
    "action, kwargs",
    [
        ("insert", {"text": "NEW", "position": "end"}),
        ("replace", {"text": "NEW"}),
        ("insert", {"text": "NEW", "position": "replace"}),
    ],
)
def test_explicit_without_formatting_refuses_before_any_write(action, kwargs):
    doc = _Doc("BASE\r")
    session = _Session(doc)
    stack = ChangeStack()

    with pytest.raises(InvalidArgument) as caught:
        text_ops.edit_text(
            session, stack, object(), lambda session, spec: _Match(doc),
            action=action, format_mode="explicit", formatting=None, **kwargs,
        )

    assert "formatting" in str(caught.value)
    assert doc.text == "BASE\r", "the write must not have happened"
    assert stack.newest() is None, "no history entry for a rejected edit"


def test_explicit_with_formatting_still_writes():
    doc = _Doc("BASE\r")
    session = _Session(doc)
    stack = ChangeStack()

    out = text_ops.edit_text(
        session, stack, object(), lambda session, spec: _Match(doc),
        action="insert", text="NEW", position="end", format_mode="explicit",
        formatting={"Bold": True},
    )

    assert out["changed"]
    assert "NEW" in doc.text
    assert stack.newest() is not None


def test_format_text_refuses_unknown_formatting_before_recording(monkeypatch):
    doc = _Doc("BASE\r")
    session = _Session(doc)
    stack = ChangeStack()

    def capture(*_args, **_kwargs):
        raise AssertionError("formatting was read before the keys were validated")

    monkeypatch.setattr(text_ops, "_capture", capture)

    with pytest.raises(InvalidArgument) as caught:
        text_ops.format_text(
            session, stack, object(), lambda session, spec: _Match(doc),
            action="character", formatting={"NotAFontProperty": 1},
        )

    assert "NotAFontProperty" in str(caught.value)
    assert stack.newest() is None, "no history entry for a rejected format"
