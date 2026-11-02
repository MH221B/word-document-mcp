"""`edit_links` footnote/endnote insertion must pass the note text third.

Word's signature is `Footnotes.Add(Range, Reference, Text)` and
`Endnotes.Add(Range, Reference, Text)`. Passing the body text as the second
positional argument makes it the custom *reference mark* and leaves the note
body empty; confirmed against live Word 16.0, where `Footnote.Reference.Text`
held the text and the footnote story held only the mark. An empty `Reference`
requests automatic numbering, so the body text goes third.
"""

from __future__ import annotations

from word_mcp.addressing import Match
from word_mcp.operations import content as content_ops


class _Notes:
    def __init__(self, name, log):
        self.name = name
        self.log = log

    def Add(self, *args, **kwargs):
        self.log.append((self.name, args, kwargs))
        return object()


class _Handle:
    def __init__(self, log):
        self.Footnotes = _Notes("footnote", log)
        self.Endnotes = _Notes("endnote", log)


class _Doc:
    pass


class _Session:
    def __init__(self):
        self._doc = _Doc()

    def doc(self):
        return self._doc

    def guard(self, fn):
        return fn()

    def require_writable(self):
        pass


def _match(handle):
    return Match(
        token="anchor",
        text="anchor",
        paragraph_index=0,
        heading_path=None,
        style="Normal",
        container="body",
        snippet="anchor",
        handle=handle,
    )


def _resolve(match):
    return lambda session, spec: match


def test_footnote_text_is_the_third_argument_and_reference_is_empty():
    log: list = []
    handle = _Handle(log)

    out = content_ops.edit_links(
        _Session(), _resolve(_match(handle)), "footnote", spec=object(),
        text="The note body.",
    )

    assert log == [("footnote", (handle, "", "The note body."), {})], (
        "Word reads the second argument as the reference mark; the body text "
        "belongs in the third"
    )
    assert out["footnote"] == "The note body."
    assert out["at"]["text"] == "anchor"


def test_endnote_text_is_the_third_argument_and_reference_is_empty():
    log: list = []
    handle = _Handle(log)

    out = content_ops.edit_links(
        _Session(), _resolve(_match(handle)), "endnote", spec=object(),
        text="The endnote body.",
    )

    assert log == [("endnote", (handle, "", "The endnote body."), {})]
    assert out["endnote"] == "The endnote body."


def test_an_empty_note_still_uses_automatic_numbering():
    log: list = []
    handle = _Handle(log)

    content_ops.edit_links(
        _Session(), _resolve(_match(handle)), "footnote", spec=object(), text="",
    )

    assert log == [("footnote", (handle, "", ""), {})]
