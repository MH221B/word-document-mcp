"""The insert paths must never turn an anchor into a silent replace.

Word's `InlineShapes.AddPicture` and `Tables.Add` replace every character the
range they are given covers. These tests model that behaviour, confirmed against
live Word, so passing a resolved match range straight through fails here: the
target text disappears and the picture or table has replaced it.
"""

import pytest

from word_mcp.addressing import Match
from word_mcp.errors import (
    ConfirmationRequired,
    ContentLossRefused,
    ExpectMismatch,
    InvalidArgument,
    WordMcpError,
)
from word_mcp.operations import content as content_ops
from word_mcp.operations import markdown as markdown_ops
from word_mcp.operations import structure as structure_ops

PICTURE = "\x01"  # the character Word keeps in the text for an inline picture
PNG = b"\x89PNG\r\n\x1a\nfake"


# --------------------------------------------------------------- fake document


class _Collection:
    def __init__(self, items=()):
        self.items = list(items)

    @property
    def Count(self):
        return len(self.items)

    def __iter__(self):
        return iter(self.items)

    def __call__(self, number):
        return self.items[number - 1]


class _Paragraph:
    def __init__(self, rng):
        self.Range = rng


class _Paragraphs:
    """`Range.Paragraphs` is both callable and countable, as in Word."""

    def __init__(self, doc, rng):
        self.doc = doc
        self.rng = rng

    @property
    def Count(self):
        return max(1, self.doc.text.count("\r", self.rng.Start)) if self.doc.text else 0

    def __call__(self, number):
        if number != 1:
            raise IndexError(number)
        start, stop = self.doc.paragraph_bounds(self.rng.Start)
        return _Paragraph(FakeRange(self.doc, start, stop))

    def __iter__(self):
        start = self.rng.Start
        while start < len(self.doc.text):
            first, stop = self.doc.paragraph_bounds(start)
            yield _Paragraph(FakeRange(self.doc, first, stop))
            start = stop


class FakeRange:
    StoryType = 1  # wdMainTextStory

    def __init__(self, doc, start, end=None):
        self.doc = doc
        self.Start = int(start)
        self.End = int(start if end is None else end)

    @property
    def Text(self):
        return self.doc.text[self.Start:self.End]

    @Text.setter
    def Text(self, value):
        self.doc.text = self.doc.text[:self.Start] + value + self.doc.text[self.End:]
        self.End = self.Start + len(value)

    @property
    def Paragraphs(self):
        return _Paragraphs(self.doc, self)

    @property
    def Duplicate(self):
        return FakeRange(self.doc, self.Start, self.End)

    def SetRange(self, start, end):
        self.Start, self.End = int(start), int(end)

    def Delete(self):
        self.doc.text = self.doc.text[:self.Start] + self.doc.text[self.End:]
        self.End = self.Start

    def Information(self, what):
        return False

    # inspect_removal reads these; an insert test never removes anything.
    InlineShapes = _Collection()
    ShapeRange = _Collection()
    Comments = _Collection()
    Tables = _Collection()
    Fields = _Collection()


class _Shape:
    Type = 13  # wdInlineShapePicture
    AlternativeText = ""
    Name = "Picture"

    def __init__(self, doc, start, width=10.0, height=10.0):
        self.Width = width
        self.Height = height
        self.Range = FakeRange(doc, start, start + 1)
        self.Anchor = self.Range


class _InlineShapes(_Collection):
    def __init__(self, doc):
        super().__init__()
        self.doc = doc

    def AddPicture(self, FileName, LinkToFile, SaveWithDocument, Range):
        start, stop = Range.Start, Range.End
        if start != stop:
            self.doc.replaced.append(self.doc.text[start:stop])
        self.doc.text = self.doc.text[:start] + PICTURE + self.doc.text[stop:]
        self.doc.inserted_pictures.append((start, stop))
        shape = _Shape(self.doc, start)
        self.items.append(shape)
        return shape


class _Table:
    def __init__(self, doc, rows, columns, start):
        self.doc = doc
        self.Rows = _Collection([object()] * rows)
        self.Columns = _Collection([object()] * columns)
        self._start = start
        self.autofit = None

    @property
    def Range(self):
        return FakeRange(self.doc, self._start, self._start + 2)

    def AutoFitBehavior(self, mode):
        self.autofit = mode


class _Tables(_Collection):
    def __init__(self, doc):
        super().__init__()
        self.doc = doc

    def Add(self, rng, rows, columns):
        start, stop = rng.Start, rng.End
        if start != stop:
            self.doc.replaced.append(self.doc.text[start:stop])
        # A real table's cells are paragraphs ending in \r\a; the exact text
        # does not matter, only that the target text was not consumed.
        self.doc.text = self.doc.text[:start] + "\r\x07" + self.doc.text[stop:]
        self.doc.inserted_tables.append((start, stop))
        table = _Table(self.doc, rows, columns, start)
        self.items.append(table)
        return table


class FakeDoc:
    """A body whose text a range replacement really does overwrite."""

    def __init__(self, text, name="fake.docx"):
        self.text = text
        self.FullName = f"C:/docs/{name}"
        self.replaced: list[str] = []
        self.inserted_pictures: list[tuple[int, int]] = []
        self.inserted_tables: list[tuple[int, int]] = []
        self.InlineShapes = _InlineShapes(self)
        self.Shapes = _Collection()
        self.Tables = _Tables(self)

    @property
    def Content(self):
        return FakeRange(self, 0, len(self.text))

    def Range(self, start, end=None):
        return FakeRange(self, start, end)

    def paragraph_bounds(self, offset):
        start = self.text.rfind("\r", 0, offset) + 1
        stop = self.text.find("\r", offset)
        return start, (len(self.text) if stop == -1 else stop + 1)


class FakeSession:
    def __init__(self, doc):
        self._doc = doc

    def doc(self):
        return self._doc

    def guard(self, fn):
        return fn()

    def require_writable(self):
        pass


def _match(doc, start, end, container="body"):
    text = doc.text[start:end].replace("\r", "")
    return Match(
        token="anchor", text=text, paragraph_index=0, heading_path=None,
        style="Normal", container=container, snippet=text,
        handle=FakeRange(doc, start, end),
    )


def _resolve(match):
    return lambda session, spec: match


# ------------------------------------------------------------- image insertion


def test_image_insert_keeps_the_target_text_and_anchors_at_the_paragraph_end(
    tmp_path,
):
    source = tmp_path / "dot.png"
    source.write_bytes(PNG)
    doc = FakeDoc(PICTURE + "Total riders: 5\rSecond paragraph stays.\r")
    session = FakeSession(doc)
    # The match covers "Total riders", inside the paragraph that starts at 1.
    match = _match(doc, 1, 13)

    payload = content_ops.edit_media(
        session, _resolve(match), "insert", spec=object(),
        path=str(source), width=40, height=40,
    )

    assert payload["inserted_image"] is True
    assert doc.replaced == [], "a non-collapsed range would have replaced the text"
    assert doc.text == (
        PICTURE + "Total riders: 5" + PICTURE + "\rSecond paragraph stays.\r"
    ), "the target text and the existing picture both survive"
    assert doc.inserted_pictures == [(16, 16)], (
        "the picture is anchored before the paragraph mark, after the text"
    )


def test_image_insert_refuses_a_stale_expect_before_writing(tmp_path):
    source = tmp_path / "dot.png"
    source.write_bytes(PNG)
    doc = FakeDoc("Total riders: 5\rSecond paragraph stays.\r")
    before = doc.text
    session = FakeSession(doc)

    with pytest.raises(ExpectMismatch) as caught:
        content_ops.edit_media(
            session, _resolve(_match(doc, 0, 12)), "insert",
            spec=object(), path=str(source), expect="Total horses",
        )
    assert caught.value.details["actual"].startswith("Total riders")
    assert doc.inserted_pictures == [] and doc.text == before
    assert doc.replaced == []


def test_image_insert_needs_a_target(tmp_path):
    source = tmp_path / "dot.png"
    source.write_bytes(PNG)
    doc = FakeDoc("Total riders: 5\r")

    with pytest.raises(InvalidArgument):
        content_ops.edit_media(
            FakeSession(doc), _resolve(_match(doc, 0, 12)), "insert",
            spec=None, path=str(source),
        )
    assert doc.inserted_pictures == []


def test_image_insert_refuses_a_target_in_another_story(tmp_path):
    """A header's offsets are header-relative, so an anchor there would place
    the picture at the same offset in the body and its index would describe the
    wrong place."""
    source = tmp_path / "dot.png"
    source.write_bytes(PNG)
    doc = FakeDoc("Body text stays.\r")
    before = doc.text

    with pytest.raises(InvalidArgument) as caught:
        content_ops.edit_media(
            FakeSession(doc), _resolve(_match(doc, 0, 4, container="header")),
            "insert", spec=object(), path=str(source),
        )
    assert caught.value.details["container"] == "header"
    assert doc.inserted_pictures == [] and doc.text == before
    assert doc.replaced == []


# ------------------------------------------------------------- table insertion


def test_table_insert_keeps_the_target_text_and_anchors_after_the_paragraph():
    doc = FakeDoc("Total risks: 2\rNext paragraph stays.\r")
    session = FakeSession(doc)
    match = _match(doc, 0, 14)

    out = structure_ops.edit_table(
        session, None, _resolve(match), "insert",
        spec=object(), rows=2, columns=2, autofit="",
    )

    assert out["inserted_table"] is True
    assert doc.replaced == [], "Tables.Add would have consumed the target text"
    assert doc.text.startswith("Total risks: 2\r"), "the target paragraph survives"
    assert doc.inserted_tables == [(14, 14)], (
        "the table starts after the target paragraph's text"
    )


def test_table_insert_refuses_a_stale_expect_before_creating_a_table():
    doc = FakeDoc("Total risks: 2\rNext paragraph stays.\r")
    before = doc.text

    with pytest.raises(ExpectMismatch):
        structure_ops.edit_table(
            FakeSession(doc), None, _resolve(_match(doc, 0, 14)), "insert",
            spec=object(), rows=1, columns=1, expect="Total horses",
        )
    assert doc.inserted_tables == [] and doc.text == before


def test_table_insert_refuses_expect_without_a_target():
    doc = FakeDoc("Total risks: 2\r")
    with pytest.raises(InvalidArgument) as caught:
        structure_ops.edit_table(
            FakeSession(doc), None, _resolve(_match(doc, 0, 14)), "insert",
            placement="section_end", heading="Total risks", rows=1, columns=1,
            expect="Total risks: 2",
        )
    assert caught.value.details["placement"] == "section_end"
    assert doc.inserted_tables == []


def test_table_insert_refuses_a_target_in_another_story():
    """Tables.Add at a footer's offset would create the table in the body at
    unrelated text, and the reported index would not address it."""
    doc = FakeDoc("Body text stays.\r")
    before = doc.text

    with pytest.raises(InvalidArgument) as caught:
        structure_ops.edit_table(
            FakeSession(doc), None,
            _resolve(_match(doc, 0, 4, container="footer")),
            "insert", spec=object(), rows=1, columns=1,
        )
    assert caught.value.details["container"] == "footer"
    assert doc.inserted_tables == [] and doc.text == before
    assert doc.replaced == []


def test_a_partial_row_delete_is_marked_as_a_write(monkeypatch):
    """A row span delete can fail after some rows are gone; the refusal must
    not claim nothing was written, or the caller's baseline hides the damage."""
    class _Layout:
        merged_positions: list = []
        word_unaddressable: list = []
        rows = 2
        columns = 1
        addresses = {1: [(1, 1)], 2: [(2, 1)]}

    class _Row:
        def __init__(self, number):
            self._number = number

        @property
        def Range(self):
            return FakeRange(doc, 0, 5)

        def Delete(self):
            raise WordMcpError("Word could not delete this row.")

    class _Rows:
        Count = 2

        def __call__(self, number):
            return _Row(number)

    class _DeletingTable:
        Rows = _Rows()
        Columns = _Collection([object()])

    class _Doc:
        def __init__(self, text):
            self.text = text
            self.Tables = _Collection([_DeletingTable()])

        def Range(self, start, end=None):
            return FakeRange(self, start, end)

    doc = _Doc("rows\r")
    monkeypatch.setattr(structure_ops, "table_grid", lambda *a, **k: _Layout())

    with pytest.raises(WordMcpError) as caught:
        structure_ops.edit_table(
            FakeSession(doc), None, _resolve(_match(doc, 0, 4)), "delete_rows",
            row=1, row_end=2, confirm=True,
        )
    assert caught.value.code == "invalid_argument"
    assert caught.value.details["partial"] is True, (
        "a failed delete after the first mutation is a partial write"
    )


# ------------------------------------------------------- cursor replacement guard


class _SelectionRange:
    StoryType = 1  # wdMainTextStory

    def __init__(self, text, start, end, *, images=0):
        self.Text = text
        self.Start, self.End = start, end
        self.InlineShapes = _Collection([object()] * images)
        self.ShapeRange = _Collection()
        self.Comments = _Collection()
        self.Tables = _Collection()
        self.Fields = _Collection()

    def Information(self, what):
        return False


class _Selection:
    StoryType = 1  # wdStoryTypeMainText

    def __init__(self, rng):
        self.Range = rng


class CursorSession:
    def __init__(self, rng, text="", *, doc=None, active_doc=None):
        self._selection = _Selection(rng)
        self._doc = doc if doc is not None else FakeDoc(text)
        self._active_doc = active_doc if active_doc is not None else self._doc

    def doc(self):
        return self._doc

    def app(self):
        return type(
            "App", (),
            {
                "Selection": self._selection,
                "ActiveDocument": self._active_doc,
            },
        )()

    def guard(self, fn):
        return fn()

    def require_writable(self):
        pass


class _Rendered:
    xml = '<w:p><w:r><w:t>replacement</w:t></w:r></w:p>'
    blocks = ["replacement"]
    tables: list = []
    images: list = []
    kinds = ["paragraph"]


def _stub_rendering(monkeypatch):
    monkeypatch.setattr(
        markdown_ops, "house_styles",
        lambda session: type("Styles", (), {"describe": lambda self: {}})(),
    )
    monkeypatch.setattr(markdown_ops, "render", lambda text, styles: _Rendered())


def _plain_write(session, doc, start, blocks, *, append):
    """Write the rendered paragraphs the way the real writer does."""
    cursor = start
    for block in blocks:
        text = "".join(run.text for run in block.runs)
        doc.text = doc.text[:cursor] + text + "\r" + doc.text[cursor:]
        cursor += len(text) + 1
    return cursor


def test_cursor_refuses_a_selection_from_another_document(monkeypatch):
    """Application.Selection belongs to the active window. Applying another
    document's offsets to the pinned document would replace unrelated text and
    report the other document's content as removed."""
    _stub_rendering(monkeypatch)
    writes = []
    monkeypatch.setattr(
        markdown_ops, "_write_blocks",
        lambda *a, **k: writes.append(a),
    )
    pinned = FakeDoc("PINNED-A-B-C-D-E-F\r", name="pinned.docx")
    other = FakeDoc("OTHER DOCUMENT\r", name="other.docx")
    selection = _SelectionRange("her", 2, 5)  # non-empty in the other document
    session = CursorSession(selection, doc=pinned, active_doc=other)
    before = pinned.text

    with pytest.raises(InvalidArgument) as caught:
        markdown_ops.insert_markdown(
            session, None, None, "replacement", placement="cursor", confirm=True,
        )

    assert caught.value.details["active_document"].endswith("other.docx")
    assert caught.value.details["pinned_document"].endswith("pinned.docx")
    assert writes == [], "nothing is written before the active document matches"
    assert pinned.text == before
    assert other.text == "OTHER DOCUMENT\r"


def test_cursor_uses_the_pinned_documents_selection(monkeypatch):
    _stub_rendering(monkeypatch)
    monkeypatch.setattr(markdown_ops, "_write_blocks", _plain_write)
    pinned = FakeDoc("PINNED-A-B-C-D-E-F\r", name="pinned.docx")
    selection = _SelectionRange("A-B", 7, 10)
    session = CursorSession(selection, doc=pinned, active_doc=pinned)

    payload = markdown_ops.insert_markdown(
        session, None, None, "replacement", placement="cursor", confirm=True,
    )

    assert payload["replaced_selection"] == 3
    assert payload["removed"]["characters"] == 3
    assert pinned.text == "PINNED-replacement\r-C-D-E-F\r"


def test_cursor_replacement_consults_the_removal_guard_before_writing(monkeypatch):
    """A selection replacement deletes the selection, so it goes through the
    same guard as a delete and reports what it was allowed to remove."""
    _stub_rendering(monkeypatch)
    calls = []

    def write(*args, **kwargs):
        calls.append("write")
        return _plain_write(*args, **kwargs)

    monkeypatch.setattr(markdown_ops, "_write_blocks", write)
    selection = _SelectionRange("a" * 15, 5, 20, images=1)
    session = CursorSession(selection, "a" * 20 + "\r")

    payload = markdown_ops.insert_markdown(
        session, None, None, "replacement", placement="cursor", confirm=True,
    )

    assert calls == ["write"]
    assert payload["replaced_selection"] == 15
    assert payload["removed"]["images"] == 1, (
        "confirm authorises the removal, but it is still reported"
    )
    assert session.doc().text == "aaaaareplacement\r\r"


def test_cursor_replacement_refuses_a_selected_section_break(monkeypatch):
    """Deleting a section break merges two sections and cannot be undone
    locally, so it is refused even when the replacement is confirmed."""
    _stub_rendering(monkeypatch)
    writes = []
    monkeypatch.setattr(
        markdown_ops, "_write_blocks",
        lambda *a, **k: writes.append(a),
    )
    session = CursorSession(_SelectionRange("before\x0cafter", 5, 18))

    with pytest.raises(ContentLossRefused) as caught:
        markdown_ops.insert_markdown(
            session, None, None, "replacement", placement="cursor", confirm=True,
        )
    assert caught.value.details["section_breaks"] == 1
    assert writes == [], "nothing is written before the removal guard passes"


def test_a_plain_cursor_selection_still_replaces_with_confirm(monkeypatch):
    _stub_rendering(monkeypatch)
    writes = []

    def write(*args, **kwargs):
        writes.append(args)
        return _plain_write(*args, **kwargs)

    monkeypatch.setattr(markdown_ops, "_write_blocks", write)
    session = CursorSession(_SelectionRange("a" * 15, 5, 20), "a" * 20 + "\r")

    markdown_ops.insert_markdown(
        session, None, None, "replacement", placement="cursor", confirm=True,
    )

    assert len(writes) == 1, "plain text reaches the write"
    assert "replacement" in session.doc().text
    assert "a" * 15 not in session.doc().text, "the selection really was replaced"


def test_cursor_replacement_still_needs_confirm(monkeypatch):
    _stub_rendering(monkeypatch)
    writes = []
    monkeypatch.setattr(
        markdown_ops, "_write_blocks",
        lambda *a, **k: writes.append(a),
    )
    session = CursorSession(_SelectionRange("a" * 15, 5, 20))

    with pytest.raises(ConfirmationRequired):
        markdown_ops.insert_markdown(
            session, None, None, "replacement", placement="cursor",
        )
    assert writes == []
