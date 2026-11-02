"""Cell writes must not silently destroy what a cell holds.

Replacing `Cell.Range.Text` deletes an inline picture, a comment, a field or a
nested table in the cell, and no text revert can restore them. A simple cell's
`Range.Tables` also reports the table that *contains* it, so a naive guard would
refuse every write and make `set_cell`/`fill` unusable; `Cell.Tables` reports
only the nested tables the write really destroys.
"""

import pytest

from word_mcp.errors import ContentLossRefused
from word_mcp.operations import structure as structure_ops


class _Collection:
    def __init__(self, items=()):
        self.items = list(items)

    @property
    def Count(self):
        return len(self.items)

    def __call__(self, number):
        return self.items[number - 1]

    def __iter__(self):
        return iter(self.items)


class _Range:
    StoryType = 1  # wdMainTextStory: a cell is body content

    def __init__(self, text, *, images=0, comments=0, fields=0):
        self.Text = text
        self.InlineShapes = _Collection([object()] * images)
        self.ShapeRange = _Collection()
        self.Comments = _Collection([object()] * comments)
        # A real cell range reports its containing table here, not the tables
        # nested inside it.
        self.Tables = _Collection([object()])
        self.Fields = _Collection([object()] * fields)


class _Cell:
    def __init__(self, text, *, images=0, comments=0, fields=0, nested_tables=0):
        self.Range = _Range(
            text, images=images, comments=comments, fields=fields
        )
        # Cell.Tables is the nested tables the write destroys.
        self.Tables = _Collection([object()] * nested_tables)


class _Table:
    def __init__(self, cell):
        self._cell = cell
        self.Rows = _Collection([object()])
        self.Columns = _Collection([object()])
        self.Range = self._cell.Range

    def Cell(self, row, column):
        return self._cell


class _Tables:
    def __init__(self, table):
        self._table = table

    @property
    def Count(self):
        return 1

    def __call__(self, number):
        return self._table


class _Doc:
    def __init__(self, table):
        self.Tables = _Tables(table)


class _Layout:
    rows = 1
    columns = 1
    cells = [["cell"]]
    addresses = {(1, 1): (1, 1)}
    merged_positions = []
    word_unaddressable = []


class _Session:
    def __init__(self, doc):
        self._doc = doc

    def doc(self):
        return self._doc

    def guard(self, fn):
        return fn()

    def require_writable(self):
        pass


def _session(cell, monkeypatch):
    monkeypatch.setattr(structure_ops, "table_grid", lambda *a, **k: _Layout())
    return _Session(_Doc(_Table(cell)))


def test_set_cell_refuses_an_image_without_confirm(monkeypatch):
    cell = _Cell("Logo\r\x07", images=1)
    session = _session(cell, monkeypatch)

    with pytest.raises(ContentLossRefused) as caught:
        structure_ops.set_cell(session, 1, 1, 1, "Replaced")

    assert caught.value.details["images"] == 1
    assert cell.Range.Text == "Logo\r\x07", "nothing was overwritten"


@pytest.mark.parametrize("kind, key", [("comments", "comments"), ("fields", "fields")])
def test_set_cell_refuses_comments_and_fields(monkeypatch, kind, key):
    cell = _Cell("Content\r\x07", **{kind: 1})
    session = _session(cell, monkeypatch)

    with pytest.raises(ContentLossRefused) as caught:
        structure_ops.set_cell(session, 1, 1, 1, "Replaced")

    assert caught.value.details[key] == 1
    assert cell.Range.Text == "Content\r\x07"


def test_set_cell_writes_an_image_cell_with_confirm_and_reports_it(monkeypatch):
    cell = _Cell("Logo\r\x07", images=1)
    session = _session(cell, monkeypatch)

    out = structure_ops.set_cell(session, 1, 1, 1, "Replaced", confirm=True)

    assert out["written"] is True
    assert out["removed"]["images"] == 1
    assert cell.Range.Text == "Replaced"


def test_set_cell_refuses_a_nested_table_without_confirm(monkeypatch):
    cell = _Cell("\rnested\r\x07", nested_tables=1)
    session = _session(cell, monkeypatch)

    with pytest.raises(ContentLossRefused) as caught:
        structure_ops.set_cell(session, 1, 1, 1, "Replaced")

    assert caught.value.details["tables"] == 1, (
        "the containing table is not counted; the nested one is"
    )
    assert "\rnested\r\x07" == cell.Range.Text


def test_set_cell_does_not_count_the_containing_table(monkeypatch):
    """Every cell's Range.Tables names its containing table. Counting it would
    make every cell write require confirm for a table it does not delete."""
    cell = _Cell("Plain\r\x07")
    session = _session(cell, monkeypatch)

    out = structure_ops.set_cell(session, 1, 1, 1, "Written")

    assert out["written"] is True
    assert out["removed"]["tables"] == 0


def test_fill_refuses_a_nested_table_without_confirm(monkeypatch):
    cell = _Cell("\rnested\r\x07", nested_tables=1)
    session = _session(cell, monkeypatch)

    with pytest.raises(ContentLossRefused):
        structure_ops.edit_table(
            session, None, None, "fill", table_index=1, row=1, column=1,
            value="Replaced",
        )
    assert "\rnested\r\x07" == cell.Range.Text


def test_fill_writes_a_protected_cell_with_confirm(monkeypatch):
    cell = _Cell("Logo\r\x07", images=1)
    session = _session(cell, monkeypatch)

    out = structure_ops.edit_table(
        session, None, None, "fill", table_index=1, row=1, column=1,
        value="Replaced", confirm=True,
    )

    assert out["written"] is True
    assert out["removed"]["images"] == 1
    assert cell.Range.Text == "Replaced"


def test_fill_still_writes_a_plain_cell_without_confirm(monkeypatch):
    cell = _Cell("Plain\r\x07")
    session = _session(cell, monkeypatch)

    out = structure_ops.edit_table(
        session, None, None, "fill", table_index=1, row=1, column=1,
        value="Written",
    )

    assert out["written"] is True
    assert cell.Range.Text == "Written"


def test_set_cell_tool_exposes_confirm():
    """The appended confirm must be reachable from the MCP surface, or a caller
    can never authorise a cell that holds an image or nested table."""
    import asyncio

    from word_mcp.server import mcp

    tools = asyncio.run(mcp.list_tools())
    tool = next(t for t in tools if t.name == "set_cell")
    assert "confirm" in tool.inputSchema["properties"]
