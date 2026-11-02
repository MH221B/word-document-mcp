"""Invalid arguments must be refused before the first property is written.

A loop that validates each key as it applies it raises `invalid_argument`
halfway through: the document has already changed, but `mutate` classifies that
code as a pre-write refusal. These tests model a write that is observable, so
the old code fails on the recorded property rather than on the exception alone.
"""

from __future__ import annotations

import pytest

from word_mcp.errors import InvalidArgument
from word_mcp.history import ChangeStack
from word_mcp.operations import structure as structure_ops
from word_mcp.operations import styles as style_ops


class _Session:
    def __init__(self, doc):
        self._doc = doc

    def doc(self):
        return self._doc

    def guard(self, fn):
        return fn()

    def require_writable(self):
        pass


# --------------------------------------------------------------- page_setup


class _Writes:
    """Base for fakes that record every property assignment."""

    def __init__(self):
        object.__setattr__(self, "writes", [])

    def __setattr__(self, name, value):
        if name == "writes":
            object.__setattr__(self, name, value)
        else:
            self.writes.append((name, value))
            object.__setattr__(self, name, value)


class _TextColumns:
    def __init__(self):
        self.count = 1

    def SetCount(self, value):
        self.count = value


class _PageSetup(_Writes):
    Orientation = 0  # wdOrientPortrait

    def __init__(self):
        super().__init__()
        self.TextColumns = _TextColumns()
        self.writes.clear()  # construction is not a page setup write


class _Section:
    def __init__(self, setup):
        self.PageSetup = setup


class _Sections:
    Count = 1

    def __init__(self, section):
        self._section = section

    def __call__(self, number):
        return self._section


class _LayoutDoc:
    def __init__(self, section):
        self.Sections = _Sections(section)


def _layout_session(setup):
    return _Session(_LayoutDoc(_Section(setup)))


def test_page_setup_unknown_property_is_refused_before_any_property_is_set():
    setup = _PageSetup()

    with pytest.raises(InvalidArgument) as refused:
        structure_ops.edit_page_layout(
            _layout_session(setup), None, "page_setup", section=1,
            points={"top_margin": 10, "not_a_margin": 5},
        )

    assert "not_a_margin" in str(refused.value)
    assert setup.writes == [], "no page setup property may be written"


def test_page_setup_known_properties_are_still_applied_together():
    setup = _PageSetup()

    out = structure_ops.edit_page_layout(
        _layout_session(setup), None, "page_setup", section=1,
        points={"top_margin": 10, "bottom_margin": 12},
    )

    assert ("TopMargin", 10) in setup.writes
    assert ("BottomMargin", 12) in setup.writes
    assert out["applied"] == {"top_margin": 10, "bottom_margin": 12}


# ----------------------------------------------------------- cell formatting


class _Shading(_Writes):
    BackgroundPatternColor = 0


class _Font(_Writes):
    Bold = False


class _CellRange:
    Text = "plain\r\x07"

    def __init__(self):
        self.Font = _Font()


class _Cell(_Writes):
    Width = 0

    def __init__(self):
        super().__init__()
        self.Range = _CellRange()
        self.Shading = _Shading()
        self.Tables = type("Collection", (), {"Count": 0})()
        self.writes.clear()  # construction is not a formatting write


class _Table:
    def __init__(self, cell):
        self._cell = cell
        self.Rows = type("Collection", (), {"Count": 1})()
        self.Columns = type("Collection", (), {"Count": 1})()
        self.Range = cell.Range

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


class _CellLayout:
    rows = 1
    columns = 1
    cells = [["cell"]]
    addresses = {(1, 1): (1, 1)}
    merged_positions: list = []
    word_unaddressable: list = []


def _cell_session(cell, monkeypatch):
    monkeypatch.setattr(structure_ops, "table_grid", lambda *a, **k: _CellLayout())
    return _Session(_Doc(_Table(cell)))


def test_format_cell_unknown_property_is_refused_before_the_known_one(monkeypatch):
    cell = _Cell()
    session = _cell_session(cell, monkeypatch)

    with pytest.raises(InvalidArgument) as refused:
        structure_ops.edit_table(
            session, None, None, "format_cell", table_index=1, row=1, column=1,
            formatting={"background": 3, "not_a_cell_property": 1},
        )

    assert "not_a_cell_property" in str(refused.value)
    assert cell.Shading.writes == [], "the known property must not be written"
    assert cell.writes == []


def test_format_cell_unknown_font_property_is_refused_before_the_known_one(
    monkeypatch,
):
    cell = _Cell()
    session = _cell_session(cell, monkeypatch)

    with pytest.raises(InvalidArgument) as refused:
        structure_ops.edit_table(
            session, None, None, "format_cell", table_index=1, row=1, column=1,
            formatting={"font": {"Bold": True, "NotAFontProperty": 1}},
        )

    assert "NotAFontProperty" in str(refused.value)
    assert cell.Range.Font.writes == []


def test_format_cell_applies_valid_formatting(monkeypatch):
    cell = _Cell()
    session = _cell_session(cell, monkeypatch)

    structure_ops.edit_table(
        session, None, None, "format_cell", table_index=1, row=1, column=1,
        formatting={"background": 3, "width": 20, "font": {"Bold": True}},
    )

    assert ("BackgroundPatternColor", 3) in cell.Shading.writes
    assert ("Width", 20) in cell.writes
    assert ("Bold", True) in cell.Range.Font.writes


# ---------------------------------------------------------- style formatting


class _StyleProperties(_Writes):
    def Reset(self):
        pass


class _Style:
    def __init__(self):
        self.Font = _StyleProperties()
        self.ParagraphFormat = _StyleProperties()


class _Styles:
    def __init__(self):
        self.added: list[tuple[str, int]] = []
        self.looked_up: list[str] = []
        self.style = _Style()

    def Add(self, name, kind):
        self.added.append((name, kind))
        return self.style

    def __call__(self, name):
        self.looked_up.append(name)
        return self.style


class _StylesDoc:
    def __init__(self):
        self.Styles = _Styles()


def test_manage_style_create_refuses_an_unknown_key_before_creating():
    doc = _StylesDoc()

    with pytest.raises(InvalidArgument) as refused:
        style_ops.manage_style(
            _Session(doc), ChangeStack(), None, "create", name="NewStyle",
            formatting={"Bold": True, "NotAStyleProperty": 1},
        )

    assert "NotAStyleProperty" in str(refused.value)
    assert doc.Styles.added == [], "the style must not be created"
    assert doc.Styles.style.Font.writes == []


def test_manage_style_update_refuses_an_unknown_key_before_writing():
    doc = _StylesDoc()

    with pytest.raises(InvalidArgument) as refused:
        style_ops.manage_style(
            _Session(doc), ChangeStack(), None, "update", name="Existing",
            formatting={"Bold": True, "NotAStyleProperty": 1},
        )

    assert "NotAStyleProperty" in str(refused.value)
    assert doc.Styles.style.Font.writes == []


def test_manage_style_still_applies_known_formatting():
    doc = _StylesDoc()

    style_ops.manage_style(
        _Session(doc), ChangeStack(), None, "update", name="Existing",
        formatting={"Bold": True, "Alignment": 1},
    )

    assert ("Bold", True) in doc.Styles.style.Font.writes
    assert ("Alignment", 1) in doc.Styles.style.ParagraphFormat.writes
