"""Deterministic table helpers: colour conversion, spans and merged matrices."""

import pytest

from word_mcp.context import table_matrix
from word_mcp.errors import InvalidArgument
from word_mcp.operations.structure import _span, _word_color


def test_word_color_is_bgr():
    assert _word_color("#112233") == 0x332211
    assert _word_color("000000") == 0
    with pytest.raises(InvalidArgument):
        _word_color("#12345")


def test_span_validation():
    assert _span(5, 2, None, "row") == (2, 2)
    assert _span(5, 2, 4, "row") == (2, 4)
    for bad in ((0, None), (3, 2), (1, 6)):
        with pytest.raises(InvalidArgument):
            _span(5, bad[0], bad[1], "row")


def test_table_matrix_places_a_merged_cell_once():
    class _Coll:
        def __init__(self, items):
            self.items = items

        def __iter__(self):
            return iter(self.items)

    class _Cell:
        def __init__(self, row, column, text):
            self.RowIndex = row
            self.ColumnIndex = column
            self.Range = type("R", (), {"Text": text})()

    class _Table:
        class Rows:
            Count = 2

        class Columns:
            Count = 2

        class Range:
            Cells = _Coll([_Cell(1, 1, "a\r"), _Cell(2, 2, "b\r")])

    class _Session:
        def guard(self, fn):
            return fn()

    assert table_matrix(_Session(), _Table()) == [["a", ""], ["", "b"]]
