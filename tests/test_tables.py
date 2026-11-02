"""Deterministic table helpers: colour conversion, spans and merged matrices."""

import pytest

from word_mcp.context import (
    _place_by_addresses,
    _place_by_spans,
    table_grid,
    table_matrix,
    visual_cell,
)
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


def test_a_horizontal_merge_keeps_the_visual_column_of_the_next_cell():
    addresses = {
        1: [((1, 1), "a"), ((1, 2), "b"), ((1, 3), "c")],
        2: [((2, 1), "merged"), ((2, 2), "23")],
    }
    spans = [
        [(1, False, True, False)] * 3,
        [(2, False, True, False), (1, False, True, False)],
    ]
    layout = _place_by_spans(addresses, spans, 2, 3)
    assert layout.grid_source == "ooxml_grid_spans"
    assert layout.cells == [["a", "b", "c"], ["merged", "", "23"]]
    assert layout.merged_positions == [{"row": 2, "column": 2}]
    assert layout.word_unaddressable == [{"row": 2, "column": 3}]
    # Visual (2,3) is the cell Word reports at its compressed address (2,2).
    assert visual_cell(layout, 2, 3) == (2, 2)
    with pytest.raises(InvalidArgument):
        visual_cell(layout, 2, 2)  # a merged continuation is not a cell


def test_a_vertical_continuation_row_is_blank_and_not_addressable():
    addresses = {
        1: [((1, 1), "top"), ((1, 2), "a")],
        2: [((2, 2), "b")],
    }
    spans = [
        [(1, False, True, True), (1, False, True, False)],
        [(1, False, False, True), (1, False, True, False)],
    ]
    layout = _place_by_spans(addresses, spans, 2, 2)
    assert layout.cells == [["top", "a"], ["", "b"]]
    assert layout.merged_positions == [{"row": 2, "column": 1}]
    with pytest.raises(InvalidArgument):
        visual_cell(layout, 2, 1)
    assert visual_cell(layout, 2, 2) == (2, 2)


def test_span_alignment_refuses_to_guess_when_counts_cannot_match():
    addresses = {1: [((1, 1), "a")]}
    # Two non-vMerge origins cannot be reconciled with one Word cell.
    spans = [[(1, False, True, False), (1, False, True, False)]]
    fallback = _place_by_addresses(addresses, 1, 1)
    layout = _place_by_spans(addresses, spans, 1, 1)
    assert layout.grid_source == "cell_addresses"
    assert layout.cells == fallback.cells


class _RecordSession:
    """The undo-record surface `_without_open_undo_record` needs."""

    def __init__(self, open_record: bool = True, label: str = "set_cell"):
        self._undo_open = open_record
        self.undo_label = label
        self.calls: list[tuple] = []

    def guard(self, fn):
        return fn()

    def end_undo(self, opened):
        self.calls.append(("end", opened))
        self._undo_open = False
        return True

    def begin_undo(self, label="word-mcp"):
        self.calls.append(("begin", label))
        self._undo_open = True
        self.undo_label = label
        return True


def test_a_merged_grid_read_suspends_and_reopens_the_record_with_its_label():
    from word_mcp.context import _without_open_undo_record

    session = _RecordSession()
    with _without_open_undo_record(session):
        assert session._undo_open is False, "the OOXML read runs with no record"
    assert session.calls == [("end", True), ("begin", "set_cell")], (
        "the record is reopened so the write that follows still groups"
    )
    assert session._undo_open is True


def test_a_failed_grid_read_still_reopens_the_record():
    from word_mcp.context import _without_open_undo_record

    session = _RecordSession()
    with pytest.raises(RuntimeError):
        with _without_open_undo_record(session):
            raise RuntimeError("read failed")
    assert session.calls == [("end", True), ("begin", "set_cell")]
    assert session._undo_open is True


def test_a_grid_read_with_no_open_record_leaves_word_alone():
    from word_mcp.context import _without_open_undo_record

    session = _RecordSession(open_record=False)
    with _without_open_undo_record(session):
        pass
    assert session.calls == []


def test_a_post_write_grid_read_never_suspends_the_record():
    """`ooxml=False` is the read-back path: it must not close the record."""

    class _Coll:
        def __iter__(self):
            return iter(self.items)

        def __init__(self, items):
            self.items = items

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
            Cells = _Coll([_Cell(1, 1, "a\r"), _Cell(1, 2, "b\r")])

            @property
            def WordOpenXML(self):
                raise AssertionError("a post-write read must not touch WordOpenXML")

    session = _RecordSession()
    layout = table_grid(session, _Table(), ooxml=False)
    assert layout.grid_source == "cell_addresses"
    assert layout.cells == [["a", "b"], ["", ""]]
    assert session.calls == [], "no undo record was closed or reopened"


def test_a_pre_write_merged_read_suspends_the_record_and_reads_the_spans():
    """The one place the suspension is allowed: before the first write."""

    ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    xml = (
        f'<w:document xmlns:w="{ns}"><w:body><w:tbl><w:tr><w:tc>'
        '<w:tcPr><w:gridSpan w:val="2"/></w:tcPr>'
        "<w:p><w:r><w:t>Merged</w:t></w:r></w:p>"
        "</w:tc></w:tr></w:tbl></w:body></w:document>"
    )

    class _Coll:
        def __iter__(self):
            return iter([_Cell()])

    class _Cell:
        RowIndex = 1
        ColumnIndex = 1
        Range = type("R", (), {"Text": "Merged\r"})()

    class _Table:
        class Rows:
            Count = 1

        class Columns:
            Count = 2

        class Range:
            Cells = _Coll()
            WordOpenXML = xml

    session = _RecordSession()
    layout = table_grid(session, _Table())
    assert layout.grid_source == "ooxml_grid_spans"
    assert layout.cells == [["Merged", ""]]
    assert layout.merged_positions == [{"row": 1, "column": 2}]
    assert session.calls == [("end", True), ("begin", "set_cell")]
