"""Opt-in live tests for table reads, writes and structural actions.

The fixture has one table with a merged, an empty and a multi-paragraph cell,
plus a plain table for the actions Word refuses on merged cells. Every count and
matrix is read back from Word; nothing here trusts the builder's Python objects.
`_grouped` mirrors `server.mutate`, so the undo record is the one a client sees.
"""

import pytest

from word_mcp import context, inspect
from word_mcp.errors import (
    ContentLossRefused,
    ExpectMismatch,
    InvalidArgument,
    TargetNotFound,
    WordMcpError,
)
from word_mcp.history import ChangeStack
from word_mcp.operations import structure as structure_ops

pytestmark = pytest.mark.integration


def _grouped(session, fn, label: str = "table") -> dict:
    """One worker job shaped like server.mutate, including the undo record."""

    def operation():
        session.begin_call()
        session.begin_change("structure")
        opened = session.begin_undo(label)
        try:
            out = fn()
        except BaseException:
            session.end_undo(opened)
            raise
        grouped = session.end_undo(opened)
        session.settle_index()
        out["undo_grouped"] = bool(grouped)
        return out

    return session.call_operation(operation)


def _edit(session, **kwargs) -> dict:
    target = kwargs.pop("target", None)
    spec = inspect.TargetSpec.from_dict(target) if target else None
    return _grouped(
        session,
        lambda: structure_ops.edit_table(
            session, ChangeStack(), inspect.resolve, spec=spec, **kwargs
        ),
    )


def _read(session, table_index=None) -> dict:
    return session.call_operation(
        lambda: structure_ops.read_tables(session, table_index)
    )


def _matrix(session, table_index: int = 1) -> list[list[str]]:
    return _read(session, table_index)["tables"][0]["cells"]


def _cell_text(session, table_index: int, row: int, column: int) -> str:
    return session.call_operation(
        lambda: str(
            session.doc().Tables(table_index).Cell(row, column).Range.Text
        ).rstrip("\r\x07")
    )


def _column(session, table_index: int, column: int) -> list[str]:
    def read():
        table = session.doc().Tables(table_index)
        return [
            str(table.Cell(row, column).Range.Text).rstrip("\r\x07")
            for row in range(1, int(table.Rows.Count) + 1)
        ]

    return session.call_operation(read)


def _counts(session, table_index: int) -> tuple[int, int, int]:
    def read():
        table = session.doc().Tables(table_index)
        return (
            int(table.Rows.Count),
            int(table.Columns.Count),
            int(session.doc().Tables.Count),
        )

    return session.call_operation(read)


def test_live_tables_reads_every_table_and_one_from_word(tables_document):
    session = tables_document.session
    everything = _read(session)
    assert everything["count"] == 3
    assert [table["table"] for table in everything["tables"]] == [1, 2, 3]

    complex_table = everything["tables"][0]
    working_table = everything["tables"][1]
    vertical_table = everything["tables"][2]
    assert complex_table["rows"] == 5 and complex_table["columns"] == 3
    assert complex_table["cells"] == tables_document["complex"]["cells"]
    assert complex_table["merged_positions"] == tables_document["complex"]["merged_positions"]
    assert working_table["cells"] == tables_document["working"]["cells"]
    assert working_table["merged_positions"] == []
    assert vertical_table["cells"] == tables_document["vertical"]["cells"]
    assert vertical_table["merged_positions"] == tables_document["vertical"]["merged_positions"]

    one = _read(session, 2)
    assert one["count"] == 3
    assert [table["table"] for table in one["tables"]] == [2]
    assert one["tables"][0]["cells"] == working_table["cells"]

    # The matrix must equal what Word itself reports for every addressable cell.
    def word_cells():
        table = session.doc().Tables(1)
        return {
            (int(cell.RowIndex), int(cell.ColumnIndex)): str(cell.Range.Text).rstrip(
                "\r\x07"
            )
            for cell in table.Range.Cells
        }

    for (row, column), text in session.call_operation(word_cells).items():
        assert complex_table["cells"][row - 1][column - 1] == text, (row, column)

    # document_context uses the same table_matrix, so it cannot drift.
    ctx = session.call_operation(lambda: context.document_context(session))
    assert [table["cells"] for table in ctx["tables"]] == [
        complex_table["cells"],
        working_table["cells"],
        vertical_table["cells"],
    ]


def test_live_tables_matrix_keeps_merged_empty_and_multi_paragraph_cells(
    tables_document,
):
    session = tables_document.session
    matrix = _matrix(session, 1)
    complex_manifest = tables_document["complex"]

    assert matrix == complex_manifest["cells"]
    empty_row, empty_column = complex_manifest["empty_cell"]
    assert matrix[empty_row - 1][empty_column - 1] == ""
    multi_row, multi_column = complex_manifest["multi_paragraph_cell"]
    assert matrix[multi_row - 1][multi_column - 1] == "two\rparagraphs"
    assert _cell_text(session, 1, multi_row, multi_column) == "two\rparagraphs"

    # A merged cell appears once, at Word's own origin; the position Word will
    # not address is empty in the matrix.
    merged = complex_manifest["merged_positions"][0]
    assert matrix[merged["row"] - 1][merged["column"] - 1] == ""
    assert complex_manifest["merged_positions"] == [
        {"row": 4, "column": 3}
    ]
    origin_row, origin_column = complex_manifest["merged_origin"]
    assert matrix[origin_row - 1][origin_column - 1] == "Merged region"
    assert _cell_text(session, 1, origin_row, origin_column) == "Merged region"
    with pytest.raises(WordMcpError):
        session.call_operation(
            lambda: session.guard(
                lambda: session.doc().Tables(1).Cell(merged["row"], merged["column"])
            )
        )

    # A vertical merge leaves the continuation position empty too, and Word
    # refuses the whole Row object on this table.
    vertical = _matrix(session, 3)
    assert vertical == tables_document["vertical"]["cells"]
    assert vertical[2][0] == ""
    with pytest.raises(WordMcpError):
        session.call_operation(
            lambda: session.guard(lambda: session.doc().Tables(3).Cell(3, 1))
        )
    with pytest.raises(WordMcpError):
        session.call_operation(
            lambda: session.guard(lambda: session.doc().Tables(3).Rows(3))
        )


def test_live_tables_set_cell_writes_reads_back_and_refuses_stale_or_merged(
    tables_document,
):
    session = tables_document.session
    out = _grouped(
        session,
        lambda: structure_ops.set_cell(session, 1, 2, 3, "written", expect=""),
    )
    assert out["previous"] == ""
    assert out["text"] == "written"
    assert _cell_text(session, 1, 2, 3) == "written"
    assert _matrix(session, 1)[1][2] == "written"

    with pytest.raises(ExpectMismatch):
        _grouped(
            session,
            lambda: structure_ops.set_cell(
                session, 1, 2, 3, "clobbered", expect="not the cell"
            ),
        )
    assert _cell_text(session, 1, 2, 3) == "written"

    merged = tables_document["complex"]["merged_positions"][0]
    with pytest.raises(InvalidArgument) as refused:
        _grouped(
            session,
            lambda: structure_ops.set_cell(
                session, 1, merged["row"], merged["column"], "clobbered"
            ),
        )
    assert refused.value.details["row"] == merged["row"]
    assert refused.value.details["column"] == merged["column"]
    assert _matrix(session, 1)[merged["row"] - 1][merged["column"] - 1] == ""

    # Writing the merged origin changes the merged cell once, and the neighbour
    # keeps its own text: the write does not leak into the next column.
    origin_row, origin_column = tables_document["complex"]["merged_origin"]
    out = _grouped(
        session,
        lambda: structure_ops.set_cell(
            session, 1, origin_row, origin_column, "merged cell write"
        ),
    )
    assert out["previous"] == "Merged region"
    assert out["merged"] is True
    assert out["merged_positions"] == [{"row": 4, "column": 3}]
    assert _cell_text(session, 1, origin_row, origin_column) == "merged cell write"
    assert _cell_text(session, 1, 4, 2) == "3"

    with pytest.raises(TargetNotFound):
        _grouped(
            session,
            lambda: structure_ops.set_cell(session, 9, 1, 1, "x"),
        )


def test_live_tables_fill_writes_one_cell_and_honours_expect(tables_document):
    session = tables_document.session
    out = _edit(
        session, action="fill", table_index=2, row=2, column=2, value="99",
        expect="3",
    )
    assert out["previous"] == "3"
    assert out["text"] == "99"
    assert _cell_text(session, 2, 2, 2) == "99"
    assert _matrix(session, 2)[1][1] == "99"

    with pytest.raises(ExpectMismatch):
        _edit(
            session, action="fill", table_index=2, row=2, column=2,
            value="bad", expect="3",
        )
    assert _cell_text(session, 2, 2, 2) == "99"

    merged = tables_document["complex"]["merged_positions"][0]
    with pytest.raises(InvalidArgument):
        _edit(
            session, action="fill", table_index=1, row=merged["row"],
            column=merged["column"], value="x",
        )
    with pytest.raises(InvalidArgument):
        _edit(session, action="fill", table_index=2, row=0, column=1, value="x")


def test_live_tables_sort_ascending_and_descending_excludes_the_header(
    tables_document,
):
    session = tables_document.session
    _edit(session, action="sort", table_index=2, column=2, sort_order="ascending")
    assert _column(session, 2, 1) == ["Name", "A", "B", "C"]
    _edit(session, action="sort", table_index=2, column=2, sort_order="descending")
    assert _column(session, 2, 1) == ["Name", "C", "B", "A"]

    with pytest.raises(InvalidArgument):
        _edit(session, action="sort", table_index=2, column=2, sort_order="sideways")
    with pytest.raises(InvalidArgument) as refused:
        _edit(session, action="sort", table_index=1, column=1)
    assert refused.value.details["merged_positions"] == [
        {"row": 4, "column": 3}
    ]


def test_live_tables_width_shading_alignment_bold_autofit_and_borders(
    tables_document,
):
    session = tables_document.session

    # Table-wide width first, while every column still has a uniform width.
    table_width = _edit(session, action="width", table_index=2, width=240)
    assert table_width["preferred_width_type"] == 3
    assert abs(table_width["actual_width"] - 240) < 0.5
    assert abs(
        session.call_operation(
            lambda: float(session.doc().Tables(2).PreferredWidth)
        )
        - 240
    ) < 0.5

    column_width = _edit(
        session, action="width", table_index=2, column=2, width=72
    )
    assert abs(column_width["actual_width"] - 72) < 1
    assert abs(
        session.call_operation(lambda: float(session.doc().Tables(2).Columns(2).Width))
        - 72
    ) < 1
    with pytest.raises(InvalidArgument):
        _edit(session, action="width", table_index=2, column=9, width=72)
    with pytest.raises(InvalidArgument):
        _edit(session, action="width", table_index=2)
    with pytest.raises(InvalidArgument) as refused:
        _edit(session, action="width", table_index=1, column=1, width=72)
    assert refused.value.details["merged_positions"]

    shade = _edit(
        session, action="shading", table_index=2, row=2, row_end=3,
        column=1, column_end=2, shading="#112233",
    )
    assert shade["word_colour"] == 0x332211
    for row in (2, 3):
        for column in (1, 2):
            assert session.call_operation(
                lambda r=row, c=column: int(
                    session.doc().Tables(2).Cell(r, c).Shading.BackgroundPatternColor
                )
            ) == 0x332211
    with pytest.raises(InvalidArgument):
        _edit(session, action="shading", table_index=2, row=1, column=1, shading="#12345")
    with pytest.raises(InvalidArgument) as refused:
        _edit(
            session, action="shading", table_index=1, row=1, row_end=5,
            column=1, column_end=3, shading="#112233",
        )
    assert refused.value.details["merged_positions"] == [
        {"row": 4, "column": 3}
    ]

    _edit(session, action="alignment", table_index=2, alignment="center")
    assert session.call_operation(
        lambda: int(session.doc().Tables(2).Rows.Alignment)
    ) == 1
    with pytest.raises(InvalidArgument):
        _edit(session, action="alignment", table_index=2, alignment="justify")

    _edit(session, action="bold", table_index=2, bold=True)
    assert session.call_operation(
        lambda: bool(session.doc().Tables(2).Range.Font.Bold)
    ) is True
    _edit(session, action="bold", table_index=2, bold=False)
    assert session.call_operation(
        lambda: bool(session.doc().Tables(2).Range.Font.Bold)
    ) is False
    with pytest.raises(InvalidArgument):
        _edit(session, action="bold", table_index=2)

    _edit(session, action="autofit", table_index=2, autofit="fixed")
    assert session.call_operation(
        lambda: bool(session.doc().Tables(2).AllowAutoFit)
    ) is False
    _edit(session, action="autofit", table_index=2, autofit="content")
    assert session.call_operation(
        lambda: bool(session.doc().Tables(2).AllowAutoFit)
    ) is True
    _edit(session, action="autofit", table_index=2, autofit="window")
    assert session.call_operation(
        lambda: int(session.doc().Tables(2).PreferredWidthType)
    ) == 2
    with pytest.raises(InvalidArgument):
        _edit(session, action="autofit", table_index=2, autofit="stretch")

    _edit(session, action="borders", table_index=2, borders="single")
    assert session.call_operation(
        lambda: (
            int(session.doc().Tables(2).Borders.InsideLineStyle),
            int(session.doc().Tables(2).Borders.OutsideLineStyle),
        )
    ) == (1, 1)
    _edit(session, action="borders", table_index=2, borders="double")
    assert session.call_operation(
        lambda: (
            int(session.doc().Tables(2).Borders.InsideLineStyle),
            int(session.doc().Tables(2).Borders.OutsideLineStyle),
        )
    ) == (7, 7)
    _edit(session, action="borders", table_index=2, borders="none")
    assert session.call_operation(
        lambda: (
            int(session.doc().Tables(2).Borders.InsideLineStyle),
            int(session.doc().Tables(2).Borders.OutsideLineStyle),
        )
    ) == (0, 0)
    with pytest.raises(InvalidArgument):
        _edit(session, action="borders", table_index=2, borders="triple")


def test_live_tables_add_rows_and_columns_honour_the_counts(tables_document):
    session = tables_document.session
    assert _counts(session, 2)[:2] == (4, 3)
    out = _edit(session, action="add_rows", table_index=2, rows=2)
    assert out["rows"] == 6
    out = _edit(session, action="add_columns", table_index=2, columns=2)
    assert out["columns"] == 5
    assert _counts(session, 2)[:2] == (6, 5)


def test_live_tables_delete_rows_and_columns_guard_and_count(tables_document):
    session = tables_document.session
    with pytest.raises(ContentLossRefused):
        _edit(session, action="delete_rows", table_index=2, row=2, row_end=3)
    assert _counts(session, 2)[:2] == (4, 3)

    deleted = _edit(
        session, action="delete_rows", table_index=2, row=2, row_end=3,
        confirm=True,
    )
    assert deleted["deleted_rows"] == [2, 3]
    assert deleted["removed"]["tables"] == 1
    assert _counts(session, 2)[:2] == (2, 3)
    assert _column(session, 2, 1) == ["Name", "B"]

    with pytest.raises(ContentLossRefused):
        _edit(session, action="delete_columns", table_index=2, column=3)
    assert _counts(session, 2)[1] == 3
    deleted = _edit(
        session, action="delete_columns", table_index=2, column=3, confirm=True
    )
    assert deleted["deleted_columns"] == [3, 3]
    assert _counts(session, 2)[1] == 2
    assert _column(session, 2, 1) == ["Name", "B"]

    # The pre-existing single-row and single-column actions get the same guard.
    with pytest.raises(ContentLossRefused):
        _edit(session, action="delete_row", table_index=2, row=2)
    assert _counts(session, 2)[0] == 2
    deleted = _edit(
        session, action="delete_row", table_index=2, row=2, confirm=True
    )
    assert deleted["deleted_row"] == 2
    assert _counts(session, 2)[0] == 1
    with pytest.raises(ContentLossRefused):
        _edit(session, action="delete_column", table_index=2, column=2)
    assert _counts(session, 2)[1] == 2
    deleted = _edit(
        session, action="delete_column", table_index=2, column=2, confirm=True
    )
    assert deleted["deleted_column"] == 2
    assert _counts(session, 2)[1] == 1

    with pytest.raises(InvalidArgument) as refused:
        _edit(session, action="delete_rows", table_index=1, row=3, row_end=4)
    assert refused.value.details["merged_positions"] == [
        {"row": 4, "column": 3}
    ]
    with pytest.raises(InvalidArgument):
        _edit(session, action="delete_columns", table_index=1, column=1)

    with pytest.raises(InvalidArgument) as refused:
        _edit(session, action="delete_rows", table_index=3, row=2)
    assert refused.value.details["merged_positions"] == [
        {"row": 3, "column": 1}
    ]
    with pytest.raises(InvalidArgument):
        _edit(session, action="sort", table_index=3, column=1)


def test_live_tables_delete_table_requires_confirm(tables_document):
    session = tables_document.session
    with pytest.raises(ContentLossRefused):
        _edit(session, action="delete_table", table_index=1)
    assert _counts(session, 1)[2] == 3

    with pytest.raises(ExpectMismatch):
        _edit(session, action="delete_table", table_index=1, expect="not the table")
    assert _counts(session, 1)[2] == 3

    deleted = _edit(session, action="delete_table", table_index=1, confirm=True)
    assert deleted["deleted"] is True
    assert deleted["removed"]["tables"] == 1
    assert _counts(session, 1)[2] == 2
    assert _matrix(session, 1) == tables_document["working"]["cells"]


def test_live_tables_merge_cells_is_guarded_and_flattens_the_matrix(tables_document):
    session = tables_document.session
    with pytest.raises(ContentLossRefused):
        _edit(session, action="merge_cells", table_index=2, row=2, column=1)
    assert _counts(session, 2)[1] == 3

    merged = _edit(
        session, action="merge_cells", table_index=2, row=2, column=1,
        confirm=True,
    )
    assert merged["merged"] == [2, 1]
    assert merged["removed"]["tables"] == 1
    matrix = _matrix(session, 2)
    assert matrix[1][0] == "C\r3"
    assert matrix[1][1] == "iii"
    assert matrix[1][2] == ""
    assert tables_document["working"]["cells"][1][2] == "iii"

    with pytest.raises(InvalidArgument):
        _edit(session, action="merge_cells", table_index=1, row=4, column=2)


def test_live_tables_insert_with_header_style_autofit_and_section_end(
    tables_document,
):
    session = tables_document.session
    inserted = _edit(
        session, action="insert",
        target={"text": "Before the tables."},
        rows=3, columns=3,
        values=[["Key", "Value", "Unit"], ["mass", "5", "kg"], ["length", "2", "m"]],
        header=True, style="Table Grid", autofit="content",
    )
    assert inserted["table_index"] == 1, "the inserted table is not the last table"
    assert inserted["tables_now"] == 4
    assert inserted["header_row_repeat"] is True
    assert inserted["autofit"] == "content"
    assert inserted["placement"] == "after"
    assert inserted["at"]["text"] == "Before the tables."

    def read_inserted():
        table = session.doc().Tables(1)
        return {
            "rows": int(table.Rows.Count),
            "columns": int(table.Columns.Count),
            "heading": bool(table.Rows(1).HeadingFormat),
            "autofit": bool(table.AllowAutoFit),
            "style": str(table.Style.NameLocal),
            "cells": [
                [str(table.Cell(row, column).Range.Text).rstrip("\r\x07")
                 for column in range(1, 4)]
                for row in range(1, 4)
            ],
        }

    truth = session.call_operation(read_inserted)
    assert truth["rows"] == 3 and truth["columns"] == 3
    assert truth["heading"] is True
    assert truth["autofit"] is True
    assert truth["style"] == "Table Grid"
    assert truth["cells"][0] == ["Key", "Value", "Unit"]
    assert truth["cells"][2] == ["length", "2", "m"]

    at_end = _edit(
        session, action="insert", placement="section_end", heading="End",
        rows=2, columns=2, values=[["A", "B"], ["1", "2"]],
    )
    assert at_end["table_index"] == 5
    assert at_end["placement"] == "section_end"
    assert "at" not in at_end
    assert _counts(session, 5)[2] == 5
    assert session.call_operation(
        lambda: int(session.doc().Sections.Count)
    ) == 1

    with pytest.raises(InvalidArgument):
        _edit(session, action="insert", placement="section_end")
    with pytest.raises(InvalidArgument):
        _edit(session, action="insert")
    with pytest.raises(InvalidArgument):
        _edit(
            session, action="insert", target={"text": "Before the tables."},
            placement="before", rows=1, columns=1,
        )
    with pytest.raises(InvalidArgument):
        _edit(
            session, action="insert", target={"text": "Alpha"}, rows=1, columns=1
        )
    with pytest.raises(InvalidArgument):
        _edit(
            session, action="insert", target={"text": "Between the tables."},
            rows=1, columns=1, style="No Such Table Style",
        )
    assert _counts(session, 1)[2] == 5


def test_live_tables_read_tables_reports_a_missing_table(tables_document):
    session = tables_document.session
    with pytest.raises(TargetNotFound) as missing:
        _read(session, 4)
    assert missing.value.details["tables"] == 3
