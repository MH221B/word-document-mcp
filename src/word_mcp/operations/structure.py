"""read_tables, set_cell, edit_table, edit_page_layout, edit_fields."""

from __future__ import annotations

from word_mcp.context import table_matrix
from word_mcp.errors import InvalidArgument, WordMcpError
from word_mcp.history import ChangeStack
from word_mcp.operations import check_expect, insert_caption, inspect_removal, pick
from word_mcp.sections import resolve_heading, section_bounds

# Word object-model constants used by the table actions. Values are from the
# public Wd* enums; the live table tests assert each one's effect.
WD_PREFERRED_WIDTH_POINTS = 3
WD_AUTOFIT_FIXED, WD_AUTOFIT_CONTENT, WD_AUTOFIT_WINDOW = 0, 1, 2
WD_ALIGN_ROW_LEFT, WD_ALIGN_ROW_CENTER, WD_ALIGN_ROW_RIGHT = 0, 1, 2
WD_LINE_NONE, WD_LINE_SINGLE, WD_LINE_DOT, WD_LINE_DASH, WD_LINE_DOUBLE = 0, 1, 2, 3, 7
WD_SORT_ASCENDING, WD_SORT_DESCENDING = 0, 1
WD_SORT_FIELD_ALPHANUMERIC = 0
WD_WITH_IN_TABLE = 12


def find_table(session, table_index: int, doc):
    return pick(session, doc.Tables, table_index, "table", "tables")


def read_tables(session, table_index: int | None = None) -> dict:
    """Read every table, or one, as a 2-D cell matrix."""
    doc = session.doc()
    count = int(session.guard(lambda: doc.Tables.Count))
    wanted = range(1, count + 1) if table_index is None else [table_index]
    tables = []
    for number in wanted:
        table = pick(session, doc.Tables, number, "table", "tables")
        rows, columns, merged_positions = _merge_layout(session, table)
        tables.append({
            "table": number,
            "rows": rows,
            "columns": columns,
            "cells": table_matrix(session, table),
            "merged_positions": merged_positions,
        })
    return {"tables": tables, "count": count}


def set_cell(
    session,
    table_index: int,
    row: int,
    column: int,
    text: str,
    expect: str | None = None,
) -> dict:
    """Write one cell, refusing a stale `expect` or a merged-away position."""
    doc = session.doc()
    session.require_writable()
    table = find_table(session, table_index, doc)
    _check_row(session, table, row)
    _check_column(session, table, column)
    cell = _cell_or_merged(session, table, row, column)
    check_expect(session, cell.Range, expect)
    merged_positions = _merge_layout(session, table)[2]
    previous = str(session.guard(lambda: cell.Range.Text)).rstrip("\r\x07")
    session.guard(lambda: setattr(cell.Range, "Text", text))
    return {
        "table": table_index,
        "cell": [row, column],
        "text": text,
        "previous": previous,
        "merged": bool(merged_positions),
        "merged_positions": merged_positions,
    }


def edit_table(
    session,
    stack: ChangeStack,
    resolve,
    action: str,
    spec=None,
    table_index: int = 1,
    row: int = 0,
    column: int = 0,
    rows: int = 1,
    columns: int = 1,
    values: list | None = None,
    formatting: dict | None = None,
    label: str = "Table",
    title: str = "",
    position: str = "below",
    confirm: bool = False,
    row_end: int | None = None,
    column_end: int | None = None,
    value: str = "",
    shading: str = "",
    sort_order: str = "ascending",
    width: float | None = None,
    alignment: str = "",
    bold: bool | None = None,
    autofit: str = "",
    borders: str = "",
    header: bool = False,
    style: str = "",
    placement: str = "after",
    heading: str = "",
    heading_path: str = "",
    expect: str | None = None,
) -> dict:
    doc = session.doc()
    session.require_writable()

    if action == "insert":
        if spec is None and placement != "section_end":
            raise InvalidArgument(
                "action='insert' needs a target, or placement='section_end' with a heading."
            )
        if placement not in ("after", "section_end"):
            raise InvalidArgument(
                f"Unknown placement {placement!r}.", allowed=["after", "section_end"]
            )
        if placement == "section_end" and not heading and not heading_path:
            raise InvalidArgument(
                "placement='section_end' needs heading or heading_path."
            )
        return _insert_table(
            session, resolve, spec, rows, columns, values,
            header=header, style=style, autofit=autofit, placement=placement,
            heading=heading or None, heading_path=heading_path or None,
        )

    table = find_table(session, table_index, doc)

    if action == "add_rows":
        for _ in range(max(1, rows)):
            session.guard(lambda: table.Rows.Add())
        return {"table": table_index, "rows": int(session.guard(lambda: table.Rows.Count))}

    if action == "add_columns":
        for _ in range(max(1, columns)):
            session.guard(lambda: table.Columns.Add())
        return {"table": table_index, "columns": int(session.guard(lambda: table.Columns.Count))}

    if action == "delete_row":
        _check_row(session, table, row)
        _refuse_merged(session, table, action)
        affected = session.guard(lambda: table.Rows(row).Range)
        check_expect(session, affected, expect)
        removed = inspect_removal(session, affected, confirm)
        session.guard(lambda: table.Rows(row).Delete())
        return {
            "table": table_index,
            "deleted_row": row,
            "rows": int(session.guard(lambda: table.Rows.Count)),
            "removed": removed,
        }

    if action == "delete_column":
        _check_column(session, table, column)
        _refuse_merged(session, table, action)
        affected = _column_range(session, table, column)
        check_expect(session, affected, expect)
        removed = inspect_removal(session, affected, confirm)
        session.guard(lambda: table.Columns(column).Delete())
        return {
            "table": table_index,
            "deleted_column": column,
            "columns": int(session.guard(lambda: table.Columns.Count)),
            "removed": removed,
        }

    if action == "delete_rows":
        count = int(session.guard(lambda: table.Rows.Count))
        first, last = _span(count, row, row_end, "row")
        _refuse_merged(session, table, action)
        # Touch every row before deleting any of them, so a merged or protected
        # range fails before the first mutation rather than halfway through.
        for index in range(first, last + 1):
            session.guard(lambda i=index: table.Rows(i).Range.Start)
        affected = session.guard(
            lambda: doc.Range(table.Rows(first).Range.Start, table.Rows(last).Range.End)
        )
        check_expect(session, affected, expect)
        removed = inspect_removal(session, affected, confirm)
        try:
            for index in range(last, first - 1, -1):  # descending keeps indices valid
                session.guard(lambda i=index: table.Rows(i).Delete())
        except WordMcpError as exc:
            raise InvalidArgument(
                "The row range contains a merged cell or a protected range.",
                rows=[first, last], cause=exc.to_dict(),
            ) from exc
        return {
            "table": table_index,
            "deleted_rows": [first, last],
            "rows": int(session.guard(lambda: table.Rows.Count)),
            "removed": removed,
        }

    if action == "delete_columns":
        count = int(session.guard(lambda: table.Columns.Count))
        first, last = _span(count, column, column_end, "column")
        _refuse_merged(session, table, action)
        for index in range(first, last + 1):
            session.guard(lambda i=index: table.Columns(i).Width)
        affected = _column_range(session, table, first, last)
        check_expect(session, affected, expect)
        removed = inspect_removal(session, affected, confirm)
        try:
            for index in range(last, first - 1, -1):
                session.guard(lambda i=index: table.Columns(i).Delete())
        except WordMcpError as exc:
            raise InvalidArgument(
                "The column range contains a merged cell or a protected range.",
                columns=[first, last], cause=exc.to_dict(),
            ) from exc
        return {
            "table": table_index,
            "deleted_columns": [first, last],
            "columns": int(session.guard(lambda: table.Columns.Count)),
            "removed": removed,
        }

    if action == "merge_cells":
        _check_row(session, table, row)
        _check_column(session, table, column)
        if column + 1 > int(session.guard(lambda: table.Columns.Count)):
            raise InvalidArgument(
                "action='merge_cells' needs a cell to the right of the anchor.",
                column=column,
            )
        first_cell = _cell_or_merged(session, table, row, column)
        second_cell = _cell_or_merged(session, table, row, column + 1)
        affected = session.guard(
            lambda: doc.Range(first_cell.Range.Start, second_cell.Range.End)
        )
        check_expect(session, affected, expect)
        removed = inspect_removal(session, affected, confirm)
        session.guard(lambda: first_cell.Merge(second_cell))
        return {
            "table": table_index,
            "merged": [row, column],
            "removed": removed,
        }

    if action == "split_cell":
        _check_row(session, table, row)
        _check_column(session, table, column)
        if rows < 1 or columns < 1:
            raise InvalidArgument(
                "action='split_cell' needs rows and columns >= 1.",
                rows=rows, columns=columns,
            )
        cell = _cell_or_merged(session, table, row, column)
        session.guard(lambda: cell.Split(rows, columns))
        return {"table": table_index, "split": [row, column]}

    if action == "format_cell":
        _check_row(session, table, row)
        _check_column(session, table, column)
        cell = _cell_or_merged(session, table, row, column)
        _apply_cell_formatting(session, cell, formatting or {})
        merged_positions = _merge_layout(session, table)[2]
        return {
            "table": table_index,
            "cell": [row, column],
            "applied": formatting or {},
            "merged": bool(merged_positions),
            "merged_positions": merged_positions,
        }

    if action == "fill":
        _check_row(session, table, row)
        _check_column(session, table, column)
        cell = _cell_or_merged(session, table, row, column)
        check_expect(session, cell.Range, expect)
        merged_positions = _merge_layout(session, table)[2]
        previous = str(session.guard(lambda: cell.Range.Text)).rstrip("\r\x07")
        session.guard(lambda: setattr(cell.Range, "Text", value))
        return {
            "table": table_index,
            "filled": [row, column],
            "text": value,
            "previous": previous,
            "merged": bool(merged_positions),
            "merged_positions": merged_positions,
        }

    if action == "sort":
        _check_column(session, table, column)
        if sort_order not in ("ascending", "descending"):
            raise InvalidArgument(
                f"Unknown sort_order {sort_order!r}.",
                allowed=["ascending", "descending"],
            )
        _refuse_merged(session, table, action)
        order = WD_SORT_ASCENDING if sort_order == "ascending" else WD_SORT_DESCENDING
        try:
            # Positional args: named-argument dispatch for Table.Sort differs by
            # build.
            session.guard(
                lambda: table.Sort(True, column, WD_SORT_FIELD_ALPHANUMERIC, order)
            )
        except WordMcpError as exc:
            raise InvalidArgument(
                "Word could not sort this table.", column=column, cause=exc.to_dict()
            ) from exc
        return {
            "table": table_index,
            "sorted_by_column": column,
            "order": sort_order,
            "header_excluded": True,
        }

    if action == "width":
        if width is None:
            raise InvalidArgument("action='width' needs width in points.")
        if column:
            _check_column(session, table, column)
            _refuse_merged(session, table, action)
            session.guard(lambda: setattr(table.Columns(column), "Width", width))
            actual = float(session.guard(lambda: table.Columns(column).Width))
            return {
                "table": table_index,
                "column": column,
                "width": width,
                "actual_width": actual,
            }
        session.guard(lambda: setattr(table, "PreferredWidthType", WD_PREFERRED_WIDTH_POINTS))
        session.guard(lambda: setattr(table, "PreferredWidth", width))
        return {
            "table": table_index,
            "width": width,
            "scope": "table",
            "preferred_width_type": int(
                session.guard(lambda: table.PreferredWidthType)
            ),
            "actual_width": float(session.guard(lambda: table.PreferredWidth)),
        }

    if action == "shading":
        if not shading:
            raise InvalidArgument("action='shading' needs shading as #RRGGBB.")
        first, last = _span(int(session.guard(lambda: table.Rows.Count)), row, row_end, "row")
        cfirst, clast = _span(
            int(session.guard(lambda: table.Columns.Count)), column, column_end, "column"
        )
        colour = _word_color(shading)
        _refuse_merged(session, table, action)
        # Resolve every cell before writing so a merged-away position cannot
        # leave the span half-shaded.
        cells = [
            _cell_or_merged(session, table, r, c)
            for r in range(first, last + 1)
            for c in range(cfirst, clast + 1)
        ]
        for cell in cells:
            session.guard(
                lambda cell=cell: setattr(
                    cell.Shading, "BackgroundPatternColor", colour
                )
            )
        return {
            "table": table_index,
            "shaded": [first, last, cfirst, clast],
            "colour": shading,
            "word_colour": colour,
        }

    if action == "alignment":
        mapping = {
            "left": WD_ALIGN_ROW_LEFT,
            "center": WD_ALIGN_ROW_CENTER,
            "right": WD_ALIGN_ROW_RIGHT,
        }
        if alignment not in mapping:
            raise InvalidArgument(f"Unknown alignment {alignment!r}.", allowed=sorted(mapping))
        try:
            session.guard(lambda: setattr(table.Rows, "Alignment", mapping[alignment]))
        except WordMcpError as exc:
            raise InvalidArgument(
                "Word could not align this table's rows.",
                alignment=alignment, cause=exc.to_dict(),
            ) from exc
        return {"table": table_index, "alignment": alignment}

    if action == "bold":
        if bold is None:
            raise InvalidArgument("action='bold' needs bold=true or false.")
        session.guard(lambda: setattr(table.Range.Font, "Bold", bool(bold)))
        return {"table": table_index, "bold": bool(bold)}

    if action == "autofit":
        mapping = {
            "content": WD_AUTOFIT_CONTENT,
            "window": WD_AUTOFIT_WINDOW,
            "fixed": WD_AUTOFIT_FIXED,
        }
        if autofit not in mapping:
            raise InvalidArgument(f"Unknown autofit {autofit!r}.", allowed=sorted(mapping))
        try:
            session.guard(lambda: table.AutoFitBehavior(mapping[autofit]))
        except WordMcpError as exc:
            raise InvalidArgument(
                "Word could not autofit this table.",
                autofit=autofit, cause=exc.to_dict(),
            ) from exc
        return {
            "table": table_index,
            "autofit": autofit,
            "allow_autofit": bool(session.guard(lambda: table.AllowAutoFit)),
        }

    if action == "borders":
        mapping = {
            "none": WD_LINE_NONE,
            "single": WD_LINE_SINGLE,
            "double": WD_LINE_DOUBLE,
            "dashed": WD_LINE_DASH,
            "dotted": WD_LINE_DOT,
        }
        if borders not in mapping:
            raise InvalidArgument(f"Unknown borders {borders!r}.", allowed=sorted(mapping))
        value = mapping[borders]
        session.guard(lambda: setattr(table.Borders, "InsideLineStyle", value))
        session.guard(lambda: setattr(table.Borders, "OutsideLineStyle", value))
        return {"table": table_index, "borders": borders}

    if action == "delete_table":
        check_expect(session, table.Range, expect)
        removed = inspect_removal(session, table.Range, confirm)
        session.guard(lambda: table.Delete())
        return {"table": table_index, "deleted": True, "removed": removed}

    if action == "style":
        name = (formatting or {}).get("style")
        if not name:
            raise InvalidArgument("action='style' needs formatting={'style': '<name>'}.")
        session.guard(lambda: setattr(table, "Style", name))
        return {"table": table_index, "style": name}

    if action == "header_row":
        session.guard(lambda: setattr(table.Rows(1), "HeadingFormat", True))
        return {"table": table_index, "header_row_repeat": True}

    if action == "caption":
        if position not in ("above", "below"):
            raise InvalidArgument(f"Unknown position {position!r}.", allowed=["above", "below"])
        return _caption_table(session, table, label, title, position)

    raise InvalidArgument(
        f"Unknown action {action!r}.",
        allowed=[
            "insert", "add_rows", "add_columns", "delete_row", "delete_column",
            "delete_rows", "delete_columns", "merge_cells", "split_cell",
            "format_cell", "fill", "sort", "width", "shading", "alignment",
            "bold", "autofit", "borders", "delete_table", "style", "header_row",
            "caption",
        ],
    )


def _insert_table(
    session,
    resolve,
    spec,
    rows,
    columns,
    values,
    header: bool = False,
    style: str = "",
    autofit: str = "content",
    placement: str = "after",
    heading: str | None = None,
    heading_path: str | None = None,
) -> dict:
    doc = session.doc()
    if rows < 1 or columns < 1:
        raise InvalidArgument("A table needs rows and columns >= 1.", rows=rows, columns=columns)
    autofit_modes = {
        "content": WD_AUTOFIT_CONTENT,
        "window": WD_AUTOFIT_WINDOW,
        "fixed": WD_AUTOFIT_FIXED,
    }
    if autofit and autofit not in autofit_modes:
        raise InvalidArgument(
            f"Unknown autofit {autofit!r}.", allowed=sorted(autofit_modes)
        )
    # Validate every option before Tables.Add: a rejected style must not leave
    # a half-configured table behind.
    if style:
        _validate_table_style(session, doc, style)
    at = None
    if placement == "section_end":
        position = resolve_heading(session, text=heading, heading_path=heading_path)
        bounds = section_bounds(session, position)
        point = session.guard(lambda: doc.Range(bounds.body_end, bounds.body_end))
    else:
        match = resolve(session, spec)
        point = match.handle
        at = match.describe()
        if bool(session.guard(lambda: point.Information(WD_WITH_IN_TABLE))):
            raise InvalidArgument(
                "The insertion point is inside a table; Tables.Add would nest a table.",
                placement=placement,
            )
    table = session.guard(lambda: doc.Tables.Add(point, rows, columns))
    if values:
        for r, row_values in enumerate(values, start=1):
            for c, value in enumerate(row_values, start=1):
                if r > rows or c > columns:
                    break
                session.guard(
                    lambda rr=r, cc=c, v=value: setattr(
                        _cell_or_merged(session, table, rr, cc).Range, "Text", str(v)
                    )
                )
    if style:
        session.guard(lambda: setattr(table, "Style", style))
    if autofit:
        session.guard(lambda: table.AutoFitBehavior(autofit_modes[autofit]))
    # Style assignment clears the repeat-header flag, so set it last and report
    # what Word actually holds rather than what was requested.
    if header:
        session.guard(lambda: setattr(table.Rows(1), "HeadingFormat", True))
    header_repeat = (
        bool(session.guard(lambda: table.Rows(1).HeadingFormat)) if header else False
    )
    table_index = _table_index_of(session, doc, table)
    out = {
        "inserted_table": True,
        "table_index": table_index,
        "rows": rows,
        "columns": columns,
        "header_row_repeat": header_repeat,
        "style": style or None,
        "autofit": autofit or None,
        "placement": placement,
        "tables_now": int(session.guard(lambda: doc.Tables.Count)),
    }
    if at is not None:
        out["at"] = at
    return out


def _validate_table_style(session, doc, style: str) -> None:
    """Refuse an unknown or non-table style before any table is created."""
    try:
        found = session.guard(lambda: doc.Styles(style))
        kind = int(session.guard(lambda: found.Type))
    except WordMcpError as exc:
        raise InvalidArgument(
            f"Unknown table style {style!r}.", style=style, cause=exc.to_dict()
        ) from exc
    if kind != 3:  # wdStyleTypeTable
        raise InvalidArgument(
            f"{style!r} is not a table style.", style=style, style_type=kind
        )


def _table_index_of(session, doc, table) -> int:
    """The new table's 1-based position, not merely the table count.

    A table inserted before an existing one is not the last table, so
    `Tables.Count` is not its address.
    """
    start = int(session.guard(lambda: table.Range.Start))
    count = int(session.guard(lambda: doc.Tables.Count))
    for number in range(1, count + 1):
        candidate = session.guard(lambda n=number: doc.Tables(n))
        if int(session.guard(lambda c=candidate: c.Range.Start)) == start:
            return number
    return count


def _column_range(session, table, first: int, last: int | None = None):
    """The document range spanning whole columns.

    A Word `Column` has no `Range` property, so take the first top cell's start
    and the last bottom cell's end instead.
    """
    stop = first if last is None else last
    first_cell = session.guard(lambda: table.Columns(first).Cells(1))
    last_column = session.guard(lambda: table.Columns(stop))
    count = int(session.guard(lambda: last_column.Cells.Count))
    last_cell = session.guard(lambda: last_column.Cells(count))
    doc = session.doc()
    return session.guard(
        lambda: doc.Range(first_cell.Range.Start, last_cell.Range.End)
    )


def _span(count: int, start: int, end: int | None, what: str) -> tuple[int, int]:
    stop = start if end is None else end
    if start < 1 or stop < start or stop > count:
        raise InvalidArgument(
            f"{what} range {start}-{stop} is out of bounds.",
            count=count, start=start, end=stop,
        )
    return start, stop


def _word_color(value: str) -> int:
    """#RRGGBB to Word's BGR long."""
    text = value.strip().lstrip("#")
    if len(text) != 6:
        raise InvalidArgument(f"Colour must be #RRGGBB, got {value!r}.", colour=value)
    try:
        red, green, blue = (int(text[i : i + 2], 16) for i in (0, 2, 4))
    except ValueError as exc:
        raise InvalidArgument(f"Colour must be #RRGGBB, got {value!r}.", colour=value) from exc
    return red | (green << 8) | (blue << 16)


def _cell_or_merged(session, table, row: int, column: int):
    """A cell, or a typed refusal when it belongs to a merged cell."""
    try:
        return session.guard(lambda: table.Cell(row, column))
    except WordMcpError as exc:
        raise InvalidArgument(
            f"Cell {row},{column} is part of a merged cell or is not addressable.",
            row=row, column=column, cause=exc.to_dict(),
        ) from exc


def _merge_layout(session, table) -> tuple[int, int, list[dict]]:
    """Logical dimensions plus the grid positions Word will not address.

    `Table.Cell(r, c)` raises on grid positions a merge covers, and Word also
    refuses `Rows(i)` on a vertically merged table. The occupied positions come
    from the cell collection; every missing position is reported as a row and
    column. Word's own indexes compress after a merge, so this is the only
    reliable map: the cell collection is the contract, not a guessed span.
    """
    rows = int(session.guard(lambda: table.Rows.Count))
    columns = int(session.guard(lambda: table.Columns.Count))
    occupied: set[tuple[int, int]] = set()
    for cell in session.guard(lambda: list(table.Range.Cells)):
        occupied.add((
            int(session.guard(lambda c=cell: c.RowIndex)),
            int(session.guard(lambda c=cell: c.ColumnIndex)),
        ))
    missing = [
        {"row": row, "column": column}
        for row in range(1, rows + 1)
        for column in range(1, columns + 1)
        if (row, column) not in occupied
    ]
    return rows, columns, missing


def _refuse_merged(session, table, action: str) -> None:
    """Refuse a structural mutation on a table Word cannot address by grid.

    Word refuses `Sort` on merged cells outright and `Rows(i)` on a vertically
    merged table. Rather than guess which cell a merge belongs to, a row,
    column, sort, shading or width action on any merged table is refused with
    the positions Word does not expose. A whole-table action, a cell write at an
    addressable cell, or deleting the table remains available.
    """
    _, _, missing = _merge_layout(session, table)
    if missing:
        raise InvalidArgument(
            f"action={action!r} is not supported on a table with merged cells; "
            "Word does not expose every grid position.",
            action=action,
            merged_positions=missing,
        )


def _check_row(session, table, row: int) -> None:
    if row < 1 or row > int(session.guard(lambda: table.Rows.Count)):
        raise InvalidArgument(f"Row {row} is out of range.")


def _check_column(session, table, column: int) -> None:
    if column < 1 or column > int(session.guard(lambda: table.Columns.Count)):
        raise InvalidArgument(f"Column {column} is out of range.")


def _apply_cell_formatting(session, cell, formatting: dict) -> None:
    for prop, value in formatting.items():
        if prop == "background":
            session.guard(lambda v=value: setattr(cell.Shading, "BackgroundPatternColor", v))
        elif prop == "width":
            session.guard(lambda v=value: setattr(cell, "Width", v))
        elif prop == "font":
            for f_prop, f_value in dict(value).items():
                session.guard(lambda p=f_prop, v=f_value: setattr(cell.Range.Font, p, v))
        else:
            raise InvalidArgument(f"Unknown cell property {prop!r}.")


def _caption_table(session, table, label: str, title: str, position: str) -> dict:
    """Insert a caption paragraph after or before the table.

    Word's captions are SEQ fields, so they renumber on their own and a table of
    figures can collect them.
    """
    return insert_caption(session, table.Range, label, title, position)


WD_ORIENT_PORTRAIT = 0
WD_ORIENT_LANDSCAPE = 1
WD_SECTION_BREAK_NEXT_PAGE = 2
WD_SECTION_BREAK_CONTINUOUS = 3
WD_HEADER_FOOTER_PRIMARY = 1
WD_HEADER_FOOTER_FIRST_PAGE = 2
WD_HEADER_FOOTER_EVEN = 3

LAYOUT_POINT_PROPERTIES = {
    "top_margin": "TopMargin",
    "bottom_margin": "BottomMargin",
    "left_margin": "LeftMargin",
    "right_margin": "RightMargin",
    "page_width": "PageWidth",
    "page_height": "PageHeight",
    "header_distance": "HeaderDistance",
    "footer_distance": "FooterDistance",
    "gutter": "Gutter",
}


def edit_page_layout(
    session,
    resolve,
    action: str,
    spec=None,
    section: int = 1,
    orientation: str = "",
    points: dict | None = None,
    columns: int = 1,
    side: str = "header",
    which: str = "primary",
    text: str = "",
    different_first_page: bool | None = None,
    odd_and_even: bool | None = None,
) -> dict:
    doc = session.doc()
    session.require_writable()
    count = int(session.guard(lambda: doc.Sections.Count))
    if section < 1 or section > count:
        raise InvalidArgument(f"Section {section} is out of range.", sections=count)
    target_section = session.guard(lambda: doc.Sections(section))

    if action == "page_setup":
        setup = session.guard(lambda: target_section.PageSetup)
        if orientation:
            if orientation not in ("portrait", "landscape"):
                raise InvalidArgument(
                    f"Unknown orientation {orientation!r}.", allowed=["portrait", "landscape"]
                )
            value = WD_ORIENT_LANDSCAPE if orientation == "landscape" else WD_ORIENT_PORTRAIT
            session.guard(lambda: setattr(setup, "Orientation", value))
        for key, value in (points or {}).items():
            if key not in LAYOUT_POINT_PROPERTIES:
                raise InvalidArgument(f"Unknown page setup property {key!r}.", allowed=sorted(LAYOUT_POINT_PROPERTIES))
            session.guard(lambda k=key, v=value: setattr(setup, LAYOUT_POINT_PROPERTIES[k], v))
        if columns > 1:
            session.guard(lambda: setup.TextColumns.SetCount(columns))
        return {
            "section": section,
            "orientation": "landscape" if session.guard(lambda: setup.Orientation) == WD_ORIENT_LANDSCAPE else "portrait",
            "columns": columns,
            "applied": points or {},
        }

    if action == "section_break":
        match = resolve(session, spec)
        kind = WD_SECTION_BREAK_CONTINUOUS if columns == 0 else WD_SECTION_BREAK_NEXT_PAGE
        session.guard(lambda: match.handle.InsertBreak(kind))
        return {"section_break": "continuous" if columns == 0 else "next_page", "at": match.describe()}

    if action == "header_footer":
        if side not in ("header", "footer"):
            raise InvalidArgument(f"Unknown side {side!r}.", allowed=["header", "footer"])
        index = {
            "primary": WD_HEADER_FOOTER_PRIMARY,
            "first_page": WD_HEADER_FOOTER_FIRST_PAGE,
            "even": WD_HEADER_FOOTER_EVEN,
        }.get(which)
        if index is None:
            raise InvalidArgument(f"Unknown header or footer {which!r}.")
        collection = (
            session.guard(lambda: target_section.Headers(index))
            if side == "header"
            else session.guard(lambda: target_section.Footers(index))
        )
        session.guard(lambda: setattr(collection.Range, "Text", text))
        return {"side": side, "which": which, "text": text}

    if action == "flags":
        setup = session.guard(lambda: target_section.PageSetup)
        if different_first_page is not None:
            session.guard(lambda: setattr(setup, "DifferentFirstPageHeaderFooter", different_first_page))
        if odd_and_even is not None:
            session.guard(lambda: setattr(setup, "OddAndEvenPagesHeaderFooter", odd_and_even))
        return {"different_first_page": different_first_page, "odd_and_even": odd_and_even}

    raise InvalidArgument(
        f"Unknown action {action!r}.", allowed=["page_setup", "section_break", "header_footer", "flags"]
    )


WD_FIELD_PAGE = 33
WD_FIELD_DATE = 31
WD_FIELD_SEQUENCE = 12
WD_FIELD_TOC = 37


def edit_fields(
    session,
    resolve,
    action: str,
    spec=None,
    field: str = "page",
    toc_options: dict | None = None,
) -> dict:
    doc = session.doc()
    session.require_writable()

    if action == "insert":
        match = resolve(session, spec)
        kinds = {"page": WD_FIELD_PAGE, "date": WD_FIELD_DATE, "sequence": WD_FIELD_SEQUENCE}
        if field not in kinds:
            raise InvalidArgument(f"Unknown field {field!r}.", allowed=sorted(kinds))
        inserted = session.guard(lambda: match.handle.Fields.Add(match.handle, kinds[field]))
        return {"inserted": field, "at": match.describe(), "code": str(session.guard(lambda: inserted.Code.Text))}

    if action == "update_all":
        session.guard(lambda: doc.Fields.Update())
        return {"updated": "all fields"}

    if action == "update":
        match = resolve(session, spec)
        fields = session.guard(lambda: list(match.handle.Fields))
        for item in fields:
            session.guard(lambda f=item: f.Update())
        return {"updated": len(fields), "at": match.describe()}

    if action == "toc":
        options = toc_options or {}
        match = resolve(session, spec)
        toc = session.guard(
            lambda: doc.TablesOfContents.Add(
                Range=match.handle,
                UseHeadingStyles=True,
                UpperHeadingLevel=options.get("upper_heading_level", 1),
                LowerHeadingLevel=options.get("lower_heading_level", 3),
                RightAlignPageNumbers=True,
                IncludePageNumbers=True,
                UseHyperlinks=True,
            )
        )
        session.guard(lambda: toc.Update())
        return {"toc_inserted": True, "at": match.describe()}

    if action == "table_of_figures":
        options = toc_options or {}
        match = resolve(session, spec)
        label = options.get("label", "Figure")
        tof = session.guard(
            lambda: doc.TablesOfFigures.Add(
                Range=match.handle,
                Caption=label,
                IncludeLabel=True,
                RightAlignPageNumbers=True,
                IncludePageNumbers=True,
                UseHyperlinks=True,
            )
        )
        session.guard(lambda: tof.Update())
        return {"table_of_figures_inserted": True, "label": label, "at": match.describe()}

    raise InvalidArgument(
        f"Unknown action {action!r}.",
        allowed=["insert", "update", "update_all", "toc", "table_of_figures"],
    )
