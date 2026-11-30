"""Whole-document context, paragraph reads and change snapshots."""

from __future__ import annotations

import difflib
import re
from contextlib import contextmanager
from xml.etree import ElementTree

from word_mcp.addressing import normalise
from word_mcp.errors import InvalidArgument

DEFAULT_MAX_CHARS = 60_000
MAX_MAX_CHARS = 200_000
MAX_LISTED = 100
WD_WITH_IN_TABLE = 12
PARAGRAPH_END = re.compile(r"(?<=\r)(?!\x07)|(?<=[\x07\x0c])")
W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


class TableLayout:
    """The visual grid of one table, with the addressing Word uses.

    `cells` is what the document shows: a horizontally merged cell occupies its
    first column and leaves the columns it spans blank. Word's own
    `Cell.ColumnIndex` compresses after a merge, so `addresses` maps each
    visual origin to the compressed address `Table.Cell` accepts, and
    `merged_positions` names the visual continuations that are not separate
    cells. `word_unaddressable` names visual origins whose compressed address
    collides with another cell (Word refuses them by position).
    """

    def __init__(self, rows: int, columns: int) -> None:
        self.rows = rows
        self.columns = columns
        self.cells: list[list[str]] = [["" for _ in range(columns)] for _ in range(rows)]
        self.addresses: dict[tuple[int, int], tuple[int, int]] = {}
        self.merged_positions: list[dict] = []
        self.word_unaddressable: list[dict] = []
        self.grid_source = "cell_addresses"

    def describe(self) -> dict:
        return {
            "rows": self.rows,
            "columns": self.columns,
            "cells": self.cells,
            "merged_positions": self.merged_positions,
            "word_unaddressable": self.word_unaddressable,
            "grid_source": self.grid_source,
        }


@contextmanager
def _without_open_undo_record(session):
    """Suspend an open custom undo record around an OOXML read.

    On this build `Range.WordOpenXML` flushes Word's open custom record while
    `EndCustomRecord` still reports success, so a multi-step write after the
    read would claim one undo group and deliver one action per step. Close the
    (still empty) record for the read and reopen it afterwards. A read with no
    open record is untouched.

    This is only sound before the operation's first write: the closed record is
    empty, so the reopened record still holds every action and `undo_grouped`
    stays true. A read *after* a write would split the compound write into two
    records and make that claim false, so post-write reads must pass
    `ooxml=False` to `table_grid`/`table_matrix` instead.
    """
    if not getattr(session, "_undo_open", False):
        yield
        return
    try:
        session.end_undo(True)
    except Exception:
        yield
        return
    try:
        yield
    finally:
        try:
            # Keep the caller's undo label: the reopened record is the one the
            # user sees in Word's Undo list.
            label = getattr(session, "undo_label", "word-mcp")
            session.begin_undo(label)
        except Exception:
            pass


def table_grid(session, table, ooxml: bool = True) -> TableLayout:
    """Read one table as its visual grid, using OOXML spans when available.

    Merged cells are placed where the document shows them, not where Word's
    compressed cell addresses say. An unmerged table needs no OOXML read at all:
    its compressed addresses are already the visual grid, and reading the
    package inside an open Word undo record would split that record. When the
    build cannot supply usable span information for a merged table, the
    compressed placement is kept and `grid_source` says so rather than
    pretending the layout is known.

    `ooxml=False` never reads the package, so it is safe after a write; it is for
    read-back verification of content that was just inserted (unmerged by
    construction). Addressing a merged table with it would use Word's compressed
    coordinates, which are not the visual grid.
    """
    rows = int(session.guard(lambda: table.Rows.Count))
    columns = int(session.guard(lambda: table.Columns.Count))
    addresses, total = _word_addresses(session, table, rows)
    if total == rows * columns or not ooxml:
        return _place_by_addresses(addresses, rows, columns)
    with _without_open_undo_record(session):
        spans = _row_spans(session, table)
    if spans is not None:
        return _place_by_spans(addresses, spans, rows, columns)
    return _place_by_addresses(addresses, rows, columns)


def table_matrix(session, table, ooxml: bool = True) -> list[list[str]]:
    """A table as rows of cell text, with merged cells placed on the visual grid."""
    return table_grid(session, table, ooxml).cells


def _word_addresses(
    session, table, rows: int
) -> tuple[dict[int, list[tuple[tuple[int, int], str]]], int]:
    """Cells grouped by Word row, in Word's order, with their compressed address."""
    grouped: dict[int, list[tuple[tuple[int, int], str]]] = {
        n: [] for n in range(1, rows + 1)
    }
    total = 0
    for cell in session.guard(lambda: list(table.Range.Cells)):
        row = int(session.guard(lambda c=cell: c.RowIndex))
        column = int(session.guard(lambda c=cell: c.ColumnIndex))
        text = str(session.guard(lambda c=cell: c.Range.Text)).rstrip("\r\x07")
        grouped.setdefault(row, []).append(((row, column), text))
        total += 1
    return grouped, total


# (grid span, is a vertical continuation, has OOXML text, carries a vMerge)
_Span = tuple[int, bool, bool, bool]


def _row_spans(session, table) -> list[list[_Span]] | None:
    """Per row, the OOXML cell spans, in document order.

    Returns None when the package cannot be read or contains no table, so the
    caller falls back to Word's compressed addressing instead of guessing.
    """
    try:
        flat = str(session.guard(lambda: table.Range.WordOpenXML))
    except Exception:
        return None
    try:
        root = ElementTree.fromstring(flat)
    except ElementTree.ParseError:
        return None
    found = next(root.iter(f"{W_NS}tbl"), None)
    if found is None:
        return None
    spans: list[list[_Span]] = []
    for row in found.findall(f"{W_NS}tr"):
        cells: list[_Span] = []
        for cell in row.findall(f"{W_NS}tc"):
            span = 1
            continuation = False
            vmerge = False
            props = cell.find(f"{W_NS}tcPr")
            if props is not None:
                grid_span = props.find(f"{W_NS}gridSpan")
                if grid_span is not None:
                    try:
                        span = max(1, int(grid_span.get(f"{W_NS}val", "1")))
                    except ValueError:
                        span = 1
                vmerge_node = props.find(f"{W_NS}vMerge")
                if vmerge_node is not None:
                    vmerge = True
                    continuation = vmerge_node.get(f"{W_NS}val") == "continue"
            text = "".join(node.text or "" for node in cell.iter(f"{W_NS}t")).strip()
            cells.append((span, continuation, bool(text), vmerge))
        spans.append(cells)
    return spans or None


def _width(row_spans: list[_Span]) -> int:
    return sum(span for span, _continuation, _has_text, _vmerge in row_spans)


def _place_by_spans(
    addresses: dict[int, list[tuple[tuple[int, int], str]]],
    spans: list[list[_Span]],
    word_rows: int,
    word_columns: int,
) -> TableLayout:
    """Place Word's cells on the grid the OOXML spans describe."""
    width = max(word_columns, 1, max(_width(row) for row in spans))
    layout = TableLayout(max(word_rows, len(spans)), width)
    layout.grid_source = "ooxml_grid_spans"
    for number, row_spans in enumerate(spans, start=1):
        row_cells = addresses.get(number, [])
        aligned = _align_row(row_spans, len(row_cells))
        if aligned is None:  # cannot align: keep the compressed reading
            return _place_by_addresses(addresses, word_rows, word_columns)
        cursor = 1
        word_index = 0
        for span, continuation, _has_text, _vmerge in aligned:
            if continuation:
                _mark_merged(layout, number, cursor, span)
                cursor += span
                continue
            address, text = row_cells[word_index]
            word_index += 1
            layout.addresses[(number, cursor)] = address
            if 1 <= cursor <= layout.columns:
                layout.cells[number - 1][cursor - 1] = text
            _mark_merged(layout, number, cursor + 1, span - 1)
            cursor += span
    _record_unaddressable(layout)
    return layout


def _mark_merged(layout: TableLayout, row: int, start: int, count: int) -> None:
    """Mark columns covered by a merge, leaving them blank in the matrix."""
    for column in range(start, start + count):
        if 1 <= column <= layout.columns:
            layout.cells[row - 1][column - 1] = ""
            layout.merged_positions.append({"row": row, "column": column})


def _align_row(row_spans: list[_Span], word_cells: int) -> list[_Span] | None:
    """Make OOXML cells and Word's cell collection line up, or refuse.

    Word omits a vertically merged continuation from its cell collection. The
    OOXML usually says `continue`; this build sometimes repeats `restart` on
    an empty continuation row, so an empty vMerge cell is treated as a
    continuation when the counts require one. Returns None when the counts
    cannot be reconciled, so the caller keeps Word's compressed reading.
    """
    aligned = list(row_spans)
    origins = sum(1 for item in aligned if not item[1])
    while origins > word_cells:
        candidates = [
            index
            for index, item in enumerate(aligned)
            if not item[1] and item[3] and not item[2]
        ]
        if not candidates:
            return None
        index = candidates[-1]
        span, _continuation, has_text, vmerge = aligned[index]
        aligned[index] = (span, True, has_text, vmerge)
        origins -= 1
    if origins != word_cells:
        return None
    return aligned


def _place_by_addresses(
    addresses: dict[int, list[tuple[tuple[int, int], str]]],
    rows: int,
    columns: int,
) -> TableLayout:
    """The fallback: place cells at Word's compressed addresses."""
    layout = TableLayout(max(rows, 1), max(columns, 1))
    for number, cells in addresses.items():
        for (row, column), text in cells:
            if 1 <= row <= layout.rows and 1 <= column <= layout.columns:
                layout.cells[row - 1][column - 1] = text
                layout.addresses[(row, column)] = (row, column)
    _record_unaddressable(layout)
    return layout


def _record_unaddressable(layout: TableLayout) -> None:
    """Visual origins whose own coordinate Word refuses after an earlier merge.

    A horizontal merge shifts Word's compressed `Cell(s)`, so the visual origin
    of a later cell is not the coordinate `Table.Cell` takes. The mapping is
    kept in `addresses`; this list names the visual coordinates that would fail
    if passed straight back to Word.
    """
    compressed = set(layout.addresses.values())
    layout.word_unaddressable = [
        {"row": row, "column": column}
        for (row, column) in sorted(layout.addresses)
        if (row, column) not in compressed
    ]


def visual_cell(layout: TableLayout, row: int, column: int) -> tuple[int, int]:
    """The compressed address for a visual grid position, or a typed refusal."""
    if row < 1 or row > layout.rows or column < 1 or column > layout.columns:
        raise InvalidArgument(
            f"Cell {row},{column} is outside the table's "
            f"{layout.rows}x{layout.columns} grid.",
            row=row,
            column=column,
            rows=layout.rows,
            columns=layout.columns,
        )
    merged = {(item["row"], item["column"]) for item in layout.merged_positions}
    if (row, column) in merged:
        raise InvalidArgument(
            f"Cell {row},{column} is part of a merged cell and is not "
            "separately addressable.",
            row=row,
            column=column,
            merged_positions=layout.merged_positions,
        )
    address = layout.addresses.get((row, column))
    if address is None:
        raise InvalidArgument(
            f"Cell {row},{column} has no cell in Word's addressing.",
            row=row,
            column=column,
            word_unaddressable=layout.word_unaddressable,
        )
    return address


def split_paragraphs(text: str) -> list[str]:
    """Split Word story text on paragraph, cell and section terminators."""
    parts = PARAGRAPH_END.split(text)
    if parts and parts[-1] == "":
        parts.pop()
    return parts


def _paragraph_texts(session) -> list[str]:
    """Every body paragraph's text, in Word's 1-based order.

    Word's own count is the contract. The split of Content.Text is one COM read
    and normally agrees with it; when it does not (a text box, a note, a build
    that reports terminators differently) the fallback reads each paragraph so a
    wrong number is never published.
    """
    doc = session.doc()
    text = str(session.guard(lambda: doc.Content.Text))
    parts = split_paragraphs(text)
    expected = int(session.guard(lambda: doc.Paragraphs.Count))
    if len(parts) == expected:
        return parts
    from word_mcp import macroscan
    from word_mcp.errors import MacrosUnavailable

    if session.macro_available():
        try:
            parts = macroscan.paragraph_texts(session, doc)
            if len(parts) == expected:
                return parts
        except MacrosUnavailable:
            session.drop_macro()
        except macroscan.ScanFailed:
            pass
    return [
        str(session.guard(lambda i=i: doc.Paragraphs(i).Range.Text))
        for i in range(1, expected + 1)
    ]


HEADER_FOOTER_NAMES = {"primary": 1, "first_page": 2, "even": 3}


def _value(session, fn, default=None):
    """A COM read that may be missing on this build."""
    try:
        return session.guard(fn)
    except Exception:
        return default


def headers_footers(session) -> list[dict]:
    """Every section's header and footer, including linked ones."""
    doc = session.doc()
    count = int(session.guard(lambda: doc.Sections.Count))
    out = []
    for number in range(1, count + 1):
        section = session.guard(lambda n=number: doc.Sections(n))
        entry = {"section": number, "header": {}, "footer": {}}
        for side, collection in (("header", "Headers"), ("footer", "Footers")):
            for which, index in HEADER_FOOTER_NAMES.items():
                host = session.guard(
                    lambda s=section, c=collection, i=index: getattr(s, c)(i)
                )
                exists = bool(_value(session, lambda h=host: h.Exists, False))
                entry[side][which] = {
                    "exists": exists,
                    "linked_to_previous": bool(
                        _value(session, lambda h=host: h.LinkToPrevious, False)
                    ),
                    "text": (
                        str(_value(session, lambda h=host: h.Range.Text, ""))
                        .strip()
                        if exists
                        else ""
                    ),
                }
        out.append(entry)
    return out


def annotations_summary(session) -> dict:
    """Comment threads, revisions and footnotes, bounded for context output."""
    doc = session.doc()
    comments_count = int(session.guard(lambda: doc.Comments.Count))
    revisions_count = int(session.guard(lambda: doc.Revisions.Count))
    footnotes_count = int(session.guard(lambda: doc.Footnotes.Count))
    comments = [
        session.guard(lambda i=i: doc.Comments(i))
        for i in range(1, min(comments_count, MAX_LISTED) + 1)
    ]
    revisions = [
        session.guard(lambda i=i: doc.Revisions(i))
        for i in range(1, min(revisions_count, MAX_LISTED) + 1)
    ]
    footnotes = [
        session.guard(lambda i=i: doc.Footnotes(i))
        for i in range(1, min(footnotes_count, MAX_LISTED) + 1)
    ]
    return {
        "comments": {
            "count": comments_count,
            "threads": [
                {
                    "author": str(_value(session, lambda c=c: c.Author, "")),
                    "text": str(_value(session, lambda c=c: c.Range.Text, ""))[:200],
                    "done": bool(_value(session, lambda c=c: c.Done, False)),
                }
                for c in comments[:MAX_LISTED]
            ],
        },
        "revisions": {
            "count": revisions_count,
            "items": [
                {
                    "type": int(_value(session, lambda r=r: r.Type, -1)),
                    "author": str(_value(session, lambda r=r: r.Author, "")),
                    "text": str(_value(session, lambda r=r: r.Range.Text, ""))[:120],
                }
                for r in revisions[:MAX_LISTED]
            ],
        },
        "footnotes": {
            "count": footnotes_count,
            "items": [
                str(_value(session, lambda f=f: f.Range.Text, ""))[:200]
                for f in footnotes[:MAX_LISTED]
            ],
        },
    }


def read_paragraphs(
    session,
    start: int = 1,
    end: int | None = None,
    with_styles: bool = False,
    in_tables: bool = False,
) -> dict:
    """Read a 1-based paragraph range. Numbering is Word's own."""
    if start < 1:
        raise InvalidArgument("start is 1-based and must be >= 1.", start=start)
    doc = session.doc()
    total = int(session.guard(lambda: doc.Paragraphs.Count))
    stop = total if end is None else end
    if stop < start:
        raise InvalidArgument(
            "end must be greater than or equal to start.", start=start, end=stop
        )
    if stop > total:
        raise InvalidArgument(
            f"end {stop} is past the last paragraph ({total}).", total=total, end=stop
        )
    rows = []
    for index in range(start, stop + 1):
        para = session.guard(lambda i=index: doc.Paragraphs(i))
        text = str(session.guard(lambda p=para: p.Range.Text)).rstrip("\r\x07")
        table = bool(session.guard(lambda p=para: p.Range.Information(WD_WITH_IN_TABLE)))
        if table and not in_tables:
            continue
        row = {"index": index, "text": text, "in_table": table}
        if with_styles:
            row["style"] = str(session.guard(lambda p=para: p.Style.NameLocal))
        rows.append(row)
    return {
        "paragraphs": rows,
        "start": start,
        "end": stop,
        "total": total,
        "skipped_table_paragraphs": (stop - start + 1) - len(rows),
    }


def document_context(
    session,
    mode: str = "markdown",
    max_chars: int = DEFAULT_MAX_CHARS,
    cursor: int = 0,
    include_tables: bool = True,
    include_images: bool = True,
) -> dict:
    """Bounded whole-document text, plus structure and document metadata."""
    if mode not in ("markdown", "text"):
        raise InvalidArgument(f"Unknown mode {mode!r}.", allowed=["markdown", "text"])
    if not 0 <= cursor:
        raise InvalidArgument("cursor must be >= 0.", cursor=cursor)
    if not 1 <= max_chars <= MAX_MAX_CHARS:
        raise InvalidArgument(
            f"max_chars must be 1..{MAX_MAX_CHARS}.",
            max_chars=max_chars,
            max_chars_max=MAX_MAX_CHARS,
        )
    doc = session.doc()
    index = session.index()
    texts = _paragraph_texts(session)
    levels = {heading.start: heading.level for heading in index.headings}
    table_at: dict[int, int] = {}
    table_rows: list[dict] = []
    covered: set[int] = set()
    if include_tables:
        count = int(session.guard(lambda: doc.Tables.Count))
        for number in range(1, count + 1):
            table = session.guard(lambda n=number: doc.Tables(n))
            first = index.paragraph_index(int(session.guard(lambda t=table: t.Range.Start)))
            last = index.paragraph_index(int(session.guard(lambda t=table: t.Range.End)) - 1)
            table_at[first] = number
            covered.update(range(first, last + 1))
            table_rows.append({"table": number, "cells": table_matrix(session, table)})
    lines: list[str] = []
    numbers: list[int] = []
    for position, start in enumerate(index.paragraph_starts):
        if position in table_at:
            if mode == "markdown":
                lines.append(f"[[table {table_at[position]}]]")
                numbers.append(position + 1)
            continue
        if position in covered or position >= len(texts):
            continue
        text = texts[position].rstrip("\r\x07\x0c")
        level = levels.get(start)
        if level and mode == "markdown":
            lines.append(f"{'#' * min(level, 6)} {text}")
        elif level:
            lines.append(text)
        elif mode == "markdown" and text.lstrip().startswith(("- ", "* ")):
            lines.append(text)
        elif text.strip():
            lines.append(text)
        else:
            continue
        numbers.append(position + 1)
    body = ("\n\n" if mode == "markdown" else "\n").join(lines)
    window = body[cursor : cursor + max_chars]
    status = document_status_fields(session)
    # A context read is a baseline: changes are reported from the last time the
    # agent looked, not from the start of the session.
    identity = session.pinned()
    session.set_context_baseline(
        (identity.path if identity else "", [normalise(text) for text in texts])
    )
    headers = headers_footers(session)
    annotations = annotations_summary(session)
    payload = {
        "mode": mode,
        "document": status,
        "text": window,
        "cursor": cursor,
        "next_cursor": cursor + len(window),
        "truncated": cursor + len(window) < len(body),
        "total_characters": len(body),
        "paragraph_numbers": numbers,
        "paragraphs": {"count": len(texts), "numbered_from": 1},
        "headings": [
            {"level": h.level, "text": h.text, "paragraph": index.paragraph_index(h.start) + 1}
            for h in index.headings[:MAX_LISTED]
        ],
        "tables": table_rows if include_tables else [],
        "images": [],
        "headers_footers": headers,
        **annotations,
        "structure_source": index.source,
    }
    # Imported here so context.py does not depend on media.py at module load;
    # the parameter was reserved in Task 4 and must not change shape.
    from word_mcp.media import document_images as _document_images

    payload["images"] = (
        _document_images(session)["images"][:MAX_LISTED] if include_images else []
    )
    return payload


def document_status_fields(session) -> dict:
    """The small status block shared by context and document_status."""
    info = session.pinned()
    doc = session.doc()
    return {
        "name": info.name if info else "",
        "path": info.path if info else "",
        "read_only": bool(info.read_only) if info else False,
        "protected": bool(info.protected) if info else False,
        "saved": bool(session.guard(lambda: doc.Saved)),
    }


def snapshot(session) -> tuple[str, list[str]]:
    """The document identity and normalised paragraph texts."""
    info = session.pinned()
    identity = info.path if info is not None else ""
    return identity, [normalise(text) for text in _paragraph_texts(session)]


def document_changes(session) -> dict:
    """Paragraph text/count changes since the last context or changes read.

    A formatting-only change edits no paragraph text, so it is invisible here
    by design. Text is normalised, so whitespace-only Word clean-up is also
    invisible. Paragraph ranges are 1-based and half-open: `[2, 3]` is
    paragraph 2 only, which is what a one-paragraph replacement reports.
    """
    current = snapshot(session)
    baseline = session.context_baseline()
    session.set_context_baseline(current)
    if baseline is None or baseline[0] != current[0]:
        return {
            "baseline": "established",
            "reason": "first read for this document, or the pin changed",
            "changes": [],
            "paragraphs": {"before": len(current[1]), "after": len(current[1])},
        }
    before, after = baseline[1], current[1]
    changes = []
    matcher = difflib.SequenceMatcher(a=before, b=after, autojunk=False)
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            continue
        changes.append({
            "kind": tag,
            "paragraphs_before": [i1 + 1, i2 + 1],
            "paragraphs_after": [j1 + 1, j2 + 1],
            "before": before[i1:i2][:5],
            "after": after[j1:j2][:5],
        })
    return {
        "baseline": "compared",
        "changes": changes,
        "summary": {
            "paragraphs_before": len(before),
            "paragraphs_after": len(after),
            "changed_regions": len(changes),
        },
    }
