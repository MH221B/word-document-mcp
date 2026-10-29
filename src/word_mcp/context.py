"""Whole-document context, paragraph reads and change snapshots."""

from __future__ import annotations

import difflib
import re

from word_mcp.addressing import normalise
from word_mcp.errors import InvalidArgument

DEFAULT_MAX_CHARS = 60_000
MAX_MAX_CHARS = 200_000
MAX_LISTED = 100
WD_WITH_IN_TABLE = 12
PARAGRAPH_END = re.compile(r"(?<=[\r\x07\x0c])")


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
    return [
        str(session.guard(lambda i=i: doc.Paragraphs(i).Range.Text))
        for i in range(1, expected + 1)
    ]


def table_matrix(session, table) -> list[list[str]]:
    """A table as rows of cell text, with merged cells placed once.

    `Table.Cell(r, c)` raises on a merged cell, so read the cell collection
    and place each cell at its own RowIndex/ColumnIndex instead.
    """
    rows = int(session.guard(lambda: table.Rows.Count))
    columns = int(session.guard(lambda: table.Columns.Count))
    matrix = [["" for _ in range(columns)] for _ in range(rows)]
    cells = session.guard(lambda: list(table.Range.Cells))
    for cell in cells:
        row = int(session.guard(lambda c=cell: c.RowIndex)) - 1
        column = int(session.guard(lambda c=cell: c.ColumnIndex)) - 1
        if 0 <= row < rows and 0 <= column < columns:
            matrix[row][column] = str(
                session.guard(lambda c=cell: c.Range.Text)
            ).rstrip("\r\x07")
    return matrix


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
    comments = session.guard(lambda: list(doc.Comments))
    revisions = session.guard(lambda: list(doc.Revisions))
    footnotes = session.guard(lambda: list(doc.Footnotes))
    return {
        "comments": {
            "count": len(comments),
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
            "count": len(revisions),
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
            "count": len(footnotes),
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
        "headers_footers": headers_footers(session),
        **annotations_summary(session),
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
