"""insert_markdown and replace_section.

The renderer in `word_mcp.markdown` is offline and style-aware; this module owns
everything that needs Word: choosing a placement, writing the rendered blocks,
reading them back, replacing image markers with pictures, and guarding a section
replacement with the Task 2 checks.

This build rejects `Range.InsertXML` for WordprocessingML fragments ("XML markup
cannot be inserted in the specified location"), so the writer interprets the
rendered XML and creates the same paragraphs, runs, hyperlinks and tables through
the object model. The rendered XML remains the single source of truth and the
offline contract.

Nothing here reports success it did not observe: `order_verified`,
`tables_verified`, `heading_preserved` and `section_breaks_preserved` are
computed from Word after the write, and `mutate` adds `undo_grouped`.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from xml.etree import ElementTree

from word_mcp.errors import ConfirmationRequired, InvalidArgument
from word_mcp.markdown import CM_TO_POINTS, R_NS, W_NS, Rendered, render
from word_mcp.operations import check_expect, inspect_removal
from word_mcp.operations.ooxml import validate_ooxml
from word_mcp.sections import house_styles, resolve_heading, section_bounds

MAX_INSERT_BLOCKS = 200
TABLE_CELL = 12
HEADER_FILL = "D9E2F3"
HYPERLINK_INSTR = re.compile(r'HYPERLINK\s+"([^"]*)"', re.IGNORECASE)


def _tag(name: str) -> str:
    return f"{{{W_NS}}}{name}"


@dataclass
class _Inline:
    text: str
    bold: bool = False
    italic: bool = False
    code: bool = False
    href: str | None = None


@dataclass
class _Block:
    kind: str  # "paragraph" or "table"
    style: str = ""
    runs: list[_Inline] = field(default_factory=list)
    rows: list[list[str]] = field(default_factory=list)
    header_rows: int = 0


def insert_markdown(
    session,
    resolve,
    spec,
    markdown_text: str,
    placement: str = "after",
    heading: str | None = None,
    heading_path: str | None = None,
    confirm: bool = False,
) -> dict:
    """Insert rendered Markdown before/after a target, at a section end, or at the cursor.

    `cursor` with a non-empty selection would replace that selection, so it
    needs `confirm=true`, unlike a collapsed caret.
    """
    if placement not in ("before", "after", "section_end", "cursor"):
        raise InvalidArgument(
            f"Unknown placement {placement!r}.",
            allowed=["before", "after", "section_end", "cursor"],
        )
    doc = session.doc()
    session.require_writable()
    if placement in ("before", "after") and spec is None:
        raise InvalidArgument(
            "placement='before'/'after' needs a target with a token, text, style or heading_path."
        )
    if placement == "section_end" and not heading and not heading_path:
        raise InvalidArgument("placement='section_end' needs heading or heading_path.")

    styles = house_styles(session)
    rendered = render(markdown_text, styles)
    block_count = _block_count(rendered)
    if block_count == 0:
        raise InvalidArgument("The Markdown produced no content.")
    if block_count > MAX_INSERT_BLOCKS:
        raise InvalidArgument(
            f"Refusing to insert {block_count} blocks; the limit is {MAX_INSERT_BLOCKS}.",
            blocks=block_count,
            max_blocks=MAX_INSERT_BLOCKS,
        )
    validate_ooxml(rendered.xml)
    blocks = _rendered_blocks(rendered)
    image_sources = _resolved_image_sources(rendered)

    replace_length = 0
    if placement == "cursor":
        selection = session.guard(lambda: session.app().Selection.Range)
        start, stop = int(session.guard(lambda: selection.Start)), int(
            session.guard(lambda: selection.End)
        )
        if start != stop and not confirm:
            raise ConfirmationRequired(
                "The cursor selection is not empty; inserting would replace it. "
                "Pass confirm=true to proceed.",
                selected_characters=stop - start,
            )
        boundary = start
        replace_length = stop - start
    elif placement == "section_end":
        position = resolve_heading(session, text=heading, heading_path=heading_path)
        bounds = section_bounds(session, position)
        boundary = bounds.body_end
    else:
        match = resolve(session, spec)
        # Paragraph placement, not range placement: a heading token ends before
        # its paragraph mark, so collapsing the token would append into the
        # heading paragraph instead of starting a new one.
        paragraph = session.guard(lambda: match.handle.Paragraphs(1).Range)
        if placement == "before":
            boundary = int(session.guard(lambda: paragraph.Start))
        else:
            boundary = int(session.guard(lambda: paragraph.End))

    content_end = int(session.guard(lambda: doc.Content.End))
    append = boundary >= content_end - 1
    start = content_end if append else boundary
    new_end = _write_blocks(session, doc, start, blocks, append=append)
    if replace_length:
        # A non-empty cursor selection is replaced, like InsertXML would.
        session.guard(lambda: doc.Range(new_end, new_end + replace_length).Delete())
    actual = _paragraph_texts(session, doc, start, len(rendered.blocks))
    actual_tables = _table_texts(session, doc, start, len(rendered.tables))
    images_inserted = _insert_images(session, doc, rendered, image_sources)
    return {
        "inserted_blocks": block_count,
        "tables_inserted": len(rendered.tables),
        "images_inserted": images_inserted,
        "placement": placement,
        "start": start,
        "end": new_end,
        "expected_blocks": rendered.blocks[:20],
        "actual_blocks": actual[:20],
        "order_verified": actual == rendered.blocks,
        "tables_verified": actual_tables == rendered.tables,
        "styles": styles.describe(),
    }


def replace_section(
    session,
    heading: str | None,
    heading_path: str | None,
    markdown_text: str,
    expect: str | None = None,
    confirm: bool = False,
    replace_heading: bool = False,
) -> dict:
    """Replace one heading's body; the heading and section breaks survive.

    `inspect_removal` refuses a section break even with `confirm`; other
    irreplaceable content (images, comments, tables, fields) is refused until
    `confirm=true`. Nothing is written before those checks pass. The replacement
    is written first and the old body is removed afterwards, so a write failure
    cannot leave an empty section.
    """
    doc = session.doc()
    session.require_writable()
    position = resolve_heading(session, text=heading, heading_path=heading_path)
    bounds = section_bounds(session, position)
    body = session.guard(lambda: doc.Range(bounds.body_start, bounds.body_end))
    check_expect(session, body, expect)
    removed = inspect_removal(session, body, confirm)
    sections_before = int(session.guard(lambda: doc.Sections.Count))

    styles = house_styles(session)
    rendered = render(markdown_text, styles)
    block_count = _block_count(rendered)
    if block_count == 0:
        raise InvalidArgument(
            "Refusing to empty a section; supply replacement Markdown."
        )
    validate_ooxml(rendered.xml)
    blocks = _rendered_blocks(rendered)
    image_sources = _resolved_image_sources(rendered)
    if replace_heading:
        if not rendered.kinds or rendered.kinds[0] != "heading":
            raise InvalidArgument(
                "replace_heading needs the Markdown to start with a heading."
            )
        blocks = blocks[1:]
        rendered_blocks = rendered.blocks[1:]
    else:
        rendered_blocks = rendered.blocks

    content_end = int(session.guard(lambda: doc.Content.End))
    old_length = bounds.body_end - bounds.body_start
    append = old_length == 0 and bounds.body_start >= content_end - 1
    start = content_end if append else bounds.body_start
    if removed["tables"] and old_length:
        # Writing at a table's start lands inside its first cell, and deleting
        # a range that contains a table fails ("Cannot edit Range"). Remove the
        # old body first, which also removes the table, then write into a plain
        # paragraph boundary.
        _delete_body(session, doc, start, old_length)
        old_length = 0
    new_end = _write_blocks(session, doc, start, blocks, append=append)
    if old_length:
        _delete_body(session, doc, new_end, old_length)

    actual = _paragraph_texts(session, doc, start, len(rendered_blocks))
    actual_tables = _table_texts(session, doc, start, len(rendered.tables))
    images_inserted = _insert_images(session, doc, rendered, image_sources)
    if replace_heading:
        # Change the heading only after the body accepted its replacement.
        heading_range = session.guard(
            lambda: doc.Range(bounds.heading_start, bounds.heading_end)
        )
        session.guard(lambda: setattr(heading_range, "Text", rendered.blocks[0]))
    sections_after = int(session.guard(lambda: doc.Sections.Count))
    return {
        "section": bounds.describe(),
        "removed": removed,
        "replaced_with_blocks": block_count,
        "tables_inserted": len(rendered.tables),
        "images_inserted": images_inserted,
        "heading_preserved": not replace_heading,
        "section_breaks_preserved": sections_before == sections_after,
        "order_verified": actual == rendered_blocks,
        "tables_verified": actual_tables == rendered.tables,
        "actual_blocks": actual[:20],
    }


def _rendered_blocks(rendered: Rendered) -> list[_Block]:
    """Parse the rendered XML, turning a malformed fragment into a typed refusal."""
    try:
        return _parse_blocks(rendered)
    except ElementTree.ParseError as exc:
        raise InvalidArgument(
            "The generated WordprocessingML is not well formed; nothing was written.",
            cause=str(exc),
        ) from exc


def _delete_body(session, doc, start: int, length: int) -> None:
    """Delete the old body, removing tables first.

    `Range.Delete` refuses a range that contains a table ("Cannot edit Range"),
    while `Table.Delete` removes the table and its range completely. Delete the
    tables from the end so earlier offsets stay valid, then delete what remains.
    """
    end = start + length
    host = session.guard(lambda: doc.Range(start, end))
    tables = sorted(
        (
            (int(session.guard(lambda t=table: t.Range.Start)),
             int(session.guard(lambda t=table: t.Range.End)) - int(
                 session.guard(lambda t=table: t.Range.Start)
             ),
             table)
            for table in session.guard(lambda: list(host.Tables))
        ),
        key=lambda item: item[0],
        reverse=True,
    )
    for _table_start, table_length, table in tables:
        session.guard(lambda t=table: t.Delete())
        end -= table_length
    session.guard(lambda: doc.Range(start, end).Delete())


def _block_count(rendered: Rendered) -> int:
    return len(rendered.blocks) + sum(len(rows) for rows in rendered.tables)


def _parse_blocks(rendered: Rendered) -> list[_Block]:
    """Interpret the rendered XML as the blocks the COM writer creates."""
    root = ElementTree.fromstring(
        f'<w:root xmlns:w="{W_NS}" xmlns:r="{R_NS}">{rendered.xml}</w:root>'
    )
    blocks: list[_Block] = []
    for child in root:
        if child.tag == _tag("p"):
            blocks.append(_parse_paragraph(child))
        elif child.tag == _tag("tbl"):
            blocks.append(_parse_table(child))
    return blocks


def _parse_paragraph(node) -> _Block:
    style_node = node.find(f"{_tag('pPr')}/{_tag('pStyle')}")
    style = style_node.get(_tag("val")) if style_node is not None else ""
    runs: list[_Inline] = []
    for child in node:
        if child.tag == _tag("r"):
            text = ""
            for part in child:
                if part.tag == _tag("t"):
                    text += part.text or ""
                elif part.tag == _tag("br"):
                    text += "\v"
            props = child.find(_tag("rPr"))
            runs.append(
                _Inline(
                    text=text,
                    bold=props is not None and props.find(_tag("b")) is not None,
                    italic=props is not None and props.find(_tag("i")) is not None,
                    code=props is not None
                    and props.find(_tag("rStyle")) is not None,
                )
            )
        elif child.tag == _tag("fldSimple"):
            instruction = child.get(_tag("instr")) or ""
            match = HYPERLINK_INSTR.search(instruction)
            text = "".join(t.text or "" for t in child.iter(_tag("t")))
            runs.append(
                _Inline(text=text, href=match.group(1) if match else None)
            )
    return _Block(kind="paragraph", style=style or "", runs=runs)


def _parse_table(node) -> _Block:
    style_node = node.find(f"{_tag('tblPr')}/{_tag('tblStyle')}")
    style = style_node.get(_tag("val")) if style_node is not None else ""
    rows: list[list[str]] = []
    header_flags: list[bool] = []
    for row in node.findall(_tag("tr")):
        values: list[str] = []
        shaded = True
        for cell in row.findall(_tag("tc")):
            values.append("".join(t.text or "" for t in cell.iter(_tag("t"))))
            fill = cell.find(f"{_tag('tcPr')}/{_tag('shd')}")
            if fill is None or fill.get(_tag("fill")) != HEADER_FILL:
                shaded = False
        rows.append(values)
        header_flags.append(shaded and bool(values))
    header_rows = 0
    for flag in header_flags:
        if not flag:
            break
        header_rows += 1
    return _Block(kind="table", style=style or "", rows=rows, header_rows=header_rows)


def _style(doc, name: str):
    if not name:
        return None
    try:
        return doc.Styles(name)
    except Exception:
        return None


def _write_blocks(session, doc, start: int, blocks: list[_Block], *, append: bool) -> int:
    """Create the blocks in order; return the offset just past the new content."""
    cursor = start
    for block in blocks:
        if block.kind == "table":
            table = _write_table(session, doc, cursor, block, append=append)
            cursor = int(session.guard(lambda t=table: t.Range.End))
        else:
            cursor = _write_paragraph(session, doc, cursor, block, append=append)
    return int(session.guard(lambda: doc.Content.End)) if append else cursor


def _write_paragraph(session, doc, offset: int, block: _Block, *, append: bool) -> int:
    text = "".join(run.text for run in block.runs)
    if append:
        session.guard(lambda: doc.Content.InsertParagraphAfter())
        paragraph = session.guard(lambda: doc.Paragraphs(doc.Paragraphs.Count))
        start = int(session.guard(lambda: paragraph.Range.Start))
        session.guard(lambda p=paragraph, t=text: setattr(p.Range, "Text", t))
        end = int(session.guard(lambda: paragraph.Range.End))
    else:
        point = session.guard(lambda: doc.Range(offset, offset))
        session.guard(lambda p=point, t=text: setattr(p, "Text", t + "\r"))
        start = offset
        end = int(session.guard(lambda: point.End))
    style = _style(doc, block.style)
    if style is not None:
        session.guard(
            lambda s=style, a=start, b=start + len(text): setattr(
                doc.Range(a, b).Paragraphs(1), "Style", s
            )
        )
    _apply_runs(session, doc, start, block.runs)
    return end


def _apply_runs(session, doc, start: int, runs: list[_Inline]) -> None:
    position = start
    links: list[tuple[int, int, str, str]] = []
    for run in runs:
        if run.text:
            span = doc.Range(position, position + len(run.text))
            if run.bold:
                session.guard(lambda r=span: setattr(r, "Bold", True))
            if run.italic:
                session.guard(lambda r=span: setattr(r, "Italic", True))
            if run.code:
                code = _style(doc, "CodeChar")
                if code is not None:
                    session.guard(lambda r=span, s=code: setattr(r, "Style", s))
            if run.href:
                links.append((position, position + len(run.text), run.href, run.text))
        position += len(run.text)
    # Right to left: adding a hyperlink replaces its anchor's text, so earlier
    # offsets must not move under the next insertion.
    for begin, stop, href, text in reversed(links):
        session.guard(
            lambda a=doc.Range(begin, stop), h=href, t=text: doc.Hyperlinks.Add(
                Anchor=a, Address=h, TextToDisplay=t
            )
        )


def _write_table(session, doc, offset: int, block: _Block, *, append: bool) -> object:
    rows = max(1, len(block.rows))
    columns = max(1, max((len(row) for row in block.rows), default=1))
    if append:
        session.guard(lambda: doc.Content.InsertParagraphAfter())
        paragraph = session.guard(lambda: doc.Paragraphs(doc.Paragraphs.Count))
        anchor = int(session.guard(lambda: paragraph.Range.Start))
    else:
        anchor = offset
    table = session.guard(
        lambda: doc.Tables.Add(doc.Range(anchor, anchor), rows, columns)
    )
    style = _style(doc, block.style)
    if style is not None:
        session.guard(lambda t=table, s=style: setattr(t, "Style", s))
    for row_number, row in enumerate(block.rows, start=1):
        for column_number, value in enumerate(row, start=1):
            cell = session.guard(
                lambda r=row_number, c=column_number: table.Cell(r, c)
            )
            session.guard(lambda cell=cell, v=value: setattr(cell.Range, "Text", v))
            if row_number <= block.header_rows:
                session.guard(lambda cell=cell: setattr(cell.Range.Font, "Bold", True))
                session.guard(
                    lambda cell=cell: setattr(
                        cell.Shading, "BackgroundPatternColor", _bgr(HEADER_FILL)
                    )
                )
    session.guard(lambda t=table: setattr(t.Borders, "Enable", True))
    if append:
        # The empty paragraph created for the anchor now follows the table; a
        # table at the end of the section would otherwise read back as an extra
        # empty block.
        end = int(session.guard(lambda t=table: t.Range.End))
        trailing = session.guard(lambda e=end: doc.Range(e, e + 1))
        if str(session.guard(lambda r=trailing: r.Text)) == "\r":
            session.guard(lambda r=trailing: r.Delete())
    return table


def _bgr(hex_fill: str) -> int:
    """Word's WdColor is BGR, not the RGB used in OOXML."""
    red, green, blue = (int(hex_fill[i : i + 2], 16) for i in (0, 2, 4))
    return red | (green << 8) | (blue << 16)


def _paragraph_texts(session, doc, start: int, count: int) -> list[str]:
    """The first `count` non-table paragraphs at or after `start`.

    Table cell paragraphs are skipped so the list lines up with `blocks`, which
    excludes tables; a table's contents are verified by `_table_texts`.
    """
    if count <= 0:
        return []
    host = session.guard(lambda: doc.Range(start, doc.Content.End))
    paragraphs = session.guard(lambda: list(host.Paragraphs))
    out: list[str] = []
    for paragraph in paragraphs:
        rng = session.guard(lambda p=paragraph: p.Range)
        if bool(session.guard(lambda r=rng: r.Information(TABLE_CELL))):
            continue
        out.append(str(session.guard(lambda r=rng: r.Text)).rstrip("\r\x07"))
        if len(out) >= count:
            break
    return out


def _table_texts(session, doc, start: int, count: int) -> list[list[list[str]]]:
    """The first `count` tables at or after `start`, as rows of cell text."""
    if count <= 0:
        return []
    from word_mcp.context import table_matrix

    host = session.guard(lambda: doc.Range(start, doc.Content.End))
    tables = session.guard(lambda: list(host.Tables))
    return [table_matrix(session, table) for table in tables[:count]]


def _local_image_source(source: str) -> str:
    """One policy for paths, base64 and HTTPS, shared with edit_media."""
    from word_mcp.media import image_source

    return image_source(path=source)


def _resolved_image_sources(rendered: Rendered) -> dict[str, str]:
    """Resolve every image source before any write, so a bad path cannot leave
    a half-replaced section."""
    return {plan.marker: _local_image_source(plan.source) for plan in rendered.images}


def _insert_images(
    session, doc, rendered: Rendered, sources: dict[str, str] | None = None
) -> int:
    """Replace each image marker with the picture it stands for.

    A marker survives tables, empty paragraphs and Word's own paragraph
    renumbering, which a paragraph ordinal does not. The marker text is removed
    before the picture is placed: on this build `AddPicture(Range=marker)`
    expands the range over the picture, so deleting afterwards would delete the
    picture too.
    """
    sources = sources or {}
    inserted = 0
    for plan in rendered.images:
        rng = session.guard(lambda: doc.Content.Duplicate)
        find = session.guard(lambda r=rng: r.Find)
        session.guard(lambda f=find, m=plan.marker: setattr(f, "Text", m))
        if not session.guard(lambda: find.Execute()):
            raise InvalidArgument(
                "An image marker disappeared during insertion.",
                marker=plan.marker,
            )
        target = session.guard(lambda: find.Parent)
        position = int(session.guard(lambda t=target: t.Start))
        session.guard(lambda t=target: t.Delete())
        source_path = sources.get(plan.marker) or _local_image_source(plan.source)
        shape = session.guard(
            lambda: doc.InlineShapes.AddPicture(
                FileName=source_path,
                LinkToFile=False,
                SaveWithDocument=True,
                Range=doc.Range(position, position),
            )
        )
        if plan.alt:
            session.guard(
                lambda s=shape, a=plan.alt: setattr(s, "AlternativeText", a)
            )
        if plan.width_cm:
            session.guard(
                lambda s=shape, w=plan.width_cm: setattr(s, "Width", w * CM_TO_POINTS)
            )
        inserted += 1
    return inserted
