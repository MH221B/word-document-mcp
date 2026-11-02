"""Markdown to WordprocessingML, following the document's house styles.

This module is offline: it parses Markdown and returns a fragment plus the
bookkeeping later steps need (one text per paragraph, table rows, planned
images). Style names come from `word_mcp.sections.HouseStyles`, never from the
paragraph being replaced, so generated content matches the document instead of
the formatting of whatever it displaced.

Placement, insertion and the marker-to-picture step are Tasks 7d/7e; they consume
`Rendered` as-is.
"""

from __future__ import annotations

import re
import secrets
from dataclasses import dataclass, field
from xml.sax.saxutils import escape, quoteattr

from word_mcp.errors import InvalidArgument, MissingExtra

CAPTION_PREFIX = "Caption:"
CM_TO_POINTS = 28.3464567
IMAGE_TITLE = re.compile(r"^(?P<cm>\d+(?:\.\d+)?)\s*cm$", re.IGNORECASE)


@dataclass
class PlannedImage:
    marker: str
    source: str
    alt: str
    width_cm: float | None = None


@dataclass
class Rendered:
    xml: str
    blocks: list[str] = field(default_factory=list)
    kinds: list[str] = field(default_factory=list)
    tables: list[list[list[str]]] = field(default_factory=list)
    images: list[PlannedImage] = field(default_factory=list)


def require_parser():
    """A CommonMark parser with tables, or a typed `missing_extra` error."""
    try:
        from markdown_it import MarkdownIt
    except ImportError as exc:
        raise MissingExtra(
            "Markdown support needs the authoring extra: "
            "uv pip install -e '.[authoring]'",
            extra="authoring",
        ) from exc
    return MarkdownIt("commonmark", {"html": False}).enable("table")


def run(text: str, *, bold: bool = False, italic: bool = False, code: bool = False) -> str:
    """One run; every character is escaped and spaces are preserved."""
    props = ""
    if code:
        props += '<w:rStyle w:val="CodeChar"/>'
    if bold:
        props += "<w:b/>"
    if italic:
        props += "<w:i/>"
    rpr = f"<w:rPr>{props}</w:rPr>" if props else ""
    return f'<w:r>{rpr}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def paragraph(runs: str, style: str | None = None) -> str:
    """One paragraph, optionally carrying a named style."""
    ppr = f"<w:pPr><w:pStyle w:val={quoteattr(style)}/></w:pPr>" if style else ""
    return f"<w:p>{ppr}{runs}</w:p>"


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def wrap_fragment(xml: str) -> str:
    """Declare the namespaces on the fragment Word is asked to insert.

    The generated `w:` prefixes are meaningless without a declaration; a bare
    `<w:p>` is not standalone WordprocessingML, whatever Word does with it.
    """
    return f'<w:body xmlns:w="{W_NS}" xmlns:r="{R_NS}">{xml}</w:body>'


def _inline(token, images: list[PlannedImage], nonce: str) -> tuple[str, str]:
    """Inline runs and the plain text Word will hold for them.

    `nonce` makes the image marker unique per render, so text already in the
    document that looks like a marker cannot be mistaken for this render's
    marker by the picture step.
    """
    parts: list[str] = []
    plain: list[str] = []
    bold = italic = False
    text_seen = False
    image_seen = False

    def _text(content: str, **kwargs) -> str:
        nonlocal text_seen
        if image_seen and content.strip():
            raise InvalidArgument(
                "An image must be alone in its paragraph; put it on its own line."
            )
        text_seen = text_seen or bool(content.strip())
        plain.append(content)
        return run(content, **kwargs)

    for child in token.children or []:
        if child.type == "text":
            parts.append(_text(child.content, bold=bold, italic=italic))
        elif child.type == "code_inline":
            parts.append(_text(child.content, code=True))
        elif child.type == "strong_open":
            bold = True
        elif child.type == "strong_close":
            bold = False
        elif child.type == "em_open":
            italic = True
        elif child.type == "em_close":
            italic = False
        elif child.type in ("softbreak", "hardbreak"):
            parts.append("<w:br/>")
            plain.append("\v")
        elif child.type == "link_open":
            href = child.attrGet("href") or ""
            instruction = ' HYPERLINK "' + href + '" '
            parts.append(f"<w:fldSimple w:instr={quoteattr(instruction)}>")
        elif child.type == "link_close":
            parts.append("</w:fldSimple>")
        elif child.type == "image":
            if text_seen:
                raise InvalidArgument(
                    "An image must be alone in its paragraph; put it on its own line.",
                    source=child.attrGet("src") or "",
                )
            image_seen = True
            title = child.attrGet("title") or ""
            match = IMAGE_TITLE.match(title)
            marker = f"[[word-mcp-image-{nonce}-{len(images) + 1}]]"
            images.append(
                PlannedImage(
                    marker=marker,
                    source=child.attrGet("src") or "",
                    alt=child.content or "",
                    width_cm=float(match.group("cm")) if match else None,
                )
            )
            parts.append(run(marker))
            plain.append(marker)
    return "".join(parts), "".join(plain)


def _table_xml(rows: list[list[str]], header_rows: int, style: str) -> str:
    """Equal-width table in twips; an empty table style is omitted."""
    columns = max((len(row) for row in rows), default=0)
    if columns == 0:
        raise InvalidArgument("A Markdown table needs at least one column.")
    width = 9360 // columns
    style_xml = f"<w:tblStyle w:val={quoteattr(style)}/>" if style else ""
    grid = "".join(f'<w:gridCol w:w="{width}"/>' for _ in range(columns))
    body = []
    for row_number, row in enumerate(rows):
        cells = []
        for column in range(columns):
            value = row[column] if column < len(row) else ""
            bold = row_number < header_rows
            shading = '<w:shd w:val="clear" w:fill="D9E2F3"/>' if bold else ""
            cells.append(
                "<w:tc><w:tcPr>"
                f'<w:tcW w:w="{width}" w:type="dxa"/>'
                f"{shading}"
                "</w:tcPr>"
                f"{paragraph(run(value, bold=bold), None)}"
                "</w:tc>"
            )
        body.append("<w:tr>" + "".join(cells) + "</w:tr>")
    return (
        "<w:tbl><w:tblPr>"
        f"{style_xml}"
        '<w:tblW w:w="0" w:type="auto"/>'
        "<w:tblBorders>"
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        "</w:tblBorders></w:tblPr>"
        f"<w:tblGrid>{grid}</w:tblGrid>"
        + "".join(body)
        + "</w:tbl>"
    )


def render(markdown_text: str, styles) -> Rendered:
    """Parse Markdown and render it with `styles` (a HouseStyles instance)."""
    md = require_parser()
    tokens = md.parse(markdown_text)
    nonce = secrets.token_hex(4)
    out: list[str] = []
    blocks: list[str] = []
    kinds: list[str] = []
    tables: list[list[list[str]]] = []
    images: list[PlannedImage] = []
    list_kind: list[str] = []
    quote_depth = 0
    i = 0
    while i < len(tokens):
        token = tokens[i]
        if token.type == "heading_open":
            level = int(token.tag[1])
            runs, plain = _inline(tokens[i + 1], images, nonce)
            # `heading_style` borrows the nearest level the document uses, so a
            # Markdown `###` still gets a style that exists in this template.
            out.append(paragraph(runs, styles.heading_style(level)))
            blocks.append(plain)
            kinds.append("heading")
            i += 3
        elif token.type == "paragraph_open":
            if list_kind:
                style = styles.list_style(list_kind[-1], len(list_kind))
            elif quote_depth:
                style = styles.style_for("quote")
            else:
                style = styles.style_for("body")
            inline = tokens[i + 1]
            text = inline.content
            if not list_kind and not quote_depth and text.startswith(CAPTION_PREFIX):
                # Captions are plain text; rich inline markup in one is not
                # supported, matching the plan's caption branch.
                caption_text = text[len(CAPTION_PREFIX):].strip()
                out.append(paragraph(run(caption_text), styles.style_for("caption")))
                blocks.append(caption_text)
                kinds.append("paragraph")
            else:
                runs, plain = _inline(inline, images, nonce)
                out.append(paragraph(runs, style))
                blocks.append(plain)
                kinds.append("paragraph")
            i += 3
        elif token.type in ("bullet_list_open", "ordered_list_open"):
            list_kind.append("bullet" if token.type.startswith("bullet") else "number")
            i += 1
        elif token.type in ("bullet_list_close", "ordered_list_close"):
            list_kind.pop()
            i += 1
        elif token.type == "blockquote_open":
            quote_depth += 1
            i += 1
        elif token.type == "blockquote_close":
            quote_depth -= 1
            i += 1
        elif token.type in ("fence", "code_block"):
            for line in (token.content or "").rstrip("\n").split("\n"):
                out.append(paragraph(run(line), styles.style_for("code")))
                blocks.append(line)
                kinds.append("code")
            i += 1
        elif token.type == "table_open":
            rows: list[list[str]] = []
            row: list[str] = []
            header_rows = 0
            j = i + 1
            while j < len(tokens) and tokens[j].type != "table_close":
                current = tokens[j]
                if current.type == "thead_close":
                    header_rows = len(rows)
                elif current.type == "tr_open":
                    row = []
                elif current.type == "tr_close":
                    rows.append(row)
                elif current.type in ("th_open", "td_open"):
                    row.append(_inline(tokens[j + 1], images, nonce)[1])
                    j += 1
                j += 1
            # A table style is never borrowed from the body: Word would treat a
            # paragraph style as a table style. No last-table style means no
            # `tblStyle` element at all.
            out.append(_table_xml(rows, header_rows, styles.table))
            tables.append(rows)
            i = j + 1
        else:
            i += 1
    return Rendered(
        xml="".join(out), blocks=blocks, kinds=kinds, tables=tables, images=images
    )
