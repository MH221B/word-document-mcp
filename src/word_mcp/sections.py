"""Heading section bounds and the document's house styles.

This is the narrow authoring foundation Task 7 builds on:

- `resolve_heading` turns one unambiguous body heading (text, token, or path)
  into its position in the structure index.
- `section_bounds` turns that position into the writable body range and stops
  before the next peer/higher heading or the section-break paragraph.
- `resolve_section` is the one call that composes the two.
- `house_styles` reports the named styles generated content should follow, and
  `HouseStyles.style_for` / `heading_style` / `allows_heading_level` answer the
  role questions a renderer needs.
- `copy_styles` copies definitions from an explicit template and reports what
  was added versus replaced.

Headings inside table cells are never body-heading candidates. They are also
ignored when a section's end is computed and when house styles are counted.
"""

from __future__ import annotations

import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree

from word_mcp.addressing import normalise
from word_mcp.comfast import PARAGRAPH, RANGE, STYLE, raw_items
from word_mcp.errors import (
    AmbiguousTarget,
    ConfirmationRequired,
    InvalidArgument,
    MacrosUnavailable,
    TargetNotFound,
    UnsupportedOnThisBuild,
    WordBusy,
    WordDisconnected,
    WordNotRunning,
)
from word_mcp.inspect import TOKENS

SECTION_BREAK = "\x0c"
MAX_CANDIDATES = 20
WD_WITH_IN_TABLE = 12
WD_OUTLINE_BODY_TEXT = 10
WD_MAX_HEADING_LEVEL = 9
W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _in_table(session, offset: int) -> bool:
    """Whether a character offset is inside a table cell."""
    doc = session.doc()
    return bool(
        session.guard(lambda: doc.Range(offset, offset).Information(WD_WITH_IN_TABLE))
    )


def resolve_heading(
    session,
    text: str | None = None,
    token: str | None = None,
    heading_path: str | None = None,
    occurrence: int | None = None,
) -> int:
    """The position of one body heading in the structure index.

    `text` is matched exactly after whitespace and quote normalisation, so
    "Overview" does not also match "Overview of risks". `token` is an anchor
    from `document_outline` and wins over the other filters. `heading_path`
    filters on ancestor headings; `occurrence` is 0-based and is the explicit
    way to choose between otherwise identical headings.

    Ambiguity raises `AmbiguousTarget` with the candidates. A heading inside a
    table cell is not a candidate, so the same text in a cell and in the body
    still resolves to the body heading.
    """
    index = session.index()
    if token:
        match = TOKENS.get(token)
        handle = match.handle
        if handle is None:
            raise TargetNotFound("That token has no range.", token=token)
        start = int(session.guard(lambda: handle.Start))
        for position, heading in enumerate(index.headings):
            if heading.start <= start <= heading.end:
                if _in_table(session, heading.start):
                    # A token can point at a heading-styled paragraph inside a
                    # table cell. That is not a body heading and has no section
                    # body, so it must not resolve as one.
                    raise TargetNotFound(
                        "That token points at a heading inside a table cell, "
                        "which has no section body.",
                        token=token,
                        paragraph=index.paragraph_index(heading.start) + 1,
                    )
                return position
        raise TargetNotFound("That token does not point at a heading.", token=token)

    if not text and not heading_path:
        raise InvalidArgument("Give heading text, heading_path, or a heading token.")
    wanted = normalise(text or "")
    wanted_path = normalise(heading_path or "")
    rows = [
        position
        for position, heading in enumerate(index.headings)
        if (not wanted or normalise(heading.text) == wanted)
        and (not wanted_path or wanted_path in normalise(heading.path))
        and not _in_table(session, heading.start)
    ]
    if not rows:
        raise TargetNotFound(
            "No body heading matched.",
            heading=text,
            heading_path=heading_path,
            note="Headings inside table cells are excluded.",
        )
    if occurrence is not None:
        if occurrence < 0 or occurrence >= len(rows):
            raise TargetNotFound(
                "occurrence is out of range.", found=len(rows), occurrence=occurrence
            )
        return rows[occurrence]
    if len(rows) > 1:
        raise AmbiguousTarget(
            f"{len(rows)} body headings match; narrow with heading_path, "
            "occurrence, or a token.",
            candidates=[_candidate(index, position) for position in rows[:MAX_CANDIDATES]],
        )
    return rows[0]


def _candidate(index, position: int) -> dict:
    heading = index.headings[position]
    return {
        "heading": heading.text,
        "path": heading.path,
        "level": heading.level,
        "paragraph": index.paragraph_index(heading.start) + 1,
    }


@dataclass
class SectionBounds:
    heading_index: int
    heading_paragraph: int
    heading_start: int
    heading_end: int
    body_start: int
    body_end: int
    level: int
    text: str
    path: str
    section_break_at: int | None = None

    def describe(self) -> dict:
        return {
            "heading": self.text,
            "path": self.path,
            "level": self.level,
            "heading_paragraph": self.heading_paragraph,
            "heading_start": self.heading_start,
            "heading_end": self.heading_end,
            "body_start": self.body_start,
            "body_end": self.body_end,
            "body_characters": max(0, self.body_end - self.body_start),
            "stops_at_section_break": self.section_break_at is not None,
        }


def section_bounds(session, heading_index: int) -> SectionBounds:
    """The writable body of one body heading.

    The body starts after the heading's paragraph mark. It ends at the next
    peer or higher body heading, or at the final body character. A section
    break truncates it at the start of the break's paragraph, so the break is
    never inside the returned range. A final heading has an empty body at the
    final paragraph mark.
    """
    index = session.index()
    if heading_index < 0 or heading_index >= len(index.headings):
        raise TargetNotFound(
            "There is no heading at that position.",
            heading_index=heading_index,
            headings=len(index.headings),
        )
    heading = index.headings[heading_index]
    if _in_table(session, heading.start):
        raise InvalidArgument(
            "Section bounds apply to body headings, not headings inside table cells.",
            heading=heading.text,
            paragraph=index.paragraph_index(heading.start) + 1,
        )
    doc = session.doc()
    content_end = int(session.guard(lambda: doc.Content.End))
    # A final heading has no body. Clamp to the final paragraph mark: this
    # build rejects a collapsed range at Content.End itself.
    body_start = min(heading.end + 1, max(0, content_end - 1))
    body_end = max(0, content_end - 1)  # keep the final paragraph mark
    for later in index.headings[heading_index + 1 :]:
        if later.level <= heading.level and not _in_table(session, later.start):
            body_end = later.start
            break
    body_end = max(body_start, body_end)
    text = str(session.guard(lambda: doc.Range(body_start, body_end).Text))
    break_at = None
    cut = text.find(SECTION_BREAK)
    if cut >= 0:
        # The break character ends the break paragraph. Stop at the start of
        # that paragraph so deleting the body cannot remove the break.
        break_at = body_start + text.rfind("\r", 0, cut) + 1
        body_end = break_at
    return SectionBounds(
        heading_index=heading_index,
        heading_paragraph=index.paragraph_index(heading.start) + 1,
        heading_start=heading.start,
        heading_end=heading.end,
        body_start=body_start,
        body_end=body_end,
        level=heading.level,
        text=heading.text,
        path=heading.path,
        section_break_at=break_at,
    )


def resolve_section(session, **filters) -> SectionBounds:
    """Resolve one heading and return its body bounds in a single call."""
    return section_bounds(session, resolve_heading(session, **filters))


@dataclass
class HouseStyles:
    heading: dict[int, str] = field(default_factory=dict)
    # Levels the document actually uses. `heading` also holds a borrowed style
    # for every level 1-9 so a renderer always has a valid name.
    heading_levels: list[int] = field(default_factory=list)
    body: str = "Normal"
    list_bullet: str = ""
    list_number: str = ""
    caption: str = ""
    table: str = ""
    code: str = ""
    quote: str = ""

    def heading_style(self, level: int) -> str:
        """The named style for a heading level; borrows the nearest used level."""
        if not 1 <= level <= WD_MAX_HEADING_LEVEL:
            raise InvalidArgument(
                f"Heading level must be 1..{WD_MAX_HEADING_LEVEL}.", level=level
            )
        return self.heading.get(level) or self.body

    def allows_heading_level(self, level: int) -> bool:
        """Whether the document itself uses this heading level."""
        return level in self.heading_levels

    def list_style(self, kind: str, depth: int) -> str:
        base = self.list_bullet if kind == "bullet" else self.list_number
        if not base:
            return self.body
        return base if depth <= 1 else f"{base} {depth}"

    def style_for(self, role: str, level: int = 1, depth: int = 1) -> str:
        """The named style for a role, falling back to the body style.

        Roles: `body`, `heading`, `bullet`, `number`, `caption`, `table`,
        `code`, `quote`. `level` applies to `heading`; `depth` applies to the
        list roles.
        """
        if role == "heading":
            return self.heading_style(level)
        if role == "body":
            return self.body
        if role in ("bullet", "number"):
            return self.list_style(role, depth)
        if role in ("caption", "table", "code", "quote"):
            return getattr(self, role) or self.body
        raise InvalidArgument(
            f"Unknown style role {role!r}.",
            allowed=[
                "body", "heading", "bullet", "number", "caption", "table",
                "code", "quote",
            ],
        )

    def describe(self) -> dict:
        return {
            "heading": {str(level): name for level, name in sorted(self.heading.items())},
            "heading_levels": sorted(self.heading_levels),
            "body": self.body,
            "list_bullet": self.list_bullet,
            "list_number": self.list_number,
            "caption": self.caption,
            "table": self.table,
            "code": self.code,
            "quote": self.quote,
        }


def _style_names(session, doc) -> set[str]:
    raw = session.guard(lambda: raw_items(doc.Styles))
    return {str(STYLE.get(style, "NameLocal")) for style in raw}


def _in_use(session, doc, name: str) -> bool:
    try:
        return bool(session.guard(lambda: doc.Styles(name).InUse))
    except Exception:
        return False


def _body_style(session, doc, names: set[str]) -> str:
    """The body style actually applied to body paragraphs.

    `Style.InUse` is true for built-ins this document never applies (Body Text
    and Normal are both "in use" in a blank Word document), so usage is counted
    instead. The plan's candidate order still decides when several are used.
    """
    candidates = [name for name in ("Body Text", "Normal", "Paragraph") if name in names]
    if not candidates:
        return "Normal"
    if session.macro_available():
        from word_mcp import macroscan

        try:
            used = macroscan.body_styles(session, doc)
            return next((name for name in candidates if name in used),
                        "Normal" if "Normal" in names else candidates[0])
        except MacrosUnavailable:
            session.drop_macro()
        except (WordBusy, WordDisconnected, WordNotRunning):
            raise
        except Exception:
            pass  # The COM scan remains available if the macro fails.
    counts = {name: 0 for name in candidates}
    for para in session.guard(lambda: raw_items(doc.Paragraphs)):
        if int(PARAGRAPH.get(para, "OutlineLevel")) < WD_OUTLINE_BODY_TEXT:
            continue
        style_obj = RANGE.get(PARAGRAPH.get(para, "Range"), "Style")
        if style_obj is None:
            continue
        style = str(STYLE.get(style_obj, "NameLocal"))
        if style in counts:
            counts[style] += 1
    for candidate in candidates:
        if counts[candidate]:
            return candidate
    return "Normal" if "Normal" in names else candidates[0]


def house_styles(session) -> HouseStyles:
    """The styles generated content should follow.

    Heading styles come from headings actually used in the body, per level, so
    a template that renames `Heading 2` still gets the right style. Headings in
    table cells do not contribute. The remaining roles use a well-known name
    only when the document defines and uses it, so a missing `Caption` never
    produces a style that does not exist.
    """
    doc = session.doc()
    index = session.index()
    names = _style_names(session, doc)
    styles = HouseStyles()
    counts: dict[tuple[int, str], int] = {}
    for heading in index.headings:
        if _in_table(session, heading.start):
            continue
        key = (heading.level, heading.style)
        counts[key] = counts.get(key, 0) + 1
    for (level, style), _count in sorted(
        counts.items(), key=lambda item: (-item[1], item[0])
    ):
        styles.heading.setdefault(level, style)
    styles.heading_levels = sorted({level for level, _style in counts})
    styles.body = _body_style(session, doc, names)
    used = sorted(styles.heading)
    for level in range(1, WD_MAX_HEADING_LEVEL + 1):
        if level in styles.heading:
            continue
        # A level the document never uses borrows the nearest level it does use,
        # rather than inventing "Heading 7" in a template that has no such style.
        nearest = (
            min(used, key=lambda known: (abs(known - level), known)) if used else None
        )
        styles.heading[level] = styles.heading[nearest] if nearest else styles.body
    for role, candidates in (
        ("list_bullet", ("List Bullet", "Bullet")),
        ("list_number", ("List Number", "Number")),
        ("caption", ("Caption", "Table Caption")),
        ("quote", ("Quote", "Block Text")),
    ):
        for candidate in candidates:
            if candidate in names and _in_use(session, doc, candidate):
                setattr(styles, role, candidate)
                break
    for candidate in ("Code", "HTML Code", "Source Code"):
        if candidate in names and _in_use(session, doc, candidate):
            styles.code = candidate
            break
    if int(session.guard(lambda: doc.Tables.Count)) > 0:
        last = session.guard(lambda: doc.Tables(doc.Tables.Count))
        try:
            styles.table = str(session.guard(lambda: last.Style.NameLocal))
        except Exception:
            styles.table = ""
    return styles


def _template_style_names(path: Path) -> set[str] | None:
    """Style names from a .docx/.dotx template, or None for another container."""
    try:
        with zipfile.ZipFile(path) as archive:
            data = archive.read("word/styles.xml")
    except (KeyError, OSError, zipfile.BadZipFile):
        return None
    root = ElementTree.fromstring(data)
    names: set[str] = set()
    for style in root.iter(f"{W_NS}style"):
        name = style.find(f"{W_NS}name")
        value = name.get(f"{W_NS}val") if name is not None else ""
        value = value or style.get(f"{W_NS}styleId") or ""
        if value:
            names.add(value)
    return names


def _casefold_duplicates(names: set[str]) -> list[list[str]]:
    groups: dict[str, list[str]] = {}
    for name in names:
        groups.setdefault(name.casefold(), []).append(name)
    return sorted(sorted(group) for group in groups.values() if len(group) > 1)


def copy_styles(session, template_path: str, confirm: bool = False) -> dict:
    """Copy style definitions from an explicit template into this document.

    Same-name styles are replaced in place; template-only styles are added.
    Word's style collection has one style per name, so this never creates a
    second style with the same name. Names are compared case-insensitively,
    which is how Word itself matches them.
    """
    if not confirm:
        raise ConfirmationRequired(
            "Copying styles replaces this document's style definitions. Pass confirm=true."
        )
    path = Path(template_path)
    if not path.is_file():
        raise InvalidArgument(
            f"Template not found: {template_path}", template=template_path
        )
    doc = session.doc()
    session.require_writable()
    before = _style_names(session, doc)
    template = _template_style_names(path)
    session.guard(lambda: doc.CopyStylesFromTemplate(str(path)))
    after = _style_names(session, doc)
    duplicates = _casefold_duplicates(after)
    if duplicates:
        raise UnsupportedOnThisBuild(
            "Word created styles whose names differ only by case.",
            duplicates=duplicates,
        )
    if template is None:
        overwritten: list[str] = []
        note = (
            "Same-name styles are replaced, never duplicated. The template's "
            "style names could not be read, so 'overwritten' is empty."
        )
    else:
        existing = {name.casefold(): name for name in before}
        overwritten = sorted(
            {existing[name.casefold()] for name in template if name.casefold() in existing}
        )
        note = (
            "Style names are matched case-insensitively; same-name styles are "
            "replaced in place and template-only styles are added."
        )
    return {
        "copied_from": str(path),
        "template_styles_known": template is not None,
        "added": sorted(after - before),
        "overwritten": overwritten,
        "style_count_before": len(before),
        "style_count_after": len(after),
        "duplicate_names": duplicates,
        "note": note,
    }
