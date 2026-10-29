"""Read-only tools: outline, read, find, formatting, document state, OOXML."""

from __future__ import annotations

from typing import Any

import win32com.client

from word_mcp.addressing import (
    MAX_CANDIDATES,
    Match,
    TargetSpec,
    TokenStore,
    choose,
    normalise,
    split_container,
)
from word_mcp.comfast import PARAGRAPH, RANGE, STYLE, raw_items
from word_mcp.errors import InvalidArgument
from word_mcp.session import story_range

TOKENS = TokenStore()

FIND_MIN_LIMIT = 1
FIND_MAX_LIMIT = 50
# Measured and rejected on Word 16.0: the per-paragraph text cache added a Range.End
# read per hit (about as expensive as the Range.Text read it saved) plus one
# paragraph read, so the 20-near-hit median got 0.9% better at best and 24% worse
# when a paragraph held five hits. See docs/superpowers/reports/
# 2026-10-28-find-parity-benchmark.md. Kept as an off switch for a future attempt.
DENSE_TEXT_CACHE = False


def check_find_limit(limit: int) -> int:
    """The tool schema promises 1-50; anything else is a caller error."""
    if isinstance(limit, bool) or not isinstance(limit, int):
        raise InvalidArgument("limit must be an integer between 1 and 50.")
    if not FIND_MIN_LIMIT <= limit <= FIND_MAX_LIMIT:
        raise InvalidArgument(
            f"limit must be between {FIND_MIN_LIMIT} and {FIND_MAX_LIMIT}.",
            limit=limit,
            max=FIND_MAX_LIMIT,
        )
    return limit


def text_matches(pattern: str, candidate: str, match_case: bool) -> bool:
    """Whether a result really contains the pattern, honouring match_case.

    Word's search can ignore case while the reported text does not; the old
    `norm in normalise(text)` check was always case-insensitive and reported
    `matched: true` for a case-sensitive search that only matched loosely.
    """
    if match_case:
        return normalise(pattern) in normalise(candidate)
    return normalise(pattern).casefold() in normalise(candidate).casefold()


def heading_path_of(paragraphs: list, paragraph_index: int) -> str:
    """Walk back to the nearest enclosing headings, nearest last.

    Ancestors are headings with strictly smaller outline levels. A previous
    sibling at the same level is not an ancestor, so the walk starts from the
    described paragraph's own level rather than from body text.

    `paragraphs` are raw IDispatches, so properties go through PARAGRAPH/RANGE.
    """
    if paragraph_index <= 0:
        return ""
    cap = int(PARAGRAPH.get(paragraphs[paragraph_index], "OutlineLevel"))
    parts: list[str] = []
    for i in range(paragraph_index - 1, -1, -1):
        para = paragraphs[i]
        level = int(PARAGRAPH.get(para, "OutlineLevel"))
        if level < cap:
            cap = level
            text = RANGE.get(PARAGRAPH.get(para, "Range"), "Text")
            parts.insert(0, str(text).strip())
            if level == 1:
                break
    return " > ".join(parts)


def paragraph_context(session, rng: Any, paragraphs: list) -> tuple[int, str, str]:
    """Paragraph index, heading path, and style for a range, within its own story."""
    point = int(session.guard(lambda: RANGE.get(rng, "Start")))
    for i, para in enumerate(paragraphs):
        para_range = session.guard(lambda p=para: PARAGRAPH.get(p, "Range"))
        start = int(session.guard(lambda r=para_range: RANGE.get(r, "Start")))
        end = int(session.guard(lambda r=para_range: RANGE.get(r, "End")))
        if start <= point < end:
            style = session.guard(
                lambda r=para_range: STYLE.get(RANGE.get(r, "Style"), "NameLocal")
            )
            return i, heading_path_of(paragraphs, i), str(style)
    return -1, "", ""


def live_paragraph_index(session, doc: Any, handle: Any, doc_end: int) -> int:
    """The 0-based paragraph index for a body range, without the index.

    `+ 1` includes the paragraph that starts at the match. Without it a match on
    a paragraph's first character reports the previous paragraph.
    """
    start = int(session.guard(lambda: handle.Start))
    stop = min(start + 1, doc_end)
    return int(session.guard(lambda: doc.Range(0, stop).Paragraphs.Count)) - 1


def match_from_range(
    session,
    handle: Any,
    index: Any,
    paragraphs: list,
    container: str = "body",
    need_style: bool = True,
    doc_end: int | None = None,
    text: str | None = None,
    start: int | None = None,
) -> Match:
    """Wrap a Word range as a Match and register an anchor token for it.

    Body context comes from the structure index when it is warm. A cold body
    answers with a live paragraph count and no heading path; a header or footer
    has its own offset space, so it is scanned within its own story.

    `text` is the match text when the caller already has it (the dense-result
    cache slices it out of one paragraph read); only a None reads the range.
    `start` is the same deal for the range's Start offset.
    """
    name, _ = split_container(container)
    if index is not None:
        offset = start if start is not None else session.guard(lambda: handle.Start)
        paragraph_index = index.paragraph_index(offset)
        path = index.heading_path(offset)
    elif name == "body":
        doc = session.doc()
        if doc_end is None:
            doc_end = int(session.guard(lambda: doc.Content.End))
        paragraph_index = live_paragraph_index(session, doc, handle, doc_end)
        path = None
    else:
        paragraph_index, path, _ = paragraph_context(session, handle, paragraphs)
    if text is None:
        text = str(session.guard(lambda: handle.Text))
    text = text.replace("\r", "").replace("\x07", "")
    style = str(session.guard(lambda: handle.Style.NameLocal)) if need_style else ""
    match = Match(
        token="",
        text=text,
        paragraph_index=paragraph_index,
        heading_path=path,
        style=style,
        container=container,
        snippet=text[:80],
        handle=handle,
    )
    TOKENS.add(match)
    return match


def anchor(session, handle, container: str = "body") -> Match:
    """Register a token for a range and describe where it is.

    Body context comes from the warm structure index or the live range; a header
    or footer has its own offset space and is scanned within its own story.
    """
    name, _ = split_container(container)
    if name == "body":
        index = session.peek_index()
        paragraphs: list = []
        doc_end = None
        if index is None:
            doc_end = int(session.guard(lambda: session.doc().Content.End))
    else:
        index = None
        host = story_range(session.doc(), container)
        paragraphs = session.guard(lambda: raw_items(host.Paragraphs))
        doc_end = None
    return match_from_range(session, handle, index, paragraphs, container, doc_end=doc_end)


def _heading_match(index, heading, handle, token: str = "") -> Match:
    """A heading's result, described from live index data."""
    return Match(
        token=token,
        text=heading.text,
        paragraph_index=index.paragraph_index(heading.start),
        heading_path=heading.path,
        style=heading.style,
        container="body",
        snippet=heading.text[:80],
        handle=handle,
    )


def _mint_anchors(session, doc, index) -> list[tuple[str, Any]]:
    """One token and one live range per heading, minted once per index."""
    out: list[tuple[str, Any]] = []
    for heading in index.headings:
        handle = session.guard(lambda h=heading: doc.Range(h.start, h.end))
        out.append((TOKENS.add(_heading_match(index, heading, handle)), handle))
    return out


def document_outline(session, depth: int = 9, refresh: bool = False) -> dict:
    """Headings, tables, sections, and images, each with an anchor token.

    Structure comes from the session's cached index, so a second call on an
    unchanged document costs almost nothing. `refresh` forces a rebuild, for a
    structural change made by hand in Word.
    """
    if refresh:
        session.invalidate_index()
    doc = session.doc()
    index = session.index()
    kept = [n for n, h in enumerate(index.headings) if h.level <= depth]
    if (
        index.anchors is None
        or index.anchor_depth != depth
        or len(index.anchors) != len(kept)
    ):
        full = _mint_anchors(session, doc, index)
        index.anchors = [full[n] for n in kept]
        index.anchor_depth = depth
    headings = []
    for pos, n in enumerate(kept):
        heading = index.headings[n]
        token, handle = index.anchors[pos]
        headings.append(
            {"level": heading.level, **_heading_match(index, heading, handle, token).describe()}
        )
    payload = {
        "document": session.pinned().__dict__,
        "headings": headings,
        "tables": index.tables,
        "sections": index.sections,
        "images": index.images,
        "structure_source": index.source,
    }
    if index.source == "com" and session.macro_denied():
        payload["structure_hint"] = (
            "Word's VBA path is unavailable; enable 'Trust access to the VBA "
            "project object model' for a faster scan."
        )
    return payload


WD_UNDEFINED = 9999999

FONT_PROPS = [
    "Name", "Size", "Bold", "Italic", "Underline", "Color", "HighlightColorIndex",
    "Superscript", "Subscript", "AllCaps", "SmallCaps", "Spacing", "Scaling",
]

PARA_PROPS = [
    "Alignment", "LeftIndent", "RightIndent", "FirstLineIndent", "SpaceBefore",
    "SpaceAfter", "LineSpacing", "LineSpacingRule", "KeepWithNext", "KeepTogether",
    "WidowControl", "PageBreakBefore",
]


def _snapshot(obj: Any, props: list[str], session) -> dict:
    out = {}
    for prop in props:
        try:
            value = session.guard(lambda p=prop: getattr(obj, p))
        except Exception:
            continue  # a property Word does not expose here is simply absent
        if value == WD_UNDEFINED:
            continue
        out[prop] = value
    return out


def deviations(session, font: dict, paragraph: dict, style) -> dict:
    """Properties where direct formatting differs from the style definition.

    Only properties present in the direct formatting are compared, so only those
    are read from the style.
    """
    inherited = _snapshot(style.Font, [p for p in FONT_PROPS if p in font], session)
    para_style = _snapshot(
        style.ParagraphFormat, [p for p in PARA_PROPS if p in paragraph], session
    )
    return {
        prop: {
            "direct": value,
            # A font property's style value comes from the style's font, a
            # paragraph property's from its paragraph format. Reading the font
            # snapshot for both reported null for every paragraph property.
            "style": (inherited if prop in font else para_style).get(prop),
        }
        for prop, value in {**font, **paragraph}.items()
        if prop in {**inherited, **para_style} and value != {**inherited, **para_style}[prop]
    }


def read_range(session, spec, include_formatting: bool = False) -> dict:
    match = resolve(session, spec)
    payload = {
        "target": match.describe(),
        "text": session.guard(lambda: match.handle.Text),
    }
    if include_formatting:
        payload["formatting"] = _formatting(session, match)
    return payload


def get_formatting(session, spec) -> dict:
    return _formatting(session, resolve(session, spec))


def _formatting(session, match) -> dict:
    handle = match.handle
    paragraph = session.guard(lambda: handle.Paragraphs(1))
    style = session.guard(lambda: handle.Style)
    font = _snapshot(handle.Font, FONT_PROPS, session)
    para = _snapshot(handle.ParagraphFormat, PARA_PROPS, session)
    return {
        "target": match.describe(),
        "paragraph_style": str(session.guard(lambda: paragraph.Style.NameLocal)),
        "character_style": str(session.guard(lambda: style.NameLocal)),
        "surrounding_style": str(session.guard(lambda: paragraph.Range.Style.NameLocal)),
        "font": font,
        "paragraph": para,
        "deviations_from_style": deviations(session, font, para, style),
    }


def search_range(session, doc: Any, spec: TargetSpec):
    """The range a search runs against."""
    return story_range(doc, spec.container)


def _paragraph_text(session, doc, index, paragraph_number: int) -> tuple[int, str]:
    start = index.paragraph_starts[paragraph_number]
    rng = session.guard(lambda p=start: doc.Range(p, p).Paragraphs(1).Range)
    return start, str(session.guard(lambda r=rng: r.Text))


def find_all(
    session, spec: TargetSpec, stop_after: int | None = None,
    max_matches: int = MAX_CANDIDATES,
) -> list[Match]:
    """Every match, without the ambiguity failure. Used by find_text.

    `stop_after` bounds the walk. Word redefines the searched range on every
    Execute and describing one match costs a few tens of milliseconds, so a
    caller that wants the first few matches must not pay for the rest. The scan
    itself is ~0.25 s.

    `max_matches` is the hard cap: find_text keeps the 50 of MAX_CANDIDATES,
    replace_all passes a larger bound so it can prove a search is bounded.

    A cold body is labelled live. A heading_path filter is the one search that
    builds the structure index, because it asks for structure.
    """
    doc = session.doc()
    host = search_range(session, doc, spec)
    name, _ = split_container(spec.container)
    if name == "body":
        # A cold body answers live; only an explicit heading filter builds.
        index = session.peek_index()
        if index is None and spec.heading_path:
            index = session.index()
        paragraphs: list = []
        doc_end = None if index is not None else int(session.guard(lambda: doc.Content.End))
    else:
        # A header or footer has its own offset space and its own paragraphs.
        index = None
        paragraphs = session.guard(lambda: raw_items(host.Paragraphs))
        doc_end = None
    def _setup():
        find = host.Find
        find.Text = spec.text or ""
        find.Forward = True
        find.Wrap = 0  # wdFindStop
        find.MatchCase = spec.match_case
        find.MatchWildcards = spec.wildcards
        find.MatchWholeWord = spec.whole_word
        if spec.style:
            find.Style = spec.style
        return find

    find = session.guard(_setup)
    found: list[Match] = []
    paragraph_uses: dict[int, int] = {}
    paragraph_text: dict[int, tuple[int, str]] = {}
    while session.guard(lambda: bool(find.Execute())):
        # Word redefines the searched range to the match, so Duplicate it before
        # the next Execute moves it on. doc.Range() would map these offsets into
        # the body and lose the match inside a header or footer.
        rng = session.guard(lambda: find.Parent.Duplicate)
        text = None
        start = None
        if DENSE_TEXT_CACHE and index is not None:
            # The offsets are only read when the cache can use them: on a cold
            # search this costs exactly what the uncached path costs.
            start = int(session.guard(lambda: rng.Start))
            key = index.paragraph_index(start)
            if key >= 0:
                seen = paragraph_uses.get(key, 0)
                if seen and key in paragraph_text:
                    end = int(session.guard(lambda: rng.End))
                    p_start, p_text = paragraph_text[key]
                    if 0 <= start - p_start <= end - p_start <= len(p_text):
                        text = p_text[start - p_start : end - p_start]
                    # else the range crosses a cell boundary; read it directly
                if text is None:
                    text = str(session.guard(lambda: rng.Text))
                    if seen == 1:  # second use: one read serves this match onwards
                        paragraph_text[key] = _paragraph_text(session, doc, index, key)
                paragraph_uses[key] = seen + 1
        found.append(
            match_from_range(
                session, rng, index, paragraphs, spec.container,
                bool(spec.style), doc_end, text=text, start=start,
            )
        )
        if stop_after is not None and len(found) >= stop_after:
            break
        if len(found) >= max_matches:
            break
    return found


def resolve(session, spec: TargetSpec) -> Match:
    """One location, or an exception carrying the candidates."""
    if spec.token:
        return TOKENS.get(spec.token)
    if spec.text or spec.style or spec.heading_path:
        # A heading_path filter runs after the search, so bounding the walk would
        # bound the wrong list. With an explicit occurrence, occurrence+1 matches
        # answer the request, and when the occurrence is out of range the loop
        # ends by itself so the reported count is still exact.
        bound = None
        if not spec.heading_path and spec.occurrence is not None:
            bound = spec.occurrence + 1
        found = find_all(session, spec, stop_after=bound)
        if spec.heading_path:
            narrowed = [m for m in found if spec.heading_path in (m.heading_path or "")]
            found = narrowed or found
        return choose(spec.text or spec.style or "", found, spec.occurrence)[0]
    raise InvalidArgument("Give a token, or text, style, or heading_path.")


def inspect_document(session, refresh: bool = False) -> dict:
    """Styles, comments, revisions, bookmarks, content controls, template, protection.

    Read once per document version: the styles scan alone is ~2-3 s. `refresh`
    re-reads it after a change made by hand in Word.
    """
    if refresh:
        session.set_inventory(None)
    cached = session.inventory()
    if cached is not None:
        return cached
    payload = _read_inventory(session)
    session.set_inventory(payload)
    return payload


def _read_inventory(session) -> dict:
    doc = session.doc()
    styles_raw = session.guard(lambda: raw_items(doc.Styles))
    styles = []
    for style in styles_raw:
        def _st(s=style):
            return (
                str(STYLE.get(s, "NameLocal")),
                bool(STYLE.get(s, "BuiltIn")),
                int(STYLE.get(s, "Type")),
                bool(STYLE.get(s, "InUse")),
            )

        name, built_in, typ, in_use = session.guard(_st)
        styles.append({"name": name, "built_in": built_in, "type": typ, "in_use": in_use})
    comments_raw = session.guard(lambda: raw_items(doc.Comments))
    comments = []
    for i, comment in enumerate(comments_raw, start=1):
        def _cm(c=comment):
            c = win32com.client.Dispatch(c)
            return (str(c.Author), str(c.Range.Text), bool(c.Done), str(c.Scope.Text)[:120])

        author, text, done, scope = session.guard(_cm)
        comments.append(
            {"index": i, "author": author, "text": text, "done": done, "scope": scope}
        )
    revs_raw = session.guard(lambda: raw_items(doc.Revisions))
    revisions = []
    for i, rev in enumerate(revs_raw, start=1):
        def _rv(r=rev):
            r = win32com.client.Dispatch(r)
            return (int(r.Type), str(r.Author), str(r.Range.Text)[:120])

        typ, author, text = session.guard(_rv)
        revisions.append({"index": i, "type": typ, "author": author, "text": text})
    bms_raw = session.guard(lambda: raw_items(doc.Bookmarks))
    bookmarks = []
    for bm in bms_raw:
        bookmarks.append(str(session.guard(lambda b=win32com.client.Dispatch(bm): b.Name)))
    ccs_raw = session.guard(lambda: raw_items(doc.ContentControls))
    controls = []
    for i, cc in enumerate(ccs_raw, start=1):
        def _cc(c=cc):
            c = win32com.client.Dispatch(c)
            return (int(c.Type), str(c.Tag), str(c.Title), str(c.Range.Text)[:120])

        typ, tag, title, text = session.guard(_cc)
        controls.append(
            {"index": i, "type": typ, "tag": tag, "title": title, "text": text}
        )
    # doc.UpdateStylesOnOpen is one of the unverified members flagged in the spec.
    # If it raises, drop that key rather than failing the whole tool.
    try:
        template_update = bool(session.guard(lambda: doc.UpdateStylesOnOpen))
    except Exception:
        template_update = None
    return {
        "template": str(session.guard(lambda: doc.AttachedTemplate.FullName)),
        "template_update_on_open": template_update,
        "track_revisions": bool(session.guard(lambda: doc.TrackRevisions)),
        "protection_type": int(session.guard(lambda: doc.ProtectionType)),
        "properties": {
            "title": str(session.guard(lambda: doc.BuiltInDocumentProperties("Title"))),
            "author": str(session.guard(lambda: doc.BuiltInDocumentProperties("Author"))),
        },
        "styles": styles,
        "comments": comments,
        "revisions": revisions,
        "bookmarks": bookmarks,
        "content_controls": controls,
    }


def get_ooxml(session, spec) -> dict:
    match = resolve(session, spec)
    return {"target": match.describe(), "ooxml": str(session.guard(lambda: match.handle.XML))}
