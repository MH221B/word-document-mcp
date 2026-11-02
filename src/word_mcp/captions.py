"""Caption insertion shared by the image and table editors.

`Range.InsertCaption` is late-bound here: when its optional arguments are
passed by name, this Word build drops `Position` and uses the object's default,
which places a table caption above the table whatever the caller asked for.
Positional arguments are honoured, so this module is the one place that calls
it. The returned paragraph is the one Word actually added, and the payload says
where it landed.
"""

from __future__ import annotations

from word_mcp.errors import InvalidArgument

WD_CAPTION_ABOVE, WD_CAPTION_BELOW = 0, 1
WD_WITH_IN_TABLE = 12


def insert_caption(session, host, label: str, title: str, position: str) -> dict:
    """Insert a caption next to `host` and report the paragraph Word added."""
    if position not in ("above", "below"):
        raise InvalidArgument(
            f"Unknown position {position!r}.", allowed=["above", "below"]
        )
    doc = session.doc()
    start = int(session.guard(lambda: host.Start))
    end = int(session.guard(lambda: host.End))
    value = WD_CAPTION_ABOVE if position == "above" else WD_CAPTION_BELOW
    session.guard(lambda: host.InsertCaption(label, title, "", value, False))
    paragraph = _caption_paragraph(session, doc, start, end, title, position)
    session.guard(lambda: setattr(paragraph, "Style", "Caption"))
    text = str(session.guard(lambda: paragraph.Text)).strip()
    return {
        "caption_added": True,
        "label": label,
        "title": title,
        "position": position,
        "text": text,
        "in_table": bool(session.guard(lambda: paragraph.Information(WD_WITH_IN_TABLE))),
        "found": bool(title and title in text),
    }


def _caption_paragraph(session, doc, start: int, end: int, title: str, position: str):
    """The paragraph at the host's old boundary, checked against the title.

    Word inserts the caption directly before or after the anchor, so the
    caption starts at the anchor's old start (above) or old end (below). If the
    paragraph there does not carry the title, look at the neighbouring
    paragraphs instead of styling an unrelated paragraph.
    """
    point = start if position == "above" else end
    paragraph = session.guard(lambda: doc.Range(point, point).Paragraphs(1).Range)
    if not title or title in str(session.guard(lambda: paragraph.Text)):
        return paragraph
    number = int(session.guard(lambda: doc.Range(0, point).Paragraphs.Count))
    for offset in range(1, 4):
        for candidate_number in (number - offset, number + offset):
            if candidate_number < 1:
                continue
            candidate = session.guard(
                lambda n=candidate_number: doc.Paragraphs(n).Range
            )
            if title in str(session.guard(lambda c=candidate: c.Text)):
                return candidate
    return paragraph
