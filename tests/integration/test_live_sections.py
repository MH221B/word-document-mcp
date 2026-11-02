"""Opt-in live tests for heading section bounds and house styles.

The fixture in conftest.py carries duplicate body headings, two heading-styled
table cells, a section break, a caption, list/quote/code paragraphs and a final
heading. Every test opens its own copy in the hidden Word instance.
"""

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Pt

from word_mcp import inspect, sections
from word_mcp.errors import (
    AmbiguousTarget,
    ConfirmationRequired,
    TargetNotFound,
)
from word_mcp.operations import styles as style_ops

pytestmark = pytest.mark.integration


def _heading(session, **filters):
    return session.call_operation(lambda: sections.resolve_heading(session, **filters))


def _bounds(session, **filters):
    return session.call_operation(lambda: sections.resolve_section(session, **filters))


def _text(session, start, end):
    return session.call_operation(
        lambda: (
            str(session.doc().Range(start, end).Text),
            int(session.doc().Range(start, end).Start),
            int(session.doc().Range(start, end).End),
        )
    )


def test_duplicates_and_table_decoys_are_not_body_candidates(sections_document):
    session = sections_document.session

    with pytest.raises(AmbiguousTarget) as caught:
        _heading(session, text="Overview")
    candidates = caught.value.details["candidates"]
    assert len(candidates) == 2, "the two table-cell Overview headings are excluded"
    assert all(candidate["path"] == "Beta" for candidate in candidates)
    assert candidates[0]["paragraph"] != candidates[1]["paragraph"]

    with pytest.raises(TargetNotFound):
        _heading(session, text="Decoy")

    with pytest.raises(TargetNotFound):
        _heading(session, text="Over")

    exact = _bounds(session, text="Overview of risks")
    assert exact.text == "Overview of risks"

    first = _bounds(session, text="Overview", occurrence=0)
    second = _bounds(session, text="Overview", occurrence=1)
    body, _start, _end = _text(session, second.body_start, second.body_end)
    assert "Second overview body." in body
    assert "First overview body." not in body
    assert "Overview of risks" not in body
    assert "First overview body." in _text(
        session, first.body_start, first.body_end
    )[0]


def test_a_token_on_a_table_heading_is_refused(sections_document):
    session = sections_document.session
    match = session.call_operation(
        lambda: inspect.resolve(session, inspect.TargetSpec(text="Decoy"))
    )
    token = session.call_operation(lambda: sections.TOKENS.add(match))
    with pytest.raises(TargetNotFound) as refused:
        session.call_operation(
            lambda: sections.resolve_heading(session, token=token)
        )
    assert "table cell" in refused.value.message


def test_section_break_is_never_inside_the_alpha_body(sections_document):
    session = sections_document.session
    alpha = _bounds(session, text="Alpha")

    assert alpha.section_break_at is not None
    assert alpha.body_end == alpha.section_break_at
    body, start, end = _text(session, alpha.body_start, alpha.body_end)
    assert (start, end) == (alpha.body_start, alpha.body_end)
    assert "Alpha body one." in body and "Alpha body two." in body
    assert "\x0c" not in body

    break_text = _text(session, alpha.section_break_at, alpha.section_break_at + 1)[0]
    assert break_text == "\x0c", "the break paragraph starts exactly where the body stops"

    beta = _bounds(session, text="Beta")
    assert alpha.body_end < beta.heading_start
    assert session.call_operation(lambda: int(session.doc().Sections.Count)) == 2


def test_bounds_map_to_the_live_range_and_final_heading_is_empty(sections_document):
    session = sections_document.session
    beta = _bounds(session, text="Beta")
    _body, start, end = _text(session, beta.body_start, beta.body_end)
    assert (start, end) == (beta.body_start, beta.body_end)
    assert beta.describe()["body_characters"] == end - start

    final = _bounds(session, text="Final")
    content_end = session.call_operation(lambda: int(session.doc().Content.End))
    assert final.body_start == final.body_end == content_end - 1
    assert final.describe()["body_characters"] == 0
    assert _text(session, final.body_start, final.body_end)[0] == ""


def test_roles_name_the_styles_this_document_uses(sections_document):
    session = sections_document.session
    payload = session.call_operation(
        lambda: style_ops.manage_style(session, None, None, action="roles")
    )
    roles = payload["roles"]
    assert roles["heading"]["1"] == "Heading 1"
    assert roles["heading"]["2"] == "Heading 2"
    assert roles["heading_levels"] == [1, 2]
    assert roles["body"] == "Normal"
    assert roles["list_bullet"] == "List Bullet"
    assert roles["list_number"] == "List Number"
    assert roles["caption"] == "Caption"
    assert roles["quote"] == "Quote"
    assert roles["code"] == "Code"
    assert roles["table"] == "Table Grid"

    styles = session.call_operation(lambda: sections.house_styles(session))
    assert styles.allows_heading_level(1) is True
    assert styles.allows_heading_level(3) is False
    assert styles.heading_style(3) == "Heading 2", "an unused level borrows the nearest one"
    assert styles.style_for("heading", level=1) == "Heading 1"
    assert styles.style_for("body") == "Normal"
    assert styles.style_for("bullet", depth=2) == "List Bullet 2"


def test_copy_styles_replaces_same_names_and_reports_both_sets(sections_document, tmp_path):
    session = sections_document.session
    session.call_operation(
        lambda: style_ops.manage_style(
            session, None, None, action="create", name="House Body",
            formatting={"Size": 9},
        )
    )
    template = tmp_path / "house-template.docx"
    document = Document()
    body = document.styles.add_style("House Body", WD_STYLE_TYPE.PARAGRAPH)
    body.base_style = document.styles["Normal"]
    body.font.size = Pt(13)
    accent = document.styles.add_style("House Accent", WD_STYLE_TYPE.PARAGRAPH)
    accent.font.size = Pt(10)
    document.add_paragraph("House body text", style="House Body")
    document.add_paragraph("House accent text", style="House Accent")
    document.save(template)

    with pytest.raises(ConfirmationRequired):
        session.call_operation(lambda: sections.copy_styles(session, str(template)))
    before = session.call_operation(
        lambda: float(session.doc().Styles("House Body").Font.Size)
    )
    assert before == 9

    result = session.call_operation(
        lambda: sections.copy_styles(session, str(template), confirm=True)
    )
    assert result["template_styles_known"] is True
    assert "House Body" in result["overwritten"]
    assert "House Accent" in result["added"]
    assert result["duplicate_names"] == []
    assert session.call_operation(
        lambda: sum(
            1
            for style in session.doc().Styles
            if str(style.NameLocal).casefold() == "house body"
        )
    ) == 1
    assert session.call_operation(
        lambda: float(session.doc().Styles("House Body").Font.Size)
    ) == 13
