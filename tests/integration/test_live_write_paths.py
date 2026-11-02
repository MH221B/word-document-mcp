"""Opt-in live probes for the write paths this change fixes.

Disposable, code-built documents only. Each test opens its own copy through a
fixture: `header_footer_document` has a header holding a picture and a PAGE
field and a footer holding a picture, so the removal guard has real protected
content to find. `linked_header_footer_document` adds a second section whose
header is linked to the first, so a write through it would reach section 1's
shared story; the refusal must leave that story unchanged.

On this Word 16.0 build `Range.InsertXML` refuses every WordprocessingML
fragment ("XML markup cannot be inserted in the specified location"). The OOXML
probe therefore asserts the typed refusal and an unchanged document, and takes
the insertion branch only on a build that accepts the fragment. The refusal is
format-specific, not build-wide: Microsoft's documented custom-XML `abc:books`
example inserts on the same build, which
`test_live_custom_xml_is_accepted_where_wordprocessingml_is_refused` proves on a
disposable document. Namespace validity and the success payload of what would be
sent are asserted offline in `tests/test_ooxml_namespaces.py` with a fake
accepting range; no live WordprocessingML insertion success is claimed here.
"""

import pytest

from word_mcp import context, inspect
from word_mcp.errors import (
    ContentLossRefused,
    ExpectMismatch,
    InvalidArgument,
    LinkedStoryRefused,
    UnsupportedOnThisBuild,
)
from word_mcp.history import ChangeStack
from word_mcp.operations import content as content_ops
from word_mcp.operations import ooxml as ooxml_ops
from word_mcp.operations import structure as structure_ops
from word_mcp.operations import text as text_ops

pytestmark = pytest.mark.integration

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V_NS = "urn:schemas-microsoft-com:vml"

# Microsoft's Range.InsertXML example, from the VBA reference. Its XML argument
# is documented as "any valid custom XML"; this tool does not accept that form.
MICROSOFT_CUSTOM_XML = (
    '<?xml version="1.0"?><abc:books xmlns:abc="urn:books" '
    'xmlns:xsi="https://www.w3.org/2001/XMLSchema-instance" '
    'xsi:schemaLocation="urn:books books.xsd"><book>'
    "<author>Matt Hink</author><title>Migration Paths of the Red "
    "Breasted Robin</title><genre>non-fiction</genre>"
    "<price>29.95</price><pub_date>2006-05-01</pub_date>"
    "<abstract>You see them in the spring outside your windows.</abstract>"
    "</book></abc:books>"
)


def on_worker(session, fn, *args, **kwargs):
    """Run an operation where the proxies live: on the session worker."""
    return session.call_operation(lambda: fn(session, *args, **kwargs))


def body_text(session) -> str:
    return session.call_operation(lambda: str(session.doc().Content.Text))


def story_counts(session, side: str, section: int = 1) -> tuple[int, int, int]:
    """(images, fields, tables) in the primary header or footer story."""

    def read():
        section_host = session.doc().Sections(section)
        host = (
            section_host.Headers(1)
            if side == "header"
            else section_host.Footers(1)
        )
        story = host.Range
        return (
            int(story.InlineShapes.Count),
            int(story.Fields.Count),
            int(story.Tables.Count),
        )

    return session.call_operation(read)


def story_text(session, side: str, section: int = 1) -> str:
    def read():
        section_host = session.doc().Sections(section)
        host = (
            section_host.Headers(1)
            if side == "header"
            else section_host.Footers(1)
        )
        return str(host.Range.Text)

    return session.call_operation(read)


def story_link(session, side: str, section: int) -> tuple[bool, bool]:
    """(exists, linked_to_previous) for a section's primary header or footer."""

    def read():
        section_host = session.doc().Sections(section)
        host = (
            section_host.Headers(1)
            if side == "header"
            else section_host.Footers(1)
        )
        return bool(host.Exists), bool(host.LinkToPrevious)

    return session.call_operation(read)


# ---------------------------------------------------------------- footnotes


def test_live_footnote_text_reaches_the_note_body(header_footer_document):
    session = header_footer_document.session
    spec = inspect.TargetSpec(text=header_footer_document["anchor"])

    on_worker(
        session, content_ops.edit_links, inspect.resolve,
        action="footnote", spec=spec, text="Footnote body text.",
    )

    def read():
        doc = session.doc()
        assert int(doc.Footnotes.Count) == 1
        note = doc.Footnotes(1)
        return str(note.Reference.Text), str(note.Range.Text)

    reference, note_text = session.call_operation(read)
    assert "Footnote body text." in note_text, (
        "the body text must be the note body, not the reference mark"
    )
    assert reference == "\x02", "an empty Reference selects automatic numbering"
    assert "\x02" in body_text(session)


def test_live_endnote_text_reaches_the_note_body(header_footer_document):
    session = header_footer_document.session
    spec = inspect.TargetSpec(text=header_footer_document["anchor"])

    on_worker(
        session, content_ops.edit_links, inspect.resolve,
        action="endnote", spec=spec, text="Endnote body text.",
    )

    def read():
        doc = session.doc()
        assert int(doc.Endnotes.Count) == 1
        note = doc.Endnotes(1)
        return str(note.Reference.Text), str(note.Range.Text)

    reference, note_text = session.call_operation(read)
    assert "Endnote body text." in note_text
    assert reference == "\x02"


# ----------------------------------------------------------- header/footer


def test_live_header_image_and_field_are_refused_without_confirm(
    header_footer_document,
):
    session = header_footer_document.session
    before = story_text(session, "header")
    images, fields, _ = story_counts(session, "header")
    assert (images, fields) == (1, 1), "the fixture really carries both"

    with pytest.raises(ContentLossRefused) as refused:
        on_worker(
            session, structure_ops.edit_page_layout, inspect.resolve,
            action="header_footer", side="header", which="primary",
            text="Replaced header",
        )

    assert refused.value.details["images"] == 1
    assert refused.value.details["fields"] == 1
    assert story_text(session, "header") == before


def test_live_confirm_replaces_the_header_and_reports_the_removal(
    header_footer_document,
):
    session = header_footer_document.session

    result = on_worker(
        session, structure_ops.edit_page_layout, inspect.resolve,
        action="header_footer", side="header", which="primary",
        text="Replaced header", confirm=True,
    )

    assert result["removed"]["images"] == 1
    assert result["removed"]["fields"] == 1
    assert story_text(session, "header").strip() == "Replaced header"
    assert story_counts(session, "header") == (0, 0, 0)


def test_live_a_plain_header_still_edits_without_confirm_after_the_guard(
    header_footer_document,
):
    """The guard must not make every header edit need confirm. Once the
    protected content is gone (or was never there), a plain text write works
    even though this build refuses `Range.Comments` for a header story."""
    session = header_footer_document.session
    on_worker(
        session, structure_ops.edit_page_layout, inspect.resolve,
        action="header_footer", side="header", text="Clear", confirm=True,
    )

    out = on_worker(
        session, structure_ops.edit_page_layout, inspect.resolve,
        action="header_footer", side="header", text="Plain again",
    )

    assert out["removed"]["characters"] == len("Clear\r")
    assert story_text(session, "header").strip() == "Plain again"


def test_live_a_stale_header_expect_refuses_before_writing(
    header_footer_document,
):
    session = header_footer_document.session
    before = story_text(session, "header")

    with pytest.raises(ExpectMismatch):
        on_worker(
            session, structure_ops.edit_page_layout, inspect.resolve,
            action="header_footer", side="header", text="New",
            expect="not the header text",
        )

    assert story_text(session, "header") == before


def test_live_a_footer_image_is_guarded_too(header_footer_document):
    session = header_footer_document.session
    before = story_text(session, "footer")
    assert story_counts(session, "footer")[0] == 1

    with pytest.raises(ContentLossRefused) as refused:
        on_worker(
            session, structure_ops.edit_page_layout, inspect.resolve,
            action="header_footer", side="footer", which="primary",
            text="Replaced footer",
        )

    assert refused.value.details["images"] == 1
    assert story_text(session, "footer") == before

    out = on_worker(
        session, structure_ops.edit_page_layout, inspect.resolve,
        action="header_footer", side="footer", which="primary",
        text="Replaced footer", confirm=True,
    )
    assert out["removed"]["images"] == 1
    assert story_text(session, "footer").strip() == "Replaced footer"


def test_live_edit_text_replace_and_delete_work_in_a_footer(
    header_footer_document,
):
    """`edit_text` goes through the removal guard, and this build raises
    `Range.Comments` for a footer story. Deriving the skip from the story type
    lets a plain replace and delete land in the footer instead of failing on the
    comment probe."""
    session = header_footer_document.session
    on_worker(
        session, structure_ops.edit_page_layout, inspect.resolve,
        action="header_footer", side="footer", which="primary",
        text="Footer Replace Target", confirm=True,
    )
    assert story_text(session, "footer").strip() == "Footer Replace Target"

    replaced = on_worker(
        session, text_ops.edit_text, ChangeStack(),
        inspect.TargetSpec(text="Footer Replace Target", container="footer"),
        inspect.resolve, action="replace", text="Footer Renamed",
    )

    assert replaced["removed"]["characters"] == len("Footer Replace Target")
    assert story_text(session, "footer").strip() == "Footer Renamed"

    deleted = on_worker(
        session, text_ops.edit_text, ChangeStack(),
        inspect.TargetSpec(text="Footer Renamed", container="footer"),
        inspect.resolve, action="delete",
    )

    assert deleted["removed"]["characters"] == len("Footer Renamed")
    assert story_text(session, "footer").strip() == ""


def test_live_replace_all_works_in_a_footer(header_footer_document):
    """`replace_all` inspects every match through the removal guard. In a footer
    that must use the story type, not call `Range.Comments` and fail."""
    session = header_footer_document.session
    body_before = body_text(session)
    on_worker(
        session, structure_ops.edit_page_layout, inspect.resolve,
        action="header_footer", side="footer", which="primary",
        text="needle needle needle", confirm=True,
    )

    result = on_worker(
        session, text_ops.replace_all, "needle", "pin", container="footer",
    )

    assert result["matched"] == 3
    assert result["replaced"] == 3
    assert result["residual_matches"] == 0
    assert result["verified"] is True
    footer = story_text(session, "footer")
    assert footer.count("pin") == 3 and "needle" not in footer
    assert body_text(session) == body_before, "the body must not be touched"


# ------------------------------------------------- linked section stories


def test_live_a_linked_second_section_header_is_refused(
    linked_header_footer_document,
):
    """Section 2's header is the section 1 story, picture and PAGE field included.

    Writing through section 2 must refuse before touching that shared story, so
    section 1's header and its protected content stay exactly as built.
    """
    session = linked_header_footer_document.session
    assert linked_header_footer_document["sections"] == 2
    assert story_link(session, "header", 2) == (True, True), (
        "the fixture really links section 2's header to section 1"
    )
    before_text = story_text(session, "header", 1)
    before_counts = story_counts(session, "header", 1)
    assert before_counts == (1, 1, 0), "picture and PAGE field are in section 1"

    with pytest.raises(LinkedStoryRefused) as refused:
        on_worker(
            session, structure_ops.edit_page_layout, inspect.resolve,
            action="header_footer", section=2, side="header", which="primary",
            text="Should not appear",
        )

    details = refused.value.details
    assert details["section"] == 2
    assert details["previous_section"] == 1
    assert details["side"] == "header"
    assert details["which"] == "primary"
    assert details["linked_to_previous"] is True
    assert details["unchanged"] is True
    assert story_text(session, "header", 1) == before_text
    assert story_counts(session, "header", 1) == before_counts
    assert "Should not appear" not in story_text(session, "header", 1)


def test_live_confirm_does_not_unlock_a_linked_second_section_header(
    linked_header_footer_document,
):
    session = linked_header_footer_document.session
    before_text = story_text(session, "header", 1)
    before_counts = story_counts(session, "header", 1)

    with pytest.raises(LinkedStoryRefused):
        on_worker(
            session, structure_ops.edit_page_layout, inspect.resolve,
            action="header_footer", section=2, side="header", which="primary",
            text="Still not local", confirm=True,
        )

    assert story_text(session, "header", 1) == before_text
    assert story_counts(session, "header", 1) == before_counts


def test_live_reading_reports_the_linked_header_and_its_shared_text(
    linked_header_footer_document,
):
    session = linked_header_footer_document.session

    word = session.call_operation(lambda: context.headers_footers(session))

    assert word[0]["header"]["primary"]["linked_to_previous"] is False
    assert word[1]["header"]["primary"]["linked_to_previous"] is True
    assert word[1]["header"]["primary"]["exists"] is True
    assert word[1]["header"]["primary"]["text"].startswith("Previous header")


def test_live_the_owning_section_still_edits_and_reports_unlinked(
    linked_header_footer_document,
):
    session = linked_header_footer_document.session

    result = on_worker(
        session, structure_ops.edit_page_layout, inspect.resolve,
        action="header_footer", section=1, side="header", which="primary",
        text="Replaced previous", confirm=True,
    )

    assert result["section"] == 1
    assert result["linked_to_previous"] is False
    assert result["removed"]["images"] == 1
    assert result["removed"]["fields"] == 1
    assert story_text(session, "header", 1).strip() == "Replaced previous"


# ------------------------------------------------------------------- OOXML


def test_live_insert_ooxml_is_typed_and_truthful(header_footer_document):
    session = header_footer_document.session
    spec = inspect.TargetSpec(text=header_footer_document["anchor"])
    before = body_text(session)
    markup = (
        f'<w:body xmlns:w="{W_NS}" xmlns:r="{R_NS}">'
        "<w:p><w:r><w:t>OOXML</w:t></w:r></w:p>"
        "</w:body>"
    )
    prepared, unwrapped = ooxml_ops.prepare_ooxml(markup)
    assert unwrapped is True
    assert prepared.startswith("<w:p"), "the body wrapper is not sent"

    try:
        result = on_worker(
            session, ooxml_ops.insert_ooxml, ChangeStack(), inspect.resolve,
            spec, markup, confirm=True,
        )
    except UnsupportedOnThisBuild as refused:
        assert refused.details["text_changed"] is False
        assert body_text(session) == before
    else:
        # A build that accepts InsertXML must show the inserted text.
        assert result["changed"] is True
        assert "OOXML" in body_text(session)


def test_live_insert_ooxml_refuses_an_undeclared_prefix_before_word(
    header_footer_document,
):
    session = header_footer_document.session
    spec = inspect.TargetSpec(text=header_footer_document["anchor"])
    before = body_text(session)

    with pytest.raises(InvalidArgument) as refused:
        on_worker(
            session, ooxml_ops.insert_ooxml, ChangeStack(), inspect.resolve,
            spec, "<w:p><v:shape/></w:p>", confirm=True,
        )

    assert refused.value.details["prefix"] == "v"
    assert body_text(session) == before


def test_live_insert_ooxml_accepts_a_vml_fragment_declared_on_the_wrapper(
    header_footer_document,
):
    """A watermark's VML prefix is declared on the body wrapper. Preparation
    must accept it; this build then reports the typed insertion refusal rather
    than a validation error."""
    session = header_footer_document.session
    spec = inspect.TargetSpec(text=header_footer_document["anchor"])
    markup = (
        f'<w:body xmlns:w="{W_NS}" xmlns:v="{V_NS}">'
        '<w:p><w:r><w:pict><v:rect style="width:1pt;height:1pt"/></w:pict>'
        "</w:r></w:p></w:body>"
    )

    prepared, _ = ooxml_ops.prepare_ooxml(markup)
    assert f'xmlns:v="{V_NS}"' in prepared

    try:
        on_worker(
            session, ooxml_ops.insert_ooxml, ChangeStack(), inspect.resolve,
            spec, markup, confirm=True,
        )
    except UnsupportedOnThisBuild:
        pass
    except InvalidArgument as exc:  # pragma: no cover - a validation regression
        pytest.fail(f"a valid watermark fragment was refused before Word: {exc}")


def test_live_custom_xml_is_accepted_where_wordprocessingml_is_refused(
    header_footer_document,
):
    """The typed refusal is about the format, not a build-wide InsertXML failure.

    Microsoft documents InsertXML's argument as "any valid custom XML", and its
    `abc:books` example inserts the book values as document text on this build.
    The same disposable document and hidden Word instance then refuse a
    WordprocessingML fragment, which is what `insert_ooxml` reports as
    `unsupported_on_this_build`. The tool itself still refuses custom XML before
    Word, so accepting it here is evidence for the claim, not a new format.
    """
    session = header_footer_document.session
    spec = inspect.TargetSpec(text=header_footer_document["anchor"])
    markup = f'<w:p xmlns:w="{W_NS}"><w:r><w:t>OOXML</w:t></w:r></w:p>'

    with pytest.raises(UnsupportedOnThisBuild) as refused:
        on_worker(
            session, ooxml_ops.insert_ooxml, ChangeStack(), inspect.resolve,
            spec, markup, confirm=True,
        )
    assert refused.value.details["text_changed"] is False
    assert "WordprocessingML" in str(refused.value)
    assert "Note anchor line." in body_text(session)

    def insert_custom_xml():
        session.doc().Paragraphs(1).Range.InsertXML(MICROSOFT_CUSTOM_XML)
        return str(session.doc().Content.Text)

    after = session.call_operation(insert_custom_xml)
    assert "Migration Paths of the Red Breasted Robin" in after
    assert "Note anchor line." not in after
