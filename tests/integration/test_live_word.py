"""Opt-in live tests for the read/edit loop on a disposable built document.

The fixture (tests/integration/conftest.py) starts its own hidden Word instance
and opens a unique temp copy of a document built by code, so no user document
and no tracked sample is edited. Paragraph numbers, heading placement and match
counts come from the fixture manifest instead of from hard-coded sample text.

Tests run in file order and edit that disposable copy; the fixture closes it
with SaveChanges=0. Every Word proxy is obtained and used on the session worker.
"""

import base64
import json

import pytest

from word_mcp import inspect, server
from word_mcp.errors import InvalidArgument
from word_mcp.history import ChangeStack
from word_mcp.operations import content as content_ops
from word_mcp.operations import document as document_ops
from word_mcp.operations import structure as structure_ops
from word_mcp.operations import text as text_ops

pytestmark = pytest.mark.integration

DOT_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII="
)


@pytest.fixture(scope="module")
def session(predictable_document):
    return predictable_document.session


@pytest.fixture(scope="module")
def manifest(predictable_document):
    return predictable_document.manifest


def on_worker(session, fn, *args, **kwargs):
    """Run an inspect or operation call where the proxies live: on the worker."""
    return session.call_operation(lambda: fn(session, *args, **kwargs))


def test_attach_and_list(session, manifest):
    pinned = session.pinned()
    names = [d.name for d in session.documents()]
    assert pinned.name in names
    assert names.count(pinned.name) == 1, "the disposable name is unique"
    assert int(session.guard(lambda: session.doc().Paragraphs.Count)) == manifest["paragraphs"]


def test_every_instance_is_searched(session):
    """A machine runs several WINWORD processes, and the one holding this document
    may be hidden behind GetActiveObject returning a windowless instance. The
    document lives in our own instance, so finding it proves the search covers
    all of them."""
    pinned = session.pinned()
    assert session.call_operation(lambda: len(session.applications())) >= 1
    assert any(d.path == pinned.path for d in session.documents())


def test_read_and_find(session, manifest):
    found = on_worker(session, inspect.find_all, inspect.TargetSpec(text="Total"))
    assert len(found) == manifest["find"]["Total"]


def test_outline_reports_real_ancestors(session, manifest):
    outline = on_worker(session, inspect.document_outline)
    got = [
        (h["text"], h["level"], h["paragraph_index"], h["heading_path"])
        for h in outline["headings"]
    ]
    # Both fixture headings are level 1, so neither has an ancestor. The old walk
    # reported "Overview" as the parent of "Risks".
    assert got == [
        (h["text"], h["level"], h["paragraph_index"], "")
        for h in manifest["headings"]
    ]
    assert len(outline["images"]) == manifest["images"]
    assert len(outline["sections"]) == manifest["sections"]


def test_an_edit_patches_the_index_instead_of_rebuilding(session, manifest):
    first = session.index()
    stack = ChangeStack()
    # The MCP tools wrap every mutation in begin_change / settle_index; do the
    # same here so the patch path runs rather than a plain fingerprint rebuild.
    session.begin_change()
    result = on_worker(
        session, text_ops.edit_text, stack,
        inspect.TargetSpec(text=manifest["anchors"]["riders"]),
        inspect.resolve, action="insert", text=" and horses", position="end",
    )
    session.settle_index()
    assert session.index() is first, "a describable edit patches the index"
    # The patch must agree with a fresh read of the document.
    outline = on_worker(session, inspect.document_outline)
    assert [h["text"] for h in outline["headings"]] == [
        h["text"] for h in manifest["headings"]
    ]
    assert session.index().fingerprint == session.guard(lambda: session.doc().Content.End)
    on_worker(session, document_ops.revert_change, stack, result["operation_id"])


def paragraph_text(session, spec):
    """The whole paragraph holding a match, not just the matched text."""
    match = on_worker(session, inspect.resolve, spec)
    return str(session.guard(lambda: match.handle.Paragraphs(1).Range.Text))


def test_insert_then_revert(session, manifest):
    spec = inspect.TargetSpec(text=manifest["anchors"]["riders"])
    before = paragraph_text(session, spec)
    stack = ChangeStack()
    result = on_worker(
        session, text_ops.edit_text, stack,
        inspect.TargetSpec(text=manifest["anchors"]["riders"]),
        inspect.resolve, action="insert", text=" (draft)", position="end",
    )
    assert result["operation_id"] == 1
    on_worker(session, document_ops.revert_change, stack, result["operation_id"])
    # The whole paragraph, so a revert that eats the surrounding text fails here.
    assert paragraph_text(session, inspect.TargetSpec(text=manifest["anchors"]["riders"])) == before


def test_footer_edit_stays_in_its_story(session, manifest):
    """Header and footer offsets are story-relative, so an edit there must land in
    that story and a revert there must not damage the body."""
    body_spec = inspect.TargetSpec(text=manifest["headings"][0]["text"])
    body_before = paragraph_text(session, body_spec)
    on_worker(
        session, structure_ops.edit_page_layout, inspect.resolve, action="header_footer",
        side="footer", which="primary", text="Stage footer",
    )
    footer = lambda: str(session.guard(lambda: session.doc().Sections(1).Footers(1).Range.Text))
    stack = ChangeStack()
    result = on_worker(
        session, text_ops.edit_text, stack,
        inspect.TargetSpec(text="Stage footer", container="footer"),
        inspect.resolve, action="insert", text=" draft", position="end",
    )
    assert "Stage footer draft" in footer()
    assert paragraph_text(session, body_spec) == body_before
    on_worker(session, document_ops.revert_change, stack, result["operation_id"])
    assert footer().strip() == "Stage footer"
    assert paragraph_text(session, body_spec) == body_before


def test_footer_matches_keep_their_own_story(session):
    count = session.guard(lambda: session.doc().Sections(1).Footers(1).Range.Paragraphs.Count)
    matches = on_worker(
        session, inspect.find_all, inspect.TargetSpec(text="Stage footer", container="footer")
    )
    assert matches, "the footer written by the earlier test still holds text"
    assert 0 <= matches[0].paragraph_index < count
    assert matches[0].container == "footer"


def test_table_insert_refuses_a_target_in_another_story(session):
    """A footer's offsets are story-relative. Tables.Add at those offsets would
    create the table in the body at unrelated text, unreachable by its index."""
    tables_before = session.guard(lambda: int(session.doc().Tables.Count))

    with pytest.raises(InvalidArgument) as refused:
        on_worker(
            session, structure_ops.edit_table, ChangeStack(), inspect.resolve,
            action="insert",
            spec=inspect.TargetSpec(text="Stage footer", container="footer"),
            rows=1, columns=1,
        )

    assert refused.value.details["container"] == "footer"
    assert session.guard(lambda: int(session.doc().Tables.Count)) == tables_before


def test_image_insert_refuses_a_target_in_another_story(session, tmp_path):
    source = tmp_path / "dot.png"
    source.write_bytes(DOT_PNG)
    images_before = session.guard(lambda: int(session.doc().InlineShapes.Count))

    with pytest.raises(InvalidArgument) as refused:
        on_worker(
            session, content_ops.edit_media, inspect.resolve,
            action="insert",
            spec=inspect.TargetSpec(text="Stage footer", container="footer"),
            path=str(source),
        )

    assert refused.value.details["container"] == "footer"
    assert session.guard(lambda: int(session.doc().InlineShapes.Count)) == images_before


def test_explicit_format_mode_without_formatting_refuses_before_writing(
    session, manifest
):
    """The write used to happen first and the invalid_argument then looked like
    a pre-write refusal, so the caller had no reason to reread the document."""
    spec = inspect.TargetSpec(text=manifest["anchors"]["riders"])
    before = paragraph_text(session, spec)
    stack = ChangeStack()

    with pytest.raises(InvalidArgument) as refused:
        on_worker(
            session, text_ops.edit_text, stack, spec, inspect.resolve,
            action="insert", text=" SHOULD NOT APPEAR", position="end",
            format_mode="explicit", formatting=None,
        )

    assert "formatting" in str(refused.value)
    assert paragraph_text(session, spec) == before
    assert stack.newest() is None


def test_style_only_insert_has_no_direct_formatting(session, manifest):
    stack = ChangeStack()
    on_worker(
        session, text_ops.edit_text, stack,
        inspect.TargetSpec(text=manifest["anchors"]["riders"]),
        inspect.resolve, action="insert", text=" extra", position="end",
        format_mode="style_only",
    )
    fmt = on_worker(
        session, inspect.get_formatting,
        inspect.TargetSpec(text=manifest["anchors"]["riders"]),
    )
    assert fmt["deviations_from_style"] == {}


def test_caption_lands_outside_the_table(session, manifest):
    stack = ChangeStack()
    on_worker(
        session, structure_ops.edit_table, stack, inspect.resolve, action="insert",
        spec=inspect.TargetSpec(text=manifest["anchors"]["totals"]), rows=2, columns=2,
        values=[["a", "b"], ["c", "d"]],
    )
    caption = on_worker(
        session, structure_ops.edit_table, stack, inspect.resolve, action="caption",
        table_index=1, title="Integration caption",
    )
    assert "Integration caption" in caption["text"]
    table_text = session.call_operation(lambda: str(session.doc().Tables(1).Range.Text))
    assert "Integration caption" not in table_text


def test_a_structural_edit_still_rebuilds(session, manifest):
    first = session.index()
    stack = ChangeStack()
    session.begin_change()
    on_worker(
        session, structure_ops.edit_table, stack, inspect.resolve, action="insert",
        spec=inspect.TargetSpec(text=manifest["anchors"]["first"]), table_index=1,
        rows=1, columns=1, values=[["x"]],
    )
    session.settle_index()
    assert session.index() is not first, "a table insert cannot be described"


def test_offsets_survive_an_edit_and_a_delete(session, manifest):
    """A patched index must report the same paragraph as a fresh one would."""
    first = session.index()
    stack = ChangeStack()
    session.begin_change()
    inserted = on_worker(
        session, text_ops.edit_text, stack,
        inspect.TargetSpec(text=manifest["anchors"]["risks"]),
        inspect.resolve, action="insert", text=" (checked)", position="end",
    )
    session.settle_index()
    assert session.index() is first, "the insert patched the index"
    after_insert = on_worker(
        session, inspect.resolve, inspect.TargetSpec(text=manifest["anchors"]["risks"])
    )
    paragraph = str(session.guard(lambda: after_insert.handle.Paragraphs(1).Range.Text))
    assert "(checked)" in paragraph
    assert on_worker(
        session, inspect.resolve, inspect.TargetSpec(text=manifest["anchors"]["second"])
    ).paragraph_index > 0
    on_worker(session, document_ops.revert_change, stack, inserted["operation_id"])


def test_find_text_limit_bounds_the_work_and_the_results(session):
    every = on_worker(session, inspect.find_all, inspect.TargetSpec(text="Total"))
    assert every, "the disposable document still has matches at this point"
    first = on_worker(session, inspect.find_all, inspect.TargetSpec(text="Total"), stop_after=1)
    assert len(first) == 1, "the walk stops at the requested bound"
    assert first[0].text == every[0].text


def test_inventory_is_cached_until_the_document_changes(session):
    assert session.inventory() is None, "not read yet"
    first = on_worker(session, inspect.inspect_document)
    assert session.inventory() is first
    assert on_worker(session, inspect.inspect_document) is first
    assert on_worker(session, inspect.inspect_document, refresh=True) is not first


def test_inventory_sees_a_manual_edit_without_refresh(session):
    """The inventory carries the revision it was read from, so a hand edit is
    detected even when the caller does not pass refresh=true."""
    first = on_worker(session, inspect.inspect_document)
    session.call_operation(
        lambda: session.doc().Content.InsertAfter("\rmanual inventory edit")
    )
    second = on_worker(session, inspect.inspect_document)
    assert second is not first, "the old revision must not be served"


def test_inventory_sees_a_comment_added_by_hand(session):
    """A non-body change keeps the body length identical; the inventory
    signature must still notice it."""
    first = on_worker(session, inspect.inspect_document)
    session.call_operation(
        lambda: session.doc().Comments.Add(session.doc().Content, "manual comment")
    )
    second = on_worker(session, inspect.inspect_document)
    assert second is not first
    assert session.inventory_fingerprint()[1] >= 1


def test_a_cold_outline_keeps_a_matching_inventory(session):
    """document_outline after inspect_document must not force a slow inventory
    re-read when the inventory already describes the live revision."""
    session.invalidate_index()
    inventory = on_worker(session, inspect.inspect_document)
    assert session.peek_index() is None, "the fixture starts with a cold index"
    on_worker(session, inspect.document_outline)
    assert session.peek_index() is not None
    assert session.inventory() is inventory


def test_caption_above_the_anchor_is_found(session, manifest):
    stack = ChangeStack()
    on_worker(
        session, structure_ops.edit_table, stack, inspect.resolve, action="insert",
        spec=inspect.TargetSpec(text=manifest["anchors"]["second"]),
        rows=2, columns=2, values=[["a", "b"], ["c", "d"]],
    )
    caption = on_worker(
        session, structure_ops.edit_table, stack, inspect.resolve, action="caption",
        table_index=1, title="Above caption", position="above",
    )
    assert "Above caption" in caption["text"], "the caption above the table is located"


def test_deleting_a_heading_keeps_its_paragraph(session, manifest):
    """A heading's token stops before its paragraph mark, so deleting the heading
    must not delete the break and merge the next paragraph into it."""
    heading_text = manifest["headings"][-1]["text"]
    outline = on_worker(session, inspect.document_outline)
    heading = next(h for h in outline["headings"] if h["text"] == heading_text)
    paragraphs_before = int(session.guard(lambda: session.doc().Paragraphs.Count))
    index = session.index()
    stack = ChangeStack()
    session.begin_change()
    result = on_worker(
        session, text_ops.edit_text, stack, inspect.TargetSpec(token=heading["token"]),
        inspect.resolve, action="delete",
    )
    session.settle_index()
    assert int(session.guard(lambda: session.doc().Paragraphs.Count)) == paragraphs_before
    assert session.index() is index, "no paragraph mark moved, so the index patches"
    after = on_worker(session, inspect.document_outline)
    assert len(after["headings"]) == len(outline["headings"]), "the heading paragraph survives"
    emptied = next(h for h in after["headings"] if h["paragraph_index"] == heading["paragraph_index"])
    assert emptied["text"] == ""
    on_worker(session, document_ops.revert_change, stack, result["operation_id"])


def test_cold_find_does_not_build_or_walk_paragraphs(session, monkeypatch):
    """A cold search labels live and never scans the body."""
    session.invalidate_index()
    built = []
    monkeypatch.setattr(
        "word_mcp.session.StructureIndex.build",
        classmethod(lambda cls, *a: built.append(a)),
    )

    def forbid(*args, **kwargs):
        raise AssertionError("a cold body search enumerated paragraphs")

    monkeypatch.setattr(inspect, "raw_items", forbid)
    found = on_worker(session, inspect.find_all, inspect.TargetSpec(text="Total"))
    assert found, "the disposable document still has matches"
    assert all(m.heading_path is None for m in found)
    assert built == [], "find_all built the index"
    session.invalidate_index()


def test_a_heading_filter_builds_the_index(session, manifest):
    session.invalidate_index()
    heading_text = manifest["headings"][-1]["text"]
    # The phrase occurs under both headings, so only the filter can pick one.
    # ("Total" is not usable here: "Totals" survives the table insert now, so
    # the phrase has two matches in the Risks section alone.)
    phrase = "item in the body."
    unfiltered = on_worker(
        session, inspect.find_all, inspect.TargetSpec(text=phrase),
        mint_tokens=False,
    )
    assert len(unfiltered) > 1, "the phrase is not unique in the document"
    assert all(m.heading_path is None for m in unfiltered), "the search stayed cold"

    match = on_worker(
        session, inspect.resolve,
        inspect.TargetSpec(text=phrase, heading_path=heading_text),
    )
    assert session.peek_index() is not None, "a structure request builds the index"
    assert heading_text in (match.heading_path or "")
    paragraph = session.call_operation(
        lambda: str(match.handle.Paragraphs(1).Range.Text)
    )
    assert paragraph.startswith("First item"), "the Risks occurrence was chosen"


def test_live_paragraph_index_agrees_with_a_warm_index(session):
    warm = session.index()
    end = int(session.guard(lambda: session.doc().Content.End))
    positions = [0, warm.paragraph_starts[1], warm.paragraph_starts[-1], end - 1]
    if int(session.guard(lambda: session.doc().Tables.Count)) > 0:
        cell = int(session.guard(lambda: session.doc().Tables(1).Cell(1, 1).Range.Start)) + 1
        positions.append(cell)

    def agrees(pos):
        # The proxy is obtained and used on the worker in one operation.
        handle = session.guard(lambda p=pos: session.doc().Range(p, p + 1))
        return inspect.live_paragraph_index(session, session.doc(), handle, end) == warm.paragraph_index(pos)

    assert session.call_operation(lambda: [agrees(pos) for pos in positions]) == [True] * len(positions)


def test_a_cold_edit_returns_at_and_leaves_the_next_search_cold(session, manifest, monkeypatch):
    session.invalidate_index()
    monkeypatch.setattr(server, "SESSION", session)
    stack = ChangeStack()
    result = json.loads(server.mutate(lambda: text_ops.edit_text(
        session, stack, inspect.TargetSpec(text=manifest["anchors"]["riders"]), inspect.resolve,
        action="insert", text="\nCold token bullet", position="end",
    )))
    assert result.get("at"), "a paragraph insert still reports its result"
    assert result["at"]["heading_path"] is None
    found = on_worker(session, inspect.find_all, inspect.TargetSpec(text="Cold token bullet"))
    assert found and found[0].heading_path is None
    on_worker(session, document_ops.revert_change, stack, result["operation_id"])
    session.invalidate_index()


def test_saved_copy_carries_the_text(tmp_path, session, manifest):
    """Read the saved file with python-docx, so the check does not depend on our
    own reader. Must stay last: it saves the document to a copy, then puts it
    back where it was. The fixture owns the teardown."""
    from docx import Document

    original = session.pinned().path
    path = tmp_path / "check.docx"
    # The proxy is obtained and used inside the guard, on the worker.
    session.guard(lambda: session.doc().SaveAs2(str(path)))
    try:
        body = "\n".join(p.text for p in Document(str(path)).paragraphs)
        assert manifest["anchors"]["riders"] in body
        assert "Integration caption" in body, "an earlier agent edit reached the saved file"
    finally:
        session.guard(lambda: session.doc().SaveAs2(original))
