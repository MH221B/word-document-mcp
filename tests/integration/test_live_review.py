"""Task 9 checks on isolated Word fixtures."""

import pytest

from word_mcp import review_index
from word_mcp.errors import LinkedStoryRefused, UnsupportedOnThisBuild
from word_mcp.operations import review, structure

pytestmark = pytest.mark.integration


def test_comment_edit_and_resolution(disposable):
    session = disposable

    def exercise():
        doc = session.doc()
        root = doc.Comments.Add(Range=doc.Paragraphs(1).Range, Text="root")
        result = review_index.comment_threads(session)
        assert result["threads"][0]["text"] == "root"
        try:
            review.edit_annotations(session, None, "reply_comment", text="reply")
        except UnsupportedOnThisBuild:
            pass
        else:
            threads = review_index.comment_threads(session)["threads"]
            assert len(threads) == 1
            assert threads[0]["replies"][0]["text"] == "reply"
            review.edit_annotations(session, None, "edit_comment", text="reply edited", reply_index=1)
            assert review_index.comment_threads(session)["threads"][0]["replies"][0]["text"] == "reply edited"
        review.edit_annotations(session, None, "edit_comment", text="edited")
        assert review_index.comment_threads(session)["threads"][0]["text"] == "edited"
        try:
            response = review.edit_annotations(session, None, "resolve_comment")
        except UnsupportedOnThisBuild:
            pass
        else:
            assert response["done"] is True

    session.call_operation(exercise)


def test_all_section_setup_and_link_guard(sections_document):
    session = sections_document.session

    def exercise():
        result = structure.edit_page_layout(
            session, None, "page_setup", section=0, points={"top_margin": 60}
        )
        assert result["sections"] == [1, 2]
        layout = structure.document_layout(session)
        assert layout["count"] == 2
        assert all(abs(s["page_size"]["top_margin"] - 60) < 0.1 for s in layout["sections"])

    session.call_operation(exercise)


def test_revision_inventory(disposable):
    session = disposable

    def exercise():
        doc = session.doc()
        doc.TrackRevisions = True
        point = doc.Range(0, 0)
        point.InsertBefore("Tracked insertion")
        result = review_index.revision_list(session)
        assert result["track_revisions"] is True
        assert result["count"] >= 1
        assert any("Tracked insertion" in row["text"] for row in result["revisions"])

    session.call_operation(exercise)


def test_all_section_header_preflight_and_write(sections_document):
    session = sections_document.session

    def exercise():
        doc = session.doc()
        first = doc.Sections(1).Headers(1).Range.Text
        with pytest.raises(LinkedStoryRefused):
            structure.edit_page_layout(session, None, "header_footer", section=0, text="New")
        assert doc.Sections(1).Headers(1).Range.Text == first
        doc.Sections(2).Headers(1).LinkToPrevious = False
        result = structure.edit_page_layout(
            session, None, "header_footer", section=0, text="New"
        )
        assert result["sections"] == [1, 2]
        layout = structure.document_layout(session)
        assert [s["header"]["primary"]["text"] for s in layout["sections"]] == ["New", "New"]

    session.call_operation(exercise)


def test_page_number_is_in_header_story(disposable):
    session = disposable

    def exercise():
        doc = session.doc()
        structure.edit_page_layout(session, None, "page_numbers", prefix="Page ", suffix=" end")
        header = doc.Sections(1).Headers(1).Range
        assert header.Fields.Count == 1
        assert "Page " in header.Text
        assert " end" in header.Text

    session.call_operation(exercise)


def test_update_all_reports_toc(disposable):
    session = disposable

    def exercise():
        doc = session.doc()
        point = doc.Range(0, 0)
        doc.TablesOfContents.Add(Range=point, UseHeadingStyles=True)
        result = structure.edit_fields(session, None, "update_all")
        assert result["tables_of_contents"] == 1
        assert result["tables_of_figures"] == 0

    session.call_operation(exercise)
