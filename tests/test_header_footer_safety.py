"""Replacing header/footer text destroys content no text revert restores.

`Section.Headers(i).Range.Text = text` wipes an inline picture, a field, a
table or a comment in that story. `inspect_removal` is the project's gate for
that: it refuses without `confirm` and reports what was removed when consent is
given. Header and footer stories are special in one respect, confirmed against
live Word 16.0: `Range.Comments` raises "The specified range is not from the
correct document or story", and Word refuses to add a comment outside the main
story ("Comments, endnotes and footnotes can only be added to the main
story"). There is no comment content to guard in a header, so the header path
asks the guard to skip that one collection instead of failing every edit.
"""

from __future__ import annotations

import asyncio

import pytest

from word_mcp import context
from word_mcp.errors import (
    ContentLossRefused,
    ExpectMismatch,
    InvalidArgument,
    LinkedStoryRefused,
    WordMcpError,
)
from word_mcp.operations import structure as structure_ops


class _Coll:
    def __init__(self, count=0):
        self.Count = count


class _Story:
    """A header or footer story with the collections Word exposes there."""

    def __init__(
        self,
        text="\r",
        *,
        images=0,
        fields=0,
        tables=0,
        comments=0,
        comments_unreadable=False,
    ):
        self.text = text
        self.images = images
        self.fields = fields
        self.tables = tables
        self.comments = comments
        self.comments_unreadable = comments_unreadable
        self.writes: list[str] = []


class _Range:
    # wdPrimaryHeaderStory. The removal guard reads the story type, not the
    # caller's container, so any non-main story skips Range.Comments.
    StoryType = 7

    def __init__(self, story):
        self.story = story

    @property
    def Text(self):
        return self.story.text

    @Text.setter
    def Text(self, value):
        self.story.writes.append(value)
        self.story.text = value if value.endswith("\r") else value + "\r"
        # The object model has no undo for these when the paragraph mark is
        # replaced, which is why the guard exists.
        self.story.images = 0
        self.story.fields = 0
        self.story.tables = 0
        self.story.comments = 0

    @property
    def InlineShapes(self):
        return _Coll(self.story.images)

    @property
    def ShapeRange(self):
        return _Coll()

    @property
    def Tables(self):
        return _Coll(self.story.tables)

    @property
    def Fields(self):
        return _Coll(self.story.fields)

    @property
    def Comments(self):
        if self.story.comments_unreadable:
            raise WordMcpError(
                "Word returned an error: The specified range is not from the "
                "correct document or story.",
                hresult=-2147352567,
            )
        return _Coll(self.story.comments)


class _HeaderFooter:
    def __init__(self, story, linked=False):
        self._story = story
        # A linked host returns the previous section's story, so writes made
        # through it land in that earlier section.
        self.LinkToPrevious = linked
        self.Exists = True

    @property
    def Range(self):
        return _Range(self._story)


class _HeaderFooters:
    def __init__(self, story, linked=False):
        self._story = story
        self._linked = linked

    def __call__(self, index):
        return _HeaderFooter(self._story, self._linked)


class _Section:
    def __init__(
        self, header, footer, *, linked_header=False, linked_footer=False
    ):
        self.Headers = _HeaderFooters(header, linked_header)
        self.Footers = _HeaderFooters(footer, linked_footer)


class _Sections:
    Count = 1

    def __init__(self, section):
        self._section = section

    def __call__(self, index):
        return self._section


class _Doc:
    def __init__(self, header, footer):
        self.Sections = _Sections(_Section(header, footer))


class _ManySections:
    def __init__(self, sections):
        self._sections = sections
        self.Count = len(sections)

    def __call__(self, index):
        return self._sections[index - 1]


class _ManyDoc:
    def __init__(self, sections):
        self.Sections = _ManySections(sections)


class _Session:
    def __init__(self, header, footer):
        self._doc = _Doc(header, footer)

    def doc(self):
        return self._doc

    def guard(self, fn):
        return fn()

    def require_writable(self):
        pass


class _ManySession(_Session):
    def __init__(self, doc):
        self._doc = doc


def _edit(session, section=1, **kwargs):
    return structure_ops.edit_page_layout(
        session, None, "header_footer", section=section, **kwargs
    )


def test_an_image_in_the_header_is_refused_without_confirm():
    story = _Story("Header /\r", images=1, fields=1)
    session = _Session(story, _Story())

    with pytest.raises(ContentLossRefused) as refused:
        _edit(session, side="header", which="primary", text="Replaced")

    assert refused.value.details["images"] == 1
    assert refused.value.details["fields"] == 1
    assert refused.value.details["comments"] == 0
    assert story.writes == [], "nothing may be written before consent"
    assert story.text == "Header /\r"


def test_confirm_reports_what_the_header_replace_removed():
    story = _Story("Header /\r", images=1, fields=1)
    session = _Session(story, _Story())

    out = _edit(
        session, side="header", which="primary", text="Replaced", confirm=True
    )

    assert story.writes == ["Replaced"]
    assert story.text == "Replaced\r"
    assert out["removed"]["images"] == 1
    assert out["removed"]["fields"] == 1
    assert out["side"] == "header" and out["which"] == "primary"


def test_a_field_only_header_is_still_a_content_loss():
    """A page number is a field, so replacing it with text silently loses the
    numbering the caller may have wanted to keep."""
    story = _Story("Page \x02\r", fields=1)
    session = _Session(story, _Story())

    with pytest.raises(ContentLossRefused) as refused:
        _edit(session, side="header", text="Page")

    assert refused.value.details["fields"] == 1
    assert story.writes == []


def test_a_table_in_the_header_is_refused_without_confirm():
    story = _Story("Table follows\r", tables=1)
    session = _Session(story, _Story())

    with pytest.raises(ContentLossRefused) as refused:
        _edit(session, side="header", text="Replaced")

    assert refused.value.details["tables"] == 1
    assert story.writes == []


def test_header_comments_are_not_a_removal_risk_on_this_build():
    """Word refuses to add a comment outside the main story, so a header story
    cannot hold one. Its `Comments` collection also raises for that story; the
    guard reports zero comments instead of failing the edit."""
    story = _Story("Reviewed\r", comments=2, comments_unreadable=True)
    session = _Session(story, _Story())

    out = _edit(session, side="header", text="Replaced")

    assert story.writes == ["Replaced"]
    assert out["removed"]["comments"] == 0


def test_inspect_removal_derives_the_comment_skip_from_the_story_type():
    """Every caller gets the skip: a header range is not a body range, so the
    guard itself must notice, not each operation that happens to know it."""
    from word_mcp.operations import inspect_removal

    story = _Story("Reviewed\r", comments=2, comments_unreadable=True)
    session = _Session(story, _Story())

    summary = inspect_removal(session, _Range(story))

    assert summary["comments"] == 0


def test_a_comment_in_the_main_story_is_still_guarded_by_default():
    """The skip is scoped to non-main stories; body callers keep the
    comment guard."""
    from word_mcp.operations import inspect_removal

    class _Body:
        Text = "Reviewed\r"
        StoryType = 1  # wdMainTextStory
        InlineShapes = _Coll()
        ShapeRange = _Coll()
        Comments = _Coll(2)
        Tables = _Coll()
        Fields = _Coll()

    class _BodySession:
        def guard(self, fn):
            return fn()

    with pytest.raises(ContentLossRefused) as refused:
        inspect_removal(_BodySession(), _Body())

    assert refused.value.details["comments"] == 2


def test_a_story_that_refuses_the_comments_probe_still_guards_other_content():
    """This build cannot read `Comments` in a header. That must not make the
    whole edit fail, but it must not bypass the image guard either."""
    story = _Story("Header /\r", images=1, comments_unreadable=True)
    session = _Session(story, _Story())

    with pytest.raises(ContentLossRefused) as refused:
        _edit(session, side="header", text="Replaced")

    assert refused.value.details["images"] == 1
    assert refused.value.details["comments"] == 0
    assert story.writes == []


def test_a_plain_header_needs_no_confirm_even_when_comments_are_unreadable():
    story = _Story("Plain header\r", comments_unreadable=True)
    session = _Session(story, _Story())

    out = _edit(session, side="header", text="New header")

    assert story.writes == ["New header"]
    assert out["removed"]["characters"] == len("Plain header\r")


def test_an_empty_story_needs_no_confirm():
    story = _Story("\r")
    session = _Session(story, _Story())

    _edit(session, side="header", which="first_page", text="First page")

    assert story.writes == ["First page"]


def test_a_stale_expect_refuses_before_the_header_is_written():
    story = _Story("Header\r")
    session = _Session(story, _Story())

    with pytest.raises(ExpectMismatch):
        _edit(session, side="header", text="New", expect="Footer")

    assert story.writes == []
    assert story.text == "Header\r"


def test_a_matching_expect_and_confirm_write_the_header():
    story = _Story("Header\r", images=1)
    session = _Session(story, _Story())

    _edit(session, side="header", text="New", expect="Header", confirm=True)

    assert story.writes == ["New"]


def test_a_footer_image_is_guarded_the_same_way():
    header = _Story("Header\r")
    footer = _Story("Footer /\r", images=1)
    session = _Session(header, footer)

    with pytest.raises(ContentLossRefused) as refused:
        _edit(session, side="footer", which="even", text="Replaced")

    assert refused.value.details["images"] == 1
    assert footer.writes == []


@pytest.mark.parametrize("side", ["header", "footer"])
def test_a_linked_story_is_refused_before_the_shared_story_is_touched(side):
    """A linked section returns the previous section's story object.

    Writing through it changes section 1's header or footer, so the refusal
    must come before the content guard and before the text write. This fails
    against the old code twice: no refusal without confirm, and a real write
    into the shared story with confirm.
    """
    shared = _Story("Previous /\r", images=1, fields=1)
    first = _Section(shared, shared)
    second = _Section(
        shared, shared,
        linked_header=(side == "header"),
        linked_footer=(side == "footer"),
    )
    session = _ManySession(_ManyDoc([first, second]))

    with pytest.raises(LinkedStoryRefused) as refused:
        _edit(session, section=2, side=side, text="Nope")

    details = refused.value.details
    assert details["section"] == 2
    assert details["previous_section"] == 1
    assert details["side"] == side
    assert details["which"] == "primary"
    assert details["linked_to_previous"] is True
    assert details["unchanged"] is True
    assert shared.writes == [], "the shared earlier story must not be written"
    assert shared.text == "Previous /\r"

    with pytest.raises(LinkedStoryRefused):
        _edit(session, section=2, side=side, text="Nope", confirm=True)

    assert shared.writes == [], "confirm cannot make a linked write local"


def test_an_unlinked_second_section_writes_and_reports_its_link_state():
    first = _Story("First\r")
    second = _Story("Second\r")
    session = _ManySession(
        _ManyDoc([_Section(first, first), _Section(second, second)])
    )

    out = _edit(session, section=2, side="header", text="Second new")

    assert second.writes == ["Second new"]
    assert out["section"] == 2
    assert out["linked_to_previous"] is False


def test_reading_linked_stories_stays_allowed_and_names_the_link():
    shared = _Story("Previous header\r", images=1, fields=1)
    word = context.headers_footers(
        _ManySession(
            _ManyDoc([
                _Section(shared, _Story()),
                _Section(shared, _Story(), linked_header=True),
            ])
        )
    )

    assert word[0]["header"]["primary"]["linked_to_previous"] is False
    assert word[1]["header"]["primary"] == {
        "exists": True,
        "linked_to_previous": True,
        "text": "Previous header",
    }


def test_an_unknown_side_is_refused_before_any_guard_read():
    story = _Story("Header\r")
    session = _Session(story, _Story())

    with pytest.raises(InvalidArgument) as refused:
        _edit(session, side="margin", text="Nope")

    assert refused.value.details["allowed"] == ["header", "footer"]
    assert story.writes == []


def test_the_tool_schema_exposes_confirm_and_expect():
    from word_mcp.server import mcp

    tools = asyncio.run(mcp.list_tools())
    tool = next(t for t in tools if t.name == "edit_page_layout")
    properties = tool.inputSchema["properties"]
    assert "confirm" in properties
    assert "expect" in properties
