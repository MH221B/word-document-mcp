import pytest

from word_mcp.docindex import Heading, StructureIndex
from word_mcp.errors import (
    AmbiguousTarget,
    ConfirmationRequired,
    InvalidArgument,
    TargetNotFound,
)
from word_mcp.sections import (
    HouseStyles,
    _casefold_duplicates,
    _template_style_names,
    copy_styles,
    resolve_heading,
    resolve_section,
    section_bounds,
)


class _Rng:
    def __init__(self, text, start=0, table_offsets=()):
        self.Text = text
        self.Start = start
        self.End = start + len(text)
        self._table_offsets = table_offsets

    def Information(self, _what):
        return self.Start in self._table_offsets


class _Doc:
    def __init__(self, text, table_offsets=()):
        self._text = text
        self._table_offsets = table_offsets
        self.Content = _Rng(text, 0)

    def Range(self, start, end):
        return _Rng(self._text[start:end], start, self._table_offsets)


def _index(headings, text):
    starts = [0]
    for offset, char in enumerate(text):
        if char in ("\r", "\x0c") and offset + 1 < len(text):
            starts.append(offset + 1)
    return StructureIndex(
        len(text),
        starts,
        headings,
        [],
        [],
        [],
        1,
    )


class _Session:
    def __init__(self, index, text, table_offsets=()):
        self._index = index
        self._doc = _Doc(text, table_offsets)

    def index(self):
        return self._index

    def doc(self):
        return self._doc

    def guard(self, fn):
        return fn()


def test_body_ends_at_the_next_peer_heading():
    text = "One\rbody\rTwo\rmore\r"
    headings = [
        Heading(1, "Heading 1", "One", 0, 3, ""),
        Heading(1, "Heading 1", "Two", 9, 12, ""),
    ]
    session = _Session(_index(headings, text), text)
    bounds = section_bounds(session, 0)
    assert (bounds.body_start, bounds.body_end) == (4, 9)
    assert session.doc().Range(bounds.body_start, bounds.body_end).Text == "body\r"


def test_a_higher_level_heading_also_ends_the_body():
    text = "Sub\rbody\rTop\rmore\r"
    headings = [
        Heading(2, "Heading 2", "Sub", 0, 3, ""),
        Heading(1, "Heading 1", "Top", 9, 12, ""),
    ]
    session = _Session(_index(headings, text), text)
    assert section_bounds(session, 0).body_end == 9


def test_a_deeper_heading_does_not_end_the_body():
    text = "One\rbody\rSub\rmore\rTwo\r"
    headings = [
        Heading(1, "Heading 1", "One", 0, 3, ""),
        Heading(2, "Heading 2", "Sub", 9, 12, ""),
        Heading(1, "Heading 1", "Two", 18, 21, ""),
    ]
    session = _Session(_index(headings, text), text)
    assert section_bounds(session, 0).body_end == 18


def test_a_section_break_truncates_and_is_reported():
    text = "One\rbody\x0cTwo\r"
    headings = [Heading(1, "Heading 1", "One", 0, 3, "")]
    session = _Session(_index(headings, text), text)
    bounds = section_bounds(session, 0)
    # The section-break paragraph itself is excluded, even when it is the
    # first body paragraph; the break is never inside the writable range.
    assert bounds.body_end == 4
    assert bounds.section_break_at == 4
    assert bounds.describe()["stops_at_section_break"] is True


def test_a_section_break_after_body_text_keeps_the_break_paragraph_out():
    text = "One\rbody\rbreak\x0cNext\r"
    headings = [Heading(1, "Heading 1", "One", 0, 3, "")]
    session = _Session(_index(headings, text), text)
    bounds = section_bounds(session, 0)
    assert bounds.section_break_at == 9
    assert bounds.body_end == 9
    assert "\x0c" not in session.doc().Range(bounds.body_start, bounds.body_end).Text


def test_the_last_section_keeps_the_final_mark():
    text = "One\rbody\r"
    headings = [Heading(1, "Heading 1", "One", 0, 3, "")]
    session = _Session(_index(headings, text), text)
    bounds = section_bounds(session, 0)
    assert bounds.body_end == len(text) - 1


def test_a_final_heading_has_an_empty_body_at_the_story_end():
    text = "One\rbody\rFinal\r"
    headings = [
        Heading(1, "Heading 1", "One", 0, 3, ""),
        Heading(1, "Heading 1", "Final", 9, 14, ""),
    ]
    session = _Session(_index(headings, text), text)
    bounds = section_bounds(session, 1)
    assert bounds.body_start == bounds.body_end == len(text) - 1
    assert bounds.describe()["body_characters"] == 0


def test_duplicate_heading_text_returns_candidates():
    text = "Same\rone\rSame\rtwo\r"
    headings = [
        Heading(1, "Heading 1", "Same", 0, 4, ""),
        Heading(1, "Heading 1", "Same", 9, 13, ""),
    ]
    session = _Session(_index(headings, text), text)
    with pytest.raises(AmbiguousTarget) as caught:
        resolve_heading(session, text="Same")
    assert len(caught.value.details["candidates"]) == 2
    assert caught.value.details["candidates"][0]["paragraph"] == 1
    assert caught.value.details["candidates"][1]["paragraph"] == 3


def test_occurrence_selects_the_second_duplicate():
    text = "Same\rone\rSame\rtwo\r"
    headings = [
        Heading(1, "Heading 1", "Same", 0, 4, ""),
        Heading(1, "Heading 1", "Same", 9, 13, ""),
    ]
    session = _Session(_index(headings, text), text)
    assert resolve_heading(session, text="Same", occurrence=1) == 1
    assert resolve_section(session, text="Same", occurrence=1).body_start == 14


def test_a_heading_in_a_table_is_not_a_body_candidate():
    text = "Same\rone\rSame\rtwo\r"
    headings = [
        Heading(1, "Heading 1", "Same", 0, 4, ""),
        Heading(1, "Heading 1", "Same", 9, 13, ""),
    ]
    session = _Session(_index(headings, text), text, table_offsets={9})
    assert resolve_heading(session, text="Same") == 0
    with pytest.raises(TargetNotFound):
        resolve_heading(session, text="Same", occurrence=1)


def test_a_table_heading_cannot_have_section_bounds():
    text = "Same\rone\r"
    headings = [Heading(1, "Heading 1", "Same", 0, 3, "")]
    session = _Session(_index(headings, text), text, table_offsets={0})
    with pytest.raises(InvalidArgument):
        section_bounds(session, 0)


def test_a_token_on_a_table_heading_is_not_a_body_section(monkeypatch):
    import types

    import word_mcp.sections as sections

    text = "Body\rone\rSame\rtwo\r"
    headings = [
        Heading(1, "Heading 1", "Body", 0, 4, ""),
        Heading(2, "Heading 2", "Same", 9, 13, ""),
    ]
    session = _Session(_index(headings, text), text, table_offsets={9})
    handle = types.SimpleNamespace(Start=9, End=13, Text="Same")
    monkeypatch.setattr(
        sections.TOKENS, "get", lambda token: types.SimpleNamespace(handle=handle)
    )
    with pytest.raises(TargetNotFound) as caught:
        resolve_heading(session, token="table-heading")
    assert "table cell" in caught.value.message


def test_exact_text_does_not_match_a_longer_heading():
    text = "Overview\rone\rOverview of risks\rtwo\r"
    headings = [
        Heading(1, "Heading 1", "Overview", 0, 8, ""),
        Heading(1, "Heading 1", "Overview of risks", 13, 30, ""),
    ]
    session = _Session(_index(headings, text), text)
    assert resolve_heading(session, text="Overview") == 0
    with pytest.raises(TargetNotFound):
        resolve_heading(session, text="Over")


def test_heading_path_narrows_the_candidates():
    text = "Top\rbody\rChild\rone\r"
    headings = [
        Heading(1, "Heading 1", "Top", 0, 3, ""),
        Heading(2, "Heading 2", "Child", 9, 14, "Top"),
    ]
    session = _Session(_index(headings, text), text)
    assert resolve_heading(session, text="Child", heading_path="Top") == 1


def test_house_styles_answers_the_role_questions():
    styles = HouseStyles(
        heading={1: "Heading 1", 2: "Heading 2", 3: "Heading 2"},
        heading_levels=[1, 2],
        body="Normal",
        list_bullet="List Bullet",
        list_number="List Number",
        caption="Caption",
        table="Table Grid",
        code="",
        quote="",
    )
    assert styles.allows_heading_level(1) is True
    assert styles.allows_heading_level(3) is False
    assert styles.heading_style(1) == "Heading 1"
    assert styles.heading_style(3) == "Heading 2"
    assert styles.style_for("body") == "Normal"
    assert styles.style_for("heading", level=2) == "Heading 2"
    assert styles.style_for("bullet", depth=2) == "List Bullet 2"
    assert styles.style_for("number") == "List Number"
    assert styles.style_for("caption") == "Caption"
    assert styles.style_for("table") == "Table Grid"
    assert styles.style_for("code") == "Normal"
    assert styles.list_style("bullet", 1) == "List Bullet"
    with pytest.raises(InvalidArgument):
        styles.style_for("diagram")
    with pytest.raises(InvalidArgument):
        styles.heading_style(10)


def test_house_styles_describe_is_json_shaped():
    described = HouseStyles(heading={1: "H1"}, heading_levels=[1]).describe()
    assert described["heading"] == {"1": "H1"}
    assert described["heading_levels"] == [1]


def test_copy_styles_requires_confirmation_and_an_existing_template(tmp_path):
    with pytest.raises(ConfirmationRequired):
        copy_styles(object(), str(tmp_path / "missing.docx"))
    with pytest.raises(InvalidArgument):
        copy_styles(object(), str(tmp_path / "missing.docx"), confirm=True)


def test_template_style_names_read_a_docx(tmp_path):
    from docx import Document
    from docx.enum.style import WD_STYLE_TYPE

    path = tmp_path / "template.docx"
    template = Document()
    template.styles.add_style("House Body", WD_STYLE_TYPE.PARAGRAPH)
    template.styles.add_style("House Accent", WD_STYLE_TYPE.PARAGRAPH)
    template.save(path)
    names = _template_style_names(path)
    assert {"House Body", "House Accent"} <= names


def test_copy_styles_reports_added_and_overwritten(monkeypatch, tmp_path):
    import word_mcp.sections as sections

    path = tmp_path / "template.docx"
    path.write_bytes(b"not a real package; the name reader is patched")

    class _Doc:
        def __init__(self, session):
            self.session = session

        def CopyStylesFromTemplate(self, _path):
            self.session.names |= {"House Body", "House Accent"}
            self.session.copied = True

    class _Session:
        def __init__(self):
            self.names = {"Normal", "House Body"}
            self.copied = False

        def doc(self):
            return _Doc(self)

        def require_writable(self):
            return None

        def guard(self, fn):
            return fn()

    monkeypatch.setattr(sections, "_style_names", lambda session, doc: set(session.names))
    monkeypatch.setattr(
        sections, "_template_style_names",
        lambda _path: {"normal", "house body", "House Accent"},
    )
    session = _Session()
    result = copy_styles(session, str(path), confirm=True)
    assert session.copied is True
    assert result["added"] == ["House Accent"]
    assert result["overwritten"] == ["House Body", "Normal"]
    assert result["duplicate_names"] == []
    assert result["template_styles_known"] is True


def test_casefold_duplicates_are_reported():
    assert _casefold_duplicates({"Caption", "caption"}) == [["Caption", "caption"]]
    assert _casefold_duplicates({"Caption", "Body"}) == []
