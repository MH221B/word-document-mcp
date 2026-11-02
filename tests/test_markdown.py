"""Offline tests for the Markdown renderer (Tasks 7a, 7b and 7c).

The renderer must not touch COM: every test passes a `HouseStyles` value
directly, which is also the proof that generated content follows the detected
house styles rather than the paragraph it replaces.
"""

import builtins

import pytest

from word_mcp.errors import InvalidArgument, MissingExtra
from word_mcp.markdown import (
    _table_xml,
    paragraph,
    render,
    require_parser,
    run,
    wrap_fragment,
)
from word_mcp.sections import HouseStyles


def _styles(**overrides) -> HouseStyles:
    values = {
        "heading": {
            1: "Heading 1",
            2: "Heading 2",
            3: "Heading 2",
            4: "Heading 2",
            5: "Heading 2",
            6: "Heading 2",
            7: "Heading 2",
            8: "Heading 2",
            9: "Heading 2",
        },
        "heading_levels": [1, 2],
        "body": "Body Text",
        "list_bullet": "List Bullet",
        "list_number": "List Number",
        "caption": "Caption",
        "table": "Table Grid",
        "code": "Code",
        "quote": "Quote",
    }
    values.update(overrides)
    return HouseStyles(**values)


# ---------------------------------------------------------------- 7a: parse


def test_7a_wrap_fragment_declares_the_word_namespaces():
    wrapped = wrap_fragment("<w:p/>")
    assert wrapped.startswith("<w:body")
    assert 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"' in wrapped
    assert 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' in wrapped


def test_7a_run_escapes_text_and_preserves_spaces():
    assert run("a & b") == '<w:r><w:t xml:space="preserve">a &amp; b</w:t></w:r>'
    assert run("  padded  ") == (
        '<w:r><w:t xml:space="preserve">  padded  </w:t></w:r>'
    )
    assert "&lt;tag&gt;" in run("<tag>")


def test_7a_run_marks_bold_italic_and_inline_code():
    assert "<w:b/>" in run("x", bold=True)
    assert "<w:i/>" in run("x", italic=True)
    assert '<w:rStyle w:val="CodeChar"/>' in run("x", code=True)
    assert "<w:rPr>" not in run("plain")


def test_7a_paragraph_attaches_a_named_style_only_when_given():
    styled = paragraph(run("x"), "Heading 1")
    assert '<w:pStyle w:val="Heading 1"/>' in styled
    assert "<w:pPr>" not in paragraph(run("x"))


def test_7a_headings_use_the_house_styles_in_order():
    rendered = render("# One\n\n## Two\n\ntext\n", _styles())
    assert rendered.kinds == ["heading", "heading", "paragraph"]
    assert '<w:pStyle w:val="Heading 1"/>' in rendered.xml
    assert '<w:pStyle w:val="Heading 2"/>' in rendered.xml
    assert rendered.xml.index("Heading 1") < rendered.xml.index("Heading 2")
    assert rendered.blocks == ["One", "Two", "text"]


def test_7a_an_unused_heading_level_borrows_the_nearest_house_style():
    rendered = render("### Three\n", _styles())
    assert '<w:pStyle w:val="Heading 2"/>' in rendered.xml


def test_7a_paragraphs_use_the_house_body_style():
    rendered = render("plain words\n", _styles())
    assert '<w:pStyle w:val="Body Text"/>' in rendered.xml
    assert rendered.blocks == ["plain words"]


def test_7a_inline_markup_is_rendered_as_runs():
    rendered = render("a **bold** and *soft* and `code`\n", _styles())
    assert "<w:b/>" in rendered.xml
    assert "<w:i/>" in rendered.xml
    assert '<w:rStyle w:val="CodeChar"/>' in rendered.xml
    assert rendered.blocks == ["a bold and soft and code"]


def test_7a_links_become_hyperlink_fields_without_a_relationship():
    rendered = render("[Open](https://example.com/a?b=1&c=2)\n", _styles())
    assert "<w:fldSimple" in rendered.xml
    assert "HYPERLINK" in rendered.xml
    assert "https://example.com/a?b=1&amp;c=2" in rendered.xml
    assert rendered.blocks == ["Open"]


def test_7a_soft_and_hard_breaks_become_run_breaks():
    rendered = render("first\nsecond\n", _styles())
    assert "<w:br/>" in rendered.xml
    assert rendered.blocks == ["first\vsecond"]


def test_7a_a_missing_parser_raises_missing_extra(monkeypatch):
    real_import = builtins.__import__

    def fake_import(name, *args, **kwargs):
        if name == "markdown_it":
            raise ImportError("no markdown_it")
        return real_import(name, *args, **kwargs)

    monkeypatch.setattr(builtins, "__import__", fake_import)
    with pytest.raises(MissingExtra) as caught:
        require_parser()
    assert caught.value.details["extra"] == "authoring"


def test_7a_combined_document_preserves_source_order():
    markdown_text = (
        "# Title\n\nIntro **bold**.\n\n"
        "- one\n  - two\n\n1. first\n2. second\n\n"
        "> quote\n\n```py\ncode\n```\n\nCaption: figure\n\n"
        "| A | B |\n| - | - |\n| 1 | 2 |\n\n"
        '![p](p.png "3 cm")\n'
    )
    rendered = render(markdown_text, _styles())
    assert rendered.blocks[:9] == [
        "Title", "Intro bold.", "one", "two", "first", "second",
        "quote", "code", "figure",
    ]
    assert rendered.blocks[9].startswith("[[word-mcp-image-")
    assert rendered.kinds == [
        "heading", "paragraph", "paragraph", "paragraph", "paragraph",
        "paragraph", "paragraph", "code", "paragraph", "paragraph",
    ]
    assert len(rendered.tables) == 1
    assert rendered.images[0].width_cm == 3.0
    table_at = rendered.xml.index("<w:tbl>")
    assert (
        rendered.xml.index("figure")
        < table_at
        < rendered.xml.index(rendered.blocks[9])
    )


# ------------------------------------------------------- 7b: lists, code, captions


def test_7b_bullet_and_ordered_lists_use_their_house_styles():
    rendered = render("- a\n- b\n\n1. one\n2. two\n", _styles())
    assert '<w:pStyle w:val="List Bullet"/>' in rendered.xml
    assert '<w:pStyle w:val="List Number"/>' in rendered.xml
    assert rendered.blocks == ["a", "b", "one", "two"]


def test_7b_nested_lists_carry_the_depth_suffix():
    rendered = render("- a\n  - b\n    - c\n", _styles())
    assert '<w:pStyle w:val="List Bullet"/>' in rendered.xml
    assert '<w:pStyle w:val="List Bullet 2"/>' in rendered.xml
    assert '<w:pStyle w:val="List Bullet 3"/>' in rendered.xml
    assert rendered.blocks == ["a", "b", "c"]


def test_7b_lists_without_a_house_style_fall_back_to_the_body():
    rendered = render("- a\n", _styles(list_bullet=""))
    assert '<w:pStyle w:val="Body Text"/>' in rendered.xml


def test_7b_fenced_code_becomes_one_paragraph_per_line():
    rendered = render("```python\nx = 1\n\ny = 2\n```\n", _styles())
    assert rendered.kinds == ["code", "code", "code"]
    assert rendered.blocks == ["x = 1", "", "y = 2"]
    assert rendered.xml.count('<w:pStyle w:val="Code"/>') == 3


def test_7b_code_without_a_house_style_falls_back_to_the_body():
    rendered = render("```\nplain\n```\n", _styles(code=""))
    assert '<w:pStyle w:val="Body Text"/>' in rendered.xml


def test_7b_caption_paragraphs_use_the_caption_style_and_drop_the_prefix():
    rendered = render("Caption: A figure\n", _styles())
    assert '<w:pStyle w:val="Caption"/>' in rendered.xml
    assert rendered.blocks == ["A figure"]


def test_7b_caption_falls_back_to_the_body_style():
    rendered = render("Caption: A figure\n", _styles(caption=""))
    assert '<w:pStyle w:val="Body Text"/>' in rendered.xml


def test_7b_caption_inside_a_list_is_just_list_content():
    rendered = render("- Caption: not a caption\n", _styles())
    assert '<w:pStyle w:val="List Bullet"/>' in rendered.xml
    assert rendered.blocks == ["Caption: not a caption"]


def test_7b_blockquotes_use_the_quote_style():
    rendered = render("> quoted\n", _styles())
    assert '<w:pStyle w:val="Quote"/>' in rendered.xml
    assert rendered.blocks == ["quoted"]


def test_7b_blockquote_falls_back_to_the_body_style():
    rendered = render("> quoted\n", _styles(quote=""))
    assert '<w:pStyle w:val="Body Text"/>' in rendered.xml


# ------------------------------------------------------ 7c: tables, links, images


def test_7c_table_xml_has_equal_twip_widths_and_one_row():
    xml = _table_xml([["a", "b"]], 1, "")
    assert xml.count("<w:tr>") == 1
    assert xml.count('<w:tcW w:w="4680" w:type="dxa"/>') == 2
    assert xml.count('<w:gridCol w:w="4680"/>') == 2
    assert "<w:tblStyle" not in xml


def test_7c_table_xml_shades_only_the_header_rows_and_uses_the_house_style():
    xml = _table_xml([["h"], ["v"]], 1, "Table Grid")
    assert '<w:tblStyle w:val="Table Grid"/>' in xml
    assert xml.count('w:fill="D9E2F3"') == 1
    assert "<w:b/>" in xml


def test_7c_table_xml_pads_short_rows_and_refuses_an_empty_table():
    xml = _table_xml([["a", "b"], ["c"]], 1, "")
    assert xml.count("<w:tc>") == 4
    with pytest.raises(InvalidArgument):
        _table_xml([], 0, "")


def test_7c_render_collects_tables_without_polluting_blocks():
    markdown_text = "intro\n\n| A | B |\n| - | - |\n| 1 | 2 |\n"
    rendered = render(markdown_text, _styles())
    assert rendered.tables == [[["A", "B"], ["1", "2"]]]
    assert rendered.blocks == ["intro"]
    assert rendered.xml.count("<w:tbl>") == 1
    assert rendered.xml.count("<w:tr>") == 2


def test_7c_render_omits_the_table_style_when_the_document_has_none():
    rendered = render("| A |\n| - |\n| 1 |\n", _styles(table=""))
    assert "<w:tblStyle" not in rendered.xml
    assert '<w:pStyle w:val="Body Text"/>' not in rendered.xml


def test_7c_table_cells_keep_only_the_plain_link_text():
    # Matches the plan: table cells are emitted from `_inline(...)[1]`, the
    # plain text, so a link in a cell keeps its label but is not a field.
    rendered = render(
        "| A |\n| - |\n| [x](https://example.com) |\n", _styles()
    )
    assert rendered.tables == [[["A"], ["x"]]]
    assert "HYPERLINK" not in rendered.xml
    assert ">x</w:t>" in rendered.xml


def test_7c_image_alone_is_planned_with_its_centimetre_width():
    rendered = render('![chart](chart.png "7.5 cm")\n', _styles())
    assert len(rendered.images) == 1
    image = rendered.images[0]
    assert image.marker.startswith("[[word-mcp-image-")
    assert image.marker.endswith("-1]]")
    assert image.source == "chart.png"
    assert image.alt == "chart"
    assert image.width_cm == 7.5
    assert rendered.blocks == [image.marker]
    assert rendered.xml.count("<w:p>") == 1


def test_7c_image_with_text_in_the_same_paragraph_is_rejected():
    with pytest.raises(InvalidArgument) as caught:
        render("before ![x](x.png)\n", _styles())
    assert "alone in its paragraph" in caught.value.message
    with pytest.raises(InvalidArgument):
        render("![x](x.png) after\n", _styles())


def test_7c_two_images_get_distinct_markers():
    rendered = render("![a](a.png)\n\n![b](b.png)\n", _styles())
    markers = [image.marker for image in rendered.images]
    assert len(markers) == 2 and markers[0] != markers[1]
    assert all(marker.startswith("[[word-mcp-image-") for marker in markers)
    assert rendered.blocks == markers


def test_7c_markers_are_unique_per_render_so_document_text_cannot_collide():
    first = render("![a](a.png)\n", _styles())
    second = render("![a](a.png)\n", _styles())
    assert first.images[0].marker != second.images[0].marker


def test_7c_image_size_accepts_centimetres_only():
    for title, expected in (
        ("7.5cm", 7.5),
        ("7.5 cm", 7.5),
        ("2 CM", 2.0),
        ("50%", None),
        ("", None),
    ):
        rendered = render(f'![x](x.png "{title}")\n', _styles())
        assert rendered.images[0].width_cm == expected, title


def test_7c_image_alt_text_and_source_are_kept_verbatim():
    rendered = render("![A & B](https://example.com/a.png)\n", _styles())
    image = rendered.images[0]
    assert image.alt == "A & B"
    assert image.source == "https://example.com/a.png"
    assert image.width_cm is None


# ------------------------------------------- 7d/7e: COM writer contract, guards


class _FakeSession:
    def __init__(self, doc=None):
        self._doc = doc if doc is not None else object()

    def doc(self):
        return self._doc

    def require_writable(self):
        return None

    def guard(self, fn):
        return fn()


def test_7d_unknown_placement_is_typed():
    from word_mcp.operations.markdown import insert_markdown

    with pytest.raises(InvalidArgument) as caught:
        insert_markdown(_FakeSession(), None, object(), "x", placement="middle")
    assert caught.value.details["allowed"] == [
        "before", "after", "section_end", "cursor"
    ]


def test_7d_before_and_after_require_a_target():
    from word_mcp.operations.markdown import insert_markdown

    with pytest.raises(InvalidArgument):
        insert_markdown(_FakeSession(), None, None, "# x", placement="after")


def test_7d_section_end_requires_a_heading():
    from word_mcp.operations.markdown import insert_markdown

    with pytest.raises(InvalidArgument):
        insert_markdown(_FakeSession(), None, None, "# x", placement="section_end")


def test_7d_empty_markdown_is_refused(monkeypatch):
    import word_mcp.operations.markdown as ops

    monkeypatch.setattr(ops, "house_styles", lambda session: _styles())
    with pytest.raises(InvalidArgument) as caught:
        ops.insert_markdown(_FakeSession(), None, object(), "")
    assert "produced no content" in caught.value.message


def test_7d_the_block_limit_counts_table_rows(monkeypatch):
    import word_mcp.operations.markdown as ops
    from word_mcp.markdown import Rendered

    rendered = Rendered(
        xml="<w:p/>",
        blocks=[f"p{i}" for i in range(199)],
        kinds=["paragraph"] * 199,
        tables=[[["a"], ["b"]]],
    )
    monkeypatch.setattr(ops, "house_styles", lambda session: _styles())
    monkeypatch.setattr(ops, "render", lambda text, styles: rendered)
    with pytest.raises(InvalidArgument) as caught:
        ops.insert_markdown(_FakeSession(), None, object(), "x")
    assert caught.value.details == {"blocks": 201, "max_blocks": 200}


def test_7d_block_plan_preserves_styles_runs_and_header_rows():
    from word_mcp.operations.markdown import _bgr, _parse_blocks

    rendered = render(
        "# Title\n\nA **bold** and [link](https://e.com) line.\n\n"
        "| H1 | H2 |\n| - | - |\n| a | b |\n",
        _styles(),
    )
    blocks = _parse_blocks(rendered)
    assert blocks[0].kind == "paragraph"
    assert blocks[0].style == "Heading 1"
    assert blocks[0].runs[0].text == "Title"
    assert any(run.bold for run in blocks[1].runs)
    assert [run.href for run in blocks[1].runs if run.href] == ["https://e.com"]
    assert blocks[2].kind == "table"
    assert blocks[2].style == "Table Grid"
    assert blocks[2].rows == [["H1", "H2"], ["a", "b"]]
    assert blocks[2].header_rows == 1
    assert _bgr("D9E2F3") == 0xF3E2D9


def test_7d_validate_ooxml_rejects_non_markup():
    from word_mcp.errors import InvalidArgument
    from word_mcp.operations.ooxml import validate_ooxml

    validate_ooxml("<w:p/>")
    validate_ooxml(
        '<w:body xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>'
    )
    with pytest.raises(InvalidArgument):
        validate_ooxml("plain text")
    with pytest.raises(InvalidArgument):
        validate_ooxml("<p/>")
    with pytest.raises(InvalidArgument):
        validate_ooxml("<w:p><w:r>")
    with pytest.raises(InvalidArgument):
        validate_ooxml('<w:body xmlns:w="http://example.com/not-wordml"/>')


def test_7e_malformed_markup_is_a_typed_refusal():
    from word_mcp.markdown import Rendered
    from word_mcp.operations.markdown import _rendered_blocks

    with pytest.raises(InvalidArgument) as caught:
        _rendered_blocks(Rendered(xml="<w:p><w:r>", blocks=["x"]))
    assert "not well formed" in caught.value.message


def test_7e_the_post_write_table_read_stays_off_wordopenxml(monkeypatch):
    """The read-back runs inside the undo record. Reading `WordOpenXML` there
    flushes the record on this build, which would split the compound write, so
    `_table_texts` must ask for Word's cell-address grid instead."""
    from word_mcp import context
    from word_mcp.operations.markdown import _table_texts

    seen = []

    def recording_matrix(session, table, ooxml=True):
        seen.append(ooxml)
        return [["cell"]]

    monkeypatch.setattr(context, "table_matrix", recording_matrix)

    class _Tables:
        def __iter__(self):
            return iter([object(), object()])

    class _Range:
        Tables = _Tables()

    class _Doc:
        Content = type("C", (), {"End": 100})()

        def Range(self, start, end):
            return _Range()

    class _Session:
        def guard(self, fn):
            return fn()

    assert _table_texts(_Session(), _Doc(), 0, 2) == [[["cell"]], [["cell"]]]
    assert seen == [False, False], "a post-write read never asks for OOXML"
