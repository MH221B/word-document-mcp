"""Opt-in live tests for insert_markdown and replace_section.

InsertXML is refused by this build for WordprocessingML fragments, so the
operation writes through the object model; these tests prove the result in Word
rather than in the rendered string. `_grouped` mirrors what `server.mutate` does
around a tool call, so `undo_grouped` is the same value the MCP client sees.
"""

import base64

import pytest

from word_mcp import context, inspect, sections
from word_mcp.errors import (
    AmbiguousTarget,
    ConfirmationRequired,
    ContentLossRefused,
    ExpectMismatch,
    InvalidArgument,
    TargetNotFound,
)
from word_mcp.markdown import Rendered, render
from word_mcp.operations import inspect_removal
from word_mcp.operations import markdown as markdown_ops

pytestmark = pytest.mark.integration

DOT_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII="
)


def _grouped(session, fn, label: str = "test") -> dict:
    """One worker job shaped like server.mutate, including the undo record."""

    def operation():
        session.begin_call()
        session.begin_change("structure")
        opened = session.begin_undo(label)
        try:
            out = fn()
        except BaseException:
            session.end_undo(opened)
            raise
        grouped = session.end_undo(opened)
        session.settle_index()
        out["undo_grouped"] = bool(grouped)
        return out

    return session.call_operation(operation)


def _texts(session) -> list[str]:
    total = session.call_operation(lambda: int(session.doc().Paragraphs.Count))
    payload = session.call_operation(lambda: context.read_paragraphs(session, 1, total))
    return [row["text"] for row in payload["paragraphs"]]


def _styled(session) -> list[tuple[str, str]]:
    total = session.call_operation(lambda: int(session.doc().Paragraphs.Count))
    payload = session.call_operation(
        lambda: context.read_paragraphs(session, 1, total, with_styles=True)
    )
    return [(row["text"], row["style"]) for row in payload["paragraphs"]]


def _body_text(session, heading: str) -> str:
    bounds = session.call_operation(lambda: sections.resolve_section(session, text=heading))
    return session.call_operation(
        lambda: str(session.doc().Range(bounds.body_start, bounds.body_end).Text)
    )


def _forty_blocks(image_path) -> str:
    paragraphs = [
        f"Paragraph {number:02d} of the insertion." for number in range(1, 29)
    ]
    bullets = "\n".join(
        ["- bullet one", "  - nested bullet", "- bullet two", "  - nested two"]
    )
    code = "\n".join(["```text", "code one", "code two", "code three", "```"])
    table = "\n".join(["| A | B |", "| - | - |", "| a1 | b1 |"])
    return "\n\n".join(
        [
            "# Inserted heading",
            *paragraphs,
            bullets,
            code,
            table,
            "Caption: Inserted caption",
            f'![dot]({image_path.as_posix()} "2 cm")',
        ]
    ) + "\n"


def test_live_markdown_inserts_forty_blocks_and_one_undo_removes_them(
    disposable, tmp_path
):
    session = disposable
    image = tmp_path / "dot.png"
    image.write_bytes(DOT_PNG)
    markdown_text = _forty_blocks(image)
    before = session.call_operation(
        lambda: (
            int(session.doc().Paragraphs.Count),
            int(session.doc().InlineShapes.Count),
            int(session.doc().Tables.Count),
        )
    )
    styles = session.call_operation(lambda: sections.house_styles(session))
    rendered = session.call_operation(lambda: render(markdown_text, styles))
    assert len(rendered.blocks) + sum(len(rows) for rows in rendered.tables) == 40

    result = _grouped(
        session,
        lambda: markdown_ops.insert_markdown(
            session,
            inspect.resolve,
            inspect.TargetSpec(text="Total riders extra"),
            markdown_text,
            placement="after",
        ),
        label="insert_markdown",
    )

    assert result["inserted_blocks"] == 40
    assert result["order_verified"] is True
    assert result["tables_verified"] is True
    assert result["tables_inserted"] == 1
    assert result["images_inserted"] == 1
    assert result["undo_grouped"] is True

    texts = _texts(session)
    start = texts.index("Inserted heading")
    # The image marker paragraph reads back as Word's inline-picture character.
    assert texts[start : start + len(rendered.blocks) - 1] == rendered.blocks[:-1]
    assert texts[start + len(rendered.blocks) - 1] == "/"

    roles = result["styles"]
    styled = _styled(session)
    caption = next(row for row in styled if row[0] == "Inserted caption")
    assert caption[1] == (roles["caption"] or roles["body"])
    if roles["list_bullet"]:
        assert ("nested bullet", f"{roles['list_bullet']} 2") in styled
    after = session.call_operation(
        lambda: (
            int(session.doc().Paragraphs.Count),
            int(session.doc().InlineShapes.Count),
            int(session.doc().Tables.Count),
        )
    )
    assert after[1] == before[1] + 1
    assert after[2] == before[2] + 1
    assert "[[word-mcp-image" not in str(
        session.call_operation(lambda: session.doc().Content.Text)
    )

    session.call_operation(lambda: session.doc().Undo())
    restored = session.call_operation(
        lambda: (
            int(session.doc().Paragraphs.Count),
            int(session.doc().InlineShapes.Count),
            int(session.doc().Tables.Count),
        )
    )
    assert restored == before
    assert "Inserted heading" not in str(
        session.call_operation(lambda: session.doc().Content.Text)
    )


def test_live_markdown_placements_before_after_section_end_and_cursor(markdown_document):
    session = markdown_document.session

    after = _grouped(
        session,
        lambda: markdown_ops.insert_markdown(
            session,
            inspect.resolve,
            inspect.TargetSpec(text="Intro body."),
            "after-line",
            placement="after",
        ),
    )
    assert after["order_verified"] is True
    assert _texts(session).index("after-line") == _texts(session).index("Intro body.") + 1

    before = _grouped(
        session,
        lambda: markdown_ops.insert_markdown(
            session,
            inspect.resolve,
            inspect.TargetSpec(text="Tail", occurrence=0),
            "before-line",
            placement="before",
        ),
    )
    assert before["order_verified"] is True
    texts = _texts(session)
    assert texts[texts.index("Tail") - 1] == "before-line"

    end = _grouped(
        session,
        lambda: markdown_ops.insert_markdown(
            session, inspect.resolve, None, "end-line", placement="section_end",
            heading="Intro",
        ),
    )
    assert end["order_verified"] is True
    texts = _texts(session)
    assert texts[texts.index("end-line") + 1] == "Body"
    assert texts.index("Intro body.") < texts.index("end-line")

    offset = session.call_operation(
        lambda: sections.resolve_section(session, text="Body").heading_start
    )
    session.call_operation(
        lambda: session.app().Selection.SetRange(offset, offset)
    )
    cursor = _grouped(
        session,
        lambda: markdown_ops.insert_markdown(
            session, None, None, "cursor-line", placement="cursor"
        ),
    )
    assert cursor["order_verified"] is True
    assert _texts(session).index("cursor-line") + 1 == _texts(session).index("Body")


def test_live_markdown_cursor_replaces_a_selection_only_with_confirm(markdown_document):
    session = markdown_document.session
    start = session.call_operation(
        lambda: int(
            inspect.resolve(
                session, inspect.TargetSpec(text="Body paragraph one.")
            ).handle.Start
        )
    )
    session.call_operation(
        lambda: session.app().Selection.SetRange(start, start + 20)
    )
    with pytest.raises(ConfirmationRequired) as caught:
        _grouped(
            session,
            lambda: markdown_ops.insert_markdown(
                session, None, None, "cursor replacement", placement="cursor"
            ),
        )
    assert caught.value.details["selected_characters"] == 20
    assert "Body paragraph one." in _texts(session)

    result = _grouped(
        session,
        lambda: markdown_ops.insert_markdown(
            session, None, None, "cursor replacement", placement="cursor",
            confirm=True,
        ),
    )
    assert result["order_verified"] is True
    texts = _texts(session)
    assert "cursor replacement" in texts
    assert "Body paragraph one." not in texts


def test_live_markdown_replacement_refuses_images_and_comments(markdown_document):
    session = markdown_document.session
    session.call_operation(
        lambda: session.doc().Comments.Add(
            inspect.resolve(
                session, inspect.TargetSpec(text="Body paragraph one.")
            ).handle,
            "replace me",
        )
    )
    before_text = _body_text(session, "Body")
    before_images = session.call_operation(
        lambda: int(session.doc().InlineShapes.Count)
    )

    with pytest.raises(ContentLossRefused) as caught:
        _grouped(
            session,
            lambda: markdown_ops.replace_section(
                session, "Body", None, "replacement body"
            ),
        )
    assert caught.value.details["images"] == 1
    assert caught.value.details["comments"] == 1
    assert _body_text(session, "Body") == before_text
    assert session.call_operation(
        lambda: int(session.doc().InlineShapes.Count)
    ) == before_images

    result = _grouped(
        session,
        lambda: markdown_ops.replace_section(
            session, "Body", None, "replacement body", confirm=True
        ),
    )
    assert result["removed"]["images"] == 1
    assert result["removed"]["comments"] == 1
    assert result["undo_grouped"] is True
    assert result["order_verified"] is True
    assert result["heading_preserved"] is True
    assert result["section_breaks_preserved"] is True
    assert _body_text(session, "Body") == "replacement body\r"
    assert session.call_operation(
        lambda: int(session.doc().InlineShapes.Count)
    ) == before_images - 1
    assert session.call_operation(lambda: int(session.doc().Comments.Count)) == 0
    assert _texts(session).count("Body") == 1


def test_live_markdown_replacement_refuses_a_table(markdown_document):
    session = markdown_document.session
    session.call_operation(
        lambda: (
            lambda bounds: session.doc().Tables.Add(
                session.doc().Range(bounds.body_start, bounds.body_start), 2, 2
            )
        )(sections.resolve_section(session, text="Body"))
    )
    with pytest.raises(ContentLossRefused) as caught:
        _grouped(
            session,
            lambda: markdown_ops.replace_section(session, "Body", None, "x"),
        )
    assert caught.value.details["tables"] == 1

    result = _grouped(
        session,
        lambda: markdown_ops.replace_section(
            session, "Body", None, "after table", confirm=True
        ),
    )
    assert result["removed"]["tables"] == 1
    assert result["order_verified"] is True, (result["actual_blocks"], result["section"])
    assert session.call_operation(lambda: int(session.doc().Tables.Count)) == 0
    assert _body_text(session, "Body") == "after table\r"


def test_live_markdown_replacement_refuses_a_field(markdown_document):
    session = markdown_document.session
    session.call_operation(
        lambda: (
            lambda bounds: session.doc().Fields.Add(
                session.doc().Range(bounds.body_start, bounds.body_start), 33
            )
        )(sections.resolve_section(session, text="Body"))
    )
    with pytest.raises(ContentLossRefused) as caught:
        _grouped(
            session,
            lambda: markdown_ops.replace_section(session, "Body", None, "x"),
        )
    assert caught.value.details["fields"] == 1

    result = _grouped(
        session,
        lambda: markdown_ops.replace_section(
            session, "Body", None, "after field", confirm=True
        ),
    )
    assert result["removed"]["fields"] == 1
    assert result["order_verified"] is True
    assert session.call_operation(lambda: int(session.doc().Fields.Count)) == 0
    assert _body_text(session, "Body") == "after field\r"


def test_live_markdown_section_break_refuses_even_with_confirm(markdown_document):
    session = markdown_document.session
    bounds = session.call_operation(
        lambda: sections.resolve_section(session, text="Tail")
    )
    with pytest.raises(ContentLossRefused) as caught:
        session.call_operation(
            lambda: inspect_removal(
                session,
                session.doc().Range(bounds.body_start, bounds.body_end + 1),
                confirm=True,
            )
        )
    assert caught.value.details["section_breaks"] == 1

    result = _grouped(
        session,
        lambda: markdown_ops.replace_section(
            session, "Tail", None, "tail replaced", confirm=True
        ),
    )
    assert result["section_breaks_preserved"] is True
    assert result["order_verified"] is True
    assert session.call_operation(lambda: int(session.doc().Sections.Count)) == 2
    bounds = session.call_operation(
        lambda: sections.resolve_section(session, text="Tail")
    )
    break_text = session.call_operation(
        lambda: str(session.doc().Range(bounds.body_end, bounds.body_end + 1).Text)
    )
    assert break_text == "\x0c"


def test_live_markdown_malformed_output_leaves_the_body_untouched(
    markdown_document, monkeypatch
):
    session = markdown_document.session
    before = session.call_operation(
        lambda: (
            (lambda b: str(session.doc().Range(b.body_start, b.body_end).Text))(
                sections.resolve_section(session, text="Body")
            ),
            int(session.doc().Paragraphs.Count),
        )
    )
    monkeypatch.setattr(
        markdown_ops,
        "render",
        lambda *args, **kwargs: Rendered(
            xml="<w:p><w:r>", blocks=["x"], kinds=["paragraph"]
        ),
    )
    with pytest.raises(InvalidArgument) as caught:
        _grouped(
            session,
            lambda: markdown_ops.replace_section(
                session, "Body", None, "x", confirm=True
            ),
        )
    assert "not well formed" in caught.value.message
    after = session.call_operation(
        lambda: (
            (lambda b: str(session.doc().Range(b.body_start, b.body_end).Text))(
                sections.resolve_section(session, text="Body")
            ),
            int(session.doc().Paragraphs.Count),
        )
    )
    assert after == before


def test_live_markdown_duplicate_headings_and_table_decoys_refuse(sections_document):
    session = sections_document.session
    with pytest.raises(AmbiguousTarget) as caught:
        _grouped(
            session,
            lambda: markdown_ops.replace_section(session, "Overview", None, "x"),
        )
    assert len(caught.value.details["candidates"]) == 2

    with pytest.raises(TargetNotFound):
        _grouped(
            session,
            lambda: markdown_ops.replace_section(session, "Decoy", None, "x"),
        )

    with pytest.raises(TargetNotFound):
        _grouped(
            session,
            lambda: markdown_ops.insert_markdown(
                session, None, None, "x", placement="section_end", heading="Decoy"
            ),
        )

    with pytest.raises(AmbiguousTarget):
        _grouped(
            session,
            lambda: markdown_ops.insert_markdown(
                session, None, None, "x", placement="section_end", heading="Overview"
            ),
        )

    with pytest.raises(AmbiguousTarget):
        _grouped(
            session,
            lambda: markdown_ops.insert_markdown(
                session,
                inspect.resolve,
                inspect.TargetSpec(text="Overview"),
                "x",
                placement="after",
            ),
        )
    # The read path can still request table paragraphs explicitly.
    table_only = session.call_operation(
        lambda: context.read_paragraphs(
            session, 1, int(session.doc().Paragraphs.Count), in_tables=True
        )
    )
    assert any(row["text"] == "Decoy" for row in table_only["paragraphs"])


def test_live_markdown_inserts_table_caption_and_image_in_order(sections_document, tmp_path):
    session = sections_document.session
    image = tmp_path / "dot.png"
    image.write_bytes(DOT_PNG)
    markdown_text = (
        "# Inserted overview\n\nBody line.\n\n"
        "| Overview | Value |\n| - | - |\n| Decoy | 1 |\n\n"
        "Caption: Inserted caption\n\n"
        f'![dot]({image.as_posix()} "1 cm")\n'
    )
    result = _grouped(
        session,
        lambda: markdown_ops.insert_markdown(
            session, None, None, markdown_text, placement="section_end", heading="Alpha"
        ),
    )
    assert result["inserted_blocks"] == 6
    assert result["tables_inserted"] == 1
    assert result["images_inserted"] == 1
    assert result["tables_verified"] is True
    assert result["order_verified"] is True

    texts = _texts(session)
    alpha = texts.index("Alpha")
    assert texts[alpha + 1 : alpha + 3] == ["Alpha body one.", "Alpha body two."]
    inserted = texts.index("Inserted overview")
    assert texts[inserted : inserted + 3] == [
        "Inserted overview", "Body line.", "Inserted caption",
    ]
    assert texts[inserted + 3] == "/", "the image paragraph follows the caption"
    assert any(text == "[[word-mcp-image" for text in texts) is False
    assert texts.count("Overview") == 2, "the table's Overview cell is not a body heading"
    table_count = session.call_operation(lambda: int(session.doc().Tables.Count))
    assert table_count == 2
    inserted_table = session.call_operation(lambda: session.doc().Tables(1))
    assert session.call_operation(lambda: int(inserted_table.Rows.Count)) == 2
    assert session.call_operation(lambda: int(inserted_table.Columns.Count)) == 2
    assert session.call_operation(lambda: bool(inserted_table.Cell(1, 1).Range.Font.Bold)) is True
    assert session.call_operation(
        lambda: int(inserted_table.Cell(1, 1).Shading.BackgroundPatternColor)
    ) == 0xF3E2D9
    assert session.call_operation(
        lambda: round(float(session.doc().InlineShapes(1).Width), 1)
    ) == 28.3
    styled = _styled(session)
    roles = result["styles"]
    assert ("Inserted caption", roles["caption"] or roles["body"]) in styled
    assert ("Inserted overview", roles["heading"]["1"]) in styled
    assert session.call_operation(lambda: int(session.doc().InlineShapes.Count)) >= 1


def test_live_markdown_inserts_at_the_final_section(sections_document):
    session = sections_document.session
    result = _grouped(
        session,
        lambda: markdown_ops.insert_markdown(
            session, None, None,
            "## After final\n\nfinal body with [link](https://example.com)",
            placement="section_end", heading="Final",
        ),
    )
    assert result["order_verified"] is True
    texts = _texts(session)
    final = texts.index("Final")
    assert texts[final + 1 : final + 3] == ["After final", "final body with link"]
    assert session.call_operation(lambda: int(session.doc().Hyperlinks.Count)) == 1
    assert session.call_operation(lambda: int(session.doc().Sections.Count)) == 2


def test_live_markdown_replaces_the_final_sections_empty_body(sections_document):
    session = sections_document.session
    result = _grouped(
        session,
        lambda: markdown_ops.replace_section(
            session, "Final", None, "replacement body", confirm=True
        ),
    )
    assert result["order_verified"] is True
    assert result["heading_preserved"] is True
    assert result["section_breaks_preserved"] is True
    assert result["removed"]["characters"] == 0
    assert _body_text(session, "Final") == "replacement body"
    assert session.call_operation(lambda: int(session.doc().Sections.Count)) == 2


def test_live_markdown_inserts_a_table_into_the_final_empty_section(sections_document):
    session = sections_document.session
    result = _grouped(
        session,
        lambda: markdown_ops.insert_markdown(
            session, None, None, "| A | B |\n| - | - |\n| 1 | 2 |",
            placement="section_end", heading="Final",
        ),
    )
    assert result["inserted_blocks"] == 2
    assert result["tables_inserted"] == 1
    assert result["tables_verified"] is True
    assert result["order_verified"] is True
    tables = session.call_operation(lambda: int(session.doc().Tables.Count))
    assert tables == 2, "the decoy table plus the inserted one"
    matrix = session.call_operation(
        lambda: context.table_matrix(session, session.doc().Tables(tables))
    )
    assert matrix == [["A", "B"], ["1", "2"]]
    assert session.call_operation(lambda: int(session.doc().Sections.Count)) == 2


def test_live_markdown_replace_heading_true_keeps_the_level(markdown_document):
    session = markdown_document.session
    result = _grouped(
        session,
        lambda: markdown_ops.replace_section(
            session, "Body", None, "## Body renamed\n\nAfter rename.",
            confirm=True, replace_heading=True,
        ),
    )
    assert result["order_verified"] is True
    assert result["heading_preserved"] is False
    assert result["section_breaks_preserved"] is True
    texts = _texts(session)
    assert "Body renamed" in texts
    styled = _styled(session)
    assert ("Body renamed", "Heading 1") in styled
    assert _body_text(session, "Body renamed") == "After rename.\r"


def test_live_markdown_expect_guard_refuses_a_stale_section(markdown_document):
    session = markdown_document.session
    before = _body_text(session, "Body")
    with pytest.raises(ExpectMismatch):
        _grouped(
            session,
            lambda: markdown_ops.replace_section(
                session, "Body", None, "x", expect="not the body"
            ),
        )
    assert _body_text(session, "Body") == before
