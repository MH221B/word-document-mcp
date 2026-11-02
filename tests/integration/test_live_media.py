"""Opt-in live tests for the image index, extraction and editing.

Every test runs on a disposable copy inside the hidden Word instance owned by
conftest.py. The 1x1 PNG is the same trick samples/make_samples.py uses.
"""

import base64

import pytest

from word_mcp import context, inspect, media
from word_mcp.errors import (
    ExpectMismatch,
    InvalidArgument,
    MissingExtra,
    UnsupportedOnThisBuild,
)
from word_mcp.operations import content as content_ops

pytestmark = pytest.mark.integration

DOT_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII="
)
OTHER_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAFElEQVR42mNk+M9Qz0AEYBxVSFUAANsAB/9p3WQAAAAASUVORK5CYII="
)


def _image(session, **kwargs):
    return session.call_operation(lambda: media.find_image(session, **kwargs).describe())


def _payload(session, **kwargs):
    return session.call_operation(
        lambda: media.image_payload(session, media.find_image(session, **kwargs))
    )


def _edit(session, **kwargs):
    return session.call_operation(lambda: content_ops.edit_media(session, inspect.resolve, **kwargs))


def test_index_extract_wrap_and_replace(disposable, tmp_path):
    session = disposable
    source = tmp_path / "dot.png"
    source.write_bytes(DOT_PNG)

    before = session.call_operation(lambda: media.document_images(session))
    assert before["inline"] >= 1, "the sample carries an inline image"
    existing = before["images"][0]
    assert set(existing) == {
        "image_index", "image_id", "placement", "alt", "width_points",
        "height_points", "paragraph", "anchor_offset", "readable",
    }
    assert existing["placement"] == "inline"
    assert existing["readable"] is True
    assert existing["image_id"] == f"{existing['anchor_offset']}:0"

    extracted = _payload(session, index=existing["image_index"])
    assert extracted["bytes"] > 0
    assert base64.b64decode(extracted["base64"])

    inserted = _edit(
        session, action="insert", spec=inspect.TargetSpec(text="Total riders"),
        path=str(source), width=40, height=40,
    )
    assert inserted["inserted_image"] is True
    image_id = inserted["image_id"]
    item = _image(session, image_id=image_id)
    assert item["placement"] == "inline"
    assert item["width_points"] == pytest.approx(40, abs=0.5)
    assert item["height_points"] == pytest.approx(40, abs=0.5)

    stored = _payload(session, image_id=image_id)
    assert base64.b64decode(stored["base64"]) == source.read_bytes(), \
        "Range.WordOpenXML carries the original image bytes"

    alt = _edit(session, action="alt", image_id=image_id, text="Live alt text")
    assert alt["alt"] == "Live alt text"
    assert _image(session, image_id=image_id)["alt"] == "Live alt text"

    wrapped = _edit(session, action="wrap", image_id=image_id, wrap="square")
    assert wrapped["placement"] == "floating"
    assert wrapped["image_id"] == image_id, "image_id survives the wrap"
    moving = _image(session, image_id=image_id)
    assert moving["placement"] == "floating"
    assert moving["image_index"] == wrapped["image_index"]

    floating_bytes = _payload(session, image_id=image_id)
    assert base64.b64decode(floating_bytes["base64"]) == source.read_bytes(), \
        "the anchor paragraph's WordOpenXML carries the image bytes"

    replacement = tmp_path / "other.png"
    replacement.write_bytes(OTHER_PNG)
    replaced = _edit(
        session, action="replace", image_id=image_id, path=str(replacement), confirm=True,
    )
    assert replaced["replaced"] is True
    assert replaced["image_id"] == image_id, "image_id survives the replacement"
    assert replaced["width"] == pytest.approx(40, abs=0.5)
    assert replaced["height"] == pytest.approx(40, abs=0.5)
    new = _payload(session, image_id=image_id)
    assert base64.b64decode(new["base64"]) == replacement.read_bytes()

    floated_again = _edit(session, action="wrap", image_id=image_id, wrap="square")
    assert floated_again["placement"] == "floating"
    assert floated_again["image_id"] == image_id
    inlined_again = _edit(session, action="wrap", image_id=image_id, wrap="inline")
    assert inlined_again["placement"] == "inline"
    assert inlined_again["image_id"] == image_id, "image_id survives a round trip"

    outline = session.call_operation(lambda: inspect.document_outline(session))
    assert outline["images"], "document_outline still reports images"
    assert set(outline["images"][0]) == {
        "inline_shape", "type", "caption_paragraph",
    }, "document_outline's image payload is unchanged"


def test_context_exposes_the_same_image_index(disposable):
    session = disposable
    payload = session.call_operation(lambda: context.document_context(session))
    listed = session.call_operation(lambda: media.document_images(session))
    assert payload["images"] == listed["images"][:100]
    assert payload["images"][0]["image_id"] == listed["images"][0]["image_id"]

    without = session.call_operation(
        lambda: context.document_context(session, include_images=False)
    )
    assert without["images"] == []


def test_non_picture_shapes_are_not_numbered_as_images(disposable):
    session = disposable

    def shapes():
        doc = session.doc()
        doc.Shapes.AddTextbox(1, 10, 10, 80, 40)
        doc.Shapes.AddLine(1, 1, 40, 40)

    session.call_operation(shapes)
    payload = session.call_operation(lambda: media.document_images(session))
    assert all(image["placement"] == "inline" for image in payload["images"])
    assert payload["other_shapes"] >= 2
    assert payload["floating"] == 0
    assert payload["numbering"].endswith("pictures only")


def test_caption_lands_on_the_requested_side_of_the_image(disposable, tmp_path):
    session = disposable
    source = tmp_path / "dot.png"
    source.write_bytes(DOT_PNG)
    inserted = _edit(
        session, action="insert",
        spec=inspect.TargetSpec(text="Total riders"),
        path=str(source), width=40, height=40,
    )
    image_id = inserted["image_id"]

    def paragraphs():
        doc = session.doc()
        return [
            (int(doc.Paragraphs(i).Range.Start), str(doc.Paragraphs(i).Range.Text).strip())
            for i in range(1, int(doc.Paragraphs.Count) + 1)
        ]

    def caption_number(title: str) -> int:
        rows = session.call_operation(paragraphs)
        return next(i + 1 for i, (_s, t) in enumerate(rows) if title in t)

    def image_number() -> int:
        return session.call_operation(
            lambda: media.find_image(session, index=inserted["image_index"]).paragraph
        )

    below = _edit(
        session, action="caption", image_id=image_id, title="Below figure",
        position="below",
    )
    assert below["caption_added"] is True and below["found"] is True
    assert below["in_table"] is False
    below_number = caption_number("Below figure")
    image_paragraph = image_number()
    assert below_number > image_paragraph, "below puts the caption after the image"
    assert session.call_operation(
        lambda: str(session.doc().Paragraphs(below_number).Style.NameLocal)
    ) == "Caption"

    above = _edit(
        session, action="caption", image_id=image_id, title="Above figure",
        position="above",
    )
    assert above["found"] is True and above["in_table"] is False
    above_number = caption_number("Above figure")
    image_paragraph = image_number()
    assert above_number < image_paragraph, "above puts the caption before the image"


def test_live_media_insert_keeps_the_target_text_and_honours_expect(disposable, tmp_path):
    """Word replaced the matched text with the picture before this was fixed:
    both `range` and `expect` were ignored, so an insert deleted the anchor."""
    session = disposable
    source = tmp_path / "dot.png"
    source.write_bytes(DOT_PNG)

    def paragraphs():
        doc = session.doc()
        return [
            (number, str(doc.Paragraphs(number).Range.Text).rstrip("\r"))
            for number in range(1, int(doc.Paragraphs.Count) + 1)
        ]

    before = session.call_operation(paragraphs)
    target_row = next(row for row in before if "Total riders" in row[1])
    target_paragraph, target_text = target_row
    before_images = session.call_operation(
        lambda: int(session.doc().InlineShapes.Count)
    )

    inserted = _edit(
        session, action="insert", spec=inspect.TargetSpec(text="Total riders"),
        path=str(source), width=20, height=20,
    )
    assert inserted["inserted_image"] is True
    assert inserted["at"]["text"] == "Total riders"

    after = session.call_operation(paragraphs)
    assert after[target_paragraph - 1][1].startswith(target_text), (
        "the target text must survive the picture: it was replaced before"
    )
    assert session.call_operation(
        lambda: int(session.doc().InlineShapes.Count)
    ) == before_images + 1
    listed = session.call_operation(lambda: media.document_images(session))
    assert inserted["image_id"] in {image["image_id"] for image in listed["images"]}
    item = next(
        image for image in listed["images"]
        if image["image_id"] == inserted["image_id"]
    )
    assert item["paragraph"] == target_paragraph, (
        "the picture belongs to the target's own paragraph"
    )

    with pytest.raises(ExpectMismatch):
        _edit(
            session, action="insert", spec=inspect.TargetSpec(text="Total riders"),
            path=str(source), expect="Total horses",
        )
    assert session.call_operation(
        lambda: int(session.doc().InlineShapes.Count)
    ) == before_images + 1, "a stale expect wrote nothing"
    assert session.call_operation(paragraphs)[target_paragraph - 1][1].startswith(
        target_text
    )


def test_page_image_caps_render_and_restore(disposable):
    session = disposable
    for page in (0, 11):
        with pytest.raises(InvalidArgument):
            session.call_operation(lambda p=page: media.page_image(session, page=p))
    for dpi in (47, 201):
        with pytest.raises(InvalidArgument):
            session.call_operation(lambda d=dpi: media.page_image(session, dpi=d))

    def snapshot():
        app = session.app()
        doc = session.doc()
        return (
            int(app.Selection.Start),
            int(app.Selection.End),
            int(app.Selection.StoryType),
            int(doc.ActiveWindow.View.Type),
            int(doc.ActiveWindow.View.Zoom.Percentage),
        )

    def set_state():
        app = session.app()
        doc = session.doc()
        # A user bookmark with the name the old implementation used must not be
        # deleted, and a selection in the header must return to the header.
        doc.Bookmarks.Add("__word_mcp_page", doc.Range(0, 1))
        header = doc.Sections(1).Headers(1)
        header.Range.Text = "probe header"
        header.Range.Select()
        doc.ActiveWindow.View.Type = 1  # wdNormalView
        doc.ActiveWindow.View.Zoom.Percentage = 90
        return snapshot()

    def select_header_state():
        doc = session.doc()
        header = doc.Sections(1).Headers(1)
        header.Range.Select()
        return snapshot()

    before = session.call_operation(set_state)
    before = session.call_operation(select_header_state)
    assert before[2] == 7, "the selection is in the primary header story"
    try:
        payload = session.call_operation(
            lambda: media.page_image(session, page=1, dpi=96)
        )
    except UnsupportedOnThisBuild as exc:
        # This build copies the page as a metafile, which Pillow cannot read;
        # the contract is a typed refusal, never a traceback.
        assert exc.details.get("reason") in (
            "clipboard rendering unavailable", "clipboard was not updated",
        )
    except MissingExtra as exc:
        # The images extra is optional; without it rendering is refused before
        # Word's state is touched.
        assert exc.details.get("extra") == "images"
    else:
        import io

        from PIL import Image

        image = Image.open(io.BytesIO(base64.b64decode(payload["base64"])))
        assert image.format == "PNG"
        assert (image.width, image.height) == (payload["width"], payload["height"])
        assert image.width * image.height <= media.MAX_PIXELS
        assert payload["page"] == 1 and payload["dpi"] == 96
        assert payload["selection_restored"] is True
        assert payload["view_restored"] is True

    after = session.call_operation(snapshot)
    assert after == before, "page rendering restores selection, view and zoom"
    assert session.call_operation(
        lambda: bool(session.doc().Bookmarks.Exists("__word_mcp_page"))
    ), "a pre-existing bookmark with the old internal name survives"
