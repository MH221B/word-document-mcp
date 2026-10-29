"""Opt-in live tests for the image index, extraction and editing.

Every test runs on a disposable copy inside the hidden Word instance owned by
conftest.py. The 1x1 PNG is the same trick samples/make_samples.py uses.
"""

import base64

import pytest

from word_mcp import context, inspect, media
from word_mcp.errors import (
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
        "height_points", "paragraph", "anchor_offset",
    }
    assert existing["placement"] == "inline"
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
            int(doc.ActiveWindow.View.Type),
            int(doc.ActiveWindow.View.Zoom.Percentage),
        )

    def set_state():
        app = session.app()
        doc = session.doc()
        app.Selection.SetRange(20, 60)
        doc.ActiveWindow.View.Type = 1  # wdNormalView
        doc.ActiveWindow.View.Zoom.Percentage = 90
        return snapshot()

    before = session.call_operation(set_state)
    try:
        payload = session.call_operation(
            lambda: media.page_image(session, page=1, dpi=96)
        )
    except UnsupportedOnThisBuild as exc:
        # This build copies the page as a metafile, which Pillow cannot read;
        # the contract is a typed refusal, never a traceback.
        assert exc.details.get("reason") == "clipboard rendering unavailable"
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

    after = session.call_operation(snapshot)
    assert after == before, "page rendering restores selection, view and zoom"
    assert not session.call_operation(
        lambda: bool(session.doc().Bookmarks.Exists("__word_mcp_page"))
    ), "the temporary bookmark is removed"
