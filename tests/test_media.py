import base64
import sys

import pytest

from word_mcp.errors import InvalidArgument, MissingExtra, UnsupportedOnThisBuild
from word_mcp.media import _mime, first_media_part

FLAT = """<?xml version="1.0"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part pkg:name="/word/document.xml">
    <pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/></pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/media/image1.png">
    <pkg:binaryData>{payload}</pkg:binaryData>
  </pkg:part>
</pkg:package>"""


def test_first_media_part_returns_the_payload_bytes():
    raw = b"\x89PNG\r\n\x1a\nfake"
    name, data = first_media_part(FLAT.format(payload=base64.b64encode(raw).decode()))
    assert name == "image1.png" and data == raw


def test_a_package_without_media_is_unsupported():
    with pytest.raises(UnsupportedOnThisBuild):
        first_media_part(FLAT.format(payload=""))


TWO_DRAWINGS = """<?xml version="1.0"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"
 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <pkg:part pkg:name="/word/document.xml">
    <pkg:xmlData>
      <wp:anchor>
        <wp:docPr id="1" name="Picture 1"/>
        <a:graphic><a:blip r:embed="rId1"/></a:graphic>
      </wp:anchor>
      <wp:anchor>
        <wp:docPr id="2" name="Picture 2"/>
        <a:graphic><a:blip r:embed="rId2"/></a:graphic>
      </wp:anchor>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/_rels/document.xml.rels">
    <pkg:xmlData>
      <Relationships>
        <Relationship Id="rId1" Target="media/image1.png"/>
        <Relationship Id="rId2" Target="media/image2.png"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/media/image1.png">
    <pkg:binaryData>{one}</pkg:binaryData>
  </pkg:part>
  <pkg:part pkg:name="/word/media/image2.png">
    <pkg:binaryData>{two}</pkg:binaryData>
  </pkg:part>
</pkg:package>"""


def test_first_media_part_follows_the_named_drawing():
    one = base64.b64encode(b"first").decode()
    two = base64.b64encode(b"second").decode()
    flat = TWO_DRAWINGS.format(one=one, two=two)
    assert first_media_part(flat, "Picture 2") == ("image2.png", b"second")
    assert first_media_part(flat, "Picture 1") == ("image1.png", b"first")


def test_first_media_part_rejects_an_unknown_drawing():
    flat = TWO_DRAWINGS.format(
        one=base64.b64encode(b"first").decode(),
        two=base64.b64encode(b"second").decode(),
    )
    with pytest.raises(UnsupportedOnThisBuild) as caught:
        first_media_part(flat, "Picture 9")
    assert caught.value.details["shape"] == "Picture 9"


def test_mime_guesses_from_the_part_name():
    assert _mime("image1.png") == "image/png"
    assert _mime("image2.jpeg") == "image/jpeg"
    assert _mime("image3.bin") == "application/octet-stream"


# ---------------------------------------------------- inventory classification


class _Range:
    def __init__(self, start: int, end: int | None = None):
        self.Start = start
        self.End = start + 1 if end is None else end
        self.Paragraphs = self

    @property
    def Count(self):
        return 1


class _Collection:
    def __init__(self, items):
        self.items = items

    @property
    def Count(self):
        return len(self.items)

    def __call__(self, number):
        return self.items[number - 1]


class _Anchor:
    def __init__(self, start):
        self.Start = start
        self.End = start + 1


class _Shape:
    def __init__(self, type_, start, *, fail=False, alt=""):
        self.Type = type_
        self.Anchor = _Anchor(start)
        self.Range = _Range(start)
        self.AlternativeText = alt
        self._fail = fail

    @property
    def Width(self):
        if self._fail:
            raise RuntimeError("shape is locked")
        return 10.0

    @property
    def Height(self):
        if self._fail:
            raise RuntimeError("shape is locked")
        return 10.0

    @property
    def Name(self):
        return "Shape"


class _InventoryDoc:
    def __init__(self, inline, floating):
        self.InlineShapes = _Collection(inline)
        self.Shapes = _Collection(floating)
        self.Content = _Range(0, 200)

    def Range(self, start, end):
        return _Range(start, end)


class _InventorySession:
    def __init__(self, doc):
        self._doc = doc

    def doc(self):
        return self._doc

    def guard(self, fn):
        return fn()


def test_inventory_numbering_skips_non_picture_shapes():
    from word_mcp.media import document_images

    picture = _Shape(13, 5)
    text_box = _Shape(17, 8)
    line = _Shape(9, 9)
    session = _InventorySession(_InventoryDoc([], [picture, text_box, line]))
    payload = document_images(session)
    assert [image["placement"] for image in payload["images"]] == ["floating"]
    assert payload["floating"] == 1
    assert payload["other_shapes"] == 2
    assert payload["unreadable"] == 0


def test_one_unreadable_shape_does_not_hide_the_rest():
    from word_mcp.media import document_images, find_image

    broken = _Shape(13, 6, fail=True)
    session = _InventorySession(_InventoryDoc([_Shape(3, 2)], [broken]))
    payload = document_images(session)
    assert payload["inline"] == 1 and payload["floating"] == 1
    assert payload["unreadable"] == 1
    assert payload["images"][0]["readable"] is True
    assert payload["images"][1]["readable"] is False
    assert "locked" in payload["images"][1]["error"]
    with pytest.raises(UnsupportedOnThisBuild):
        find_image(session, index=payload["images"][1]["image_index"])



def test_image_source_writes_a_data_uri_to_a_temp_png_and_removes_it():
    from pathlib import Path

    from word_mcp.media import image_source

    uri = "data:image/png;base64," + base64.b64encode(b"\x89PNG\r\n\x1a\nx").decode()
    with image_source(data=uri) as path:
        assert Path(path).is_file() and path.endswith(".png")
    assert not Path(path).exists(), "the temporary source is not leaked"


def test_image_source_yields_a_local_path_unchanged_and_keeps_it(tmp_path):
    from word_mcp.media import image_source

    local = tmp_path / "dot.png"
    local.write_bytes(b"\x89PNG\r\n\x1a\nx")
    with image_source(path=str(local)) as path:
        assert path == str(local)
    assert local.exists()


def test_image_source_rejects_a_non_https_remote():
    from word_mcp.media import image_source

    with pytest.raises(InvalidArgument):
        with image_source(path="http://example.com/a.png"):
            pass


@pytest.mark.parametrize("page", [0, 11])
def test_page_image_rejects_a_page_outside_the_cap(page):
    from word_mcp.media import page_image

    with pytest.raises(InvalidArgument) as caught:
        page_image(object(), page=page, dpi=96)
    assert caught.value.details == {"page": page, "max_pages": 10}


@pytest.mark.parametrize("dpi", [47, 201])
def test_page_image_rejects_a_dpi_outside_the_range(dpi):
    from word_mcp.media import page_image

    with pytest.raises(InvalidArgument) as caught:
        page_image(object(), page=1, dpi=dpi)
    assert caught.value.details == {"dpi": dpi}


def test_page_image_reports_the_missing_extra(monkeypatch):
    from word_mcp.media import page_image

    monkeypatch.setitem(sys.modules, "PIL", None)
    with pytest.raises(MissingExtra) as caught:
        page_image(object(), page=1, dpi=96)
    assert caught.value.details == {"extra": "images"}


class _FakeImage:
    def __init__(self, width, height):
        self.width, self.height = width, height

    def resize(self, size):
        return _FakeImage(*size)

    def save(self, buffer, format):
        assert format == "PNG"
        buffer.write(b"\x89PNG\r\n\x1a\nfake")


def test_render_payload_scales_to_the_requested_dpi():
    from word_mcp.media import _render_payload

    payload = _render_payload(_FakeImage(100, 50), page=2, dpi=192)
    assert (payload["page"], payload["dpi"]) == (2, 192)
    assert (payload["width"], payload["height"]) == (200, 100)
    assert base64.b64decode(payload["base64"]).startswith(b"\x89PNG")


def test_render_payload_enforces_the_pixel_budget():
    from word_mcp.media import _render_payload

    with pytest.raises(InvalidArgument) as caught:
        _render_payload(_FakeImage(4001, 3000), page=1, dpi=96)
    assert caught.value.details == {"pixels": 12_003_000, "max_pixels": 12_000_000}
