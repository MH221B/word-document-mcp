"""The image index shared by document_images, get_image and edit_media."""

from __future__ import annotations

import base64
import io
import posixpath
import tempfile
import urllib.request
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import urlparse
from xml.etree import ElementTree

from word_mcp.errors import (
    InvalidArgument,
    MissingExtra,
    TargetNotFound,
    UnsupportedOnThisBuild,
)

PKG = "{http://schemas.microsoft.com/office/2006/xmlPackage}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
MAX_IMAGE_BYTES = 8_000_000


@dataclass
class ImageRef:
    index: int
    placement: str  # "inline" or "floating"
    shape: object
    alt: str
    width: float
    height: float
    paragraph: int | None
    anchor_offset: int | None
    image_id: str = ""

    def describe(self) -> dict:
        return {
            "image_index": self.index,
            "image_id": self.image_id,
            "placement": self.placement,
            "alt": self.alt,
            "width_points": round(self.width, 2),
            "height_points": round(self.height, 2),
            "paragraph": self.paragraph,
            "anchor_offset": self.anchor_offset,
        }


def image_index(session) -> list[ImageRef]:
    """Every image, inline first, numbered from 1, with a stable id.

    `image_index` is positional, so wrapping moves an image to the floating
    group. `image_id` is derived from the anchor offset and the ordinal among
    images at that anchor, so it survives the wrap.
    """
    doc = session.doc()
    refs: list[ImageRef] = []
    inline_count = int(session.guard(lambda: doc.InlineShapes.Count))
    for number in range(1, inline_count + 1):
        shape = session.guard(lambda n=number: doc.InlineShapes(n))
        refs.append(_ref(session, shape, number, "inline"))
    floating_count = int(session.guard(lambda: doc.Shapes.Count))
    for number in range(1, floating_count + 1):
        shape = session.guard(lambda n=number: doc.Shapes(n))
        refs.append(_ref(session, shape, len(refs) + 1, "floating"))
    seen: dict[int, int] = {}
    for ref in refs:
        anchor = ref.anchor_offset or 0
        ordinal = seen.get(anchor, 0)
        seen[anchor] = ordinal + 1
        ref.image_id = f"{anchor}:{ordinal}"
    return refs


def _ref(session, shape, index: int, placement: str) -> ImageRef:
    def _read():
        alt = str(shape.AlternativeText or "")
        anchor = shape.Range if placement == "inline" else shape.Anchor
        return (alt, float(shape.Width), float(shape.Height), int(anchor.Start))

    try:
        alt, width, height, offset = session.guard(_read)
    except Exception as exc:  # a locked or broken shape must not hide the rest
        raise UnsupportedOnThisBuild(
            f"Image {index} ({placement}) could not be read.", image_index=index
        ) from exc
    doc = session.doc()
    content_end = int(session.guard(lambda: doc.Content.End))
    paragraph = int(session.guard(
        lambda: doc.Range(0, min(offset + 1, content_end)).Paragraphs.Count
    ))
    return ImageRef(index, placement, shape, alt, width, height, paragraph, offset)


def find_image(session, index: int | None = None, image_id: str = "") -> ImageRef:
    refs = image_index(session)
    if image_id:
        for ref in refs:
            if ref.image_id == image_id:
                return ref
        raise TargetNotFound(f"There is no image with id {image_id!r}.", images=len(refs))
    if index is None or index < 1 or index > len(refs):
        raise TargetNotFound(f"There is no image {index}.", images=len(refs))
    return refs[index - 1]


def document_images(session) -> dict:
    refs = image_index(session)
    return {
        "images": [ref.describe() for ref in refs],
        "inline": sum(1 for ref in refs if ref.placement == "inline"),
        "floating": sum(1 for ref in refs if ref.placement == "floating"),
        "numbering": "inline first, then floating, from 1",
    }


def image_payload(session, ref: ImageRef) -> dict:
    """The image's bytes from the range's Flat OPC package."""
    if ref.placement == "inline":
        handle = ref.shape.Range
        shape_name = ""
    else:
        # `Shape.Anchor.WordOpenXML` is rejected by this build, and a Shape has
        # no Range of its own. Its anchor paragraph carries the drawing; the
        # shape name then picks this drawing's media part from the package.
        handle = session.guard(lambda: ref.shape.Anchor.Paragraphs(1).Range)
        shape_name = str(session.guard(lambda: ref.shape.Name))
    flat = str(session.guard(lambda: handle.WordOpenXML))
    name, data = first_media_part(flat, shape_name)
    if len(data) > MAX_IMAGE_BYTES:
        raise InvalidArgument(
            f"The image is {len(data)} bytes; the limit is {MAX_IMAGE_BYTES}.",
            bytes=len(data), max_bytes=MAX_IMAGE_BYTES,
        )
    return {
        "image_index": ref.index,
        "image_id": ref.image_id,
        "placement": ref.placement,
        "alt": ref.alt,
        "name": name,
        "mime": _mime(name),
        "bytes": len(data),
        "base64": base64.b64encode(data).decode("ascii"),
    }


def first_media_part(flat_opc: str, shape_name: str = "") -> tuple[str, bytes]:
    """The first media part, or the one belonging to a named drawing.

    A floating shape's range covers its whole anchor paragraph, which can hold
    several drawings. `shape_name` matches Word's `Shape.Name` to the
    `wp:docPr` name, then follows that drawing's `r:embed` through the flat
    package's relationships to the media part.
    """
    root = ElementTree.fromstring(flat_opc)
    wanted = None
    if shape_name:
        wanted = _media_target(root, shape_name)
    for part in root.iter(f"{PKG}part"):
        name = part.get(f"{PKG}name", "")
        if not name.startswith("/word/media/"):
            continue
        if wanted is not None and posixpath.normpath(name) != wanted:
            continue
        data = part.find(f"{PKG}binaryData")
        if data is not None and data.text:
            return name.rsplit("/", 1)[-1], base64.b64decode(data.text)
    raise UnsupportedOnThisBuild(
        "Word did not include the image bytes in the range's Flat OPC package.",
        shape=shape_name or None,
    )


def _media_target(root, shape_name: str) -> str:
    """Resolve a drawing's relationship to its media part name."""
    rel_id = None
    for node in root.iter():
        if node.tag not in (f"{WP}inline", f"{WP}anchor"):
            continue
        doc_pr = node.find(f"{WP}docPr")
        if doc_pr is None or doc_pr.get("name") != shape_name:
            continue
        blip = node.find(f".//{DRAWING}blip")
        if blip is not None:
            rel_id = blip.get(f"{REL}embed")
        break
    if rel_id is None:
        raise UnsupportedOnThisBuild(
            "The shape's drawing did not carry an image relationship.",
            shape=shape_name,
        )
    for part in root.iter(f"{PKG}part"):
        if part.get(f"{PKG}name") != "/word/_rels/document.xml.rels":
            continue
        data = part.find(f"{PKG}xmlData")
        if data is None:
            continue
        for relationship in data.iter():
            if relationship.get("Id") != rel_id:
                continue
            target = relationship.get("Target", "")
            if target.startswith("/"):
                return posixpath.normpath(target)
            return posixpath.normpath(posixpath.join("/word", target))
    raise UnsupportedOnThisBuild(
        "The drawing's relationship was not in the Flat OPC package.",
        shape=shape_name,
    )


def _mime(name: str) -> str:
    suffix = name.rsplit(".", 1)[-1].lower()
    return {
        "png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg",
        "gif": "image/gif", "bmp": "image/bmp", "tif": "image/tiff",
        "tiff": "image/tiff", "emf": "image/emf", "wmf": "image/wmf",
    }.get(suffix, "application/octet-stream")


IMAGE_SUFFIX = {
    "image/png": ".png", "image/jpeg": ".jpg", "image/gif": ".gif",
    "image/bmp": ".bmp", "image/tiff": ".tif",
}
ALLOWED_IMAGE_SUFFIXES = set(IMAGE_SUFFIX.values()) | {".jpeg", ".emf", ".wmf"}


def image_source(path: str = "", data: str = "") -> str:
    """A local path Word can open, from a path, base64 or an HTTPS URL.

    `data` accepts a `data:image/...;base64,` URI or raw base64. A data URI
    passed in `path` is accepted too. Remote input is HTTPS-only and the final
    URL after redirects is checked again; a redirect to `http:` or `file:` is
    refused.
    """
    if not data and path.startswith("data:"):
        data, path = path, ""
    if data:
        header, _, payload = data.partition(",")
        if data.startswith("data:"):
            if ";base64" not in header:
                raise InvalidArgument("Only base64 data URIs are supported.", source="data:")
            mime = header[5:].split(";")[0].lower()
            suffix = IMAGE_SUFFIX.get(mime)
            if suffix is None:
                raise InvalidArgument(f"Unsupported data URI type {mime!r}.", mime=mime)
        else:
            payload, suffix = data, ".png"
        try:
            raw = base64.b64decode("".join(payload.split()), validate=True)
        except Exception as exc:
            raise InvalidArgument("image data is not valid base64.") from exc
        if len(raw) > MAX_IMAGE_BYTES:
            raise InvalidArgument(
                f"Image data exceeds {MAX_IMAGE_BYTES} bytes.", bytes=len(raw)
            )
        handle = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
        handle.write(raw)
        handle.close()
        return handle.name

    if path.startswith("https://"):
        parsed = urlparse(path)
        if parsed.scheme != "https":
            raise InvalidArgument("Remote images must use https://.", source=path)
        with urllib.request.urlopen(path, timeout=15) as response:
            final = urlparse(response.geturl())
            if final.scheme != "https":
                raise InvalidArgument(
                    "The image redirect left HTTPS; refusing.", source=path,
                    final=response.geturl(),
                )
            raw = response.read(MAX_IMAGE_BYTES + 1)
        if len(raw) > MAX_IMAGE_BYTES:
            raise InvalidArgument(
                f"Remote image exceeds {MAX_IMAGE_BYTES} bytes.", source=path
            )
        suffix = Path(final.path).suffix.lower()
        if suffix not in ALLOWED_IMAGE_SUFFIXES:
            raise InvalidArgument(
                f"Unsupported remote image type: {suffix or 'none'}.", source=path
            )
        handle = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
        handle.write(raw)
        handle.close()
        return handle.name

    if path.startswith(("http://", "ftp://", "file://")):
        raise InvalidArgument("Remote images must use https://.", source=path)
    local = Path(path)
    if not local.is_file():
        raise InvalidArgument(f"Image not found: {path}", source=path)
    if local.suffix.lower() not in ALLOWED_IMAGE_SUFFIXES:
        raise InvalidArgument(f"Unsupported image type: {local.suffix}", source=path)
    return str(local)


MAX_PAGES = 10
MIN_DPI, MAX_DPI = 48, 200
MAX_PIXELS = 12_000_000


def _page_range(doc, page: int):
    """The range covering one page.

    `GoTo(What=wdGoToPage)` returns a collapsed range at the page start, so the
    end has to come from the next page's start (or the document end); selecting
    the collapsed range makes `CopyAsPicture` fail with "no text is selected".
    """
    start = int(doc.GoTo(What=1, Which=1, Count=page).Start)
    pages = int(doc.ComputeStatistics(2))  # wdStatisticPages
    end = (
        int(doc.Content.End)
        if page >= pages
        else int(doc.GoTo(What=1, Which=1, Count=page + 1).Start) - 1
    )
    return doc.Range(start, max(start, end))


def _render_payload(image, page: int, dpi: int) -> dict:
    """Scale a clipboard image to the requested dpi and enforce the budget."""
    scale = dpi / 96
    if scale != 1:
        image = image.resize(
            (max(1, int(image.width * scale)), max(1, int(image.height * scale)))
        )
    if image.width * image.height > MAX_PIXELS:
        raise InvalidArgument(
            "The rendered page exceeds the pixel budget; lower dpi.",
            pixels=image.width * image.height,
            max_pixels=MAX_PIXELS,
        )
    buffer = io.BytesIO()
    image.save(buffer, format="PNG")
    return {
        "page": page,
        "dpi": dpi,
        "width": image.width,
        "height": image.height,
        "base64": base64.b64encode(buffer.getvalue()).decode("ascii"),
        "note": "dpi scales Word's screen rendering; it is not a print-resolution render.",
    }


def page_image(session, page: int = 1, dpi: int = 96) -> dict:
    """Render one page by copying its range as a picture.

    Word puts the picture on the clipboard and Pillow reads it back. The
    selection is moved to the page and then restored with `SetRange`, which
    keeps a multi-paragraph selection intact. The view, zoom and a temporary
    bookmark are restored in `finally`, even when rendering fails.
    """
    if not 1 <= page <= MAX_PAGES:
        raise InvalidArgument(
            f"page must be 1..{MAX_PAGES}.", page=page, max_pages=MAX_PAGES
        )
    if not MIN_DPI <= dpi <= MAX_DPI:
        raise InvalidArgument(f"dpi must be {MIN_DPI}..{MAX_DPI}.", dpi=dpi)
    try:
        from PIL import ImageGrab
    except ImportError as exc:
        raise MissingExtra(
            "install word-mcp[images] for page rendering.", extra="images"
        ) from exc

    app = session.app()
    doc = session.doc()
    before = session.guard(lambda: (int(app.Selection.Start), int(app.Selection.End)))
    view = session.guard(lambda: int(doc.ActiveWindow.View.Type))
    zoom = session.guard(lambda: int(doc.ActiveWindow.View.Zoom.Percentage))
    marker = "__word_mcp_page"
    try:
        session.guard(
            lambda: doc.Bookmarks.Add(marker, _page_range(doc, page))
        )
        session.guard(lambda: doc.Bookmarks(marker).Range.Select())
        session.guard(lambda: app.Selection.CopyAsPicture())
        image = ImageGrab.grabclipboard()
        if image is None or not hasattr(image, "width"):
            raise UnsupportedOnThisBuild(
                "This Word build did not render the page to the clipboard.",
                reason="clipboard rendering unavailable",
            )
        return _render_payload(image, page, dpi)
    finally:
        try:
            session.guard(lambda: doc.Bookmarks(marker).Delete())
        except Exception:
            pass
        # Restore best-effort: a failed restore must not replace the real error.
        try:
            session.guard(lambda: app.Selection.SetRange(before[0], before[1]))
        except Exception:
            pass
        for restore in (
            lambda: setattr(doc.ActiveWindow.View, "Type", view),
            lambda: setattr(doc.ActiveWindow.View.Zoom, "Percentage", zoom),
        ):
            try:
                session.guard(restore)
            except Exception:
                pass
