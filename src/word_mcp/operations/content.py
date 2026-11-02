"""edit_media, edit_links, edit_content_controls."""

from __future__ import annotations

from word_mcp.addressing import split_container
from word_mcp.captions import insert_caption
from word_mcp.errors import InvalidArgument, TargetNotFound, UnsupportedOnThisBuild
from word_mcp.media import document_images, find_image, image_source
from word_mcp.operations import (
    check_expect,
    inspect_removal,
    paragraph_end,
    pick,
)

WD_WRAP_INLINE = 0
WD_WRAP_SQUARE = 1
WD_WRAP_TIGHT = 2
WD_WRAP_THROUGH = 3
WD_WRAP_TOP_BOTTOM = 4


def edit_media(
    session,
    resolve,
    action: str,
    spec=None,
    image_index: int = 1,
    path: str = "",
    width: float | None = None,
    height: float | None = None,
    wrap: str = "inline",
    label: str = "Figure",
    title: str = "",
    position: str = "below",
    image_id: str = "",
    alt: str = "",
    text: str = "",
    data: str = "",
    expect: str | None = None,
    confirm: bool = False,
) -> dict:
    doc = session.doc()
    session.require_writable()

    if action == "insert":
        if not path and not data:
            raise InvalidArgument("action='insert' needs a path or data.")
        if spec is None:
            raise InvalidArgument(
                "action='insert' needs a target with a token, text, style or "
                "heading_path."
            )
        match = resolve(session, spec)
        # A header, footer, note or text box has its own offset space. The
        # picture would be anchored at a body offset that means different text,
        # and its index would not describe where it landed.
        if split_container(match.container)[0] != "body":
            raise InvalidArgument(
                "action='insert' writes only in the main body story; the target "
                "is in another story (a header, footer, note or text box).",
                container=match.container,
            )
        # The target is a precondition, not a range to replace: the picture is
        # anchored at the end of its paragraph, so its text survives.
        check_expect(session, match.handle, expect)
        point = paragraph_end(session, match.handle)
        with image_source(path=path, data=data) as source:
            shape = session.guard(
                lambda: doc.InlineShapes.AddPicture(
                    FileName=source, LinkToFile=False, SaveWithDocument=True,
                    Range=point,
                )
            )
        _apply_size(session, shape, width, height)
        offset = int(session.guard(lambda: shape.Range.Start))
        item = _item_at(session, offset, "inline")
        payload = {
            "inserted_image": True,
            "at": match.describe(),
            "width": float(session.guard(lambda: shape.Width)),
            "height": float(session.guard(lambda: shape.Height)),
            "note": "The picture is inserted at the end of the target's paragraph; "
                    "the target text is not replaced.",
        }
        if item is not None:
            payload.update(
                image_index=item["image_index"], image_id=item["image_id"],
                placement=item["placement"],
            )
        return payload

    ref = _resolve_image(session, image_index, image_id)

    if action == "size":
        _apply_size(session, ref.shape, width, height)
        return {
            "image": image_index,
            "image_index": ref.index,
            "image_id": ref.image_id,
            "placement": ref.placement,
            "width": float(session.guard(lambda: ref.shape.Width)),
            "height": float(session.guard(lambda: ref.shape.Height)),
        }

    if action == "wrap":
        if wrap == "inline":
            if ref.placement == "floating":
                inline = session.guard(lambda: ref.shape.ConvertToInlineShape())
                offset = int(session.guard(lambda: inline.Range.Start))
                item = _item_at(session, offset, "inline")
                if item is None:
                    raise UnsupportedOnThisBuild(
                        "The inline image did not reappear in the index."
                    )
                return {
                    "image_index": item["image_index"], "image_id": item["image_id"],
                    "wrap": "inline", "placement": "inline",
                }
            return {"image_index": ref.index, "image_id": ref.image_id, "wrap": "inline"}
        mapping = {
            "square": WD_WRAP_SQUARE,
            "tight": WD_WRAP_TIGHT,
            "through": WD_WRAP_THROUGH,
            "top_bottom": WD_WRAP_TOP_BOTTOM,
        }
        if wrap not in mapping:
            raise InvalidArgument(f"Unknown wrap {wrap!r}.", allowed=["inline", *mapping])
        if ref.placement != "inline":
            raise InvalidArgument("This image is already floating.", image_id=ref.image_id)
        floating = session.guard(lambda: ref.shape.ConvertToShape())
        session.guard(lambda: setattr(floating.WrapFormat, "Type", mapping[wrap]))
        offset = int(session.guard(lambda: floating.Anchor.Start))
        item = _item_at(session, offset, "floating")
        if item is None:
            raise UnsupportedOnThisBuild("The wrapped image did not reappear in the index.")
        return {
            "image_index": item["image_index"], "image_id": item["image_id"],
            "wrap": wrap, "placement": "floating",
            "note": "Wrapping moves the image to the floating group; image_id is stable.",
        }

    if action == "alt":
        value = text if text else alt
        session.guard(lambda: setattr(ref.shape, "AlternativeText", value))
        return {"image_index": ref.index, "image_id": ref.image_id, "alt": value}

    if action == "caption":
        if position not in ("above", "below"):
            raise InvalidArgument(f"Unknown position {position!r}.", allowed=["above", "below"])
        return _caption_image(session, _anchor(ref), label, title, position)

    if action == "replace":
        if not path and not data:
            raise InvalidArgument("action='replace' needs path or data.")
        anchor = _anchor(ref)
        check_expect(session, anchor, expect)
        inspect_removal(session, anchor, confirm)
        old_width, old_height = ref.width, ref.height
        with image_source(path=path, data=data) as source:
            shape = session.guard(
                lambda: doc.InlineShapes.AddPicture(
                    FileName=source, LinkToFile=False, SaveWithDocument=True, Range=anchor
                )
            )
            _apply_size(
                session, shape,
                width if width is not None else old_width,
                height if height is not None else old_height,
            )
        session.guard(lambda: ref.shape.Delete())
        new_offset = int(session.guard(lambda: shape.Range.Start))
        item = _item_at(session, new_offset, "inline")
        if item is None:
            raise UnsupportedOnThisBuild("The replacement image did not reappear in the index.")
        return {
            "image_index": item["image_index"], "image_id": item["image_id"],
            "replaced": True, "placement": item["placement"],
            "width": float(session.guard(lambda: shape.Width)),
            "height": float(session.guard(lambda: shape.Height)),
        }

    raise InvalidArgument(
        f"Unknown action {action!r}.",
        allowed=["insert", "size", "wrap", "caption", "alt", "replace"],
    )


def _resolve_image(session, image_index: int | None, image_id: str):
    return find_image(session, image_index or None, image_id)


def _anchor(ref):
    return ref.shape.Range if ref.placement == "inline" else ref.shape.Anchor


def _item_at(session, offset: int, placement: str) -> dict | None:
    """The indexed entry at an anchor offset, newest first when several share it."""
    candidates = [
        item for item in document_images(session)["images"]
        if item["placement"] == placement and item["anchor_offset"] == offset
    ]
    return max(candidates, key=lambda item: item["image_index"]) if candidates else None


def _apply_size(session, shape, width, height) -> None:
    if width:
        session.guard(lambda: setattr(shape, "Width", width))
    if height:
        session.guard(lambda: setattr(shape, "Height", height))


def _caption_image(session, anchor, label: str, title: str, position: str) -> dict:
    """Insert a caption paragraph next to the image's paragraph."""
    para = session.guard(lambda: anchor.Paragraphs(1).Range)
    return insert_caption(session, para, label, title, position)


def edit_links(session, resolve, action: str, spec=None, **kwargs) -> dict:
    doc = session.doc()

    if action == "hyperlink":
        session.require_writable()
        address = kwargs.get("address", "")
        if not address:
            raise InvalidArgument("action='hyperlink' needs an address.")
        match = resolve(session, spec)
        session.guard(
            lambda: doc.Hyperlinks.Add(
                Anchor=match.handle,
                Address=address,
                SubAddress=kwargs.get("sub_address", ""),
                ScreenTip=kwargs.get("screen_tip", ""),
                TextToDisplay=kwargs.get("display_text") or match.text,
            )
        )
        return {"hyperlink": address, "at": match.describe()}

    if action == "bookmark_add":
        session.require_writable()
        name = kwargs.get("name", "")
        if not name:
            raise InvalidArgument("action='bookmark_add' needs a name.")
        match = resolve(session, spec)
        session.guard(lambda: doc.Bookmarks.Add(Name=name, Range=match.handle))
        return {"bookmark": name, "at": match.describe()}

    if action == "bookmark_find":
        name = kwargs.get("name", "")
        exists = session.guard(lambda: bool(doc.Bookmarks.Exists(name)))
        if not exists:
            raise TargetNotFound(f"No bookmark named {name!r}.")
        rng = session.guard(lambda: doc.Bookmarks(name).Range)
        return {"bookmark": name, "text": str(session.guard(lambda: rng.Text))}

    if action in ("footnote", "endnote"):
        session.require_writable()
        text = kwargs.get("text", "")
        match = resolve(session, spec)
        # Word's signature is Add(Range, Reference, Text). Passing the body text
        # second made it the custom reference mark and left the note body empty
        # (confirmed live). An empty Reference asks for automatic numbering.
        if action == "footnote":
            session.guard(
                lambda: match.handle.Footnotes.Add(match.handle, "", text)
            )
        else:
            session.guard(
                lambda: match.handle.Endnotes.Add(match.handle, "", text)
            )
        return {action: text, "at": match.describe()}

    raise InvalidArgument(
        f"Unknown action {action!r}.",
        allowed=["hyperlink", "bookmark_add", "bookmark_find", "footnote", "endnote"],
    )


WD_CONTENT_CONTROL_RICH_TEXT = 0
WD_CONTENT_CONTROL_TEXT = 1
WD_CONTENT_CONTROL_DROPDOWN = 3
WD_CONTENT_CONTROL_DATE = 6
WD_CONTENT_CONTROL_CHECKBOX = 8

CONTROL_TYPES = {
    "rich_text": WD_CONTENT_CONTROL_RICH_TEXT,
    "text": WD_CONTENT_CONTROL_TEXT,
    "dropdown": WD_CONTENT_CONTROL_DROPDOWN,
    "date": WD_CONTENT_CONTROL_DATE,
    "checkbox": WD_CONTENT_CONTROL_CHECKBOX,
}


def edit_content_controls(
    session,
    resolve,
    action: str,
    spec=None,
    control_index: int = 1,
    control_type: str = "rich_text",
    tag: str = "",
    title: str = "",
    value: str = "",
    items: list | None = None,
) -> dict:
    doc = session.doc()

    if action == "insert":
        session.require_writable()
        if control_type not in CONTROL_TYPES:
            raise InvalidArgument(f"Unknown control type {control_type!r}.", allowed=sorted(CONTROL_TYPES))
        match = resolve(session, spec)
        control = session.guard(lambda: doc.ContentControls.Add(CONTROL_TYPES[control_type], match.handle))
        if tag:
            session.guard(lambda: setattr(control, "Tag", tag))
        if title:
            session.guard(lambda: setattr(control, "Title", title))
        if value:
            session.guard(lambda: setattr(control.Range, "Text", value))
        if items and control_type == "dropdown":
            control = session.guard(lambda: control.DropdownListEntries)
            for item in items:
                session.guard(lambda i=item: control.Add(Text=i, Value=i))
        return {"inserted": control_type, "tag": tag, "title": title, "at": match.describe()}

    if action == "list":
        # Reuse the cached inventory only while it describes the live document.
        # A control added or removed by hand can change the indices this list
        # reports even when the body text is untouched, so serving the cache
        # without this check would repeat stale indices. Reading the whole
        # inventory cold just to list controls would cost more than the controls
        # do, so fall back to reading the collection directly.
        cached = session.fresh_inventory()
        if cached is not None:
            return {"content_controls": cached["content_controls"]}
        controls = session.guard(lambda: list(doc.ContentControls))
        return {
            "content_controls": [
                {
                    "index": i,
                    "type": int(session.guard(lambda c=c: c.Type)),
                    "tag": str(session.guard(lambda c=c: c.Tag)),
                    "title": str(session.guard(lambda c=c: c.Title)),
                    "text": str(session.guard(lambda c=c: c.Range.Text))[:120],
                }
                for i, c in enumerate(controls, start=1)
            ]
        }

    if action == "set_value":
        session.require_writable()
        control = pick(session, doc.ContentControls, control_index, "content control", "controls")
        if session.guard(lambda: control.Type) == WD_CONTENT_CONTROL_CHECKBOX:
            session.guard(lambda: setattr(control, "Checked", value in ("true", "True", "1", "yes")))
        else:
            session.guard(lambda: setattr(control.Range, "Text", value))
        return {"content_control": control_index, "value": value}

    raise InvalidArgument(f"Unknown action {action!r}.", allowed=["insert", "set_value", "list"])
