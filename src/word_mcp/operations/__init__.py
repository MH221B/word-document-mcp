"""Shared validation for the operation modules."""

from pythoncom import com_error

from word_mcp.addressing import normalise
from word_mcp.errors import (
    MISSING_MEMBER_HRESULTS,
    ConfirmationRequired,
    ContentLossRefused,
    ExpectMismatch,
    InvalidArgument,
    TargetNotFound,
    WordBusy,
    WordDisconnected,
    WordMcpError,
    map_com_error,
)

DELETE_PARA_THRESHOLD = 1
DELETE_CHAR_THRESHOLD = 500
RANGE_CHAR_THRESHOLD = 2000

FORMAT_MODES = ("inherit", "style_only", "explicit")


def check_format_mode(mode: str) -> str:
    if mode not in FORMAT_MODES:
        raise InvalidArgument(f"Unknown format_mode {mode!r}.", allowed=list(FORMAT_MODES))
    return mode


def check_formatting_keys(formatting: dict | None) -> None:
    """Reject unknown formatting keys before the document is touched."""
    if not formatting:
        return
    from word_mcp.inspect import FONT_PROPS, PARA_PROPS

    known = set(FONT_PROPS) | set(PARA_PROPS)
    unknown = sorted(k for k in formatting if k not in known)
    if unknown:
        raise InvalidArgument(f"Unknown formatting property(ies) {unknown}.", allowed=sorted(known))


def gate_delete(text: str, confirm: bool) -> None:
    """Deletions big enough to hurt need an explicit confirm."""
    paragraphs = text.count("\r")
    if not confirm and (paragraphs > DELETE_PARA_THRESHOLD or len(text) > DELETE_CHAR_THRESHOLD):
        raise ConfirmationRequired(
            "This deletes a large amount of content. Pass confirm=true to proceed.",
            paragraphs=paragraphs,
            characters=len(text),
            paragraphs_threshold=DELETE_PARA_THRESHOLD,
            characters_threshold=DELETE_CHAR_THRESHOLD,
        )


def gate_range(length: int, confirm: bool) -> None:
    if not confirm and length > RANGE_CHAR_THRESHOLD:
        raise ConfirmationRequired(
            "This touches a large range. Pass confirm=true to proceed.",
            characters=length,
            characters_threshold=RANGE_CHAR_THRESHOLD,
        )


def require_confirm(confirm: bool, what: str) -> None:
    if not confirm:
        raise ConfirmationRequired(f"{what} requires confirm=true.")


def pick(session, collection, index: int, what: str, key: str):
    """The `index`-th item of a collection, or TargetNotFound.

    Word collections are 1-based and indexable, so this is two round-trips
    instead of one per item.
    """
    count = int(session.guard(lambda: collection.Count))
    if index < 1 or index > count:
        raise TargetNotFound(f"There is no {what} {index}.", **{key: count})
    return session.guard(lambda: collection(index))


def paragraph_end(session, handle):
    """A collapsed range just after the target paragraph's text.

    Word's `AddPicture` and `Tables.Add` replace whatever text the range they
    are given covers. Passing the resolved match range straight in therefore
    deleted the target: an insert silently became a replace. A picture or a
    table anchored to a target belongs after that target's paragraph, so the
    paragraph itself is collapsed to its last content position and no text is
    removed.

    The paragraph range is duplicated instead of being rebuilt with
    `doc.Range()`, because a header or footer has its own offset space. `End`
    of a paragraph is the start of the next one, so one character is trimmed;
    that also keeps the point inside the last paragraph, where `End` itself is
    out of range.
    """
    paragraph = session.guard(lambda: handle.Paragraphs(1).Range)
    point = session.guard(lambda: paragraph.Duplicate)
    start = int(session.guard(lambda: point.Start))
    end = int(session.guard(lambda: point.End))
    offset = max(start, end - 1)
    session.guard(lambda: point.SetRange(offset, offset))
    return point


def note_span(session, rng, container: str = "body") -> None:
    """Tell the session which span this operation changed, and where.

    `rng` is the range the change produced, in post-edit offsets: the inserted
    text for an insert, the new text for a replace, the collapsed point for a
    delete. `container` says which story those offsets belong to, so a header
    edit does not look like a body edit. A tool that does not call this drops the
    index, as it always did.
    """
    session.note_change(
        int(session.guard(lambda: rng.Start)),
        int(session.guard(lambda: rng.End)),
        container,
    )


PROTECTED_COLLECTIONS = ("InlineShapes", "ShapeRange", "Comments", "Tables", "Fields")
SECTION_BREAK = "\x0c"
WD_MAIN_TEXT_STORY = 1  # wdStoryTypeMainText


def _is_main_text_story(session, rng) -> bool:
    """Whether `rng` lives in the main text story.

    Comments can only be added to the main story, so `Range.Comments` is
    meaningless there and Word raises "The specified range is not from the
    correct document or story" for a header, footer, note or text-box range.
    Deriving this from the range itself gives every caller the same guard; a
    module-level flag only worked for the one call site that remembered it.

    A stand-in range that does not expose `StoryType` is treated as body, so the
    comment guard still applies rather than silently disappearing.
    """
    try:
        return int(session.guard(lambda: rng.StoryType)) == WD_MAIN_TEXT_STORY
    except AttributeError:
        return True


def story_text(value: str) -> str:
    """Word story text with paragraph, cell and section terminators normalised.

    A cell's `Range.Text` ends with `\r\x07`; the caller's `expect` almost never
    contains those markers. Treating them as plain whitespace is what makes a
    cell precondition usable.
    """
    return normalise(value.replace("\r", "\n").replace("\x07", "\n").replace("\x0c", "\n"))


def check_expect(session, rng, expect: str | None) -> None:
    """Refuse a write when the target no longer holds the text the caller saw.

    Tokens survive text movement by design, so a token alone cannot prove the
    content is the content the caller meant.
    """
    if expect is None:
        return

    actual = str(session.guard(lambda: rng.Text))
    if story_text(actual) != story_text(expect):
        raise ExpectMismatch(
            "The target text changed since it was read; nothing was written.",
            expected=expect[:200],
            actual=actual[:200],
        )


def _count(session, fn, optional: bool = False) -> int:
    """A collection count, or 0 only when the member is genuinely absent.

    ``optional`` marks a collection this build may not expose at all, such as
    ``Range.ShapeRange`` on older builds; a missing member there means zero, not
    a failure. Every other failure - Word busy, disconnected, an unreadable
    range, an unexpected exception - is passed on as a typed domain error. A
    removal check must never treat an unreadable range as empty.
    """
    try:
        return int(session.guard(fn))
    except AttributeError as exc:
        if optional:
            return 0
        raise WordMcpError(
            "Could not inspect the range for protected content: a required "
            "collection is not exposed.",
            optional=optional,
        ) from exc
    except WordBusy:
        raise
    except WordDisconnected:
        raise
    except WordMcpError as exc:
        if optional and exc.details.get("hresult") in MISSING_MEMBER_HRESULTS:
            return 0
        raise
    except com_error as exc:
        mapped = map_com_error(exc)
        if isinstance(mapped, (WordBusy, WordDisconnected)):
            raise mapped from exc
        if optional and mapped.details.get("hresult") in MISSING_MEMBER_HRESULTS:
            return 0
        raise mapped from exc
    except Exception as exc:
        raise WordMcpError(
            f"Could not inspect the range for protected content: {exc}"
        ) from exc


def inspect_removal(
    session, rng, confirm: bool = False, *, tables_owner=None,
) -> dict:
    """What deleting this range would destroy, and whether that needs consent.

    A text revert cannot restore an image, comment, table, field or section
    break, so those need an explicit confirm. A section break is refused even
    with confirm: deleting it merges two sections and there is no local tool
    that restores the page setup.

    `tables_owner` overrides where the table count is read. A table cell's
    `Range.Tables` reports the table that contains the cell, which overwriting
    the cell does not destroy; `Cell.Tables` reports the tables nested inside
    the cell, which it does. Callers that overwrite a cell pass the cell as
    `tables_owner` so the containing table is not a false positive while a
    nested table is still refused without confirm.

    Comments are counted only in the main text story. Word refuses
    `Range.Comments` in a header, footer, note or text-box story ("The
    specified range is not from the correct document or story") and refuses to
    add a comment outside the main story, so those stories hold no comment
    content to remove. The story comes from the range's own `StoryType`, so
    every caller gets the guard without passing a flag.
    """
    text = str(session.guard(lambda: rng.Text))
    owner = rng if tables_owner is None else tables_owner
    guard_comments = _is_main_text_story(session, rng)
    found = {
        "characters": len(text),
        "paragraphs": text.count("\r"),
        "images": _count(session, lambda: rng.InlineShapes.Count)
        + _count(session, lambda: rng.ShapeRange.Count, optional=True),
        "comments": _count(session, lambda: rng.Comments.Count) if guard_comments else 0,
        "tables": _count(session, lambda: owner.Tables.Count),
        "fields": _count(session, lambda: rng.Fields.Count),
        "section_breaks": text.count(SECTION_BREAK),
    }
    if found["section_breaks"]:
        raise ContentLossRefused(
            "This range contains a section break. Section breaks are never "
            "removed implicitly; edit inside the section instead.",
            **found,
        )
    protected = found["images"] + found["comments"] + found["tables"] + found["fields"]
    if protected and not confirm:
        raise ContentLossRefused(
            "This range contains content that a text revert cannot restore. "
            "Pass confirm=true to delete it.",
            **found,
        )
    return found
