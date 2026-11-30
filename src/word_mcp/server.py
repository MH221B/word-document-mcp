"""MCP tool registration. Validation and dispatch only, no COM here."""

from __future__ import annotations

import json
from typing import Annotated, Any, Callable, Literal

from mcp.server.fastmcp import FastMCP
from pydantic import Field

from word_mcp import context, dispatch, inspect, media, review_index
from word_mcp.errors import WordMcpError
from word_mcp.history import ChangeStack
from word_mcp.operations import content as content_ops
from word_mcp.operations import document as document_ops
from word_mcp.operations import markdown as markdown_ops
from word_mcp.operations import lifecycle as lifecycle_ops
from word_mcp.operations import ooxml as ooxml_ops
from word_mcp.operations import review as review_ops
from word_mcp.operations import structure as structure_ops
from word_mcp.operations import styles as style_ops
from word_mcp.operations import text as text_ops
from word_mcp.session import ComWordSession

mcp = FastMCP("word")
SESSION = ComWordSession()
HISTORY = ChangeStack()


def tool_error(exc: WordMcpError) -> str:
    return json.dumps({"error": exc.to_dict()}, indent=2)


def _request(fn: Callable[[], Any]) -> Any:
    """One entry point for a tool call: worker and begin_call."""
    def operation():
        SESSION.begin_call()
        return fn()

    return SESSION.call_operation(operation)


def run(fn: Callable[[], Any]) -> str:
    """Call an operation, turning domain errors into tool output."""
    try:
        return json.dumps(_request(fn), indent=2, default=str)
    except WordMcpError as exc:
        return tool_error(exc)


def _close_undo(opened: bool) -> bool:
    """Close the record without turning a write error into a teardown error."""
    try:
        return SESSION.end_undo(opened)
    except Exception:
        return False


_PRE_WRITE_ERRORS = frozenset({
    "ambiguous_target",
    "confirmation_required",
    "content_loss_refused",
    "document_ambiguous",
    "document_not_found",
    "expect_mismatch",
    "invalid_argument",
    "linked_story_refused",
    "missing_extra",
    "protected_document",
    "read_only_document",
    "stale_token",
    "target_not_found",
})


def _may_have_written(exc: WordMcpError) -> bool:
    """Whether a failed mutation can have changed the document.

    A refusal that happens before the first write (a stale target, a missing
    confirmation, a type error) has not, so advancing the change baseline would
    silently consume a user edit the caller has not been told about. Anything
    else - including a busy or disconnected Word - is uncertain until reread.

    The error code alone is not proof: a row or column span delete, or an image
    marker that went missing after the blocks were written, reports
    `invalid_argument` after part of the document already changed. Those paths
    mark the error `partial=True`, and a partial write is always uncertain even
    when its code normally means "refused before writing".

    `insert_ooxml` measures the target text after a refusal and reports
    `text_changed`. A format refusal that left the text untouched is pre-write
    even though `unsupported_on_this_build` is otherwise uncertain; the same
    code with `text_changed=true` is a partial write.
    """
    if exc.details.get("partial"):
        return True
    if exc.code == "unsupported_on_this_build" and exc.details.get("text_changed") is False:
        return False
    return exc.code not in _PRE_WRITE_ERRORS


def mutate(fn: Callable[[], Any], effect: str = "structure", label: str = "word-mcp") -> str:
    """Call a mutating operation, settle the index, then attach `at`.

    `effect` says what the mutation can touch, so an edit that moves no
    characters keeps the cached index and inventory. A failed operation still
    drops the index.

    The whole mutation, including the undo record, the write, `settle_index` and
    the `at` label, is one worker job: a transport-thread lock would deadlock the
    tools `batch_edit` runs on that same worker. `undo_grouped` reports whether
    Word actually grouped the write, so a caller never reads a degraded undo
    state as success.
    """
    def operation():
        SESSION.begin_call()
        SESSION.begin_change(effect)
        opened = SESSION.begin_undo(label)
        try:
            out = fn()
        except WordMcpError as exc:
            # A failed write can have changed part of the document. Drop the
            # caches on the worker. A pre-write refusal moved nothing, so it
            # must not advance the change baseline past an unseen user edit.
            SESSION.invalidate_index()
            if _may_have_written(exc):
                SESSION.advance_context_baseline()
            _close_undo(opened)
            raise
        except BaseException:
            # Same uncertainty for an unexpected failure.
            SESSION.invalidate_index()
            SESSION.advance_context_baseline()
            _close_undo(opened)
            raise
        grouped = _close_undo(opened)
        SESSION.settle_index()
        SESSION.advance_context_baseline()
        stash = SESSION.take_result_range()
        if stash is not None and not out.get("error"):
            handle, container = stash
            try:
                out["at"] = inspect.anchor(SESSION, handle, container).describe()
            except WordMcpError:
                pass
        out["undo_grouped"] = bool(grouped)
        return out

    try:
        return json.dumps(SESSION.call_operation(operation), indent=2, default=str)
    except WordMcpError as exc:
        # No cache mutation here: this runs on the transport thread, and a
        # timed-out operation may still be running on the worker. The operation
        # itself invalidates on any error it can observe; a timeout is reported
        # as an uncertain outcome and the caller must reread.
        return tool_error(exc)


@mcp.tool()
def list_open_documents() -> str:
    """List every document currently open in Word."""
    def go():
        return {"documents": [d.__dict__ for d in SESSION.documents()]}
    return run(go)


@mcp.tool()
def connect_document(path_or_name: str) -> str:
    """Pin one open document for the session. Fails if the name is ambiguous."""
    def go():
        info = SESSION.pin(path_or_name)
        inspect.TOKENS.clear()
        HISTORY.clear()
        SESSION.reset_context_baseline()
        return {"pinned": info.__dict__, "read_only": info.read_only}
    return run(go)


@mcp.tool()
def disconnect_document() -> str:
    """Forget the pinned document."""
    def go():
        SESSION.unpin()
        inspect.TOKENS.clear()
        HISTORY.clear()
        SESSION.reset_context_baseline()
        return {"pinned": None}
    return run(go)


def _reset_document_stores() -> None:
    inspect.TOKENS.clear()
    HISTORY.clear()
    SESSION.reset_context_baseline()
    SESSION.invalidate_index()


@mcp.tool()
def create_document(path: str = "", template: str = "", confirm: bool = False) -> str:
    """Create and pin a document; an existing destination needs confirmation."""
    def go():
        out = lifecycle_ops.create_document(SESSION, path, template, confirm)
        _reset_document_stores()
        return out
    return run(go)


@mcp.tool()
def open_document(path: str, activate: bool = True) -> str:
    """Open or pin an already-open document without closing other documents."""
    def go():
        out = lifecycle_ops.open_document(SESSION, path, activate)
        _reset_document_stores()
        return out
    return run(go)


@mcp.tool()
def activate_document(path_or_name: str) -> str:
    """Activate and pin a uniquely identified open document."""
    def go():
        out = lifecycle_ops.activate_document(SESSION, path_or_name)
        _reset_document_stores()
        return out
    return run(go)


@mcp.tool()
def close_document(save: bool = False, confirm: bool = False) -> str:
    """Close the pinned document; discarding unsaved edits requires confirmation."""
    def go():
        out = lifecycle_ops.close_document(SESSION, save, confirm)
        _reset_document_stores()
        return out
    return run(go)


@mcp.tool()
def save_document_as(path: str, confirm: bool = False) -> str:
    """Save the pinned document under a new identity and clear old anchors."""
    def go():
        try:
            out = lifecycle_ops.save_document_as(SESSION, path, confirm)
        except WordMcpError as exc:
            if exc.details.get("identity_may_have_changed"):
                _reset_document_stores()
            raise
        _reset_document_stores()
        return {**out, "stores_reset": True}
    return run(go)


@mcp.tool()
def export_pdf(path: str, confirm: bool = False) -> str:
    """Export the whole document to PDF without saving or changing its pin."""
    return run(lambda: lifecycle_ops.export_pdf(SESSION, path, confirm))


@mcp.tool()
def document_status() -> str:
    """Read the pinned document's save, AutoSave, revision and window status."""
    return run(lambda: lifecycle_ops.document_status(SESSION))


@mcp.tool()
def set_autosave(enabled: bool, confirm: bool = False) -> str:
    """Change AutoSave only with confirmation; enabled edits may persist immediately."""
    return run(lambda: lifecycle_ops.set_autosave(SESSION, enabled, confirm))


@mcp.tool()
def get_selection() -> str:
    """Read the selection only when the pinned document is active."""
    return run(lambda: lifecycle_ops.get_selection(SESSION))


@mcp.tool()
def navigate_selection(action: Literal["move", "go_to"] = "move", unit: str = "paragraph",
                       count: int = 1, page: int = 1, bookmark: str = "",
                       extend: bool = False) -> str:
    """Navigate the active pinned document's selection."""
    return run(lambda: lifecycle_ops.navigate_selection(
        SESSION, action, unit, count, page, bookmark, extend
    ))


@mcp.tool()
def document_outline(depth: int = 9, refresh: bool = False) -> str:
    """Headings, tables, sections, and images, each with an anchor token."""
    return run(lambda: inspect.document_outline(SESSION, depth, refresh))


@mcp.tool()
def read_range(target: dict, include_formatting: bool = False) -> str:
    """Read text at a target. Target is {"token": "..."} or {"text": "...", ...}."""
    return run(lambda: inspect.read_range(SESSION, inspect.TargetSpec.from_dict(target), include_formatting))


@mcp.tool()
def get_formatting(target: dict) -> str:
    """Formatting for a target, plus where direct formatting deviates from the style."""
    return run(lambda: inspect.get_formatting(SESSION, inspect.TargetSpec.from_dict(target)))


@mcp.tool()
def document_context(
    mode: Literal["markdown", "text"] = "markdown",
    max_chars: int = 60_000,
    cursor: int = 0,
    include_tables: bool = True,
    include_images: bool = True,
) -> str:
    """Document context: max_chars and cursor bound text only, not metadata or total output."""
    return run(lambda: context.document_context(
        SESSION, mode=mode, max_chars=max_chars, cursor=cursor,
        include_tables=include_tables, include_images=include_images,
    ))


@mcp.tool()
def read_paragraphs(
    start: int = 1,
    end: int | None = None,
    with_styles: bool = False,
    in_tables: bool = False,
) -> str:
    """Read a 1-based paragraph range, optionally with styles and table cells."""
    return run(lambda: context.read_paragraphs(
        SESSION, start=start, end=end, with_styles=with_styles, in_tables=in_tables,
    ))


@mcp.tool()
def document_changes() -> str:
    """Paragraph changes since the last context or changes read."""
    return run(lambda: context.document_changes(SESSION))


@mcp.tool()
def find_text(
    text: str,
    container: str = "body",
    heading_path: str | None = None,
    style: str | None = None,
    wildcards: bool = False,
    match_case: bool = False,
    limit: Annotated[
        int, Field(ge=inspect.FIND_MIN_LIMIT, le=inspect.FIND_MAX_LIMIT)
    ] = 20,
    whole_word: bool = False,
) -> str:
    """Find matches with context. limit is an integer from 1 to 50; never guesses."""
    def go():
        limit_value = inspect.check_find_limit(limit)
        spec = inspect.TargetSpec.from_dict({
            "text": text, "container": container, "heading_path": heading_path,
            "style": style, "wildcards": wildcards, "match_case": match_case,
            "whole_word": whole_word,
        })
        stop = None if heading_path else limit_value
        out = []
        for match in inspect.find_all(SESSION, spec, stop_after=stop):
            if heading_path and heading_path not in (match.heading_path or ""):
                continue
            out.append({
                **match.describe(),
                # 1-based, the same numbering as document_context/read_paragraphs;
                # paragraph_index stays for callers written against the old shape.
                "paragraph": match.paragraph_index + 1 if match.paragraph_index >= 0 else 0,
                "matched": inspect.text_matches(text, match.text, match_case),
            })
            if len(out) >= limit_value:
                break
        return {
            "searched": text, "container": container,
            "match_case": match_case, "whole_word": whole_word,
            "limit": limit_value, "limit_max": inspect.FIND_MAX_LIMIT,
            "matches": out,
        }
    return run(go)


@mcp.tool()
def inspect_document(refresh: bool = False) -> str:
    """Styles, comments, revisions, bookmarks, content controls, template, protection."""
    return run(lambda: inspect.inspect_document(SESSION, refresh))


@mcp.tool()
def get_ooxml(target: dict) -> str:
    """WordprocessingML for a target, for detailed inspection or copying."""
    return run(lambda: inspect.get_ooxml(SESSION, inspect.TargetSpec.from_dict(target)))


@mcp.tool()
def edit_text(
    target: dict,
    action: Literal["insert", "replace", "delete"],
    text: str = "",
    position: Literal["start", "end", "replace"] = "end",
    format_mode: Literal["inherit", "style_only", "explicit"] = "inherit",
    formatting: dict | None = None,
    confirm: bool = False,
    expect: str | None = None,
) -> str:
    """Insert, replace, or delete text at a target.

    action is insert, replace, or delete; position is start, end, or replace;
    format_mode is inherit, style_only, or explicit. Pass expect with the text
    you last read there: a mismatch refuses the write.
    """
    def go():
        return text_ops.edit_text(
            SESSION, HISTORY, inspect.TargetSpec.from_dict(target), inspect.resolve,
            action=action, text=text, position=position, format_mode=format_mode,
            formatting=formatting, confirm=confirm, expect=expect,
        )
    return mutate(go)


@mcp.tool()
def replace_all(
    pattern: str,
    replacement: str = "",
    container: str = "body",
    match_case: bool = False,
    whole_word: bool = False,
    wildcards: bool = False,
    expect_matches: int | None = None,
    confirm: bool = False,
    limit: int = 100,
) -> str:
    """Replace all matches, bounded and counted. Refuses protected ranges."""
    return mutate(lambda: text_ops.replace_all(
        SESSION, pattern, replacement, container=container, match_case=match_case,
        whole_word=whole_word, wildcards=wildcards,
        expect_matches=expect_matches, confirm=confirm, limit=limit,
    ), label="replace_all")


@mcp.tool()
def format_text(
    target: dict,
    action: Literal["character", "paragraph", "clear", "copy_from"],
    formatting: dict | None = None,
    source: dict | None = None,
    confirm: bool = False,
) -> str:
    """Character, paragraph, clear, or copy-from formatting for a target."""
    def go():
        return text_ops.format_text(
            SESSION, HISTORY, inspect.TargetSpec.from_dict(target), inspect.resolve,
            action=action, formatting=formatting, source=source, confirm=confirm,
        )
    return mutate(go)


@mcp.tool()
def apply_edits(edits: list[dict], confirm: bool = False) -> str:
    """Apply several text edits in one call. Stops at the first failure."""
    def go():
        return text_ops.apply_edits(SESSION, HISTORY, edits, inspect.resolve, confirm=confirm)
    return mutate(go)


@mcp.tool()
def revert_change(operation_id: int) -> str:
    """Revert the newest change. Reverts text and formatting only."""
    return mutate(lambda: document_ops.revert_change(SESSION, HISTORY, operation_id))


@mcp.tool()
def save_document() -> str:
    """Save the pinned document."""
    return run(lambda: document_ops.save_document(SESSION))


@mcp.tool()
def set_document_properties(properties: dict) -> str:
    """Set built-in (Title, Author, ...) or custom document properties."""
    # Document properties are read into the inventory, so that cache must go.
    return mutate(
        lambda: document_ops.set_document_properties(SESSION, properties), effect="inventory"
    )


@mcp.tool()
def manage_style(
    action: Literal[
        "list", "create", "update", "delete", "apply", "roles",
        "copy_from_template",
    ],
    target: dict | None = None,
    name: str = "",
    based_on: str = "",
    formatting: dict | None = None,
    confirm: bool = False,
    template_path: str = "",
) -> str:
    """List, inspect roles, copy from a template, create, update, delete, or apply a style."""
    def go():
        spec = inspect.TargetSpec.from_dict(target) if target else None
        return style_ops.manage_style(
            SESSION, HISTORY, inspect.resolve, action=action, spec=spec, name=name,
            based_on=based_on, formatting=formatting, confirm=confirm,
            template_path=template_path,
        )
    return run(go) if action in ("list", "roles") else mutate(go)


@mcp.tool()
def manage_list(
    target: dict,
    action: Literal["apply", "continue", "restart", "set_level"],
    list_format: Literal["bullet", "number"] = "bullet",
    level: int = 1,
    start_at: int = 1,
    confirm: bool = False,
) -> str:
    """Apply, continue, restart, or change the level of a list."""
    def go():
        return style_ops.manage_list(
            SESSION, HISTORY, inspect.resolve, action=action,
            spec=inspect.TargetSpec.from_dict(target), list_format=list_format, level=level,
            start_at=start_at, confirm=confirm,
        )
    return mutate(go)


@mcp.tool()
def read_tables(table_index: int | None = None) -> str:
    """Read every table, or one, as a 2-D cell matrix."""
    return run(lambda: structure_ops.read_tables(SESSION, table_index))


@mcp.tool()
def set_cell(
    table_index: int = 1,
    row: int = 1,
    column: int = 1,
    text: str = "",
    expect: str | None = None,
    confirm: bool = False,
) -> str:
    """Write one table cell, refusing when `expect` no longer matches."""
    return mutate(lambda: structure_ops.set_cell(
        SESSION, table_index, row, column, text, expect=expect, confirm=confirm,
    ), label="set_cell")


@mcp.tool()
def edit_table(
    action: Literal[
        "insert", "add_rows", "add_columns", "delete_row", "delete_column",
        "delete_rows", "delete_columns", "merge_cells", "split_cell",
        "format_cell", "fill", "sort", "width", "shading", "alignment",
        "bold", "autofit", "borders", "delete_table", "style", "header_row",
        "caption",
    ],
    target: dict | None = None,
    table_index: int = 1,
    row: int = 0,
    column: int = 0,
    rows: int = 1,
    columns: int = 1,
    values: list | None = None,
    formatting: dict | None = None,
    label: str = "Table",
    title: str = "",
    position: str = "below",
    confirm: bool = False,
    row_end: int | None = None,
    column_end: int | None = None,
    value: str = "",
    shading: str = "",
    sort_order: str = "ascending",
    width: float | None = None,
    alignment: str = "",
    bold: bool | None = None,
    autofit: str = "",
    borders: str = "",
    header: bool = False,
    style: str = "",
    placement: str = "after",
    heading: str = "",
    heading_path: str = "",
    expect: str | None = None,
) -> str:
    """Insert or edit a table, including formatting, fill, sort and deletion."""
    def go():
        spec = inspect.TargetSpec.from_dict(target) if target else None
        return structure_ops.edit_table(
            SESSION, HISTORY, inspect.resolve, action=action, spec=spec,
            table_index=table_index, row=row, column=column, rows=rows,
            columns=columns, values=values, formatting=formatting, label=label,
            title=title, position=position, confirm=confirm, row_end=row_end,
            column_end=column_end, value=value, shading=shading,
            sort_order=sort_order, width=width, alignment=alignment, bold=bold,
            autofit=autofit, borders=borders, header=header, style=style,
            placement=placement, heading=heading, heading_path=heading_path,
            expect=expect,
        )
    return mutate(go)


@mcp.tool()
def edit_page_layout(
    action: Literal["page_setup", "section_break", "header_footer", "flags", "page_numbers"],
    target: dict | None = None,
    section: int = 1,
    orientation: Literal["", "portrait", "landscape"] = "",
    points: dict | None = None,
    columns: int = 1,
    side: Literal["header", "footer"] = "header",
    which: Literal["primary", "first_page", "even"] = "primary",
    text: str = "",
    different_first_page: bool | None = None,
    odd_and_even: bool | None = None,
    confirm: bool = False,
    expect: str | None = None,
    prefix: str = "",
    suffix: str = "",
    alignment: Literal["", "left", "center", "right"] = "",
) -> str:
    """Page setup, section breaks, columns, headers and footers, and layout flags.

    `action=header_footer` replaces the whole story's text, so a picture, field
    or table in it needs `confirm=true`; pass `expect` with the text you last
    read there to refuse a stale write. `removed` reports what was deleted. A
    header or footer linked to the previous section is refused with
    `linked_story_refused`, because writing it would change that earlier
    section too; the result reports `linked_to_previous` for a direct write.
    """
    def go():
        spec = inspect.TargetSpec.from_dict(target) if target else None
        return structure_ops.edit_page_layout(
            SESSION, inspect.resolve, action=action, spec=spec, section=section,
            orientation=orientation, points=points, columns=columns, side=side,
            which=which, text=text, different_first_page=different_first_page,
            odd_and_even=odd_and_even, confirm=confirm, expect=expect,
            prefix=prefix, suffix=suffix, alignment=alignment,
        )
    # page_setup changes the index's sections (page size and orientation), and a
    # section_break changes the body, so both invalidate the index. header_footer
    # and flags touch neither cache, so the index and inventory stay warm.
    effect = "structure" if action in ("page_setup", "section_break") else "none"
    return mutate(go, effect=effect)


@mcp.tool()
def edit_fields(
    action: Literal["insert", "update", "update_all", "toc", "table_of_figures"],
    target: dict | None = None,
    field: Literal["page", "date", "sequence"] = "page",
    toc_options: dict | None = None,
) -> str:
    """Insert fields, update fields, insert a table of contents or table of figures."""
    def go():
        spec = inspect.TargetSpec.from_dict(target) if target else None
        return structure_ops.edit_fields(
            SESSION, inspect.resolve, action=action, spec=spec, field=field,
            toc_options=toc_options,
        )
    return mutate(go)


@mcp.tool()
def document_layout() -> str:
    """Page setup and header/footer stories for every section."""
    return run(lambda: structure_ops.document_layout(SESSION))


@mcp.tool()
def document_comments(include_resolved: bool = True) -> str:
    """List comment threads and replies, including available resolution state."""
    return run(lambda: review_index.comment_threads(SESSION, include_resolved))


@mcp.tool()
def document_revisions() -> str:
    """List tracked revisions and the current tracking state."""
    return run(lambda: review_index.revision_list(SESSION))


@mcp.tool()
def document_images() -> str:
    """Every inline and floating image, numbered from 1, with alt text and size."""
    return run(lambda: media.document_images(SESSION))


@mcp.tool()
def get_image(image_index: int = 1, image_id: str = "") -> str:
    """One image's bytes as base64, by index or stable image_id."""
    return run(lambda: media.image_payload(
        SESSION, media.find_image(SESSION, image_index or None, image_id)
    ))


@mcp.tool()
def page_image(page: int = 1, dpi: int = 96) -> str:
    """Render page 1-10 as a PNG at 48-200 dpi, within a 12,000,000 pixel budget.

    Needs the `images` extra and a build whose clipboard copy Pillow can read;
    otherwise it returns unsupported_on_this_build or missing_extra.
    """
    return run(lambda: media.page_image(SESSION, page=page, dpi=dpi))


@mcp.tool()
def edit_media(
    action: Literal["insert", "size", "wrap", "caption", "alt", "replace"],
    target: dict | None = None,
    image_index: int = 1,
    path: str = "",
    width: float | None = None,
    height: float | None = None,
    wrap: Literal["inline", "square", "tight", "through", "top_bottom"] = "inline",
    label: str = "Figure",
    title: str = "",
    position: str = "below",
    image_id: str = "",
    alt: str = "",
    text: str = "",
    data: str = "",
    expect: str | None = None,
    confirm: bool = False,
) -> str:
    """Insert, size, wrap, caption, set alt text, or replace an image."""
    def go():
        spec = inspect.TargetSpec.from_dict(target) if target else None
        return content_ops.edit_media(
            SESSION, inspect.resolve, action=action, spec=spec, image_index=image_index,
            path=path, width=width, height=height, wrap=wrap, label=label, title=title,
            position=position, image_id=image_id, alt=alt, text=text, data=data,
            expect=expect, confirm=confirm,
        )
    effect = "none" if action in ("size", "wrap", "alt") else "structure"
    return mutate(go, effect=effect)


@mcp.tool()
def edit_links(
    action: Literal["hyperlink", "bookmark_add", "bookmark_find", "footnote", "endnote"],
    target: dict | None = None,
    address: str = "",
    sub_address: str = "",
    screen_tip: str = "",
    display_text: str = "",
    name: str = "",
    text: str = "",
) -> str:
    """Hyperlinks, bookmarks, footnotes, and endnotes."""
    def go():
        spec = inspect.TargetSpec.from_dict(target) if target else None
        return content_ops.edit_links(
            SESSION, inspect.resolve, action=action, spec=spec, address=address,
            sub_address=sub_address, screen_tip=screen_tip, display_text=display_text,
            name=name, text=text,
        )
    if action == "bookmark_find":
        return run(go)
    effect = "inventory" if action == "bookmark_add" else "structure"
    return mutate(go, effect=effect)


@mcp.tool()
def edit_content_controls(
    action: Literal["insert", "set_value", "list"],
    target: dict | None = None,
    control_index: int = 1,
    control_type: str = "rich_text",
    tag: str = "",
    title: str = "",
    value: str = "",
    items: list | None = None,
) -> str:
    """Insert, set, or list content controls."""
    def go():
        spec = inspect.TargetSpec.from_dict(target) if target else None
        return content_ops.edit_content_controls(
            SESSION, inspect.resolve, action=action, spec=spec,
            control_index=control_index, control_type=control_type, tag=tag,
            title=title, value=value, items=items,
        )
    return run(go) if action == "list" else mutate(go)


@mcp.tool()
def edit_annotations(
    action: Literal[
        "add_comment", "reply_comment", "edit_comment", "resolve_comment", "delete_comment",
        "track_changes", "accept_all", "reject_all",
    ],
    target: dict | None = None,
    text: str = "",
    comment_index: int = 1,
    done: bool = True,
    mode: Literal["", "on", "off", "mine"] = "",
    confirm: bool = False,
    reply_index: int = 0,
) -> str:
    """Comments, track changes mode, and accepting or rejecting revisions."""
    def go():
        spec = inspect.TargetSpec.from_dict(target) if target else None
        return review_ops.edit_annotations(
            SESSION, inspect.resolve, action=action, spec=spec, text=text,
            comment_index=comment_index, done=done, mode=mode, confirm=confirm,
            reply_index=reply_index,
        )
    if action in (
        "track_changes", "add_comment", "reply_comment", "edit_comment", "resolve_comment", "delete_comment"
    ):
        effect = "inventory"
    else:
        effect = "structure"
    return mutate(go, effect=effect)


@mcp.tool()
def insert_ooxml(
    target: dict, ooxml: str, confirm: bool = False, expect: str | None = None
) -> str:
    """Insert a WordprocessingML fragment at a target. Use for watermarks and shapes.

    This tool accepts WordprocessingML only, not the custom XML `InsertXML` also
    takes. `InsertXML` may replace the target's contents, so pass `expect` with
    the text you last read there: a mismatch refuses the write. A fragment that
    would remove images, comments, tables, or fields needs `confirm=true`. When
    the build refuses a WordprocessingML fragment, it returns
    `unsupported_on_this_build` and says whether the target text changed.
    """
    def go():
        return ooxml_ops.insert_ooxml(
            SESSION, HISTORY, inspect.resolve, inspect.TargetSpec.from_dict(target),
            ooxml, confirm=confirm, expect=expect,
        )
    return mutate(go)


@mcp.tool()
def insert_markdown(
    target: dict | None = None,
    markdown_text: str = "",
    placement: Literal["before", "after", "section_end", "cursor"] = "after",
    heading: str = "",
    heading_path: str = "",
    confirm: bool = False,
) -> str:
    """Insert Markdown at a target, a section end, or the Word cursor."""
    def go():
        spec = inspect.TargetSpec.from_dict(target) if target else None
        return markdown_ops.insert_markdown(
            SESSION, inspect.resolve, spec, markdown_text, placement=placement,
            heading=heading or None, heading_path=heading_path or None,
            confirm=confirm,
        )
    return mutate(go, label="insert_markdown")


@mcp.tool()
def replace_section(
    heading: str = "",
    heading_path: str = "",
    markdown_text: str = "",
    expect: str | None = None,
    confirm: bool = False,
    replace_heading: bool = False,
    heading_token: str = "",
) -> str:
    """Replace one heading section's body; the heading and section breaks survive."""
    def go():
        return markdown_ops.replace_section(
            SESSION, heading or None, heading_path or None, markdown_text,
            expect=expect, confirm=confirm, replace_heading=replace_heading,
            heading_token=heading_token or None,
        )
    return mutate(go, label="replace_section")


# Names are explicitly whitelisted in dispatch; use the same registered tool
# schemas as the MCP entry points, without permitting arbitrary globals.
BATCH_CALLABLES = {name: globals()[name] for name in dispatch.BATCHABLE}
BATCH_TOOLS = {name: mcp._tool_manager.get_tool(name) for name in dispatch.BATCHABLE}


@mcp.tool()
def batch_edit(calls: list[dict]) -> str:
    """Run up to 25 validated, whitelisted calls; stop on failure, without rollback."""
    return run(lambda: dispatch.execute(
        dispatch.prepare(calls, BATCH_TOOLS),
        lambda name, arguments: BATCH_CALLABLES[name](**arguments),
    ))


@mcp.tool()
def undo_document(steps: Annotated[int, Field(strict=True, ge=1, le=20)] = 1) -> str:
    """Undo 1–20 shared Word history records; clears local anchors and history."""
    return run(lambda: document_ops.word_undo(SESSION, HISTORY, steps))


@mcp.tool()
def redo_document(steps: Annotated[int, Field(strict=True, ge=1, le=20)] = 1) -> str:
    """Redo 1–20 shared Word history records; clears local anchors and history."""
    return run(lambda: document_ops.word_redo(SESSION, HISTORY, steps))
