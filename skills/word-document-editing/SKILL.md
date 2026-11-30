---
name: word-document-editing
description: 'Read and edit Word documents through the local word-mcp MCP server (tools list_open_documents, connect_document, disconnect_document, document_outline, read_range, get_formatting, find_text, inspect_document, get_ooxml, edit_text, format_text, apply_edits, replace_all, revert_change, save_document, set_document_properties, manage_style, manage_list, edit_table, edit_page_layout, edit_fields, edit_media, edit_links, edit_content_controls, edit_annotations, insert_ooxml, document_context, read_paragraphs, document_changes, document_images, get_image, page_image, insert_markdown, replace_section, read_tables, set_cell, document_comments, document_revisions, document_layout, create_document, open_document, activate_document, close_document, save_document_as, export_pdf, document_status, set_autosave, get_selection, navigate_selection, batch_edit, undo_document, redo_document). Use for inspecting or changing a live Word document, including text, styles, tables, media, page layout, fields, comments, revisions and document lifecycle.'
---

# Editing a live Word document

`word-mcp` works with live Word documents through an explicit pin. It creates,
opens, closes, saves-as or exports only when asked; opening never closes another
document to make room. It does not save edits automatically, although Word's
AutoSave can persist changes immediately if enabled.

## Quick start

```
list_open_documents()                      # what Word has open
connect_document("report.docx")             # pin one for the session
document_outline()                          # headings, tables, sections, images, each with a token
edit_text({"text": "Total riders"}, "replace", text="Total riders: 9")   # returns an "at" token for the result
```

## The loop

Name a target in this order: a token from a read, then text with context, then a
style, then a heading path. Add `occurrence` only after seeing the candidates.

Read first when you need candidates or formatting. For a single, immediately
applied edit, targeting by text directly is fine: the first text-targeted edit is
the probe, and if you get `ambiguous_target`, call `find_text` and narrow with
`heading_path`, `occurrence`, or a candidate token. Target-bearing reads can return
tokens, and the server holds the resolved Word range behind each. A token can
survive shifts elsewhere, but the server rejects it if the anchored text changes
or the range disappears. A text edit reports an `at` token when it can read the
result's context, so edits can chain without a verification read.
Locations are never guessed: call `find_text` first when in doubt. `find_text`
takes `limit` from 1 to 50, and the schema states those bounds; `whole_word`
asks Word for whole-word matches. For a bulk change, `replace_all` counts every
match with `matched`, reports the observed fall as `replaced`, and proves a clean
finish with `residual_matches: 0` and `verified: true`; it refuses more than
`limit` matches and checks each match for content loss. Some content requires
confirmation, while section breaks are refused. Its counting passes do not mint
tokens.

Use `apply_edits` for several changes in one call.

## Workflows

**Change existing text.** `read_range` for the token, then `edit_text` with that
token. Actions are `insert` (with `position` of `start`, `end`, or `replace`),
`replace`, and `delete`. Prefer `replace` over delete then insert.

**Read the whole document.** `document_context` returns paragraph-numbered
Markdown or plain text. `max_chars` bounds only its text window, not the metadata
or total output; page through the text with `next_cursor` while `truncated` is
true. It also sets the change baseline, so a
later `document_changes` reports paragraph text and count changes since that
read. `read_paragraphs` reads one 1-based range in Word's own body numbering,
optionally with styles and table-cell paragraphs.

**Write Markdown.** `insert_markdown` renders CommonMark (headings, paragraphs,
nested lists, code fences, `Caption:` paragraphs, tables, links, images) using
the document's house styles, then reports `order_verified`, `tables_verified`,
`images_inserted`, and `undo_grouped` from what Word actually holds. Placement is
`before`/`after` a target, `section_end` with `heading`/`heading_path`, or
`cursor`; `before`/`after` and `cursor` write only in the main body story, and a
target or cursor inside a table cell is refused. `cursor` also requires the
pinned document to be the active Word document: Word keeps one selection per
window, and another document's offsets would replace unrelated text. A non-empty
cursor selection needs `confirm=true`, and it is refused with
`content_loss_refused` if it contains an image, comment, table, field, or section
break. Image titles such as
`"7.5 cm"` set the width; everything
else uses points. `replace_section` rewrites one heading's body and keeps the
heading and section breaks. It refuses images, comments, tables, or fields
without `confirm=true`, refuses a section break even with confirm, and
`replace_heading=true` only works when the Markdown starts with a heading. Both
tools list the first 20 blocks and set `blocks_truncated` when there are more.
When headings share a name, pass the intended heading's token from
`document_outline` as `heading_token`; an empty `heading_path` does not distinguish
root headings from nested matches. A Word operation has a 60-second deadline.
If it times out, its outcome may be unknown: inspect Word before retrying a write.

**Add content to a templated document.** `format_mode` decides the formatting.
`inherit` is the default and behaves as if the user typed at that point, direct
formatting included. `style_only` applies the style and clears direct formatting,
which is what you want when the template's style definition should govern.
`explicit` applies exactly the `formatting` dict you pass. Run `get_formatting`
first when it matters whether a paragraph has drifted: it reports
`deviations_from_style`.

**Tables and figures.** `read_tables(table_index=)` returns every table, or one,
as rows of cell text on the visual grid; a merged cell fills its origin and the
columns it covers are empty, with `merged_positions` and `word_unaddressable`
naming them, and `grid_source` saying whether Word supplied the spans.
`set_cell(table_index, row, column, text, expect=, confirm=)` writes one grid
position and reports the previous text plus `actual`/`written`; it refuses a
merged-away position. A cell holding an image, comment, field, or nested table
needs `confirm=true`; the containing table is not counted. `fill` uses the same
guard. For structure, `edit_table("insert", target={...}, rows=, columns=,
values=, header=, style=, autofit=)` creates one after the target paragraph
without replacing its text (`expect=` refuses a stale target; a header, footer,
note, or text box target is refused), or use
`placement="section_end"` with `heading=`; `values` must fit the requested size,
and the result's
`table_index` addresses it even when it is not the last table. `fill`, `sort`,
`width`, `shading`, `alignment`, `bold`, `autofit`, and `borders` format in
place. `delete_table`, `delete_rows`/`delete_columns` (with
`row_end`/`column_end`), and the single-row/column deletes call the removal guard,
so they need `confirm=true` after you have read what they would destroy; row,
column, sort, and column-width actions are refused on a table whose merge grid
Word cannot address. `edit_table("caption", ...)` and
`edit_media("caption", image_index=1, ...)` insert real captions, which
are SEQ fields, so numbers renumber themselves and
`edit_fields("table_of_figures")` can collect them.

**Page furniture.** `edit_page_layout` handles page setup, columns, section
breaks, and headers and footers by `side` and `which`. `header_footer` writes
literal text, replacing the story's whole text: a picture, field, or table in
that story is destroyed and the call refuses with `content_loss_refused` unless
`confirm=true`. It reports what the confirmed write deleted in `removed`; pass
`expect` with the text you last read there to refuse a stale story. A header or
footer linked to the previous section shares that earlier section's story, so
the write is refused with `linked_story_refused` (even with `confirm=true`);
edit the owning section, or unlink it in Word first. A direct write reports
`linked_to_previous: false`. Word cannot
store comments in a header or footer story, so comments are not a removal risk
there. Header and footer offsets belong to their own story, so a target
with `container="footer"` stays in the footer. Name a section after a colon,
`container="footer:2"`; a bare name means section 1. `which` is not reachable
from a container, so `container` always means the primary header or footer.

To replace a footer with a page-number field and prefix:

```
edit_page_layout("page_numbers", side="footer", prefix="Page ")
```

The footer then reads "Page 1", with the number still a live field.

**Comments and revisions.** `document_comments` lists threads and `document_revisions`
lists tracked changes and tracking status. `document_layout` reads each section.
`edit_annotations` adds, replies to, edits, resolves, and deletes
comments, and toggles track changes. Replies and resolution depend on the Word
build and can return `unsupported_on_this_build`. Word tracks edits when the
document's track-changes setting is on. Check `document_revisions`, and call
`edit_annotations("track_changes", mode="on")` before a review pass if needed.

**Document lifecycle.** `create_document`, `open_document`, `activate_document`,
`close_document`, `save_document_as` and `export_pdf` are explicit operations.
`document_status` reads AutoSave; `set_autosave` requires confirmation.
`get_selection` and `navigate_selection` require the pinned document to be active.
Unsaved close without saving needs confirmation; pin changes and Save As clear anchors.

**Batch and Word history.** `batch_edit` validates up to 25 whitelisted calls
before running them in order. It stops at the first failure and is not atomic;
earlier calls remain applied. `undo_document` and `redo_document` use Word's
shared history (including user actions), not `revert_change`. Each requests at
most 20 steps and clears local anchors, history and change baselines.

**Images.** `document_images` lists pictures in one 1-based index (inline first)
with `image_id`, alt text and size; `image_id` survives a wrap even though
`image_index` may change. Text boxes, lines, groups, and OLE objects are counted
in `other_shapes`, not numbered, and a picture Word cannot read is listed with
`readable: false` instead of being hidden. `get_image` returns the bytes as
base64, `edit_media` inserts/sizes/wraps/captions/alt-texts/replaces by that
index (path, base64 `data`, or an `https://` URL), and `page_image` renders one
page as PNG when the `images` extra and the build support it; otherwise it
returns `missing_extra` or `unsupported_on_this_build`. `page_image` restores the
selection and view and reports `selection_restored`/`view_restored`.

**Inventory, metadata, and raw XML.** `inspect_document` lists styles, comments,
revisions, bookmarks, and content controls in one cached call. Use it for a
formatting or review audit instead of enumerating collections yourself.
`manage_style("roles")` names the document's house styles for headings (by
level), body, lists, captions, tables, code, and quotes, so generated content
matches the file instead of the defaults. `manage_style("copy_from_template",
template_path=..., confirm=true)` imports a template's styles, replacing
same-name definitions in place and reporting what was added and overwritten.
`set_document_properties` sets built-in (Title, Author, ...) or custom document
properties. `get_ooxml` returns WordprocessingML for a target when the object
model has no property for what you need; `insert_ooxml` is the matching escape
hatch, guarded by `expect` and the removal check and reporting the text it
actually changed. It takes WordprocessingML only: the custom XML `InsertXML`
also accepts is refused as `invalid_argument`, and on this build a
WordprocessingML fragment returns `unsupported_on_this_build`. `save_document` saves the pinned
document. `disconnect_document` forgets the pin when you are done with it.

**Undo a mistake.** `revert_change(operation_id)` undoes the newest change only,
in reverse order. Only `edit_text`, `format_text`, `manage_style("apply")`, and
`insert_ooxml` return a top-level operation id, and each `apply_edits` entry
returns its own; the other mutations are not recorded and cannot be reverted.

## Rules that keep you out of trouble

- One document is pinned per session, and the pin is checked before every
  operation. Call `connect_document` again to switch documents.
- Ambiguity is never guessed. `ambiguous_target` returns the candidates; narrow by
  `heading_path`, `container`, `occurrence`, or a candidate token.
- `confirm=true` is required for deleting more than one paragraph or 500
  characters, for ranges over 2,000 characters, and for accepting or rejecting all
  revisions. Ask the user before passing it.
- Mutations fail with `read_only_document` or `protected_document` on a document
  that cannot be edited. Report that to the user.
- `word_busy` means Word is mid-edit or behind a dialog. The server already retries
  for ten seconds, so wait for the user rather than looping. Retrying with the
  same token is correct: a busy Word does not make a token stale.
- An edit that would remove images, comments, tables, fields, or a section break
  is refused (`content_loss_refused`) unless you confirm, and a section break is
  never removable. If Word cannot report what the range holds, the guard refuses
  rather than assuming it is empty.
- `word_disconnected` means Word closed. Ask the user to reopen the document, then
  connect again.
- Reads use a structure index when one is already warm. A plain `find_text` never
  builds it: on a cold document a match carries `paragraph_index` and
  `heading_path: null`. Call `document_outline` when you need paths, or pass
  `heading_path` to a search, which builds the index. Some edits keep a warm
  index; others, including a multi-change `apply_edits`, drop it, and the next
  `document_outline` rebuilds it, not the next search. The inventory carries a
  cheap revision signature (body length plus comment, bookmark, revision, and
  content-control counts, track-changes and protection state), so
  `inspect_document` notices a hand edit or non-body change without `refresh`.
  A hand change to only Title, Author, or the attached template needs
  `refresh=true`. A body edit that changes none of those scalars is still
  invisible. A change made directly in Word may need
  `document_outline(refresh=true)` before the new headings appear.

## Reference

Tool catalogue with parameters, error codes, and recipes for watermarks, tables of
contents, cross-references, numbering, and formatting audits: [REFERENCE.md](REFERENCE.md).
