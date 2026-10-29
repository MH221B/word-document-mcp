---
name: word-document-editing
description: 'Read and edit a Word document that is currently open in Word desktop on Windows, through the local word-mcp MCP server (tools list_open_documents, connect_document, disconnect_document, document_outline, read_range, find_text, get_formatting, inspect_document, get_ooxml, document_context, read_paragraphs, document_changes, edit_text, apply_edits, format_text, edit_table, read_tables, set_cell, edit_page_layout, edit_fields, edit_media, edit_links, edit_content_controls, edit_annotations, manage_style, manage_list, insert_ooxml, insert_markdown, replace_section, replace_all, document_images, get_image, page_image, revert_change, save_document, set_document_properties). Use when a task involves changing or inspecting a live Word document: inserting or replacing text, applying or auditing styles, tables, captions, headers, footers, page setup, fields, tables of contents, images, comments, tracked changes, or content controls in an open .docx, or when the user refers to word-mcp, "the document I have open", or wants edits to appear in Word right now.'
---

# Editing a live Word document

`word-mcp` edits the document the user has open in Word. It never opens or
saves-as a document, so every operation acts on the live document in memory, and
only the pinned document is reachable.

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
`heading_path`, `occurrence`, or a candidate token. Every read returns a token
per location, and the server holds the resolved Word range behind it, so an edit
lands where you read even if the document shifted in between. Every text edit
returns an `at` token for the result, so edits chain without a verification read.
Locations are never guessed: call `find_text` first when in doubt. For a bulk
change, `replace_all` counts every match before writing, refuses more than
`limit` matches and protected content, and reports `verified` afterwards.

Use `apply_edits` for several changes in one call.

## Workflows

**Change existing text.** `read_range` for the token, then `edit_text` with that
token. Actions are `insert` (with `position` of `start`, `end`, or `replace`),
`replace`, and `delete`. Prefer `replace` over delete then insert.

**Write Markdown.** `insert_markdown` renders CommonMark (headings, paragraphs,
nested lists, code fences, `Caption:` paragraphs, tables, links, images) using
the document's house styles, then reports `order_verified`, `tables_verified`,
`images_inserted`, and `undo_grouped` from what Word actually holds. Placement is
`before`/`after` a target, `section_end` with `heading`/`heading_path`, or
`cursor`; a non-empty cursor selection needs `confirm=true`. Image titles such as
`"7.5 cm"` set the width; everything else uses points. `replace_section` rewrites
one heading's body and keeps the heading and section breaks. It refuses images,
comments, tables, or fields without `confirm=true`, refuses a section break even
with confirm, and `replace_heading=true` only works when the Markdown starts with
a heading.

**Add content to a templated document.** `format_mode` decides the formatting.
`inherit` is the default and behaves as if the user typed at that point, direct
formatting included. `style_only` applies the style and clears direct formatting,
which is what you want when the template's style definition should govern.
`explicit` applies exactly the `formatting` dict you pass. Run `get_formatting`
first when it matters whether a paragraph has drifted: it reports
`deviations_from_style`.

**Tables and figures.** `read_tables(table_index=)` returns every table, or one,
as rows of cell text; a merged cell appears once and the position Word will not
address is empty. `set_cell(table_index, row, column, text, expect=)` writes one
cell and reports the previous text; it refuses a merged-away position. For
structure, `edit_table("insert", target={...}, rows=, columns=, values=,
header=, style=, autofit=)` creates one, or use `placement="section_end"` with
`heading=`; the result's `table_index` addresses it even when it is not the last
table. `fill`, `sort`, `width`, `shading`, `alignment`, `bold`, `autofit`, and
`borders` format in place. `delete_table`, `delete_rows`/`delete_columns` (with
`row_end`/`column_end`), and the single-row/column deletes call the removal guard,
so they need `confirm=true` after you have read what they would destroy; a table
with merged cells is refused for row, column, sort, shading, and column-width
actions because Word cannot address every grid position. `edit_table("caption",
...)` and `edit_media("caption", image_index=1, ...)` insert real captions, which
are SEQ fields, so numbers renumber themselves and
`edit_fields("table_of_figures")` can collect them.

**Page furniture.** `edit_page_layout` handles page setup, columns, section
breaks, and headers and footers by `side` and `which`. `header_footer` writes
literal text. Header and footer offsets belong to their own story, so a target
with `container="footer"` stays in the footer. Name a section after a colon,
`container="footer:2"`; a bare name means section 1. `which` is not reachable
from a container, so `container` always means the primary header or footer.

Putting a page number in a footer takes two steps, because inserting a field
replaces the text it was aimed at. Insert the field over a placeholder, then put
the literal text back in front of it:

```
edit_page_layout("header_footer", side="footer", which="primary", text="NN")
res = edit_fields("insert", target={"text": "NN", "container": "footer"}, field="page")
edit_text(res["at"]["token"], "insert", text="Page ", position="start")
```

The footer then reads "Page 1", with the number still a live field.

**Comments and revisions.** `edit_annotations` adds, replies to, and deletes
comments, and toggles track changes. Marking a comment done (`resolve_comment`)
is not available on this Word build. Agent edits are not tracked unless you call
`track_changes` with `mode="on"` first, so do that before a review pass when the
user wants to accept or reject your work.

**Images.** `document_images` lists inline and floating images in one 1-based
index (inline first) with `image_id`, alt text and size; `image_id` survives a
wrap even though `image_index` may change. `get_image` returns the bytes as
base64, `edit_media` inserts/sizes/wraps/captions/alt-texts/replaces by that
index, and `page_image` renders one page as PNG when the `images` extra and the
build support it; otherwise it returns `missing_extra` or
`unsupported_on_this_build`.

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
model has no property for what you need. `save_document` saves the pinned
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
  for ten seconds, so wait for the user rather than looping.
- `word_disconnected` means Word closed. Ask the user to reopen the document, then
  connect again.
- Reads use a structure index when one is already warm. A plain `find_text` never
  builds it: on a cold document a match carries `paragraph_index` and
  `heading_path: null`. Call `document_outline` when you need paths, or pass
  `heading_path` to a search, which builds the index. A normal edit made through a
  tool keeps a warm index; a multi-change `apply_edits` drops it, and the next
  `document_outline` rebuilds it, not the next search. A change made directly in
  Word may need `document_outline(refresh=true)` before the new headings appear.

## Reference

Tool catalogue with parameters, error codes, and recipes for watermarks, tables of
contents, cross-references, numbering, and formatting audits: [REFERENCE.md](REFERENCE.md).
