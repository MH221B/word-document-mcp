---
name: word-document-editing
description: 'Read and edit Word documents through the local word-mcp MCP server (tools list_open_documents, connect_document, disconnect_document, document_outline, read_range, get_formatting, find_text, inspect_document, get_ooxml, edit_text, format_text, apply_edits, replace_all, revert_change, save_document, set_document_properties, manage_style, manage_list, edit_table, edit_page_layout, edit_fields, edit_media, edit_links, edit_content_controls, edit_annotations, insert_ooxml, document_context, read_paragraphs, document_changes, document_images, get_image, page_image, insert_markdown, replace_section, read_tables, set_cell, document_comments, document_revisions, document_layout, create_document, open_document, activate_document, close_document, save_document_as, export_pdf, document_status, set_autosave, get_selection, navigate_selection, batch_edit, undo_document, redo_document). Use for inspecting or changing a live Word document, including text, styles, tables, media, page layout, fields, comments, revisions and document lifecycle.'
---

# Editing a live Word document

`word-mcp` edits a live, pinned Word document. It creates, opens, closes, saves,
or exports only when asked. Word's AutoSave can persist edits immediately.

## Start and target

```
list_open_documents()
connect_document("report.docx")
document_outline()
find_text("Total riders", limit=5)
edit_text({"text": "Total riders"}, "replace", text="Total riders: 9")
```

Use `create_document` or `open_document` when the user asks for a new or closed
file. `activate_document` switches the active pin; `disconnect_document` forgets
it. Opening does not close other documents.

Read before editing when you need context or formatting. Prefer a token from
`read_range` or `find_text`; otherwise use text and narrow an `ambiguous_target`
with `heading_path`, `container`, `occurrence`, or a candidate token. Tokens can
survive shifts elsewhere, but `stale_token` requires a fresh read. Pass `expect`
with the text last read to guard against changes. `edit_text` may return an `at`
token for the result. Use `apply_edits` for multiple text edits, or `replace_all`
for a bounded bulk replacement and check `verified` and `residual_matches`.

## Workflows

- Read with `document_context`, using `next_cursor` while `truncated` is true.
  `max_chars` bounds the text window, not metadata or the whole response.
  `document_changes` compares paragraph text against the last context or changes
  read; `read_paragraphs` reads a 1-based range.
- Use `get_formatting` and `inspect_document` to audit formatting. `format_text`
  changes it; `manage_style` and `manage_list` manage styles and lists. For
  inserted text, `format_mode="style_only"` clears direct formatting, while the
  default `inherit` keeps Word's formatting. `explicit` requires `formatting`.
- Use `insert_markdown` for styled content and `replace_section` for a heading's
  body. For duplicate headings, pass `heading_token` from `document_outline`.
  Cursor insertion requires the pinned document to be active. Resolve relative
  image paths before calling. Check the returned verification and undo fields.
- Use `read_tables` before `set_cell` or `edit_table`. Merged-away positions are
  refused; cell replacement can remove nested content. Use `document_images`,
  `get_image`, and `edit_media` for pictures. Prefer `image_id` across wrap
  changes. `page_image` needs the images extra and clears the desktop clipboard.
- Use `document_layout` and `edit_page_layout` for page setup, headers, footers,
  and page numbers. Header/footer writes replace the whole story. A story linked
  to the previous section is refused; edit the owning section or unlink it in Word.
  Use `edit_fields` for fields and tables of contents or figures, `edit_links` for
  hyperlinks, bookmarks and notes, and `edit_content_controls` for controls.
- Use `document_comments`, `document_revisions`, and `edit_annotations` for
  reviews. Check tracking before a review pass and enable it with
  `edit_annotations("track_changes", mode="on")` if needed. Comment replies and
  resolution depend on the Word build.
- `set_document_properties` changes metadata. `get_ooxml` reads markup;
  `insert_ooxml` accepts WordprocessingML only and may be unsupported by Word.
  Prefer typed tools where available.
- `document_status` reports save and AutoSave state; `set_autosave` requires
  confirmation. Use `save_document`, `save_document_as`, `export_pdf`, or
  `close_document` only as requested. `get_selection` and `navigate_selection`
  require the pinned document to be active.

## Safety

- Ask the user before `confirm=true`. Large edits, accepting or rejecting all
  revisions, and some content-removing writes require confirmation. A section
  break is refused even with confirmation. If the removal check cannot inspect
  the content, it refuses the write.
- `batch_edit` and `apply_edits` are not atomic: earlier edits may remain after a
  failure. Inspect the result and document before retrying. A timed-out write may
  still finish; inspect Word first.
- `revert_change` undoes only the newest recorded change and cannot restore
  deleted images, fields, or comments. `undo_document` and `redo_document` use
  Word's shared history, including user actions, and clear local anchors.
- Report `read_only_document` or `protected_document`. For `word_busy`, wait for
  the user to finish editing or close the dialog; the same token can be retried.
  For `word_disconnected`, reconnect after Word reopens.
- Changes made directly in Word can leave cached results stale. Use
  `document_outline(refresh=true)` or `inspect_document(refresh=true)` when needed.

See [REFERENCE.md](REFERENCE.md) for parameters, errors, limits, and recipes.
