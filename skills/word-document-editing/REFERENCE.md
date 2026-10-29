# word-mcp reference

Every tool returns JSON. Success is the operation's own payload. Failure is
`{"error": {"code": ..., "message": ..., ...}}`, where the extra keys carry the
useful detail, such as `candidates` on `ambiguous_target`.

## Targeting

A `target` argument is an object with any of these keys:

| Key | Meaning |
|---|---|
| `token` | An anchor from an earlier read. Most precise, and immune to text shifting. |
| `text` | A literal or wildcard pattern. |
| `style` | Restrict matches to a paragraph style. |
| `heading_path` | Restrict matches to one heading, using the `"Overview > Risks"` form. |
| `container` | `body` (default), `header`, or `footer`. Name a section after a colon, as in `footer:2`; a bare name means section 1. Offsets inside a header or footer belong to that story, so targets and edits there stay in it. |
| `wildcards` | Treat `text` as a Word wildcard pattern. |
| `match_case` | Case-sensitive matching. |
| `occurrence` | Pick the nth match instead of failing on ambiguity. |

`heading_path` lists **ancestors only**, nearest last: headings with a smaller
outline level. A heading does not name itself, and a previous sibling at the
same level is not an ancestor. So a match under a level-2 heading reports
`"Top > Sub"`, and a level-1 heading reports `""`.

`find_text` collapses whitespace and folds curly quotes to straight when it
decides whether a candidate `matched`; the Word search itself uses the text as
given. Searches stop at 50 candidates. `limit` bounds the search itself, not just
the returned list: the walk stops once that many matches are collected, and is
dropped only when a `heading_path` filter runs after the search.
`footnote`, `endnote`, and `comment`
containers are accepted by the spec but not implemented in search, which reports
`invalid_argument`.

There is no paragraph-index addressing. Use the tokens from `document_outline`
or `find_text`. A heading's token stays valid across calls until the document
changes, because `document_outline` reuses the same tokens while the structure is
unchanged.

A heading's token covers the heading's text and stops before its paragraph mark.
Deleting through it empties the heading and leaves the paragraph where it is,
rather than eating the break and merging the next paragraph into the heading.

## Connection

| Tool | Parameters | Notes |
|---|---|---|
| `list_open_documents` | none | Name, path, read-only, protected. Every Word instance on the machine is searched, because a machine runs several `WINWORD` processes and the document you see is not always in the one `GetActiveObject` returns. |
| `connect_document` | `path_or_name` | Pins one document. Ambiguous names return `document_ambiguous`. |
| `disconnect_document` | none | Forgets the pin. |

## Inspection

| Tool | Parameters | Returns |
|---|---|---|
| `document_outline` | `depth=9`, `refresh=false` | Headings with tokens, tables with size, sections with page size, images, and `structure_source` (`"vba"` or `"com"`). Structure is cached, so calling it again on an unchanged document is cheap. `refresh=true` rebuilds after a structural change made by hand in Word. When the COM fallback was due to a denied VBA path, `structure_hint` explains how to enable the faster scan. This is the tool that builds the index; a `heading_path`-filtered search can also build it. |
| `read_range` | `target`, `include_formatting=False` | Text, and optionally the formatting block. |
| `get_formatting` | `target` | Paragraph and character style, font and paragraph snapshots, and `deviations_from_style`. |
| `find_text` | `text`, `container`, `heading_path`, `style`, `wildcards`, `match_case`, `limit=20` | Candidates with context. Never fails on ambiguity. When the index is cold, `heading_path` is null; the search does not build it. |
| `inspect_document` | `refresh=false` | Template path, protection, track-changes state, styles, comments, revisions, bookmarks, content controls, properties. Read once per document version and cached, so a repeat call is nearly free; `refresh=true` re-reads it after a change made by hand in Word. |
| `get_ooxml` | `target` | Flat WordprocessingML for the range. |
| `document_images` | none | Inline and floating images in one 1-based index (inline first), with `image_id`, alt text, width and height in points, paragraph, and anchor offset. |
| `get_image` | `image_index=1`, `image_id=""` | The embedded image bytes as base64, with name, MIME type, and byte count. Prefer `image_id`, which survives a wrap. |
| `page_image` | `page=1`, `dpi=96` | One page as base64 PNG. Pages 1-10, 48-200 dpi, 12,000,000-pixel budget. Needs the `images` extra and a build whose clipboard copy Pillow can read; otherwise `missing_extra` or `unsupported_on_this_build`. |
| `read_tables` | `table_index=None` | Every table, or one, as a 2-D cell matrix. See the table detail below for merged and empty cells. |

`deviations_from_style` lists only the properties where direct formatting differs
from the style definition, so an empty dict means the paragraph is
template-conformant.

## Editing

`edit_text` (`target`, `action`, `text`, `position`, `format_mode`, `formatting`, `confirm`)
Actions: `insert`, `replace`, `delete`. The result carries `at`, describing the
**post-edit** range: for `delete` it is the zero-width caret where the text was,
so `at.text` is empty. `at` is best effort: if its context cannot be read, the key
is omitted rather than failing the edit.

`apply_edits` (`edits`, `confirm`)
Applies a list of `edit_text` argument objects in order, in one call. Stops at the
first failure and returns the partial state under the standard error key:
`{"applied": [...], "error": {"code": "batch_stopped", "index": i, "cause": {...}}}`.
Each applied entry carries its own `operation_id`; recover a partial batch with
reverse-order `revert_change` calls. A multi-change batch drops the cached index,
so the next `document_outline` rebuilds it. `at` describes the last applied entry;
a partial batch carries an error and no `at`.

`format_text` (`target`, `action`, `formatting`, `source`, `confirm`)
Actions: `character`, `paragraph`, `clear`, `copy_from` where `source` is another target.
The result carries `at` for the target range.

`manage_style` (`action`, `target`, `name`, `based_on`, `formatting`, `confirm`, `template_path`)
Actions: `list`, `create`, `update`, `delete`, `apply`, `roles`, `copy_from_template`.
`roles` is read-only and returns the styles new content should follow: `heading`
for levels 1-9 (an unused level borrows the nearest level the document uses),
`heading_levels` for the levels actually in use, and `body`, `list_bullet`,
`list_number`, `caption`, `table`, `code`, `quote`. A role with no matching style
in the document falls back to the body style. `copy_from_template` requires
`confirm=true` and `template_path`, and returns `added`, `overwritten`,
`style_count_before`, `style_count_after`, `duplicate_names`, and
`template_styles_known`. Same-name styles are replaced in place, never
duplicated; names are matched case-insensitively.

`manage_list` (`target`, `action`, `list_format`, `level`, `start_at`)
Actions: `apply`, `continue`, `restart`, `set_level`.

`edit_table` (`action`, `target`, `table_index`, `row`, `column`, `rows`, `columns`, `values`, `formatting`, `label`, `title`, `position`, `confirm`, `row_end`, `column_end`, `value`, `shading`, `sort_order`, `width`, `alignment`, `bold`, `autofit`, `borders`, `header`, `style`, `placement`, `heading`, `heading_path`, `expect`)
Actions: `insert`, `add_rows`, `add_columns`, `delete_row`, `delete_column`,
`delete_rows`, `delete_columns`, `merge_cells`, `split_cell`, `format_cell`,
`fill`, `sort`, `width`, `shading`, `alignment`, `bold`, `autofit`, `borders`,
`delete_table`, `style`, `header_row`, `caption`.

`row` and `column` are 1-based. `row_end`/`column_end` make a range; a missing
end means one cell. `fill` writes `value`; `shading` takes `#RRGGBB` (converted
to Word's BGR); `sort` takes `sort_order` `ascending` or `descending` and excludes
the header row; `width` is points, for `column` or the whole table; `alignment` is
`left`, `center`, or `right`; `bold` is required; `autofit` is `content`,
`window`, or `fixed`; `borders` is `none`, `single`, `double`, `dashed`, or
`dotted`. `delete_table`, `delete_row`, `delete_column`, `delete_rows`,
`delete_columns`, and `merge_cells` call the Task 2 removal guard, so content
Word cannot restore needs `confirm=true`; a row or column range includes the
containing table, so the guard reports `tables: 1`. A shape or comment in the
affected range is reported the same way.

`insert` accepts `header=true` for a repeating header row, `style` for a table
style name, `autofit` for the new table, and `placement="section_end"` with
`heading`/`heading_path` instead of a target. It returns `table_index`, which is
the new table's position even when it is not the last table. A target inside a
table is refused rather than nested. Style and autofit are validated before the
table is created.

Every action on a table with merged cells is refused with `merged_positions`
except whole-table formatting, an addressable cell write, and `delete_table`.
Word cannot address every grid position after a merge, and refuses `Sort` and
`Rows(i)` outright on some merges, so the operation does not guess a span.

`read_tables` (`table_index`)
Reads every table, or one, as a 2-D matrix using the same `table_matrix` as
`document_context`. `rows` and `columns` are Word's counts; a merged cell appears
once at Word's origin and the position Word will not address is an empty string.
`merged_positions` names those positions. Empty cells are empty strings; a
multi-paragraph cell keeps its internal `\r`. Returns `tables` (each with
`table`, `rows`, `columns`, `cells`, `merged_positions`) and `count`.

`set_cell` (`table_index`, `row`, `column`, `text`, `expect`)
Writes one cell and returns `previous`, `text`, `merged`, and `merged_positions`.
`expect` refuses a stale cell with `expect_mismatch`. A merged-away position
raises `invalid_argument` rather than guessing a merge origin; writing the merge
origin changes Word's merged cell once and reports the table's
`merged_positions`.

`edit_page_layout` (`action`, `target`, `section`, `orientation`, `points`, `columns`, `side`, `which`, `text`, `different_first_page`, `odd_and_even`)
Actions: `page_setup`, `section_break`, `header_footer`, `flags`.
`points` keys: `top_margin`, `bottom_margin`, `left_margin`, `right_margin`, `page_width`, `page_height`, `header_distance`, `footer_distance`, `gutter`.

`edit_fields` (`action`, `target`, `field`, `toc_options`)
Actions: `insert` (`field` is `page`, `date`, or `sequence`), `update`, `update_all`, `toc`, `table_of_figures`.

`edit_media` (`action`, `target`, `image_index`, `image_id`, `path`, `data`, `width`, `height`, `wrap`, `label`, `title`, `position`, `alt`, `text`, `expect`, `confirm`)
Actions: `insert`, `size`, `wrap`, `caption`, `alt`, `replace`. `wrap` is `inline`, `square`, `tight`, `through`, or `top_bottom`. `image_id` is the stable address from `document_images`; `data` accepts a base64 data URI or raw base64. `replace` keeps the old size unless `width` or `height` is given, and `confirm` guards deletion.

`edit_links` (`action`, `target`, `address`, `sub_address`, `screen_tip`, `display_text`, `name`, `text`)
Actions: `hyperlink`, `bookmark_add`, `bookmark_find`, `footnote`, `endnote`.

`edit_content_controls` (`action`, `target`, `control_index`, `control_type`, `tag`, `title`, `value`, `items`)
Actions: `insert`, `set_value`, `list`. `control_type` is `rich_text`, `text`, `dropdown`, `date`, or `checkbox`.

`edit_annotations` (`action`, `target`, `text`, `comment_index`, `done`, `mode`, `confirm`)
Actions: `add_comment`, `reply_comment`, `resolve_comment`, `delete_comment`, `track_changes` (`mode` is `on`, `off`, or `mine`), `accept_all`, `reject_all`.

`set_document_properties` (`properties`)
Built-in names: `Title`, `Author`, `Subject`, `Category`, `Comments`, `Keywords`, `Company`. Anything else becomes a custom property.

`save_document` (none)
Saves the pinned document. Nothing calls it implicitly, and AutoSave documents save themselves.

`revert_change` (`operation_id`)
Reverts the newest change only. Restores text and formatting, not deleted images, fields, or comments.

`insert_ooxml` (`target`, `ooxml`, `confirm`)
Inserts a WordprocessingML fragment. Flat `w:` markup, not the `pkg:package`
wrapper the Office.js API uses. Prefer the typed tools, and use this for
constructs with no object model.

`insert_markdown` (`target`, `markdown_text`, `placement`, `heading`, `heading_path`, `confirm`)
Renders CommonMark through markdown-it-py, which needs the `authoring` extra; a
missing extra returns `missing_extra`. `placement` is `before`, `after`,
`section_end`, or `cursor`; `before`/`after` need `target`, and `section_end`
needs `heading` or `heading_path`. A non-empty cursor selection is replaced only
with `confirm=true`. Blocks follow the styles `manage_style("roles")` reports,
not the paragraph being replaced. An image title such as `"7.5 cm"` sets its
width; the image tools still use points. The result reports
`inserted_blocks`, `tables_inserted`, `images_inserted`, `start`, `end`,
`order_verified`, `tables_verified`, `styles`, and `undo_grouped`, all read back
from Word. If Word cannot group the undo record, `undo_grouped` is false.

`replace_section` (`heading`, `heading_path`, `markdown_text`, `expect`, `confirm`, `replace_heading`)
Replaces one heading's body in place. `expect` refuses stale text with
`expect_mismatch`. Images, comments, tables, and fields need `confirm=true`, or
the call refuses with `content_loss_refused`. A section break is refused even
with confirm. `replace_heading=true` needs the Markdown to start with a heading
and keeps the heading's level. Returns `section`, `removed`,
`replaced_with_blocks`, `tables_inserted`, `images_inserted`,
`heading_preserved`, `section_breaks_preserved`, `order_verified`,
`tables_verified`, and `undo_grouped`.

## Errors

| Code | What to do |
|---|---|
| `word_not_running` | Ask the user to start Word. |
| `document_not_found` | The pin was lost, or the document was renamed or moved. Reconnect. |
| `document_ambiguous` | Two open documents share the name. Pass a path. |
| `ambiguous_target` | Narrow the target using `candidates`. |
| `target_not_found` | Re-read the document (the text may have changed), or use a valid table, image, comment, or control index. |
| `stale_token` | The anchored range was deleted. Read again for a fresh token. |
| `word_busy` | A dialog or an active edit is blocking Word. Wait for the user. |
| `word_disconnected` | Word closed. Reconnect after it reopens. |
| `protected_document` | Editing restrictions are on. Report them. |
| `read_only_document` | The document opened read-only. Report it. |
| `confirmation_required` | Re-issue with `confirm=true` once the user agrees. |
| `content_loss_refused` | The range holds images, comments, tables, fields, or a section break. Section breaks are never removable. |
| `expect_mismatch` | The range no longer holds `expect`; re-read it before writing. |
| `missing_extra` | Install the named extra, for example `.[authoring]` or `.[images]`. |
| `invalid_argument` | The message names the problem and usually the allowed values. |
| `word_error` | A Word COM failure the server could not classify, or the busy timeout. The message carries Word's error. |

## Recipes

**Watermark.** There is no watermark object model. Target a header range and
`insert_ooxml` a WordArt fragment.

**Page number in a footer.** Write placeholder text with
`edit_page_layout("header_footer", side="footer", which="primary", text="NN")`,
insert the field over it with `edit_fields("insert", target={"text": "NN",
"container": "footer"}, field="page")`, then prepend the surrounding words with
`edit_text` at the returned token, because the field insert consumes the text it
was aimed at. Footer and header offsets are story-relative, so these targets land
in the footer rather than the body.

**Table of contents and table of figures.** `edit_fields("toc", target={...})` at the
insertion point, with `toc_options` keys `upper_heading_level` and
`lower_heading_level`. Collect captions with `edit_fields("table_of_figures",
toc_options={"label": "Figure"})`. Refresh both with `edit_fields("update_all")`.

**Cross-reference.** Captions are SEQ fields. No tool inserts a reference (REF)
field — `edit_fields` insert supports only `page`, `date`, and `sequence` — so
`get_ooxml` an existing reference and re-insert its markup with `insert_ooxml`.
Caption numbering that follows the document scheme renumbers itself.

**Numbering a list.** `manage_list("apply", list_format="number")` then
`manage_list("restart", start_at=3, level=1)`. The returned `restarted_at` is the
value Word actually used, which is worth checking rather than assuming. `restart`
sets `StartAt` on the shared number gallery template, which lasts for the session.

**Formatting audit.** `inspect_document` for the style inventory, then
`get_formatting` per paragraph and read `deviations_from_style`. Clear the drift
with `format_text(action="clear")`, or re-apply the style with
`manage_style("apply", name=...)`.

**Insert text that matches the template.** Find the paragraph you are extending,
then `edit_text(..., action="insert", position="end", format_mode="style_only")`. The
operation result reports the resulting style, so confirm it is the one you wanted.
