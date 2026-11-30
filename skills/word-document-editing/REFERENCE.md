# word-mcp reference

The tool handlers return JSON. Success is the operation's own payload. Failure is
`{"error": {"code": ..., "message": ..., ...}}`, where the extra keys carry the
useful detail, such as `candidates` on `ambiguous_target`. MCP argument validation
can reject a call before the handler runs, producing a framework error instead.

## Targeting

A `target` argument is an object with any of these keys:

| Key | Meaning |
|---|---|
| `token` | An anchor from an earlier read. It can survive shifts elsewhere, but becomes stale if its text changes or its range disappears. |
| `text` | A literal or wildcard pattern. |
| `style` | Restrict matches to a paragraph style. |
| `heading_path` | Restrict matches to one heading, using the `"Overview > Risks"` form. |
| `container` | `body` (default), `header`, or `footer`. Name a section after a colon, as in `footer:2`; a bare name means section 1. Offsets inside a header or footer belong to that story, so targets and edits there stay in it. |
| `wildcards` | Treat `text` as a Word wildcard pattern. |
| `match_case` | Case-sensitive matching. |
| `whole_word` | Require whole-word matches in `find_text`. |
| `occurrence` | Pick the nth match instead of failing on ambiguity. |

`heading_path` lists **ancestors only**, nearest last: headings with a smaller
outline level. A heading does not name itself, and a previous sibling at the
same level is not an ancestor. So a match under a level-2 heading reports
`"Top > Sub"`, and a level-1 heading reports `""`.

`find_text` collapses whitespace and folds curly quotes to straight when it
decides whether a candidate `matched`; the Word search itself uses the text as
given, and `match_case` also makes the `matched` check case-sensitive. `limit` is
an integer from 1 to 50, and the tool schema publishes those bounds; a value
outside them is rejected by the tool schema before the tool body runs, so the
caller sees the framework's validation error, not this server's JSON error shape
(the same bounds are re-checked in code and would be `invalid_argument`).
Searches stop at 50 candidates in any case. `limit` bounds the search itself,
not just the returned list: the walk stops once that many matches are collected,
and is dropped only when a `heading_path` filter runs after the search.
`whole_word` asks Word for whole-word matches.
Find results include `paragraph` in 1-based Word numbering alongside the legacy
zero-based `paragraph_index`.
`footnote`, `endnote`, and `comment`
containers are accepted by the spec but not implemented in search, which reports
`invalid_argument`.

There is no paragraph-index addressing. Use the tokens from `document_outline`
or `find_text`. `document_outline` reuses heading tokens while the structure is
unchanged. A token may also survive unrelated changes.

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
| `find_text` | `text`, `container`, `heading_path`, `style`, `wildcards`, `match_case`, `limit=20` (1-50), `whole_word=false` | Candidates with context. Never fails on ambiguity. When the index is cold, `heading_path` is null; the search does not build it. |
| `inspect_document` | `refresh=false` | Template path, protection, track-changes state, styles, comments, revisions, bookmarks, content controls, properties. Read once per document version and cached, so a repeat call is nearly free; `refresh=true` re-reads it after a change made by hand in Word. |
| `get_ooxml` | `target` | Flat WordprocessingML for the range. |
| `document_context` | `mode="markdown"` or `mode="text"`, `max_chars=60000`, `cursor=0`, `include_tables=true`, `include_images=true` | Paragraph-numbered Markdown or plain text. `max_chars` bounds only the text window, not the total response: paragraph numbers, tables, headers and other metadata are additional and can be large. `next_cursor` and `truncated` continue the text. Reading it also sets the change baseline. |
| `read_paragraphs` | `start=1`, `end=None`, `with_styles=false`, `in_tables=false` | A 1-based paragraph range in Word's own body numbering, with `text`, `in_table`, and optional `style`; table paragraphs are skipped unless `in_tables=true`. |
| `document_changes` | none | Paragraph text and count changes since the last `document_context` or `document_changes` read, with before/after ranges. The first read establishes a baseline and reports nothing; formatting-only changes are invisible. |
| `document_images` | none | Pictures in one 1-based index (inline first), with `image_id`, alt text, width and height in points, paragraph, anchor offset, and `readable`. Returns `inline`, `floating`, `unreadable`, and `other_shapes` counts: text boxes, lines, groups, and OLE objects are not images and are not numbered. |
| `get_image` | `image_index=1`, `image_id=""` | The embedded image bytes as base64, with name, MIME type, and byte count; source bytes are limited to 8,000,000. Prefer `image_id`, which survives a wrap. An unreadable picture returns `unsupported_on_this_build` rather than empty bytes. |
| `page_image` | `page=1`, `dpi=96` | One page as base64 PNG. Pages 1-10, 48-200 dpi, 12,000,000-pixel budget, and never past the document's page count. Needs the `images` extra and a build whose clipboard copy Pillow can read; otherwise `missing_extra` or `unsupported_on_this_build`. The clipboard is emptied before and after the copy, and the result reports `selection_restored` and `view_restored`. |
| `read_tables` | `table_index=None` | Every table, or one, as a 2-D cell matrix on the visual grid. See the table detail below for merged cells, `grid_source`, and `word_unaddressable`. |

`deviations_from_style` lists only the properties where direct formatting differs
from the style definition, so an empty dict means the paragraph is
template-conformant.

The structure index and the inventory are caches of the same document revision.
The inventory carries a cheap revision signature: body length, comment, bookmark,
revision and content-control counts, track-changes state, and protection.
`inspect_document` re-reads a cached inventory whose signature no longer matches,
so a hand edit or a non-body change is seen without `refresh`. An index rebuild
drops only an inventory with a different signature: a cold build with a matching
signature keeps it, while a stale one is re-read. Title, Author, and the attached
template are outside the signature; a hand change to only those needs
`refresh=true`. A body edit that preserves every scalar in the signature is
invisible.

## Editing

`edit_text` (`target`, `action`, `text`, `position`, `format_mode`, `formatting`, `confirm`, `expect`)
Actions: `insert`, `replace`, `delete`. `format_mode="explicit"` needs a
`formatting` dict; otherwise the call is refused before anything is written.
The result carries `at`, describing the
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
Unknown formatting keys are refused before any formatting or history entry is
written. The result carries `at` for the target range.

`replace_all` (`pattern`, `replacement`, `container`, `match_case`, `whole_word`, `wildcards`, `expect_matches`, `confirm`, `limit=100`)
Counts and inspects every match before one Word ReplaceAll. `matched` is the
pre-replacement count, `residual_matches` is the count afterwards, and `replaced`
is the observed fall (`matched - residual_matches`). Word does not report how many
replacements it made, so `replaced` is evidence, not Word's own tally;
`verified=true` requires zero residual matches. `limit` must be 1–200; a search
over that limit is refused. `expect_matches` guards the pre-count and protected
content requires confirmation; Word's native replacement preserves destination
formatting by default. Counting passes do not mint anchor tokens.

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

`manage_list` (`target`, `action`, `list_format`, `level`, `start_at`, `confirm`)
Actions: `apply`, `continue`, `restart`, `set_level`.

`edit_table` (`action`, `target`, `table_index`, `row`, `column`, `rows`, `columns`, `values`, `formatting`, `label`, `title`, `position`, `confirm`, `row_end`, `column_end`, `value`, `shading`, `sort_order`, `width`, `alignment`, `bold`, `autofit`, `borders`, `header`, `style`, `placement`, `heading`, `heading_path`, `expect`)
Actions: `insert`, `add_rows`, `add_columns`, `delete_row`, `delete_column`,
`delete_rows`, `delete_columns`, `merge_cells`, `split_cell`, `format_cell`,
`fill`, `sort`, `width`, `shading`, `alignment`, `bold`, `autofit`, `borders`,
`delete_table`, `style`, `header_row`, `caption`.

`row` and `column` are 1-based grid positions. `row_end`/`column_end` make a
range; a missing end means one cell. `fill` writes `value`; `shading` takes
`#RRGGBB` (converted to Word's BGR); `sort` takes `sort_order` `ascending` or
`descending` and excludes the header row; `width` is points, for `column` or the
whole table; `alignment` is `left`, `center`, or `right`; `bold` is required;
`autofit` is `content`, `window`, or `fixed`; `borders` is `none`, `single`,
`double`, `dashed`, or `dotted`. `fill` and `set_cell` return `actual` and
`written`, so a write Word silently reflowed is visible rather than assumed.
Replacing a cell's text deletes an image, comment, field, or nested table it
holds, so `fill` and `set_cell` refuse that with `content_loss_refused` until
`confirm=true` and report what was removed. The table that contains the cell is
not counted; a cell write does not delete it.
`delete_table`, `delete_row`, `delete_column`, `delete_rows`, `delete_columns`,
and `merge_cells` call the removal guard, so content Word cannot restore
needs `confirm=true`; a row or column range includes the containing table, so the
guard reports `tables: 1`. A shape or comment in the affected range is reported
the same way.

`insert` accepts `header=true` for a repeating header row, `style` for a table
style name, `autofit` for the new table, and `placement="section_end"` with
`heading`/`heading_path` instead of a target. `values` must fit the table:
more rows or cells than `rows`/`columns` is refused rather than truncated.
The table lands after the target's paragraph and the target text is kept:
`expect` checks that text before anything is written, and a target inside a
table is refused rather than nested. A target in a header, footer, note, or text
box is refused too, because those offsets are story-relative; use the body.
`expect` needs a target, so
`placement="section_end"` refuses it. Returns `table_index`, which is the new
table's position even when it is not the last table, plus `rows`/`columns` as
Word actually created them and `values_written`. Style and autofit are
validated before the table is created.

Cell addressing follows the visual grid. A single-cell `fill`, `format_cell`,
`merge_cells`, or `split_cell` on a merged table addresses the grid position the
document shows; a merged-away position is refused with
`merged_positions`/`word_unaddressable` rather than written to a neighbour.
Structural actions that Word cannot perform safely across a merge (`delete_row`,
`delete_column`, `delete_rows`, `delete_columns`, `sort`, and per-column
`width`) refuse the whole table. `shading` resolves every cell in the span
before writing any, so a merged-away position cannot leave the span half-shaded.

`read_tables` (`table_index`)
Reads every table, or one, as a 2-D matrix on the visual grid, the same
`table_grid` that `document_context` and cell writes use. `rows` and `columns`
are the grid's dimensions. A merged cell fills its origin and the columns it
covers are empty strings; `merged_positions` names those positions.
`grid_source` is `ooxml_grid_spans` when Word's OOXML supplied the spans, or
`cell_addresses` when it did not and the matrix is Word's compressed cell
addresses. `word_unaddressable` names visual positions whose compressed address
Word refuses because an earlier merge shifted it. Empty cells are empty strings;
a multi-paragraph cell keeps its internal `\r`. Returns `tables` (each with
`table`, `rows`, `columns`, `cells`, `merged_positions`, `word_unaddressable`,
`grid_source`, and a `note`) and `count`.

`set_cell` (`table_index`, `row`, `column`, `text`, `expect`, `confirm`)
Writes one cell at its visual grid position and returns `previous`, `text`,
`actual`, `written`, `removed`, `merged`, and `merged_positions`. `expect`
refuses a stale cell with `expect_mismatch`. Content a text revert cannot
restore (an image, comment, field, or nested table) needs `confirm=true`; the
containing table is not counted. A merged-away position raises
`invalid_argument` rather than guessing a merge origin; writing the merge origin
changes Word's merged cell once.

`document_layout` reads page setup, flags and header/footer stories for all sections. `document_comments` lists comment threads; `document_revisions` lists tracked revisions and tracking state.

`edit_page_layout` (`action`, `target`, `section`, `orientation`, `points`, `columns`, `side`, `which`, `text`, `different_first_page`, `odd_and_even`, `confirm`, `expect`, `prefix`, `suffix`, `alignment`)
Actions: `page_setup`, `section_break`, `header_footer`, `flags`, `page_numbers`. Section 0 selects all sections except for section breaks. `page_numbers` replaces the chosen story with a PAGE field and optional prefix and suffix; the same linked-story, expect and content-loss guards apply.
`points` keys: `top_margin`, `bottom_margin`, `left_margin`, `right_margin`, `page_width`, `page_height`, `header_distance`, `footer_distance`, `gutter`.
`header_footer` replaces the whole header or footer story. A picture, field, or table in it is destroyed by that write and cannot be restored by `revert_change`, so it is refused with `content_loss_refused` unless `confirm=true`; the result's `removed` reports what the confirmed write deleted. `expect` refuses a stale story before writing. A story linked to the previous section is refused with `linked_story_refused` even with `confirm=true`, because it is the earlier section's shared story; `section`, `previous_section`, `side`, `which`, `linked_to_previous`, and `unchanged` describe that state. A direct write returns `linked_to_previous: false`. Word cannot store comments in a header or footer story, so `removed.comments` is 0 there.

`edit_fields` (`action`, `target`, `field`, `toc_options`)
Actions: `insert` (`field` is `page`, `date`, or `sequence`), `update`, `update_all`, `toc`, `table_of_figures`.
`update_all` also updates tables of contents and figures and reports their counts.

`edit_media` (`action`, `target`, `image_index`, `image_id`, `path`, `data`, `width`, `height`, `wrap`, `label`, `title`, `position`, `alt`, `text`, `expect`, `confirm`)
Actions: `insert`, `size`, `wrap`, `caption`, `alt`, `replace`. `wrap` is `inline`, `square`, `tight`, `through`, or `top_bottom`. `image_id` is the stable address from `document_images`; `data` accepts a base64 data URI or raw base64, and `path` accepts a local file or an `https://` URL. Base64 and remote input is written to a temporary file that is removed when the call ends, including on failure. `alt` (or `text`) sets the alternative text. `insert` anchors the picture at the end of the target's paragraph, so the target text is never replaced, and it accepts only a main-body target: a header, footer, note, or text box is refused because its offsets are story-relative. `expect` still refuses a stale target with `expect_mismatch`. `replace` keeps the old size unless `width` or `height` is given, and `confirm` guards its deletion of the old image.

`edit_links` (`action`, `target`, `address`, `sub_address`, `screen_tip`, `display_text`, `name`, `text`)
Actions: `hyperlink`, `bookmark_add`, `bookmark_find`, `footnote`, `endnote`.
For `footnote` and `endnote`, `text` is the note body and the reference mark is automatic. Both note collections use Word's `Add(Range, Reference, Text)` order, so the body text is passed third with an empty `Reference`.

`edit_content_controls` (`action`, `target`, `control_index`, `control_type`, `tag`, `title`, `value`, `items`)
Actions: `insert`, `set_value`, `list`. `control_type` is `rich_text`, `text`, `dropdown`, `date`, or `checkbox`. `list` reflects the live control set, so a control added by hand is not served from a stale cache; a hand change to a control's tag or title alone needs `inspect_document(refresh=true)`.

`edit_annotations` (`action`, `target`, `text`, `comment_index`, `done`, `mode`, `confirm`, `reply_index`)
Actions: `add_comment`, `reply_comment`, `edit_comment`, `resolve_comment`, `delete_comment`, `track_changes` (`mode` is `on`, `off`, or `mine`), `accept_all`, `reject_all`. `reply_index=0` selects the root; positive values select a reply. Reply and resolution support depends on the Word build and can return `unsupported_on_this_build`.

`set_document_properties` (`properties`)
Built-in names: `Title`, `Author`, `Subject`, `Category`, `Comments`, `Keywords`, `Company`. Anything else becomes a custom property.

`save_document` (none)
Saves the pinned document. Nothing calls it implicitly, and AutoSave documents save themselves.

`create_document(path="", template="", confirm=false)`, `open_document(path, activate=true)`,
`activate_document(path_or_name)`, `close_document(save=false, confirm=false)`: explicit
lifecycle operations. Open never closes another document. Closing unsaved changes
without saving requires confirmation; untitled documents must first be saved with
`save_document_as`. Pin changes clear anchors, history and the context baseline.

`save_document_as(path, confirm=false)` saves under a new identity and clears those
stores. `export_pdf(path, confirm=false)` exports the entire document without
saving it or changing the pin. Existing destinations require confirmation; paths
already open in Word are refused even with confirmation.

`document_status()` reports saved and AutoSave state; AutoSave can be null where
Word does not expose it. `set_autosave(enabled, confirm=false)` requires confirmation;
when enabled, subsequent edits may persist immediately.

`get_selection()` and `navigate_selection(action="move", unit="paragraph", count=1,
page=1, bookmark="", extend=false)` operate only when the pinned document is
active. `move` supports character, word, sentence, paragraph, line and story;
`go_to` supports page, line, section and bookmark.

`batch_edit(calls)` takes 1–25 entries of the form
`{"tool": "find_text", "arguments": {"text": "example"}}`. Names and argument
schemas are validated before any call runs. It runs only whitelisted tools,
never nested batches, lifecycle or Word-history tools. It stops at the first
failure, reports the completed prefix and does not roll it back. A failed call
may itself have partially written; inspect its error and reread before retrying.
If the overall worker deadline expires while the batch is running, the result is
unknown and the worker may continue; reread before writing again.

`undo_document(steps=1)` and `redo_document(steps=1)` perform at most 20
individual steps on Word's shared history, which can include user actions.
Results report the number Word confirmed, the requested count and whether it
stopped early. These tools are distinct from `revert_change` and clear anchors,
local history, cached structures and the changes baseline, including after an
uncertain Word failure.

`revert_change` (`operation_id`)
Reverts the newest change only. Restores text and formatting, not deleted images, fields, or comments.

`insert_ooxml` (`target`, `ooxml`, `confirm`, `expect`)
Inserts a WordprocessingML fragment. Flat `w:` markup, not the `pkg:package`
wrapper the Office.js API uses; a top-level `<w:body>` wrapper is removed before
Word sees it, and `body_wrapper_removed` says whether that happened. The emitted
fragment declares every namespace it uses: a bare `<w:p>` is completed with
`xmlns:w`, and a `<w:body>` wrapper's declarations are carried onto its
children, because Word's fragment parser inherits nothing. A prefix the tool
cannot bind is named in an `invalid_argument` (for example `prefix: "v"`) before
Word is called. The fragment is parsed before anything is written, so truncated
or non-Wordprocessing markup is `invalid_argument` and leaves the document
untouched. This tool takes WordprocessingML only: `Range.InsertXML` also accepts
custom XML (Microsoft documents its argument as "any valid custom XML"), but that
format is outside this tool's contract and is refused as `invalid_argument`
before Word is called. `InsertXML` can replace the target, so `expect` refuses a
target whose text changed, and a fragment that would remove images, comments,
tables, or fields needs `confirm=true`; a section break is refused outright. The
result reports `inserted` (the characters of prepared markup Word received),
`changed`, `before_characters`, `after_characters`, and
`replaced_characters` read from Word, plus `removal`. The installed Word 16.0
build refuses WordprocessingML fragments with "XML markup cannot be inserted in
the specified location" while accepting documented custom XML; that
format-specific refusal returns `unsupported_on_this_build` and says whether the
target text changed. A busy, disconnected, or protected Word keeps its own
`word_busy`, `word_disconnected`, or `protected_document` code instead of being
relabelled. When the refusal changed nothing, the change baseline is not
advanced, so the caller's next read still reports its own unseen edit. Prefer
the typed tools; use this for constructs with no object model.

`insert_markdown` (`target`, `markdown_text`, `placement`, `heading`, `heading_path`, `confirm`)
Renders CommonMark through markdown-it-py, which needs the `authoring` extra; a
missing extra returns `missing_extra`. `placement` is `before`, `after`,
`section_end`, or `cursor`; `before`/`after` need `target`, and `section_end`
needs `heading` or `heading_path`. `before`/`after` write only in the main body
story, so a header or footer target is refused; `cursor` also refuses a
selection outside the main body or inside a table cell, and a
non-empty cursor selection is replaced only with `confirm=true`. The Markdown is
capped at 200 blocks. Blocks follow
the styles `manage_style("roles")` reports, not the paragraph being replaced. An
image title such as `"7.5 cm"` sets its width; the image tools still use points.
Every image source is resolved before the first write (base64 and HTTPS through
a temporary file removed afterwards), and each picture's marker is unique to the
render and searched for only inside the inserted range. The result reports
`inserted_blocks`, `tables_inserted`, `images_inserted`, `start`, `end`,
`order_verified`, `tables_verified`, `styles`, and `undo_grouped`, all read back
from Word. `expected_blocks`/`actual_blocks` list the first `blocks_listed` (20)
blocks, and `blocks_truncated` says whether there were more. If Word cannot group
the undo record, `undo_grouped` is false.

`replace_section` (`heading`, `heading_path`, `heading_token`, `markdown_text`, `expect`, `confirm`, `replace_heading`)
Replaces one heading's body in place. `expect` refuses stale text with
`expect_mismatch`. Images, comments, tables, and fields need `confirm=true`, or
the call refuses with `content_loss_refused`. A section break is refused even
with confirm. `replace_heading=true` needs the Markdown to start with a heading
and keeps the heading's level. Replacement Markdown is capped at 200 blocks. A
`heading_token` from `document_outline` identifies the exact heading when text
matches more than one heading; an empty `heading_path` does not disambiguate it.
Remove the Markdown's top-level heading if the existing Word heading should stay.
Resolve relative image paths against the Markdown file before calling the tool.
Word operations have a 60-second deadline; a timed-out write may still finish on
the COM worker, so inspect the document before attempting it again. A
body that holds a table is written after the old body and the old body is then
removed, so a failed write cannot leave the section empty; the payload reports
`heading_text`, `heading_preserved`, `heading_replaced`,
`section_breaks_preserved`, `order_verified`, `tables_verified`,
`blocks_listed`, `blocks_truncated`, `section`, `removed`,
`replaced_with_blocks`, `tables_inserted`, `images_inserted`, and
`undo_grouped`.

## Errors

| Code | What to do |
|---|---|
| `word_not_running` | Ask the user to start Word. |
| `document_not_found` | The pin was lost, or the document was renamed or moved. Reconnect. |
| `document_ambiguous` | Two open documents share the name. Pass a path. |
| `ambiguous_target` | Narrow the target using `candidates`. |
| `target_not_found` | Re-read the document (the text may have changed), or use a valid table, image, comment, or control index. |
| `stale_token` | The anchored text changed or the range disappeared. Read again for a fresh token. A `word_busy` failure does not make a token stale. |
| `word_busy` | A dialog or an active edit is blocking Word. Wait for the user, then retry; existing tokens remain valid. |
| `word_disconnected` | Word closed. Reconnect after it reopens. |
| `protected_document` | Editing restrictions are on. Report them. |
| `read_only_document` | The document opened read-only. Report it. |
| `confirmation_required` | Re-issue with `confirm=true` once the user agrees. |
| `content_loss_refused` | The range holds images, comments, tables, fields, or a section break. Section breaks are never removable. The guard fails closed: if Word cannot report one of those collections, the removal is refused rather than assumed empty. |
| `expect_mismatch` | The range no longer holds `expect`; re-read it before writing. |
| `missing_extra` | Install the named extra, for example `.[authoring]` or `.[images]`. |
| `invalid_argument` | The message names the problem and usually the allowed values. `partial: true` means part of the document was already changed before the refusal: reread it, then undo the group if needed. |
| `word_error` | A Word COM failure the server could not classify, or the busy timeout. The message carries Word's error. |

## Recipes

**Watermark.** There is no watermark object model, and this Word 16.0 build
refuses every WordprocessingML fragment `insert_ooxml` sends, so the tool cannot
author one. Do not target a header with a WordArt fragment: it returns
`unsupported_on_this_build` and inserts nothing. Create the watermark in Word
(Design > Watermark) and read the header markup back with `get_ooxml` if you
need to inspect it.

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
target={...}, toc_options={"label": "Figure"})`. Refresh both with
`edit_fields("update_all")`.

**Cross-reference.** Captions are SEQ fields. `edit_fields` supports only `page`,
`date`, and `sequence` inserts, not REF fields. You can inspect an existing
reference with `get_ooxml` and try its markup with `insert_ooxml`, but the Word
build described above refuses WordprocessingML fragments. Caption numbering that
follows the document scheme renumbers itself.

**Numbering a list.** Select a target, then call
`manage_list(target={...}, action="apply", list_format="number")` and
`manage_list(target={...}, action="restart", start_at=3, level=1)`. The returned `restarted_at` is the
value Word actually used, which is worth checking rather than assuming. `restart`
sets `StartAt` on the shared number gallery template, which lasts for the session.

**Formatting audit.** `inspect_document` for the style inventory, then
`get_formatting` per paragraph and read `deviations_from_style`. Clear the drift
with `format_text(target={...}, action="clear")`, or re-apply the style with
`manage_style("apply", target={...}, name=...)`.

**Insert text that matches the template.** Find the paragraph you are extending,
then `edit_text(..., action="insert", position="end", format_mode="style_only")`. The
operation result reports the resulting style, so confirm it is the one you wanted.
