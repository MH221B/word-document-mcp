# word-mcp

An MCP server that reads and edits the document you have open in Word desktop on
Windows.

It attaches to a pinned document, and can explicitly create, open, close, save as,
or export a document when requested. Opening never closes an existing document.
Edits appear in Word as they are made; Word's AutoSave can persist them immediately
when enabled. The server otherwise saves only on an explicit call.

## Setup

    uv venv
    uv pip install -e ".[dev]"

For Markdown authoring and page rendering, install the optional extras:

    uv pip install -e ".[authoring,images]"

Word must run in the same user session as the server. Connect to an open document
or explicitly create or open one.

## Register with an MCP client

OpenCode reads `mcp` entries from its config. The global config is at
`~/.config/opencode/opencode.jsonc`. A project can also carry one.

Replace the placeholder with the path to this checkout, in the form your machine
uses (`D:/word-document-mcp`, `/home/you/word-document-mcp`). Forward slashes work
everywhere.

    {
      "mcp": {
        "word": {
          "type": "local",
          "command": ["uv", "run", "--directory", "<path to this checkout>", "word-mcp"],
          "enabled": true
        }
      }
    }

`uv run` creates the environment when it is missing, and resolves dependencies at
launch. To skip that work on every start, point at the environment interpreter
directly. Use `<path to this checkout>/.venv/Scripts/python.exe` on Windows, and
`<path to this checkout>/.venv/bin/python` on macOS and Linux.

    "command": ["<path to this checkout>/.venv/Scripts/python.exe", "-m", "word_mcp"]

## How a session runs

`connect_document` pins one open document. Document operations use that pin;
explicit lifecycle operations can change it, and `list_open_documents` lists
open documents.

```text
connect_document        pin one open document
  document_outline      headings, tables, sections, images, and a token for each
  inspect_document      styles, comments, revisions, bookmarks, content controls,
                        properties
  find_text             search for text, and get candidate tokens
  read_range            read a target, optionally with its formatting
  document_context      paragraph-numbered text with a bounded body and continuation
  read_paragraphs       one 1-based paragraph range, optionally with styles
  document_changes      paragraph changes since the last context read
  document_comments     comment threads and replies
  document_revisions    tracked revisions and tracking status
  document_layout       page setup and header/footer stories for each section
  document_status       save, AutoSave and revision state of the pinned document
  create_document / open_document / activate_document / close_document
                        explicit lifecycle and pin management
  save_document_as      save under a new identity, clearing anchors and history
  export_pdf            export the whole document without saving it
  get_selection / navigate_selection
                        inspect or move the active pinned document's selection
  set_autosave          change AutoSave with explicit confirmation
  batch_edit            validated, non-atomic calls; stop on first failure
  undo_document / redo_document
                        bounded Word shared history; clears local anchors
  read_tables           every table, or one, as a 2-D cell matrix
  get_formatting        font and paragraph values, and deviations_from_style
  set_cell              write one table cell, guarded by `expect` and `confirm`
  edit_text             insert, replace, or delete, then report the new range as
                        `at`
  insert_markdown       Markdown at a target, a section end, or the cursor
  replace_section       replace one heading's body, guarded by confirm;
                        heading_token selects an exact heading from the outline
  revert_change         undo the newest change
```

The complete tool registry, grouped by purpose:

- Connection: `list_open_documents`, `connect_document`, `disconnect_document`,
  `create_document`, `open_document`, `activate_document`, `close_document`.
- Inspection: `document_outline`, `read_range`, `get_formatting`, `find_text`,
  `inspect_document`, `get_ooxml`, `document_context`, `read_paragraphs`,
  `document_changes`, `document_images`, `get_image`, `page_image`, `read_tables`,
  `document_comments`, `document_revisions`, `document_layout`, `document_status`,
  `get_selection`.
- Editing: `edit_text`, `format_text`, `apply_edits`, `replace_all`,
  `insert_markdown`, `replace_section`, `edit_table`, `set_cell`, `edit_page_layout`,
  `edit_fields`, `edit_media`, `edit_links`, `edit_content_controls`,
  `edit_annotations`, `manage_style`, `manage_list`, `insert_ooxml`,
  `set_document_properties`, `set_autosave`, `navigate_selection`.
- Persistence and orchestration: `save_document`, `save_document_as`, `export_pdf`,
  `revert_change`, `batch_edit`, `undo_document`, `redo_document`.

`document_context.max_chars` limits its text window, **not the full response**:
tables, paragraph numbers, headers, comments and other metadata are additional.
`page_image` copies through the desktop clipboard and clears it; it does not
preserve the previous clipboard contents.
Local benchmark evidence, when available in this checkout, is in the ignored
`docs/superpowers/reports/2026-10-28-find-parity-benchmark.md`; it does not
establish an accepted dense-search optimization.

A `target` names what to act on. A `token` from an earlier read is the most
precise form, and it stays valid until the document changes. You can also target
by `text`, by `style`, by `heading_path`, or by `occurrence`. Ambiguity is never
guessed. The server returns the candidates instead. A `word_busy` error does not
make a token stale: retry it once Word is free. `stale_token` means the anchored
text changed or the range disappeared.

One pass looks like this.

```text
connect_document("quarterly.docx")                      pin the document
document_outline()                                      a token per heading
find_text("Draft", limit=5)                             candidates, not a guess
edit_text({"text": "Draft"}, "replace", text="Final")    the result carries `at`
revert_change(1)                                        undo it
```

Two caches make a repeat read cheap. `document_outline` builds a structure index,
and `inspect_document` builds an inventory. A plain `find_text` does not build the
index: when it is cold, a match carries `paragraph_index` and a null
`heading_path`. A `heading_path`-filtered search, or `document_outline`, builds it.

```text
both caches kept
  edit_text, in the body or in a header or footer
  apply_edits with a single edit
  edit_page_layout header_footer
  edit_media size or wrap
  manage_list

index kept, inventory re-read
  edit_annotations add_comment or delete_comment
  set_document_properties

both caches re-read
  edit_page_layout page_setup
  apply_edits with two or more edits
  insert_ooxml, insert_markdown, replace_section, edit_table, set_cell,
  edit_fields, manage_style
```

An edit that can describe the span it changed patches the index in place. An edit
that cannot drops the index, and dropping the index drops the inventory with it.
An edit that only changes the inventory keeps the index, and the next
`inspect_document` re-reads the inventory. The inventory records a cheap revision
signature: body length plus comment, bookmark, revision, and content-control
counts, track-changes state, and protection. `inspect_document` re-reads when
that signature changes, so a hand edit or a comment/bookmark/revision/control
change is noticed without `refresh`. Building an index drops the inventory only
when the signature disagrees; a cold build with a matching signature keeps it, so
the outline-then-inspect path does not pay for a second slow read. A hand change
to Title, Author, or the attached template is outside that signature: pass
`refresh=true` to see it. A body edit that keeps every scalar unchanged is still
invisible.

Before a destructive edit, the server counts images, comments, tables, fields,
and section breaks in the target. A section break is refused outright; the rest
need `confirm=true`. If Word cannot report one of those collections, the check
fails closed: the write is refused rather than assumed safe.

A restyle you make by hand in Word is invisible to the index. Pass
`document_outline(refresh=true)` to force a rebuild.

## Tests

    uv run pytest                    # unit tests, no Word needed
    uv run pytest -m integration     # needs Word; uses disposable copies

The live suite starts its own hidden Word instance and each write test opens a
fresh temp copy of `samples/plain.docx`. No open user document and no tracked
sample is edited, and every proxy is created and used on a COM worker rather
than the pytest thread. To rebuild the sample, run
`uv run python samples/make_samples.py`.

## Manual checks

These checks need a person at the keyboard. Nobody has run them here, so each one
states the result to expect.

- A modal dialog is open in Word, for example File > Options, and a tool is
  called. Expected: a `word_busy` error after the 10 second call timeout. The
  server must not hang. Not run, because the dialog blocks the COM server and a
  person must leave it open during the call.
- Word is killed while a tool call is in flight. Expected: a `word_disconnected`
  error, or `word_not_running` on the next reconnect. The pin is not cleared, so
  call `connect_document` when Word is back. Not run, because the Word processes on
  this machine hold unrelated documents, and killing them would risk that work.

## Timings

Measured on a 2,207-paragraph, 2-section, 42-table document.

| Call | First | Repeat |
|---|---|---|
| `document_outline`, VBA scan | 2.5 s | 0.006 s |
| `document_outline`, COM fallback | 11 to 22 s | 0.006 s |
| `inspect_document` | 1.2 s | 0.002 s |
| `find_text`, 1 match | 0.05 s | 0.05 s |
| `find_text`, `limit=20` | 0.7 s | 0.7 s |

A cold `find_text` labels from the live range, so the first call costs the search
alone.

An edit that drops a cache pays for the rebuild on the next `document_outline`.
`find_text` stays live and does not rebuild. That is about 2.7 s for the index and
about 1.1 s for the inventory, paid only when the structure is asked for.

Turn on Trust access to the VBA project object model. It is the difference between
a 2.5 second outline and an 11 second one. Without it the server uses COM, reports
`structure_source: "com"`, and adds a `structure_hint` that says how to enable the
faster scan.

`find_text` costs about 30 ms per match when the index is warm, and 4 to 27 ms for
the live paragraph index when it is cold. It skips the style unless the search
filters by style. The `limit` argument bounds the search itself, so `limit=20`
stops after 20 matches instead of visiting all 47.

The COM fallback walks collections with `IEnumVARIANT.Next(256)`. That halves the
paragraph enumeration, from 0.86 s to 0.44 s on this document.

## Known limitations

Each item below was checked against the sample document.

- Only `body`, `header`, and `footer` containers work. The names `footnote`,
  `endnote`, and `comment` pass target validation, and then every tool rejects them
  with `invalid_argument: Container 'footnote' is not supported yet.`
- `container="footer:2"` names a section. A bare name means section 1. The `which`
  argument is not reachable from a container, so a container always means the
  primary header or footer. `edit_page_layout("header_footer", which="first_page")`
  writes a first-page header that no container can read back.
- `edit_page_layout("header_footer")` replaces the story's whole text. A picture,
  field, or table in that story needs `confirm=true`, and `removed` reports what
  the confirmed write deleted; `expect` refuses a stale story. A header or
  footer linked to the previous section is refused with `linked_story_refused`
  even with `confirm=true`, because the write would land in the earlier
  section's shared story; edit that section directly, or unlink it in Word
  first. A successful write to an unlinked story returns
  `linked_to_previous: false`. Word
  cannot store comments outside the main story, so `removed.comments` is 0 for a
  header or footer.
- `read_tables` places cells on the visual grid: a horizontally merged cell
  fills its first column and leaves the columns it spans empty, and the OOXML
  `gridSpan`/`vMerge` decides where the next cell really sits. `grid_source` is
  `ooxml_grid_spans` when Word supplied those spans, or `cell_addresses` when it
  did not; in that fallback the matrix is Word's compressed cell addresses.
  `merged_positions` are the grid positions a merge covers and
  `word_unaddressable` names visual positions whose compressed address Word
  itself refuses. Row, column, sort, and column-width actions refuse a table
  with a merge Word cannot address, and a merged-away position is refused rather
  than written to a neighbouring cell. `delete_table` and every row or column
  deletion call the removal guard, so they need `confirm=true`; a row or column
  range always includes its containing table, which the guard reports as
  `tables: 1`.
- `document_images` numbers pictures only. Text boxes, lines, groups, and OLE
  objects are counted in `other_shapes` and are not addressable. A picture whose
  properties Word cannot read is still listed, with `readable: false` and an
  `error`, so it neither disappears nor blocks the rest; `get_image` and
  `edit_media` refuse it with `unsupported_on_this_build`.
- Only the newest change reverts, in reverse order, and only a change that reports
  an `operation_id` is recorded. These tools report one: `edit_text`,
  `format_text`, `manage_style("apply")`, `insert_ooxml`, and each entry of
  `apply_edits`. These tools do not, so they cannot be reverted: `edit_table`,
  `edit_page_layout`, `edit_fields`, `manage_list`, `edit_media`, `edit_links`,
  `edit_annotations`, `edit_content_controls`. Revert restores text and formatting.
  It does not restore deleted images, fields, or comments.
- `find_text` accepts `limit` from 1 to 50 and returns at most that many matches.
  The tool schema publishes the same bounds, and a value outside them is an
  `invalid_argument` before any search runs. `whole_word=true` uses Word's own
  whole-word search.
- `insert_ooxml` accepts WordprocessingML only. `Range.InsertXML` also accepts
  custom XML (Microsoft documents its argument as "any valid custom XML"), and
  the documented custom-XML example inserts on this build; `insert_ooxml`
  refuses that form with `invalid_argument` before Word is called. On this Word
  16.0 build a valid WordprocessingML fragment is refused with
  `unsupported_on_this_build` and "XML markup cannot be inserted in the
  specified location", so the refusal is about the format, not `InsertXML` as a
  whole. A busy, disconnected, or protected Word keeps its own typed error
  instead of being relabelled. When that refusal changed no text, the change
  baseline stays put so the caller's next read still reports its own unseen
  edit.
- `resolve_comment` does not work on this Word build. It returns `word_error` with
  Word's message "This command is not available". Adding, replying to, and deleting
  comments all work.
- One document is pinned per session, and only the pinned document is reachable.
  Call `connect_document` to switch.
- `word_property` is not registered. It was skipped in v1, so no tool reads or
  writes a single document property on its own.
