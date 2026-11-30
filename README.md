# word-mcp

An MCP server for reading and editing live Microsoft Word documents. It connects
to one pinned document at a time and can also create, open, save, close, and
export documents when asked.

## Requirements and setup

Use Windows with desktop Word running in the same user session as the server.
You also need Python 3.11 or later and [uv](https://docs.astral.sh/uv/).
From the checkout, run:

```powershell
uv venv
uv pip install -e ".[dev]"
```

For Markdown authoring and page images, install the optional extras:

```powershell
uv pip install -e ".[authoring,images]"
```

## Connect an MCP client

For OpenCode, add the following to `~/.config/opencode/opencode.jsonc` or a
project config. Replace the placeholder with the checkout path, such as
`D:/word-document-mcp`.

```json
{
  "mcp": {
    "word": {
      "type": "local",
      "command": ["uv", "run", "--directory", "<path to this checkout>", "word-mcp"],
      "enabled": true
    }
  }
}
```

The client starts the server over standard input and output. To start it
directly from the checkout, run `uv run word-mcp`. You can also configure the
client to use the installed environment without `uv run`:

```json
"command": ["<path to this checkout>/.venv/Scripts/python.exe", "-m", "word_mcp"]
```

## Basic workflow

Open a document in Word, then use the MCP client to call:

```text
list_open_documents()
connect_document("quarterly.docx")
document_outline()
find_text("Draft", limit=5)
edit_text({"text": "Draft"}, "replace", text="Final")
save_document()
```

The example edit works only if the text identifies one target. If a target is
ambiguous, use `find_text` and narrow it by context or a candidate token. Use
`read_range` to inspect a target, and pass `expect` to an edit when you want to
check that its text has not changed. A stale token requires a fresh read.
`create_document` and `open_document` can instead create or open and pin a
document; opening one does not close the others.

## Safety

Edits appear in Word immediately. The server saves only when asked, but Word's
AutoSave can persist edits immediately. Check `document_status` if save state
matters.

Some destructive edits require `confirm=true`, including edits that would remove
images, comments, tables, or fields. Section breaks are refused. Ask the user
before confirming. Not every operation can be reversed with `revert_change`, and
it cannot restore deleted images, fields, or comments.

If Word reports `word_busy`, wait until the user closes the dialog or finishes
editing. If a write times out, inspect the document before retrying: the write
may still finish. For a structural change made directly in Word, use
`document_outline(refresh=true)` to rebuild the outline.

## Tests

```powershell
uv run pytest
uv run pytest -m integration
```

The default run excludes integration tests. The integration suite requires Word
and uses a hidden Word instance and disposable document copies.

## More details

See the [Word editing skill](skills/word-document-editing/SKILL.md) for workflows
and the [reference](skills/word-document-editing/REFERENCE.md) for tool
parameters, errors, and recipes.
