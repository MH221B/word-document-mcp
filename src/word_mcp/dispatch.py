"""Prevalidated, non-recursive batch dispatch."""

import json

from pydantic import ValidationError

from word_mcp.errors import InvalidArgument

MAX_BATCH_CALLS = 25
BATCHABLE = frozenset({
    "list_open_documents", "document_outline", "read_range", "get_formatting",
    "find_text", "inspect_document", "get_ooxml", "document_context",
    "read_paragraphs", "document_changes", "document_images", "get_image",
    "page_image", "read_tables", "document_comments", "document_revisions",
    "document_layout", "edit_text", "format_text", "apply_edits",
    "insert_markdown", "replace_section", "edit_table", "set_cell",
    "edit_media", "edit_links", "edit_content_controls", "edit_annotations",
    "manage_style", "manage_list", "edit_page_layout", "edit_fields",
    "set_document_properties", "insert_ooxml", "save_document",
})


def prepare(calls, tools):
    """Validate all entry shapes and registered tool arguments before any call."""
    if not isinstance(calls, list) or not calls:
        raise InvalidArgument("calls must be a non-empty list.")
    if len(calls) > MAX_BATCH_CALLS:
        raise InvalidArgument(f"At most {MAX_BATCH_CALLS} calls per batch.", max_calls=MAX_BATCH_CALLS)
    prepared = []
    for index, entry in enumerate(calls):
        if not isinstance(entry, dict) or set(entry) - {"tool", "arguments"}:
            raise InvalidArgument("Each call must contain only tool and arguments.", index=index)
        name = entry.get("tool")
        if not isinstance(name, str) or name not in BATCHABLE or name not in tools:
            raise InvalidArgument("Tool is not batchable.", index=index, tool=name, allowed=sorted(BATCHABLE))
        arguments = entry.get("arguments", {})
        if not isinstance(arguments, dict):
            raise InvalidArgument("Call arguments must be an object.", index=index)
        model = tools[name].fn_metadata.arg_model
        unknown = set(arguments) - set(model.model_fields)
        if unknown:
            raise InvalidArgument("Unknown tool arguments.", index=index, arguments=sorted(unknown))
        try:
            validated = model.model_validate(arguments, strict=True)
        except ValidationError as exc:
            raise InvalidArgument("Invalid tool arguments.", index=index, tool=name,
                                  validation=exc.errors(include_url=False, include_context=False,
                                                        include_input=False)) from exc
        prepared.append((index, name, validated.model_dump(exclude_unset=True)))
    return prepared


def execute(prepared, call_tool):
    completed = []
    for index, name, arguments in prepared:
        try:
            payload = json.loads(call_tool(name, arguments))
        except Exception as exc:
            return {"completed": completed,
                    "failed": {"index": index, "tool": name,
                               "error": {"code": "internal_error", "message": str(exc),
                                         "outcome": "unknown"}},
                    "atomic": False, "continued_after_failure": False}
        if isinstance(payload, dict) and payload.get("error"):
            return {"completed": completed,
                    "failed": {"index": index, "tool": name, "error": payload["error"]},
                    "atomic": False, "continued_after_failure": False}
        completed.append({"index": index, "tool": name, "result": payload})
    return {"completed": completed, "failed": None, "atomic": False,
            "continued_after_failure": False}
