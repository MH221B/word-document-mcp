"""Snapshot stack and revert. Reverts the newest change only."""

from __future__ import annotations

import threading
from dataclasses import dataclass, field
from typing import Any

from word_mcp.addressing import normalise
from word_mcp.errors import InvalidArgument, StaleToken, WordMcpError
from word_mcp.inspect import FONT_PROPS as _FONT_PROPS
from word_mcp.session import story_range

MAX_DEPTH = 20
MAX_WORD_STEPS = 20


@dataclass
class Change:
    op_id: int
    kind: str  # "text" or "format"
    description: str
    start: int
    end: int
    container: str = "body"
    text_before: str = ""
    format_before: dict = field(default_factory=dict)
    # Appended so existing positional construction keeps its meaning.
    text_after: str = ""


class ChangeStack:
    def __init__(self, depth: int = MAX_DEPTH):
        self._items: list[Change] = []
        self._depth = depth
        self._next_id = 1
        self._lock = threading.RLock()

    def record(self, kind: str, description: str, rng: Any, **kwargs) -> Change:
        start, end = int(rng.Start), int(rng.End)  # COM read, outside the lock
        with self._lock:
            change = Change(
                op_id=self._next_id,
                kind=kind,
                description=description,
                start=start,
                end=end,
                **kwargs,
            )
            self._next_id += 1
            self._items.append(change)
            del self._items[: max(0, len(self._items) - self._depth)]
            return change

    def newest(self) -> Change | None:
        with self._lock:
            return self._items[-1] if self._items else None

    def by_id(self, op_id: int) -> Change:
        with self._lock:
            for change in reversed(self._items):
                if change.op_id == op_id:
                    return change
            raise InvalidArgument(f"No recorded change with id {op_id}.")

    def pop(self) -> Change:
        with self._lock:
            if not self._items:
                raise WordMcpError("There is nothing to revert.")
            return self._items.pop()

    def clear(self) -> None:
        with self._lock:
            self._items.clear()


def revert(session, stack: ChangeStack, op_id: int) -> dict:
    """Revert one change. Only the newest change can be reverted."""
    change = stack.by_id(op_id)
    newest = stack.newest()
    if newest is None or newest.op_id != change.op_id:
        raise InvalidArgument(
            f"Only the newest change can be reverted. Newest is {newest.op_id if newest else None}.",
            requested=op_id,
        )
    doc = session.doc()
    # Offsets are relative to the story the change was made in, so the range is
    # rebuilt from that story rather than from the body.
    rng = session.guard(lambda: story_range(doc, change.container).Duplicate)
    session.guard(lambda: setattr(rng, "Start", change.start))
    session.guard(lambda: setattr(rng, "End", change.end))
    if change.kind == "text":
        live = str(session.guard(lambda: rng.Text))
        if normalise(live) != normalise(change.text_after):
            raise StaleToken(
                "This change was edited or undone in Word, so reverting it "
                "would overwrite newer content.",
                operation_id=op_id,
                expected=change.text_after[:200],
                actual=live[:200],
            )
        session.guard(lambda: setattr(rng, "Text", change.text_before))
    elif change.kind == "format":
        for prop, value in change.format_before.items():
            if prop == "Style":
                session.guard(lambda v=value: setattr(rng, "Style", v))
                continue
            target = rng.Font if prop in _FONT_PROPS else rng.ParagraphFormat
            session.guard(lambda t=target, p=prop, v=value: setattr(t, p, v))
    else:
        raise InvalidArgument(f"Cannot revert a {change.kind} change.")
    stack.pop()
    return {
        "reverted": change.op_id,
        "kind": change.kind,
        "description": change.description,
        "limits": "Text and formatting only. Deleted images, fields, and comments are not restored.",
    }


def _word_history(session, stack: ChangeStack, steps: int, action: str) -> dict:
    """Run bounded shared Word history, clearing local state even on failure."""
    if isinstance(steps, bool) or not isinstance(steps, int) or not 1 <= steps <= MAX_WORD_STEPS:
        raise InvalidArgument(f"steps must be an integer from 1 to {MAX_WORD_STEPS}.", steps=steps)
    doc = session.doc()
    session.require_writable()
    completed = 0
    try:
        for _ in range(steps):
            success = session.guard(lambda: getattr(doc, action)(1))
            if not success:
                break
            completed += 1
    except WordMcpError as exc:
        exc.details.update(completed_steps=completed, outcome="unknown")
        raise
    except Exception as exc:
        raise WordMcpError("Word history failed; reread the document before writing.",
                           completed_steps=completed, outcome="unknown") from exc
    finally:
        from word_mcp import inspect

        inspect.TOKENS.clear()
        stack.clear()
        session.take_result_range()
        session.invalidate_index()
        session.reset_context_baseline()
    return {
        "undone" if action == "Undo" else "redone": completed,
        "requested": steps,
        "stopped_early": completed != steps,
        "state_reset": ["tokens", "history", "context_baseline", "index", "inventory"],
        "scope": "Word's shared undo/redo stack; this is not revert_change.",
    }


def word_undo(session, stack: ChangeStack, steps: int = 1) -> dict:
    return _word_history(session, stack, steps, "Undo")


def word_redo(session, stack: ChangeStack, steps: int = 1) -> dict:
    return _word_history(session, stack, steps, "Redo")
