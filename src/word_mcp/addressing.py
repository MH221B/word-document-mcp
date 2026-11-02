"""Turn an agent request into concrete document locations, or into candidates."""

from __future__ import annotations

import re
import secrets
import threading
from dataclasses import dataclass, field, fields
from typing import Any

from pythoncom import com_error

from word_mcp.errors import (
    MISSING_MEMBER_HRESULTS,
    AmbiguousTarget,
    InvalidArgument,
    StaleToken,
    TargetNotFound,
    WordBusy,
    WordDisconnected,
    WordMcpError,
    map_com_error,
)

MAX_CANDIDATES = 50
CONTAINERS = {"body", "header", "footer", "footnote", "endnote", "comment"}


def split_container(container: str) -> tuple[str, int]:
    """Split "header:2" into ("header", 2). A bare name means section 1.

    The section rides in the container string because that string is already
    threaded through TargetSpec, Match, Change, and revert; a separate field
    would have to be carried by every one of them.
    """
    name, sep, suffix = container.partition(":")
    if not sep:
        return name, 1
    if not suffix.isdigit() or int(suffix) < 1:
        raise InvalidArgument(
            f"Container section must be a positive integer, got {suffix!r}.",
            container=container,
        )
    return name, int(suffix)


@dataclass
class TargetSpec:
    token: str | None = None
    text: str | None = None
    wildcards: bool = False
    match_case: bool = False
    style: str | None = None
    heading_path: str | None = None
    container: str = "body"
    occurrence: int | None = None
    # Appended, not inserted: existing positional construction keeps its meaning.
    whole_word: bool = False

    @classmethod
    def from_dict(cls, data: dict) -> "TargetSpec":
        """Build a spec from a tool argument, rejecting unknown keys."""
        if not isinstance(data, dict):
            raise InvalidArgument("target must be an object.")
        allowed = {f.name for f in fields(cls)}
        unknown = sorted(set(data) - allowed)
        if unknown:
            raise InvalidArgument(
                f"Unknown target key(s) {unknown}.", allowed=sorted(allowed)
            )
        spec = cls(**data)
        name, _ = split_container(spec.container)
        if name not in CONTAINERS:
            raise InvalidArgument(
                f"Unknown container {spec.container!r}.", allowed=sorted(CONTAINERS)
            )
        return spec


@dataclass
class Match:
    token: str
    text: str
    paragraph_index: int
    heading_path: str | None
    style: str
    container: str
    snippet: str
    handle: Any = field(repr=False, default=None)

    def describe(self) -> dict:
        return {
            "token": self.token,
            "text": self.text,
            "paragraph_index": self.paragraph_index,
            "heading_path": self.heading_path,
            "style": self.style,
            "container": self.container,
            "snippet": self.snippet,
        }


class TokenStore:
    """Holds resolved locations for the life of the session.

    Each entry keeps a live COM range, so the store is capped: the oldest are
    evicted, and using an evicted token raises the same StaleToken the caller
    already handles. Tokens are deliberately kept across edits, because Word
    moves the ranges with the text.
    """

    def __init__(self, limit: int = 1000) -> None:
        self._items: dict[str, Match] = {}
        # The thread that minted each token owns its COM range. Teardown uses
        # this to release only its own ranges in its own apartment.
        self._owners: dict[str, int] = {}
        self._limit = limit
        self._lock = threading.RLock()

    def add(self, match: Match) -> str:
        with self._lock:
            token = match.token or secrets.token_hex(4)
            match.token = token
            self._items[token] = match
            self._owners[token] = threading.get_ident()
            while len(self._items) > self._limit:
                oldest = next(iter(self._items))
                self._items.pop(oldest)
                self._owners.pop(oldest, None)
            return token

    def get(self, token: str, guard=None) -> Match:
        with self._lock:
            match = self._items.get(token)
            if match is None:
                raise StaleToken(
                    f"Anchor {token} is unknown. Read the document again to get a fresh one."
                )
        # Validate outside the lock: it performs a COM read on the worker.
        # `guard` is the session's retrying COM wrapper; without it (direct
        # store use) the reads stay raw but the same error rules apply.
        self.validate(match, guard)
        return match

    def validate(self, match: Match, guard=None) -> None:
        handle = match.handle
        if handle is None:
            return
        read = guard or (lambda fn: fn())
        try:
            start = int(read(lambda: handle.Start))
            end = int(read(lambda: handle.End))
            if start > end:
                raise StaleToken(
                    f"Anchor {match.token} no longer covers any content."
                )
            # Coordinates alone are not identity: Word moves a range with the
            # text, so a token whose text was replaced still has a valid
            # start/end. Compare the text too.
            current = str(read(lambda: handle.Text)).replace("\r", "").replace("\x07", "")
            if normalise(current) != normalise(match.text):
                raise StaleToken(
                    f"Anchor {match.token} now holds different text; read again.",
                    expected=match.text[:200],
                    actual=current[:200],
                )
        except StaleToken:
            raise
        except WordBusy as exc:
            # Word is mid-edit, not the anchor's text. Keep the token so the
            # caller can retry instead of re-reading a document that did not
            # change.
            raise exc
        except WordDisconnected as exc:
            # The range cannot be read because Word closed, which says nothing
            # about whether the anchor's text changed. Reconnecting clears the
            # token store anyway.
            raise exc
        except WordMcpError as exc:
            if _missing_member(exc):
                self._evict(match)
                raise StaleToken(
                    f"Anchor {match.token} is no longer valid; the document changed."
                ) from exc
            # Any other typed failure (an unclassified Word error, a guard
            # timeout) is not proof that the anchor is stale. Keep it.
            raise
        except com_error as exc:
            # A raw COM failure from direct store use. RPC_E_CALL_REJECTED means
            # busy, not stale; only an absent member proves the range is gone.
            mapped = map_com_error(exc)
            if isinstance(mapped, (WordBusy, WordDisconnected)):
                raise mapped from exc
            if _missing_member(mapped):
                self._evict(match)
                raise StaleToken(
                    f"Anchor {match.token} is no longer valid; the document changed."
                ) from exc
            raise mapped from exc
        except Exception as exc:
            # An unexpected read failure is a server-side problem, not evidence
            # that the anchor changed. Report it typed and keep the token.
            raise WordMcpError(
                f"Could not validate anchor {match.token}: {exc}"
            ) from exc

    def _evict(self, match: Match) -> None:
        with self._lock:
            self._items.pop(match.token, None)
            self._owners.pop(match.token, None)

    def discard_minted_on(self, owner: int) -> int:
        """Drop the tokens one worker minted, returning how many were removed.

        A session's teardown runs this on its own worker, so each COM range is
        released in the apartment that created it. It must not clear the whole
        store: the store is process-wide, and another pinned session's anchors
        would go stale even though their document never changed.
        """
        with self._lock:
            tokens = [
                token for token, minted_on in self._owners.items() if minted_on == owner
            ]
            for token in tokens:
                self._items.pop(token, None)
                self._owners.pop(token, None)
            return len(tokens)

    def clear(self) -> None:
        with self._lock:
            self._items.clear()
            self._owners.clear()


def _missing_member(exc: WordMcpError) -> bool:
    """Whether a typed Word error means "this member/range is not there"."""
    return exc.details.get("hresult") in MISSING_MEMBER_HRESULTS


def normalise(text: str) -> str:
    """Agents and Word disagree about whitespace and quotes. Meet in the middle."""
    text = text.replace("\u2018", "'").replace("\u2019", "'")
    text = text.replace("\u201c", '"').replace("\u201d", '"')
    return re.sub(r"\s+", " ", text).strip()


def choose(text: str, candidates: list[Match], occurrence: int | None) -> list[Match]:
    """Narrow matches by occurrence, or fail and hand the candidates back."""
    if occurrence is not None:
        if occurrence < 0 or occurrence >= len(candidates):
            raise TargetNotFound(
                f"Occurrence {occurrence} is out of range.",
                found=len(candidates),
            )
        return [candidates[occurrence]]
    if len(candidates) > 1:
        raise AmbiguousTarget(
            f"{len(candidates)} locations match. Narrow with heading_path, "
            "container, occurrence, or use one of the returned tokens.",
            candidates=[c.describe() for c in candidates[:MAX_CANDIDATES]],
        )
    if not candidates:
        raise TargetNotFound(f"Nothing matched {text!r}.")
    return candidates
