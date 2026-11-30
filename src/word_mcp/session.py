"""The live Word connection: attach, pin, and the guarded call wrapper."""

from __future__ import annotations

import functools
import sys
import threading
import time
from dataclasses import dataclass
from typing import Any, Callable, TypeVar

import pythoncom
import win32com.client
from pythoncom import com_error

from word_mcp.docindex import StructureIndex
from word_mcp.worker import ComWorker
from word_mcp.addressing import split_container
from word_mcp.errors import (
    DocumentAmbiguous,
    DocumentNotFound,
    InvalidArgument,
    MacrosUnavailable,
    ProtectedDocument,
    ReadOnlyDocument,
    WordBusy,
    WordDisconnected,
    WordMcpError,
    WordNotRunning,
    map_com_error,
)

T = TypeVar("T")
RETRY_SECONDS = 1.0
CALL_TIMEOUT_SECONDS = 10.0
LOOKUP_ATTEMPTS = 3
LOOKUP_RETRY_SECONDS = 0.5
MACRO_RETRY_SECONDS = 30.0
# Word's automation server is gone, still starting, or not registered.
DEAD_SERVER_CODES = (-2147023174, -2146959355, -2147221021, -2147221164)

WORKER_TIMEOUT_SECONDS = CALL_TIMEOUT_SECONDS + 5.0
OPERATION_TIMEOUT_SECONDS = 300.0


@dataclass
class DocumentInfo:
    name: str
    path: str
    read_only: bool
    protected: bool


def _on_worker(method):
    """Marshal a session entry point onto the COM thread."""

    @functools.wraps(method)
    def wrapper(self, *args, **kwargs):
        return self._call(lambda: method(self, *args, **kwargs))

    return wrapper


class ComWordSession:
    def __init__(self) -> None:
        self._doc: Any = None
        self._info: DocumentInfo | None = None
        self._index: StructureIndex | None = None
        self._inventory: dict | None = None
        self._inventory_fingerprint: tuple | None = None
        self._end_before: int | None = None
        self._change: tuple[int, int] | None = None
        self._macro_ok: bool | None = None
        self._macro_denied = False
        self._macro_retry_after = 0.0
        self._macro_noted = False
        self._change_count = 0
        self._result_range: tuple | None = None
        self._effect = "structure"
        self._validated = False
        self._worker: ComWorker | None = None
        self._worker_lock = threading.Lock()
        self._closed = False
        self._undo_open = False
        self._undo_label = "word-mcp"
        self._context_baseline: tuple[str, list[str]] | None = None

    # -- connection ---------------------------------------------------------

    def applications(self) -> list[Any]:
        """Every Word instance reachable on this machine, the user's one first.

        A machine runs several WINWORD processes, and GetActiveObject returns an
        arbitrary registered one, which is often a windowless background instance
        holding no documents. Each open document registers a moniker in the running
        object table, and its Application is the window the user is actually looking
        at, so the documents lead and GetActiveObject is the fallback.

        The table is a moving target while Word starts and stops, and a stale entry
        answers with "RPC server is unavailable", so the whole probe is retried
        before giving up.
        """
        self._require_worker()
        pythoncom.CoInitialize()
        last_error: BaseException | None = None
        for _ in range(LOOKUP_ATTEMPTS):
            candidates = self._rot_applications()
            try:
                candidates.append(win32com.client.GetActiveObject("Word.Application"))
            except Exception as exc:
                last_error = exc
            found = self._dedupe(candidates)
            if found:
                # A visible window with documents open, then the most documents.
                found.sort(key=self._prominence, reverse=True)
                return found
            time.sleep(LOOKUP_RETRY_SECONDS)
        raise self._no_word(last_error)

    @staticmethod
    def _rot_applications() -> list[Any]:
        """Applications found through the open documents registered in the table.

        Binding an arbitrary entry can fail in more ways than COM errors, since the
        table is machine-wide, so every failure here is skipped rather than raised.
        """
        out: list[Any] = []
        try:
            context = pythoncom.CreateBindCtx(0)
            table = pythoncom.GetRunningObjectTable()
        except Exception:
            return out
        for moniker in table:
            try:
                name = moniker.GetDisplayName(context, None)
                if name.startswith("!"):
                    continue  # class monikers and cloud sync objects
                bound = moniker.BindToObject(context, None, pythoncom.IID_IDispatch)
                out.append(win32com.client.Dispatch(bound).Application)
            except Exception:
                continue
        return out

    @classmethod
    def _dedupe(cls, candidates: list[Any]) -> list[Any]:
        seen: set[tuple] = set()
        out: list[Any] = []
        for candidate in candidates:
            key = cls._signature(candidate)
            if key is None or key in seen:
                continue
            seen.add(key)
            out.append(candidate)
        return out

    @staticmethod
    def _no_word(last_error: BaseException | None) -> WordMcpError:
        hresult = getattr(last_error, "hresult", None)
        if hresult in DEAD_SERVER_CODES:
            return WordNotRunning(
                "Word is open but its automation server is not answering, which "
                "usually means it is still starting or shutting down. Retry in a "
                "moment."
            )
        return WordNotRunning(
            "Word is not running. Open Word and the target document first."
        )

    def app(self) -> Any:
        """The pinned document's application, or the most prominent one."""
        self._require_worker()
        if self._doc is not None:
            return self._doc.Application
        return self.applications()[0]

    @_on_worker
    def documents(self) -> list[DocumentInfo]:
        infos: list[DocumentInfo] = []
        seen: set[str] = set()
        for app in self.applications():
            for doc in self._documents_of(app):
                info = self._info_for(doc)
                if info.path not in seen:
                    seen.add(info.path)
                    infos.append(info)
        return infos

    @_on_worker
    def pin(self, key: str) -> DocumentInfo:
        matches: list[tuple[Any, DocumentInfo]] = []
        open_names: list[str] = []
        for app in self.applications():
            for doc in self._documents_of(app):
                info = self._info_for(doc)
                open_names.append(info.name)
                if self._same(info, key):
                    matches.append((doc, info))
        if not matches:
            raise DocumentNotFound(
                f"No open document matches {key!r}.", open=open_names
            )
        if len(matches) > 1:
            raise DocumentAmbiguous(
                f"{key!r} matches more than one open document.",
                candidates=[info.name for _, info in matches],
            )
        return self.adopt(matches[0][0])

    @_on_worker
    def adopt(self, doc: Any) -> DocumentInfo:
        """Pin a document on the worker and discard document-scoped caches."""
        info = self.guard(lambda: self._info_for(doc))
        self._doc = doc
        self._info = info
        self._index = None
        self._inventory = None
        self._inventory_fingerprint = None
        self._context_baseline = None
        self._macro_ok = None
        self._macro_retry_after = 0.0
        self._result_range = None
        self._validated = True
        return self._info

    @_on_worker
    def unpin(self) -> None:
        self._doc = None
        self._info = None
        self._index = None
        self._inventory = None
        self._inventory_fingerprint = None
        self._context_baseline = None
        self._result_range = None
        self._validated = False

    def pinned(self) -> DocumentInfo | None:
        return self._info

    def begin_call(self) -> None:
        """Called once per tool call, so the next doc() re-validates the pin.

        A single tool call reaches doc() several times; re-reading FullName each
        time is a round-trip per call. No COM here.
        """
        self._validated = False

    def doc(self) -> Any:
        self._require_worker()
        if self._doc is None:
            raise DocumentNotFound("No document is pinned. Call connect_document.")
        if not self._validated:
            self._validated = True
            path = str(self.guard(lambda: self._doc.FullName))
            if path != self._info.path:
                was = self._info.path
                self.unpin()
                raise DocumentNotFound(
                    "The pinned document was renamed or saved elsewhere. "
                    "Call connect_document again.",
                    was=was,
                    now=path,
                )
        return self._doc

    @_on_worker
    def require_writable(self) -> None:
        """Raise unless the pinned document can be edited.

        Uses the info captured at pin time. A document does not become read-only
        or protected mid-session, and Word rejects the edit itself if it did.
        """
        info = self._info
        if info is None:
            raise DocumentNotFound("No document is pinned. Call connect_document.")
        if info.read_only:
            raise ReadOnlyDocument("The document is open read-only.")
        if info.protected:
            raise ProtectedDocument(
                "The document has editing restrictions enabled.",
                protection_type=int(self.guard(lambda: self._doc.ProtectionType)),
            )

    @_on_worker
    def index(self) -> StructureIndex:
        """The structure index for the pinned document.

        Rebuilt only when the document's character count changed, so a repeated
        read costs a single cheap property read. The build writes into a local
        and is assigned only when complete, so a failure publishes nothing.

        A rebuild drops an inventory that describes a different revision. The
        inventory's revision includes cheap non-body scalars, so a comment,
        bookmark, revision, content-control, track-changes, or protection change
        is not hidden by an unchanged body length.
        """
        doc = self.doc()
        fingerprint = int(self.guard(lambda: doc.Content.End))
        if self._index is None or self._index.fingerprint != fingerprint:
            if self._inventory is not None:
                if not self._inventory_matches_live():
                    self._inventory = None
                    self._inventory_fingerprint = None
            count = int(self.guard(lambda: doc.Paragraphs.Count))
            self._index = StructureIndex.build(self, fingerprint, count)
        return self._index

    def _inventory_matches_live(self) -> bool:
        """Whether the cached inventory was read from the live revision."""
        if self._inventory is None or self._inventory_fingerprint is None:
            return False
        try:
            return self.inventory_revision() == self._inventory_fingerprint
        except Exception:
            # An unreadable fingerprint cannot prove the inventory is current.
            return False

    def invalidate_index(self) -> None:
        """Drop the cached index and inventory; the next read rebuilds them."""
        self._index = None
        self._inventory = None
        self._inventory_fingerprint = None

    @_on_worker
    def peek_index(self) -> StructureIndex | None:
        """The cached index if it still matches the document. Never builds.

        Only the index is dropped when it is stale. An inventory whose full
        revision still matches survives, so a hand restyle does not force a slow
        inventory re-read.
        """
        index = self._index
        if index is None:
            return None
        doc = self.doc()
        live = int(self.guard(lambda: doc.Content.End))
        if live != index.fingerprint:
            self._index = None
            if not self._inventory_matches_live():
                self._inventory = None
                self._inventory_fingerprint = None
            return None
        return index

    def inventory(self) -> dict | None:
        """The cached document inventory, or None when it must be re-read."""
        return self._inventory

    @_on_worker
    def fresh_inventory(self) -> dict | None:
        """The cached inventory only while it describes the live revision.

        A caller that serves data straight from the cache (the content-control
        list) must not trust a stale copy: the returned indices address the
        document as it is now. A provably stale inventory is dropped, so the
        next `inspect_document` re-reads it.
        """
        if self._inventory is None:
            return None
        if not self._inventory_matches_live():
            self._inventory = None
            self._inventory_fingerprint = None
            return None
        return self._inventory

    def inventory_fingerprint(self):
        """The document revision the cached inventory was read from."""
        return self._inventory_fingerprint

    @_on_worker
    def inventory_revision(self) -> tuple:
        """Cheap scalars that change when non-body document state changes.

        Body length alone misses edits that preserve length and edits that only
        add, remove, or resolve a comment, bookmark, revision, or content
        control. The control count is one property read more, and it ties the
        cached indices to the control set they describe. Word counts body
        control markers in Content.End today, but that is an implementation
        detail this cache should not depend on.
        """
        doc = self.doc()

        def read():
            return (
                int(doc.Content.End),
                int(doc.Comments.Count),
                int(doc.Bookmarks.Count),
                int(doc.Revisions.Count),
                bool(doc.TrackRevisions),
                int(doc.ProtectionType),
                int(doc.ContentControls.Count),
            )

        return self.guard(read)

    def set_inventory(self, payload: dict | None, fingerprint=None) -> None:
        """Cache the inventory with the revision it describes, or clear it."""
        self._inventory = payload
        self._inventory_fingerprint = None if payload is None else fingerprint

    # -- context baseline ---------------------------------------------------

    def context_baseline(self):
        return self._context_baseline

    def set_context_baseline(self, value) -> None:
        self._context_baseline = value

    def reset_context_baseline(self) -> None:
        self._context_baseline = None

    def advance_context_baseline(self) -> None:
        """Move the baseline past an agent edit, without failing the write.

        Called from `mutate` after the index settles, so the next
        `document_changes` reports what the user did rather than replaying the
        agent's own edit. A snapshot that cannot be taken clears the baseline
        instead of failing a write that already happened.
        """
        if self._context_baseline is None:
            return
        try:
            from word_mcp.context import snapshot

            self._context_baseline = snapshot(self)
        except Exception:
            self._context_baseline = None

    @_on_worker
    def macro_available(self) -> bool:
        """Whether the batched VBA scan may run. Probed once, then cached.

        A denial caches False. Any other failure is treated as transient: it is
        not cached, and a cooldown keeps a broken probe from running on every
        build.
        """
        if self._macro_ok is not None:
            return self._macro_ok
        now = time.monotonic()
        if now < self._macro_retry_after:
            return False
        try:
            from word_mcp import macroscan

            self._macro_ok = macroscan.probe(self)
            self._macro_denied = False
        except MacrosUnavailable:
            self._macro_ok = False
            self._macro_denied = True
            self._note_macro_fallback()
        except Exception:
            self._macro_retry_after = now + MACRO_RETRY_SECONDS
            return False
        return self._macro_ok

    @_on_worker
    def drop_macro(self) -> None:
        """Disable the macro path after a confirmed denial."""
        self._macro_ok = False
        self._macro_denied = True
        self._note_macro_fallback()

    def macro_denied(self) -> bool:
        """Whether the macro path was last classified as denied (not transient)."""
        return self._macro_denied

    def _note_macro_fallback(self) -> None:
        if self._macro_noted:
            return
        self._macro_noted = True
        print(
            "word-mcp: VBA trust unavailable; using the slower COM scan.",
            file=sys.stderr,
        )

    @_on_worker
    def begin_change(self, effect: str = "structure") -> None:
        """Snapshot the length, so a mutation can be described to the index.

        `effect` is what the mutation can touch: "structure" (text or structure
        moved), "inventory" (only comments/bookmarks changed), or "none" (nothing
        observable changed). Never raises: a mutation that cannot be described
        simply drops the index, which is what happened before this existed.
        """
        self._effect = effect
        self._change = None
        self._change_count = 0
        self._end_before = None
        self._result_range = None
        self._container = "body"
        if self._index is None:
            return
        try:
            self._end_before = int(self.guard(lambda: self.doc().Content.End))
        except Exception:
            self._end_before = None

    def note_change(self, start: int, end: int, container: str = "body") -> None:
        """Record the span a mutating operation changed, in post-edit offsets.

        `container` says which story those offsets belong to. A header edit's
        offsets are header-relative, so without this they would look like a body
        edit and the body index would be thrown away for no reason.
        """
        if self._end_before is None and self._index is not None:
            # The index was built during resolve, before this mutation, so its
            # fingerprint is exactly the pre-edit Content.End.
            self._end_before = self._index.fingerprint
        self._change = (start, end)
        self._change_count += 1
        self._container = container

    def note_result_range(self, handle: Any, container: str) -> None:
        """Stash the post-edit range so `mutate` can build `at` after settling."""
        self._result_range = (handle, container)

    def take_result_range(self) -> tuple | None:
        out = self._result_range
        self._result_range = None
        return out

    def begin_undo(self, label: str = "word-mcp") -> bool:
        """Open one Word undo record for a compound write. False when unsupported."""
        if self._undo_open:
            return True
        try:
            self.guard(lambda: self.app().UndoRecord.StartCustomRecord(label))
        except Exception:
            # UndoRecord is missing on some builds and dispatchable failures are not
            # always WordMcpError; either way the write itself must still proceed.
            self._undo_open = False
            return False
        self._undo_open = True
        self._undo_label = label
        return True

    @property
    def undo_label(self) -> str:
        """The label of the open record, so a reopen keeps Word's undo name."""
        return self._undo_label


    def end_undo(self, opened: bool) -> bool:
        """Close the record. False means Word left the steps ungrouped."""
        if not opened or not self._undo_open:
            self._undo_open = False
            return False
        self._undo_open = False
        try:
            self.guard(lambda: self.app().UndoRecord.EndCustomRecord())
            return True
        except Exception:
            return False

    @_on_worker
    def settle_index(self) -> None:
        """Patch the cached index if the recorded change verifies, else drop it.

        A wrong index is worse than a slow one, so nothing here is trusted: the
        index must have been fresh, the paragraph count must be unchanged, and the
        touched paragraphs must still be headings exactly as stored. Any failure,
        including a read that raises, drops the index and costs a rebuild.
        """
        try:
            self._settle()
        except (WordDisconnected, WordNotRunning):
            self.invalidate_index()
            raise
        except Exception:
            self.invalidate_index()
        else:
            self._touch_inventory_fingerprint()

    def _touch_inventory_fingerprint(self) -> None:
        """Keep a surviving inventory tagged to the post-edit revision.

        A successful agent edit that keeps the index also keeps the inventory
        (the documented cache behaviour). Without moving the inventory's
        fingerprint forward, the next `inspect_document` would see the old
        revision, call it an external edit, and pay for a re-read.

        A cold index cannot prove the inventory describes the same revision: a
        hand edit may have happened before this agent write. In that case the
        inventory is dropped instead of stamped with the new length, which would
        hide the hand edit.
        """
        if self._inventory is None:
            return
        if self._index is None or self._inventory_fingerprint is None:
            self._inventory = None
            self._inventory_fingerprint = None
            return
        # The index settled at the post-edit body length; the non-body scalars
        # are unchanged by the mutation classes that keep the inventory.
        old = self._inventory_fingerprint
        if not isinstance(old, tuple) or len(old) < 2:
            self._inventory = None
            self._inventory_fingerprint = None
            return
        self._inventory_fingerprint = (self._index.fingerprint, *old[1:])

    def _settle(self) -> None:
        index = self._index
        if index is None:
            return
        if self._effect in ("none", "inventory") or self._container != "body":
            # The operation promised no body character moved, or it happened in a
            # header or footer, whose offsets are a different space entirely. One
            # read confirms the body is untouched.
            doc = self.doc()
            if int(self.guard(lambda: doc.Content.End)) == index.fingerprint:
                if self._effect == "inventory":
                    self._inventory = None
                    self._inventory_fingerprint = None
                return
            self.invalidate_index()
            return
        if self._change is None or self._end_before is None or self._change_count != 1:
            self.invalidate_index()
            return
        start, end = self._change
        doc = self.doc()
        end_now = int(self.guard(lambda: doc.Content.End))
        if self._end_before != index.fingerprint:
            self.invalidate_index()  # the index was already stale before the edit
            return
        count = int(self.guard(lambda: doc.Paragraphs.Count))
        if count != index.paragraph_count:
            self.invalidate_index()
            return
        # Patch first: it shifts the stored offsets into post-edit space, which is
        # the space levels_match reads the document in. Any check below that fails
        # drops the index anyway, so shifting before verifying costs nothing.
        if not index.patch(start, end_now - self._end_before, end_now, count):
            self.invalidate_index()
            return
        if not index.levels_match(self, doc, start, end):
            self.invalidate_index()
            return
        index.refresh_span(self, doc, start, end)

    # -- worker -------------------------------------------------------------

    def _com(self) -> ComWorker:
        with self._worker_lock:
            if self._closed:
                raise WordDisconnected("This session was shut down.")
            if self._worker is None:
                self._worker = ComWorker()
            return self._worker

    def _call(self, fn: Callable[[], T], timeout: float | None = None) -> T:
        """Run on the worker, or inline when already on it (no nested enqueue)."""
        worker = self._com()
        if threading.get_ident() == worker.ident():
            return fn()
        return worker.call(fn, WORKER_TIMEOUT_SECONDS if timeout is None else timeout)

    def _require_worker(self) -> None:
        """Refuse to hand a live Word proxy to a non-worker caller.

        Never starts the worker: with no worker there is nowhere the caller
        could legitimately be, so the answer is always no.
        """
        if self._closed:
            raise WordDisconnected("This session was shut down.")
        worker = self._worker
        if worker is None or threading.get_ident() != worker.ident():
            raise InvalidArgument(
                "COM access must run on the worker; wrap the operation in "
                "session.call_operation()."
            )

    def shutdown(self) -> None:
        """Stop this session's worker after dropping its proxies on that thread.

        Fixtures call this on a disposable session once they are done with it.
        Without it the worker thread and its COM apartment survive until
        interpreter exit, where ``CoUninitialize`` can run after Word is already
        gone and surface as a fatal RPC exception.

        A proxy must be released in the apartment that created it, so the pinned
        document, the cached index and its minted ranges, and any result range
        are dropped by a job on the worker before its ``CoUninitialize``. This
        never starts a worker, never touches Word (closing the document is the
        caller's job), and never raises: teardown must not mask a test result.
        It is idempotent, and a closed session refuses further calls.
        """
        with self._worker_lock:
            worker = self._worker
            self._worker = None
            self._closed = True
        if worker is None:
            # No apartment was ever created, so these are plain values only.
            self._release()
            return
        owner = worker.ident()
        if threading.get_ident() == owner:
            self._release(owner)
        else:
            try:
                worker.call(
                    lambda: self._release(owner), timeout=WORKER_TIMEOUT_SECONDS
                )
            except Exception:  # noqa: BLE001 - teardown reports nothing
                pass
        worker.shutdown()

    def _release(self, token_owner: int | None = None) -> None:
        """Drop every COM reference this session holds. Runs on the worker.

        `token_owner` is this worker's thread id. Anchor tokens live in a
        process-wide store, so teardown removes only the entries minted on this
        worker: dropping the whole store would invalidate an unrelated pinned
        session's anchors, and leaving them would release their ranges later,
        after this apartment, Word, or both are gone.
        """
        self._doc = None
        self._info = None
        self._index = None
        self._inventory = None
        self._inventory_fingerprint = None
        self._result_range = None
        self._end_before = None
        self._change = None
        self._validated = False
        self._undo_open = False
        if token_owner is not None:
            from word_mcp.inspect import TOKENS

            TOKENS.discard_minted_on(token_owner)

    def call_operation(self, fn: Callable[[], T]) -> T:
        """Run a whole tool operation on the worker.

        Entering the worker once per tool call means the document and application
        proxies are created, used and dropped on the STA thread. `guard` then runs
        inline for every COM read inside the operation. Only plain results leave
        this method. The operation deadline is much longer than a single COM call:
        a large outline legitimately takes tens of seconds.
        """
        return self._call(fn, OPERATION_TIMEOUT_SECONDS)

    # -- guard --------------------------------------------------------------

    def guard(self, fn: Callable[[], T]) -> T:
        """Run a COM call on the worker, retrying while Word reports busy."""
        return self._call(lambda: self._guard(fn))

    def _guard(self, fn: Callable[[], T]) -> T:
        deadline: float | None = None
        while True:
            try:
                return fn()
            except com_error as exc:
                mapped = map_com_error(exc)
                if isinstance(mapped, WordMcpError) and mapped.code == "word_busy":
                    if deadline is None:
                        deadline = time.monotonic() + CALL_TIMEOUT_SECONDS
                    if time.monotonic() >= deadline:
                        raise WordBusy(
                            "Word stayed busy for "
                            f"{CALL_TIMEOUT_SECONDS:.0f}s. Close any dialog in Word "
                            "and stop editing, then retry."
                        ) from exc
                    time.sleep(RETRY_SECONDS)
                    continue
                raise mapped from exc

    # -- helpers ------------------------------------------------------------

    @staticmethod
    def _documents_of(app: Any) -> list[Any]:
        try:
            return list(app.Documents)
        except Exception:
            return []

    @staticmethod
    def _signature(app: Any) -> tuple | None:
        """What identifies an instance: its open documents and its windows."""
        try:
            docs = tuple(sorted(str(doc.FullName) for doc in app.Documents))
            windows = int(app.Windows.Count)
        except Exception:
            return None
        return (docs, windows)

    @staticmethod
    def _prominence(app: Any) -> tuple[int, int, int]:
        try:
            visible = 1 if app.Visible and app.Windows.Count > 0 else 0
            return (visible, len(list(app.Documents)), int(app.Windows.Count))
        except Exception:
            return (0, 0, 0)

    @staticmethod
    def _same(info: DocumentInfo, key: str) -> bool:
        wanted = key.replace("\\", "/").casefold()
        return (
            info.path.replace("\\", "/").casefold().endswith(wanted)
            or info.name.casefold() == key.casefold()
        )

    @staticmethod
    def _info_for(doc: Any) -> DocumentInfo:
        return DocumentInfo(
            name=doc.Name,
            path=doc.FullName,
            read_only=bool(doc.ReadOnly),
            protected=bool(doc.ProtectionType != -1),  # wdNoProtection == -1
        )


def story_range(doc: Any, container: str):
    """The range a container's text lives in.

    Offsets inside a header or footer range are relative to that story, not to the
    body, so a range built with doc.Range() lands in the body. Every caller that
    needs a range inside a container goes through here. A container may name its
    section, as in "header:2"; a bare name means section 1.
    """
    name, section = split_container(container)
    if name == "body":
        return doc.Content
    if name == "header":
        return doc.Sections(section).Headers(1).Range
    if name == "footer":
        return doc.Sections(section).Footers(1).Range
    raise InvalidArgument(
        f"Container {container!r} is not supported yet.",
        supported=["body", "header", "footer"],
    )
