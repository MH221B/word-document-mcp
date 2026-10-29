"""One STA thread owns every Word COM call.

Word's automation objects are apartment-bound: a proxy made on one thread is
not safe to call from another. The MCP transport hands requests to arbitrary
threads, so every COM entry point is marshalled here. The single queue also
makes two simultaneous client requests run one after the other, which is what
Word's modal state requires.
"""

from __future__ import annotations

import queue
import threading
from dataclasses import dataclass, field
from typing import Any, Callable, TypeVar

import pythoncom

from word_mcp.errors import WordBusy

T = TypeVar("T")

_STOP = object()


@dataclass
class _Job:
    fn: Callable[[], Any]
    done: threading.Event = field(default_factory=threading.Event)
    lock: threading.Lock = field(default_factory=threading.Lock)
    value: Any = None
    error: BaseException | None = None
    state: str = "queued"  # queued | running | done | cancelled


class ComWorker:
    """A dedicated STA thread with a FIFO of callables."""

    def __init__(self, name: str = "word-com", start_timeout: float = 5.0) -> None:
        self._queue: queue.Queue = queue.Queue()
        self._ready = threading.Event()
        self._thread = threading.Thread(target=self._run, name=name, daemon=True)
        self._thread.start()
        if not self._ready.wait(start_timeout):
            raise WordBusy("The Word COM worker did not start in time.")

    def ident(self) -> int | None:
        """The worker thread's id, or None before it starts."""
        return self._thread.ident

    def _run(self) -> None:
        pythoncom.CoInitialize()
        self._ready.set()
        try:
            while True:
                job = self._queue.get()
                if job is _STOP:
                    return
                with job.lock:
                    if job.state == "cancelled":
                        job.done.set()
                        continue
                    job.state = "running"
                try:
                    job.value = job.fn()
                except BaseException as exc:  # handed to the waiting thread
                    job.error = exc
                finally:
                    with job.lock:
                        job.state = "done"
                    job.done.set()
        finally:
            pythoncom.CoUninitialize()

    def call(self, fn: Callable[[], T], timeout: float | None = None) -> T:
        """Run `fn` on the worker. A timeout says whether it ran.

        The queued/running decision is made under `job.lock`, so a job cannot
        start between the caller's timeout check and its cancel request. A
        running job may still finish; its outcome is unknown and the caller
        must reread the document before writing again.
        """
        job = _Job(fn)
        self._queue.put(job)
        if not job.done.wait(timeout):
            with job.lock:
                if job.state == "queued":
                    job.state = "cancelled"
                    raise WordBusy(
                        "Word did not start this operation before the deadline; "
                        "it did not run.",
                        outcome="not_started",
                    )
            raise WordBusy(
                "Word did not finish before the deadline. The operation may "
                "still complete, so reread the document before writing again.",
                outcome="unknown",
            )
        if job.error is not None:
            raise job.error
        return job.value

    def shutdown(self) -> None:
        self._queue.put(_STOP)
        self._thread.join(timeout=5.0)
