import threading
import time

import pytest

from word_mcp.errors import WordBusy
from word_mcp.worker import ComWorker


@pytest.fixture()
def worker():
    w = ComWorker()
    yield w
    w.shutdown()


def test_every_call_runs_on_one_thread(worker):
    ids = {worker.call(threading.get_ident) for _ in range(20)}
    assert len(ids) == 1


def test_calls_are_serial(worker):
    order = []

    def first():
        order.append("first-in")
        time.sleep(0.05)
        order.append("first-out")

    worker.call(first)
    worker.call(lambda: order.append("second"))
    assert order == ["first-in", "first-out", "second"]


def test_timeout_before_start_cancels_and_never_runs(worker):
    gate = threading.Event()
    ran = []

    def slow():
        gate.wait(1.0)

    blocked = threading.Thread(target=lambda: worker.call(slow))
    blocked.start()
    time.sleep(0.01)
    with pytest.raises(WordBusy) as exc:
        worker.call(lambda: ran.append(True), timeout=0.01)
    assert exc.value.details["outcome"] == "not_started"
    gate.set()
    blocked.join()
    assert worker.call(lambda: "next") == "next"
    assert ran == [], "a cancelled job must never run"


def test_timeout_after_start_reports_unknown(worker):
    with pytest.raises(WordBusy) as exc:
        worker.call(lambda: time.sleep(0.1), timeout=0.01)
    assert exc.value.details["outcome"] == "unknown"
    assert worker.call(lambda: "still works") == "still works"


def test_a_job_done_at_the_deadline_returns_its_result(worker, monkeypatch):
    """The job can finish between the wait timing out and the state lock. Its
    result is complete then, so reporting an unknown outcome is wrong."""
    from dataclasses import dataclass, field

    import word_mcp.worker as worker_mod

    class _LateEvent(threading.Event):
        def wait(self, timeout=None):
            super().wait(timeout)
            return False  # pretend the wait returned before the job did

    @dataclass
    class _LateJob(worker_mod._Job):
        done: threading.Event = field(default_factory=_LateEvent)

    monkeypatch.setattr(worker_mod, "_Job", _LateJob)
    assert worker.call(lambda: "finished", timeout=5) == "finished"


def test_shutdown_from_the_worker_does_not_join_itself(worker):
    """A worker may queue its own stop; only the thread can uninitialize COM."""
    ident = worker.ident()
    worker.call(worker.shutdown)
    for _ in range(100):
        if not any(
            thread.ident == ident and thread.is_alive()
            for thread in threading.enumerate()
        ):
            break
        time.sleep(0.01)
    assert not any(
        thread.ident == ident and thread.is_alive()
        for thread in threading.enumerate()
    ), "the worker did not leave after its own stop request"
