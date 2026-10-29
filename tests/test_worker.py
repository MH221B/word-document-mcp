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
