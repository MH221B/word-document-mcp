"""Opt-in live test for COM serialization on a disposable document."""

import threading

import pytest

from word_mcp import inspect

pytestmark = pytest.mark.integration


def test_concurrent_reads_are_serialized_and_consistent(disposable):
    session = disposable
    results = []
    errors = []

    def read():
        try:
            # The whole read runs on the worker; inspect's own session.doc()
            # calls then never create a proxy on this test thread.
            counts = session.call_operation(
                lambda: (
                    len(inspect.document_outline(session)["headings"]),
                    len(inspect.find_all(session, inspect.TargetSpec(text="Total"))),
                )
            )
            results.extend(counts)
        except Exception as exc:  # noqa: BLE001
            errors.append(exc)

    threads = [threading.Thread(target=read) for _ in range(4)]
    for thread in threads:
        thread.start()
    for thread in threads:
        thread.join()
    assert errors == []
    assert len(results) == 8
    pairs = list(zip(results[0::2], results[1::2]))
    assert len(set(pairs)) == 1, "every thread saw the same document"
