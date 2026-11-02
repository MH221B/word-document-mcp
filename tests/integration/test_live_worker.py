"""Opt-in live test for COM serialization on a disposable document."""

import threading

import pytest

from word_mcp import inspect

pytestmark = pytest.mark.integration


def test_the_fixture_confines_word_to_its_own_worker(word_app):
    """The live fixture must obey the same apartment rule as the server.

    A raw application proxy on the pytest thread would let the suite pass while
    bypassing the worker it is supposed to exercise.
    """
    assert word_app.thread_id() is not None
    assert word_app.thread_id() != threading.get_ident()
    assert not hasattr(word_app, "Documents"), "the fixture leaked a raw Word proxy"


def test_the_fixture_discards_com_results(word_app):
    """Only plain values may leave the fixture worker."""
    assert word_app.run(lambda app: app) is None
    assert word_app.run(lambda app: app.Version) is None


def test_a_finished_session_stops_its_worker_and_leaves_word_running(word_app):
    """Teardown must end the session's STA thread without quitting Word.

    Every live fixture session used to leave its worker running until
    interpreter exit, where CoUninitialize ran after Word was already gone.
    """
    from word_mcp.session import ComWordSession

    session = ComWordSession()
    try:
        session.call_operation(lambda: None)
        ident = session._worker.ident()
        session.shutdown()
        assert not any(
            thread.ident == ident and thread.is_alive()
            for thread in threading.enumerate()
        ), "the session worker outlived its session"
    finally:
        session.shutdown()

    # The shutdown releases the session's proxies but must not touch Word.
    word_app.run(lambda app: str(app.Version))
    assert word_app.thread_id() is not None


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
