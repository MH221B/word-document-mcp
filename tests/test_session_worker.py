"""The session's worker invariant: no live proxy leaves the COM thread."""

import threading
from types import SimpleNamespace

import pytest

from word_mcp import session as session_mod
from word_mcp.errors import InvalidArgument
from word_mcp.session import ComWordSession, DocumentInfo


def _pinned():
    session = ComWordSession()
    session._doc = SimpleNamespace(FullName="C:/tmp/a.docx", Application="app-proxy")
    session._info = DocumentInfo(
        name="a.docx", path="C:/tmp/a.docx", read_only=False, protected=False
    )
    return session


@pytest.mark.parametrize("name", ["doc", "app", "applications"])
def test_off_worker_proxy_access_is_refused(name):
    session = ComWordSession()
    with pytest.raises(InvalidArgument) as exc:
        getattr(session, name)()
    assert exc.value.code == "invalid_argument"
    assert session._worker is None, "refusing must not start a worker"


def test_doc_and_app_work_on_the_worker():
    session = _pinned()
    doc, app = session.call_operation(lambda: (session.doc(), session.app()))
    assert doc is session._doc
    assert app == "app-proxy"


def test_applications_work_on_the_worker(monkeypatch):
    app = SimpleNamespace(
        Visible=True,
        Windows=SimpleNamespace(Count=1),
        Documents=[SimpleNamespace(FullName="C:/tmp/a.docx")],
    )
    monkeypatch.setattr(
        ComWordSession, "_rot_applications", staticmethod(lambda: [app])
    )

    def no_active_object(_name):
        raise RuntimeError("no active object")

    monkeypatch.setattr(session_mod.win32com.client, "GetActiveObject", no_active_object)
    session = ComWordSession()
    assert session.call_operation(lambda: len(session.applications())) == 1


def test_the_worker_starts_lazily_on_first_com_use():
    session = ComWordSession()
    assert session._worker is None
    assert session.guard(lambda: "ok") == "ok"
    assert session._worker is not None
    assert session._worker.ident() is not None


def _alive(ident: int | None) -> bool:
    return any(
        thread.ident == ident and thread.is_alive()
        for thread in threading.enumerate()
    )


def test_shutdown_stops_the_worker_and_is_idempotent():
    """A fixture session owns one STA thread; teardown must end it, not leak it."""
    session = ComWordSession()
    assert session.guard(lambda: "ok") == "ok"
    worker = session._worker
    ident = worker.ident()
    assert _alive(ident)

    session.shutdown()
    session.shutdown()

    assert not _alive(ident), "the worker thread outlived its session"
    assert session._worker is None
    assert session._closed is True


def test_shutdown_never_starts_a_worker():
    """An unused session must not pay for an apartment just to tear it down."""
    session = ComWordSession()
    before = {thread.ident for thread in threading.enumerate()}
    session.shutdown()
    assert session._worker is None
    assert {thread.ident for thread in threading.enumerate()} == before


def test_shutdown_drops_proxies_on_the_owning_worker(monkeypatch):
    """A proxy must be released in the apartment that created it, before
    CoUninitialize runs there."""
    session = ComWordSession()
    session.guard(lambda: "ok")
    worker = session._worker
    ident = worker.ident()
    session._doc = SimpleNamespace(FullName="C:/tmp/a.docx")
    session._info = DocumentInfo(
        name="a.docx", path="C:/tmp/a.docx", read_only=False, protected=False
    )
    session._index = SimpleNamespace(anchors=[("h", SimpleNamespace())])
    session._result_range = (SimpleNamespace(), "body")

    released_on: list[int | None] = []
    original = ComWordSession._release

    def spy(self, token_owner=None):
        released_on.append(threading.get_ident())
        original(self, token_owner)

    monkeypatch.setattr(ComWordSession, "_release", spy)
    session.shutdown()

    assert released_on == [ident], "proxies were not released on their worker"
    assert session._doc is None
    assert session._index is None
    assert session._result_range is None
    assert not _alive(ident)


def test_shutdown_drops_only_the_tokens_minted_on_its_worker(monkeypatch):
    """Teardown releases its own anchor ranges, in its own apartment.

    Anchor tokens keep live COM ranges in a process-wide store. A token that
    outlives its worker would be released after CoUninitialize, off the
    apartment that created it; clearing the store instead would invalidate an
    unrelated pinned session's anchors. Only this worker's tokens may go.
    """
    from word_mcp import inspect
    from word_mcp.addressing import Match, TokenStore

    store = TokenStore()
    monkeypatch.setattr(inspect, "TOKENS", store)
    session = ComWordSession()
    other = ComWordSession()
    session.guard(lambda: "ok")
    other.guard(lambda: "ok")
    session_ident = session._worker.ident()
    other_ident = other._worker.ident()

    released: list[int] = []

    class RangeHandle:
        def __del__(self):
            released.append(threading.get_ident())

    def mint():
        return store.add(
            Match(
                token="",
                text="Total",
                paragraph_index=0,
                heading_path=None,
                style="Normal",
                container="body",
                snippet="Total",
                handle=RangeHandle(),
            )
        )

    mine = session.call_operation(mint)
    theirs = other.call_operation(mint)
    assert store._owners == {mine: session_ident, theirs: other_ident}

    try:
        session.shutdown()

        assert mine not in store._items
        assert theirs in store._items, "an unrelated session's anchor was dropped"
        assert released == [session_ident], "the range died off its own worker"
    finally:
        other.shutdown()


def test_shutdown_leaves_another_sessions_worker_alone():
    first = ComWordSession()
    second = ComWordSession()
    first.guard(lambda: "first")
    second.guard(lambda: "second")
    second_ident = second._worker.ident()

    first.shutdown()

    assert _alive(second_ident)
    assert second.call_operation(lambda: "still here") == "still here"
    second.shutdown()


def test_a_closed_session_refuses_com_work():
    from word_mcp.errors import WordDisconnected

    session = ComWordSession()
    session.guard(lambda: "ok")
    session.shutdown()
    with pytest.raises(WordDisconnected):
        session.call_operation(lambda: "never")


def test_operation_deadline_is_one_minute(monkeypatch):
    from word_mcp import session as session_module

    session = ComWordSession()
    deadlines = []
    monkeypatch.setattr(session, "_call", lambda fn, timeout=None: deadlines.append(timeout))
    session.call_operation(lambda: None)
    assert deadlines == [60.0]
    assert session_module.OPERATION_TIMEOUT_SECONDS == 60.0
