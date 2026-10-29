"""The session's worker invariant: no live proxy leaves the COM thread."""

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
