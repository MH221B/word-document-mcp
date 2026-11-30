from types import SimpleNamespace as NS

import pytest

from word_mcp.errors import ConfirmationRequired, InvalidArgument
from word_mcp.operations import lifecycle


class Doc:
    Saved = False
    ReadOnly = False
    ProtectionType = -1
    TrackRevisions = False
    Name = "a.docx"

    def __init__(self, path):
        self.FullName = str(path)
        self.closed = False
        self.activated = False

    def Activate(self):
        self.activated = True

    def Close(self, SaveChanges):
        self.closed = True


class Session:
    def __init__(self, doc):
        self.current = doc
        self.info = NS(name=doc.Name, path=doc.FullName, read_only=False, protected=False)
        self.application = NS(Documents=[doc])

    def guard(self, fn):
        return fn()

    def doc(self):
        return self.current

    def app(self):
        return self.application

    def applications(self):
        return [self.application]

    def pinned(self):
        return self.info

    def require_writable(self):
        pass

    def adopt(self, doc):
        self.current = doc
        return self.info

    def unpin(self):
        self.current = None


def test_open_reuses_an_existing_open_document(tmp_path):
    path = tmp_path / "a.docx"
    path.write_bytes(b"test")
    doc = Doc(path)
    result = lifecycle.open_document(Session(doc), str(path))
    assert result["already_open"] and doc.activated


def test_close_refuses_discard_then_reports_it(tmp_path):
    doc = Doc(tmp_path / "a.docx")
    session = Session(doc)
    with pytest.raises(ConfirmationRequired):
        lifecycle.close_document(session)
    assert not doc.closed and session.doc() is doc
    assert lifecycle.close_document(session, confirm=True)["discarded_unsaved"]
    assert doc.closed and session.current is None


def test_destination_guards_before_any_write(tmp_path):
    path = tmp_path / "a.docx"
    path.write_bytes(b"existing")
    session = Session(Doc(path))
    with pytest.raises(InvalidArgument):
        lifecycle.save_document_as(session, str(path), confirm=True)
    other = tmp_path / "other.docx"
    other.write_bytes(b"existing")
    with pytest.raises(ConfirmationRequired):
        lifecycle.save_document_as(session, str(other))
    with pytest.raises(InvalidArgument):
        lifecycle.export_pdf(session, str(tmp_path / "x.txt"))
    assert path.read_bytes() == b"existing" and other.read_bytes() == b"existing"


def test_status_without_autosave_and_autosave_confirmation(tmp_path):
    session = Session(Doc(tmp_path / "a.docx"))
    assert lifecycle.document_status(session)["autosave"] is None
    with pytest.raises(ConfirmationRequired):
        lifecycle.set_autosave(session, True)


def test_selection_refuses_a_different_active_document(tmp_path):
    session = Session(Doc(tmp_path / "a.docx"))
    session.application.ActiveDocument = Doc(tmp_path / "other.docx")
    with pytest.raises(InvalidArgument):
        lifecycle.get_selection(session)
