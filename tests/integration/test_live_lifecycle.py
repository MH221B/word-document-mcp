"""Lifecycle checks restricted to the fixture's private Word instance."""

import json

import pytest
from docx import Document

from word_mcp import server

pytestmark = pytest.mark.integration


@pytest.fixture
def isolated(disposable, monkeypatch):
    session = disposable
    session.call_operation(lambda: setattr(session, "_test_app", session.doc().Application))
    monkeypatch.setattr(session, "applications", lambda: [session._test_app])
    monkeypatch.setattr(server, "SESSION", session)
    try:
        yield session
    finally:
        session.call_operation(lambda: setattr(session, "_test_app", None))


def call(tool, *args, **kwargs):
    result = json.loads(tool(*args, **kwargs))
    assert "error" not in result, result
    return result


def test_create_save_as_pdf_and_discard(isolated, tmp_path):
    session = isolated
    original_path = tmp_path / "created.docx"
    new_path = tmp_path / "renamed.docx"
    pdf_path = tmp_path / "export.pdf"
    sentinel = session.call_operation(lambda: (
        str(session.doc().FullName), str(session.doc().Content.Text)
    ))

    call(server.create_document, str(original_path))
    session.call_operation(lambda: session.doc().Content.InsertBefore("lifecycle marker"))
    found = call(server.find_text, "lifecycle marker")
    token = found["matches"][0]["token"]
    assert call(server.document_changes)["baseline"] == "established"
    saved = call(server.save_document_as, str(new_path))
    assert saved["stores_reset"] and saved["saved_as"]["path"].casefold() == str(new_path).casefold()
    assert "error" in json.loads(server.read_range({"token": token}))
    assert call(server.document_changes)["baseline"] == "established"
    session.call_operation(lambda: session.doc().Content.InsertBefore("unsaved text "))
    before = call(server.document_status)
    result = call(server.export_pdf, str(pdf_path))
    after = call(server.document_status)
    assert pdf_path.read_bytes().startswith(b"%PDF")
    assert result["pinned_unchanged"] and result["saved_state_unchanged"]
    assert before["saved"] is False and after["saved"] is False
    assert before["autosave"] == after["autosave"]
    assert json.loads(server.close_document())["error"]["code"] == "confirmation_required"
    assert call(server.close_document, confirm=True)["discarded_unsaved"]
    assert session.pinned() is None
    # Only the original disposable fixture remains open and unchanged.
    actual = session.call_operation(lambda: [
        (str(d.FullName), str(d.Content.Text)) for d in session._test_app.Documents
    ])
    assert sentinel in actual


def test_open_activate_and_selection(isolated, tmp_path):
    session = isolated
    first_path = session.pinned().path
    second_path = tmp_path / "second.docx"
    document = Document()
    document.add_paragraph("Second document selection.")
    document.save(second_path)
    original = session.call_operation(lambda: str(session.doc().Content.Text))
    opened = call(server.open_document, str(second_path), activate=True)
    assert not opened["already_open"] and opened["closed_existing"] is False
    assert call(server.open_document, str(second_path))["already_open"]
    selection = call(server.get_selection)
    assert selection["document"]["path"].casefold() == str(second_path).casefold()
    moved = call(server.navigate_selection, action="go_to", unit="page", page=1)
    assert moved["page"] == 1
    call(server.activate_document, first_path)
    assert session.call_operation(lambda: str(session.doc().Content.Text)) == original
    # Leave the fixture pinned; close only the second disposable document.
    session.call_operation(lambda: [
        d.Close(SaveChanges=0) for d in session._test_app.Documents
        if str(d.FullName).casefold() == str(second_path).casefold()
    ])


def test_selection_rejects_active_other_document(isolated, tmp_path):
    session = isolated
    path = tmp_path / "other.docx"
    Document().save(path)
    session.call_operation(lambda: session._test_app.Documents.Open(str(path)))
    result = json.loads(server.get_selection())
    assert result["error"]["code"] == "invalid_argument"
    session.call_operation(lambda: [
        d.Close(SaveChanges=0) for d in session._test_app.Documents
        if str(d.FullName).casefold() == str(path).casefold()
    ])


def test_autosave_requires_confirmation(isolated):
    result = json.loads(server.set_autosave(True))
    assert result["error"]["code"] == "confirmation_required"
    result = json.loads(server.set_autosave(False, confirm=True))
    if "error" in result:
        assert result["error"]["code"] == "unsupported_on_this_build"
    else:
        assert result["autosave"] is False


def test_pdf_export_keeps_saved_state_and_file(isolated, tmp_path):
    path = isolated.pinned().path
    before = open(path, "rb").read()
    state = call(server.document_status)["saved"]
    result = call(server.export_pdf, str(tmp_path / "saved.pdf"))
    assert result["saved_state_unchanged"]
    assert call(server.document_status)["saved"] == state
    assert open(path, "rb").read() == before


def test_selection_move_and_extend(isolated):
    session = isolated
    session.call_operation(lambda: session.doc().Activate())
    call(server.navigate_selection, action="go_to", unit="page", page=1)
    moved = call(server.navigate_selection, action="move", unit="character", count=1)
    extended = call(server.navigate_selection, action="move", unit="character", count=2, extend=True)
    assert extended["end"] > moved["end"]


def test_close_with_save_requires_named_document(isolated, tmp_path):
    call(server.create_document)
    assert json.loads(server.close_document(save=True))["error"]["code"] == "invalid_argument"
    path = tmp_path / "named.docx"
    call(server.save_document_as, str(path))
    isolated.call_operation(lambda: isolated.doc().Content.InsertBefore("save on close"))
    assert call(server.close_document, save=True)["saved"] is True
    assert "save on close" in "\n".join(p.text for p in Document(path).paragraphs)
