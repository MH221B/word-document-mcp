"""Explicit document lifecycle and window operations."""

from pathlib import Path

from word_mcp.errors import (
    ConfirmationRequired, DocumentAmbiguous, DocumentNotFound, InvalidArgument,
    UnsupportedOnThisBuild, WordMcpError,
)
from word_mcp.operations.markdown import _active_selection


def _path(path):
    if not path or not path.strip():
        raise InvalidArgument("A nonempty path is required.")
    return Path(path).expanduser().resolve()


def _same_path(left, right):
    return str(_path(str(left))).replace("/", "\\").casefold() == str(right).replace("/", "\\").casefold()


def _open_documents(session):
    for app in session.applications():
        for doc in session.guard(lambda a=app: list(a.Documents)):
            yield doc


def _destination(session, path, confirm):
    target = _path(path)
    if not target.parent.is_dir():
        raise InvalidArgument("Destination directory does not exist.", path=str(target))
    for doc in _open_documents(session):
        if _same_path(session.guard(lambda d=doc: d.FullName), target):
            raise InvalidArgument("Destination is already open in Word.", path=str(target))
    if target.exists():
        if not target.is_file():
            raise InvalidArgument("Destination is not a file.", path=str(target))
        if not confirm:
            raise ConfirmationRequired("Destination exists; pass confirm=true to replace it.",
                                       path=str(target))
    return target


def create_document(session, path="", template="", confirm=False):
    if template and not _path(template).is_file():
        raise InvalidArgument("Template does not exist.", template=template)
    target = _destination(session, path, confirm) if path else None
    app = session.app()
    doc = session.guard(lambda: app.Documents.Add(Template=str(_path(template)))
                        if template else app.Documents.Add())
    try:
        if target:
            session.guard(lambda: doc.SaveAs2(str(target)))
        info = session.adopt(doc)
    except BaseException:
        # This document was just created by this call, never a user's open file.
        try:
            session.guard(lambda: doc.Close(SaveChanges=0))
        except Exception:
            pass
        raise
    return {"created": info.__dict__, "pinned": info.__dict__,
            "saved_path": str(target) if target else None}


def open_document(session, path, activate=True):
    target = _path(path)
    if not target.is_file():
        raise InvalidArgument("Document does not exist.", path=str(target))
    previous = session.pinned()
    matches = [doc for doc in _open_documents(session)
               if _same_path(session.guard(lambda d=doc: d.FullName), target)]
    if len(matches) > 1:
        raise DocumentAmbiguous("This document is open in multiple Word instances.", path=str(target))
    already_open = bool(matches)
    doc = matches[0] if matches else session.guard(
        lambda: session.app().Documents.Open(str(target), ReadOnly=False)
    )
    if activate:
        session.guard(lambda: doc.Activate())
    info = session.adopt(doc)
    return {"opened": info.__dict__, "already_open": already_open,
            "closed_existing": False, "previous_pin": previous.__dict__ if previous else None}


def activate_document(session, path_or_name):
    if not path_or_name:
        raise InvalidArgument("A document name or path is required.")
    matches = []
    for doc in _open_documents(session):
        info = session.guard(lambda d=doc: session._info_for(d))
        if session._same(info, path_or_name):
            matches.append(doc)
    if not matches:
        raise DocumentNotFound("No open document matches.", requested=path_or_name)
    if len(matches) > 1:
        raise DocumentAmbiguous("More than one open document matches.", requested=path_or_name)
    doc = matches[0]
    session.guard(lambda: doc.Activate())
    info = session.adopt(doc)
    return {"activated": info.__dict__, "pinned": info.__dict__}


def close_document(session, save=False, confirm=False):
    doc = session.doc()
    info = session.pinned()
    saved = bool(session.guard(lambda: doc.Saved))
    if not save and not saved and not confirm:
        raise ConfirmationRequired("Closing would discard unsaved changes; pass confirm=true or save=true.",
                                   saved=False, path=info.path)
    if save:
        session.require_writable()
        # Never let Word prompt for a filename or silently choose one.
        if not str(session.guard(lambda: doc.Path)):
            raise InvalidArgument("Save this untitled document with save_document_as first.")
        session.guard(lambda: doc.Save())
    session.guard(lambda: doc.Close(SaveChanges=0))
    session.unpin()
    return {"closed": info.name, "saved": bool(save), "discarded_unsaved": not save and not saved}


def save_document_as(session, path, confirm=False):
    doc = session.doc()
    session.require_writable()
    target = _destination(session, path, confirm)
    before = session.pinned().path
    try:
        session.guard(lambda: doc.SaveAs2(str(target)))
        info = session.adopt(doc)
    except WordMcpError as exc:
        exc.details["identity_may_have_changed"] = True
        raise
    return {"saved_as": info.__dict__, "previous_path": before,
            "identity_changed": before != info.path,
            "stores_to_reset": ["tokens", "history", "context_baseline", "index", "inventory"]}


def export_pdf(session, path, confirm=False):
    target = _path(path)
    if target.suffix.lower() != ".pdf":
        raise InvalidArgument("path must end in .pdf.", path=str(target))
    target = _destination(session, path, confirm)
    doc = session.doc()
    before_path = str(session.guard(lambda: doc.FullName))
    before_saved = bool(session.guard(lambda: doc.Saved))
    session.guard(lambda: doc.ExportAsFixedFormat(
        OutputFileName=str(target), ExportFormat=17, OpenAfterExport=False
    ))
    after_path = str(session.guard(lambda: doc.FullName))
    after_saved = bool(session.guard(lambda: doc.Saved))
    if not target.is_file() or target.stat().st_size == 0:
        raise WordMcpError("Word did not produce a PDF file.", path=str(target))
    if before_path != after_path or before_saved != after_saved:
        raise WordMcpError("Export changed the document identity or saved state; reread it.",
                           exported=str(target), identity_changed=before_path != after_path,
                           saved_state_changed=before_saved != after_saved)
    return {"exported": str(target), "bytes": target.stat().st_size,
            "pinned_unchanged": True, "saved_state_unchanged": True, "range": "whole document"}


def document_status(session):
    doc = session.doc()
    try:
        autosave = bool(session.guard(lambda: doc.AutoSaveOn))
    except AttributeError:
        autosave = None
    except WordMcpError as exc:
        if type(exc) is not WordMcpError:
            raise
        autosave = None
    try:
        window = {"caption": str(session.guard(lambda: doc.ActiveWindow.Caption)),
                  "view": int(session.guard(lambda: doc.ActiveWindow.View.Type))}
    except AttributeError:
        window = {"caption": None, "view": None}
    except WordMcpError as exc:
        if type(exc) is not WordMcpError:
            raise
        window = {"caption": None, "view": None}
    return {"document": session.pinned().__dict__, "saved": bool(session.guard(lambda: doc.Saved)),
            "autosave": autosave, "track_revisions": bool(session.guard(lambda: doc.TrackRevisions)),
            "protection_type": int(session.guard(lambda: doc.ProtectionType)), "window": window}


def set_autosave(session, enabled, confirm=False):
    if not confirm:
        raise ConfirmationRequired("Changing AutoSave changes persistence; pass confirm=true.")
    doc = session.doc()
    session.require_writable()
    try:
        session.guard(lambda: setattr(doc, "AutoSaveOn", bool(enabled)))
        actual = bool(session.guard(lambda: doc.AutoSaveOn))
    except AttributeError as exc:
        raise UnsupportedOnThisBuild("AutoSave is unavailable for this document or Word build.",
                                     enabled=bool(enabled)) from exc
    except WordMcpError as exc:
        if type(exc) is not WordMcpError:
            raise
        raise UnsupportedOnThisBuild("AutoSave is unavailable for this document or Word build.",
                                     enabled=bool(enabled)) from exc
    if actual != bool(enabled):
        raise UnsupportedOnThisBuild("Word did not apply the requested AutoSave state.", autosave=actual)
    return {"autosave": actual, "warning": "Later edits may persist immediately." if actual else None}


SELECTION_UNITS = {"character": 1, "word": 2, "sentence": 3, "paragraph": 4, "line": 5, "story": 6}
GOTO_WHAT = {"page": 1, "line": 3, "section": 4, "bookmark": -1}


def get_selection(session):
    selection = _active_selection(session, session.doc())
    rng = session.guard(lambda: selection.Range)
    return {"start": int(session.guard(lambda: rng.Start)), "end": int(session.guard(lambda: rng.End)),
            "text": str(session.guard(lambda: rng.Text))[:500],
            "page": int(session.guard(lambda: selection.Information(3))),
            "document": session.pinned().__dict__}


def navigate_selection(session, action="move", unit="paragraph", count=1, page=1, bookmark="", extend=False):
    if action == "move":
        if unit not in SELECTION_UNITS:
            raise InvalidArgument("Unknown selection unit.", allowed=sorted(SELECTION_UNITS))
    elif action == "go_to":
        if unit not in GOTO_WHAT:
            raise InvalidArgument("Unknown navigation unit.", allowed=sorted(GOTO_WHAT))
        if unit == "bookmark" and not bookmark:
            raise InvalidArgument("A bookmark name is required.")
        if unit != "bookmark" and page < 1:
            raise InvalidArgument("Navigation position must be positive.")
        if extend:
            raise InvalidArgument("extend is only supported for move.")
    else:
        raise InvalidArgument("Unknown navigation action.", allowed=["move", "go_to"])
    selection = _active_selection(session, session.doc())
    if action == "move":
        if extend:
            session.guard(lambda: selection.MoveEnd(Unit=SELECTION_UNITS[unit], Count=count))
        else:
            session.guard(lambda: selection.Move(Unit=SELECTION_UNITS[unit], Count=count))
    elif unit == "bookmark":
        session.guard(lambda: selection.GoTo(What=-1, Name=bookmark))
    else:
        session.guard(lambda: selection.GoTo(What=GOTO_WHAT[unit], Which=1, Count=page))
    return get_selection(session)
