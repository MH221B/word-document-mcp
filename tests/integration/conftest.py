"""Disposable Word documents for opt-in live tests.

One hidden Word instance is started per test session. Each write test opens its
own unique temp copy inside that instance, so a test never pins or edits a
document the user has open and no test can see another test's edits. The
predictable document is built by code, so its paragraph numbers and structure
are known without relying on a tracked sample.

A skip is reserved for Word genuinely not being available. Once ``DispatchEx``
works, a failure to open or pin a document is a test failure, not a skip: hiding
it was what let the legacy suite drift into permanent skips on this machine.
"""

from __future__ import annotations

import base64
import shutil
import threading
import uuid
from dataclasses import dataclass
from pathlib import Path

import pytest
import win32com.client

from word_mcp.session import ComWordSession
from word_mcp.worker import ComWorker

SOURCE = Path(__file__).resolve().parents[2] / "samples" / "plain.docx"

# The same 1x1 PNG trick as samples/make_samples.py: no binary is committed.
DOT_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII="
)


@dataclass(frozen=True)
class LiveDocument:
    """A pinned disposable document and the structure its builder promised."""

    session: ComWordSession
    path: Path
    name: str
    manifest: dict

    def __getitem__(self, key):
        return self.manifest[key]


class WordHost:
    """One hidden Word instance confined to one STA thread.

    `app` is deliberately not exposed. Every call takes a callable and runs it
    on the worker with the application proxy; only ``None`` ever crosses back,
    so a test thread can never hold or return a COM object. Calls carry the
    same long operation deadline the server uses, so a stuck Word reports a
    timeout instead of hanging pytest forever.
    """

    TIMEOUT_SECONDS = 300.0

    def __init__(self) -> None:
        self._worker = ComWorker(name="word-live-fixture")
        try:
            self._worker.call(self._start, timeout=self.TIMEOUT_SECONDS)
        except BaseException:
            self._worker.shutdown()
            raise

    def _start(self):
        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        self._app = app

    def run(self, fn) -> None:
        """Run `fn(app)` on the COM worker and discard any COM result."""
        def invoke():
            fn(self._app)
            return None

        self._worker.call(invoke, timeout=self.TIMEOUT_SECONDS)

    def thread_id(self) -> int | None:
        return self._worker.ident()

    def shutdown(self) -> None:
        try:
            # Closing documents and dropping the application proxy happen on
            # the owning apartment, so CoUninitialize below has nothing live to
            # release while Word is already shutting down.
            self._worker.call(self._stop, timeout=self.TIMEOUT_SECONDS)
        finally:
            self._worker.shutdown()

    def _stop(self) -> None:
        try:
            self._close_all(self._app)
        finally:
            self._app = None

    @staticmethod
    def _close_all(app) -> None:
        try:
            # The loop's last document otherwise remains alive during Quit.
            # Delete the complete collection even if closing a document fails.
            docs = list(app.Documents)
            try:
                while docs:
                    doc = docs.pop()
                    try:
                        doc.Close(SaveChanges=0)
                    finally:
                        del doc
            finally:
                del docs
        finally:
            app.Quit(SaveChanges=0)


@pytest.fixture(scope="session")
def word_app():
    """The one hidden Word instance every live test shares.

    The instance is created, used and quit on its own COM worker. The pytest
    thread never receives a Word proxy: `run` is the only way in. That is the
    same apartment rule the server enforces, and it is what makes the live
    suite a check of the worker rather than a bypass of it.
    """
    try:
        host = WordHost()
    except Exception as exc:  # noqa: BLE001 - the one legitimate skip
        pytest.skip(f"Word automation is not available: {exc}")
    try:
        yield host
    finally:
        host.shutdown()


def _session_worker_threads() -> set[int]:
    """Ids of session workers alive right now, except the server's own."""
    from word_mcp import server

    server_worker = getattr(server.SESSION, "_worker", None)
    server_ident = server_worker.ident() if server_worker is not None else None
    return {
        thread.ident
        for thread in threading.enumerate()
        if thread.name.startswith("word-com")
        and thread.is_alive()
        and thread.ident != server_ident
    }


def _stale_token_owners() -> set[int]:
    """Threads that minted anchor tokens and are gone now.

    Anchor tokens hold live COM ranges. One left behind after its worker stops
    is released later, off the apartment that created it, so a dead owner is a
    teardown bug even when the worker thread itself was joined.
    """
    from word_mcp import inspect

    alive = {thread.ident for thread in threading.enumerate() if thread.is_alive()}
    return {
        owner for owner in inspect.TOKENS._owners.values() if owner not in alive
    }


@pytest.fixture(autouse=True)
def no_leaked_session_workers():
    """Every fixture-created session must stop its worker at teardown.

    This autouse finalizer runs after the function and module fixtures, so it
    sees the state the next test would start from. ``word-com`` is the name
    ComWordSession gives its worker; ``word-live-fixture`` is the shared Word
    host thread and the server's own session is process-lived, so neither is
    counted. It also checks anchor tokens: a token whose minting worker is
    gone would release its COM range after CoUninitialize.
    """
    before = _session_worker_threads()
    yield
    leaked = _session_worker_threads() - before
    assert not leaked, f"{len(leaked)} session worker thread(s) survived teardown"
    stale = _stale_token_owners()
    assert not stale, (
        f"anchor token(s) outlived worker thread(s) {sorted(stale)}; "
        "teardown must drop them on the owning worker"
    )


def _attach(host: WordHost, path: Path) -> ComWordSession:
    """Open the copy in our own instance and pin it by its unique name.

    If pinning fails, the session's worker is stopped and the opened copy is
    closed here rather than left in Word for the whole session.
    """
    session: ComWordSession | None = None
    try:
        host.run(lambda app: app.Documents.Open(str(path), ReadOnly=False))
        session = ComWordSession()
        session.pin(path.name)
    except BaseException:
        if session is not None:
            session.shutdown()
        try:
            host.run(lambda app: _close_path(app, path))
        except Exception:  # noqa: BLE001 - the original error is the useful one
            pass
        path.unlink(missing_ok=True)
        raise
    return session


def _detach(host: WordHost, session: ComWordSession, path: Path) -> None:
    try:
        session.unpin()
    except Exception:  # noqa: BLE001
        pass
    # Release cached ranges on their own apartment while the document is still
    # open, then stop the worker. Left running, every session leaks one STA
    # thread whose CoUninitialize later runs against a Word instance that has
    # already quit.
    try:
        session.shutdown()
    except Exception:  # noqa: BLE001
        pass
    try:
        host.run(lambda app: _close_path(app, path))
    except Exception:  # noqa: BLE001
        pass
    path.unlink(missing_ok=True)


def _close_path(app, path: Path) -> None:
    for doc in list(app.Documents):
        if Path(str(doc.FullName)).resolve() == path.resolve():
            doc.Close(SaveChanges=0)


@pytest.fixture()
def disposable(word_app, tmp_path) -> ComWordSession:
    """A fresh copy of samples/plain.docx, opened in the shared hidden instance."""
    if not SOURCE.exists():
        pytest.skip(f"missing fixture {SOURCE}")
    target = tmp_path / f"word-mcp-{uuid.uuid4().hex[:8]}.docx"
    shutil.copy2(SOURCE, target)
    session = _attach(word_app, target)
    try:
        yield session
    finally:
        _detach(word_app, session, target)


def build_predictable(path: Path) -> dict:
    """Write a small document with headings, anchors, an image and one section.

    The manifest is the contract for the live tests: paragraph numbers, heading
    levels and counts are read from it instead of from a tracked sample that the
    tests then silently depend on.
    """
    from docx import Document
    from docx.shared import Inches

    png = path.parent / f"{path.stem}.png"
    png.write_bytes(DOT_PNG)
    doc = Document()
    doc.add_heading("Overview", level=1)
    doc.add_paragraph("Total riders: 5")
    doc.add_paragraph("Second item in the body.")
    doc.add_heading("Risks", level=1)
    doc.add_paragraph("Total risks: 2")
    doc.add_paragraph("First item in the body.")
    doc.add_paragraph("Totals")
    doc.add_picture(str(png), width=Inches(0.05))
    doc.save(path)
    body = [
        "Overview", "Total riders: 5", "Second item in the body.",
        "Risks", "Total risks: 2", "First item in the body.", "Totals",
    ]
    return {
        "headings": [
            {"text": "Overview", "level": 1, "paragraph_index": 0},
            {"text": "Risks", "level": 1, "paragraph_index": 3},
        ],
        "paragraphs": len(body) + 1,  # the image paragraph
        "images": 1,
        "sections": 1,
        "find": {"Total": sum(1 for text in body if "Total" in text)},
        "anchors": {
            "riders": "Total riders",
            "risks": "Total risks",
            "second": "Second item",
            "first": "First item",
            "totals": "Totals",
        },
    }


def build_markdown_document(path: Path) -> dict:
    """A document for insertion/replacement: image, section break, final heading.

    `Body` holds the image and is the replacement target. `Tail` is followed by a
    section break, and `Final` is the last heading in the second section, so its
    body is empty and it tests section-end placement at the story end.
    """
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.shared import Inches

    png = path.parent / f"{path.stem}.png"
    png.write_bytes(DOT_PNG)
    doc = Document()
    doc.add_heading("Intro", level=1)
    doc.add_paragraph("Intro body.")
    doc.add_heading("Body", level=1)
    doc.add_paragraph("Body paragraph one.")
    doc.add_paragraph("Body paragraph two.")
    doc.add_picture(str(png), width=Inches(0.05))
    doc.add_heading("Tail", level=1)
    doc.add_paragraph("Tail body.")
    doc.add_section(WD_SECTION.NEW_PAGE)
    doc.add_heading("Final", level=1)
    doc.save(path)
    png.unlink(missing_ok=True)
    return {
        "headings": ["Intro", "Body", "Tail", "Final"],
        "sections": 2,
        "images": 1,
        "body": "Body",
        "empty_body": "Final",
    }


@pytest.fixture()
def markdown_document(word_app, tmp_path) -> LiveDocument:
    """A fresh document per test: insertion and replacement both mutate it."""
    path = tmp_path / f"word-mcp-markdown-{uuid.uuid4().hex[:8]}.docx"
    manifest = build_markdown_document(path)
    session = _attach(word_app, path)
    try:
        yield LiveDocument(session=session, path=path, name=path.name, manifest=manifest)
    finally:
        _detach(word_app, session, path)


@pytest.fixture(scope="module")
def predictable_document(word_app, tmp_path_factory) -> LiveDocument:
    """A fresh code-built document per test module, opened in the shared instance."""
    folder = tmp_path_factory.mktemp("predictable")
    path = folder / f"word-mcp-predictable-{uuid.uuid4().hex[:8]}.docx"
    manifest = build_predictable(path)
    session = _attach(word_app, path)
    try:
        yield LiveDocument(session=session, path=path, name=path.name, manifest=manifest)
    finally:
        _detach(word_app, session, path)
        (folder / f"{path.stem}.png").unlink(missing_ok=True)


def build_tables(path: Path) -> dict:
    """Two tables: one with a merged, empty and multi-paragraph cell, one plain.

    The merged table proves the read matrix places a merged cell once and names
    the grid position Word refuses. The plain table is the working surface for
    formatting and destructive actions, so a merge elsewhere cannot confound
    them.
    """
    from docx import Document

    doc = Document()
    doc.add_heading("Tables", level=1)
    doc.add_paragraph("Before the tables.")

    complex_table = doc.add_table(rows=5, cols=3)
    complex_table.style = "Table Grid"
    for column, text in enumerate(("Name", "Qty", "Note")):
        complex_table.cell(0, column).text = text
    complex_table.cell(1, 0).text = "Alpha"
    complex_table.cell(1, 1).text = "1"
    complex_table.cell(1, 2).text = ""
    complex_table.cell(2, 0).text = "Beta"
    complex_table.cell(2, 1).text = "2"
    note = complex_table.cell(2, 2)
    note.paragraphs[0].text = "two"
    note.add_paragraph("paragraphs")
    merged = complex_table.cell(3, 0).merge(complex_table.cell(3, 1))
    merged.text = "Merged region"
    complex_table.cell(3, 2).text = "3"
    complex_table.cell(4, 0).text = "Gamma"
    complex_table.cell(4, 1).text = "3"
    complex_table.cell(4, 2).text = ""

    doc.add_paragraph("Between the tables.")
    working = doc.add_table(rows=4, cols=3)
    working.style = "Table Grid"
    data = (
        ("Name", "Score", "Rank"),
        ("C", "3", "iii"),
        ("A", "1", "i"),
        ("B", "2", "ii"),
    )
    for row, values in enumerate(data):
        for column, text in enumerate(values):
            working.cell(row, column).text = text

    doc.add_paragraph("Vertical merge.")
    vertical = doc.add_table(rows=4, cols=2)
    vertical.style = "Table Grid"
    vertical_cells = (
        ("Top", "a"),
        ("Merged", "b"),
        ("cleared", "c"),
        ("Bottom", "d"),
    )
    for row, values in enumerate(vertical_cells):
        for column, text in enumerate(values):
            vertical.cell(row, column).text = text
    vertical_merged = vertical.cell(1, 0).merge(vertical.cell(2, 0))
    vertical_merged.text = "Vertical"

    doc.add_paragraph("After the tables.")
    doc.add_heading("End", level=1)
    doc.save(path)
    return {
        "tables": 3,
        "sections": 1,
        "headings": ["Tables", "End"],
        "complex": {
            "rows": 5,
            "columns": 3,
            "cells": [
                ["Name", "Qty", "Note"],
                ["Alpha", "1", ""],
                ["Beta", "2", "two\rparagraphs"],
                ["Merged region", "3", ""],
                ["Gamma", "3", ""],
            ],
            "merged_positions": [{"row": 4, "column": 2}],
            "empty_cell": [2, 3],
            "multi_paragraph_cell": [3, 3],
            "merged_origin": [4, 1],
        },
        "working": {
            "rows": 4,
            "columns": 3,
            "cells": [
                ["Name", "Score", "Rank"],
                ["C", "3", "iii"],
                ["A", "1", "i"],
                ["B", "2", "ii"],
            ],
        },
        "vertical": {
            "rows": 4,
            "columns": 2,
            "cells": [
                ["Top", "a"],
                ["Vertical", "b"],
                ["", "c"],
                ["Bottom", "d"],
            ],
            "merged_positions": [{"row": 3, "column": 1}],
        },
    }


@pytest.fixture()
def tables_document(word_app, tmp_path) -> LiveDocument:
    """A fresh table document per test: every action mutates it."""
    path = tmp_path / f"word-mcp-tables-{uuid.uuid4().hex[:8]}.docx"
    manifest = build_tables(path)
    session = _attach(word_app, path)
    try:
        yield LiveDocument(session=session, path=path, name=path.name, manifest=manifest)
    finally:
        _detach(word_app, session, path)


def build_cell_safety(path: Path) -> dict:
    """A table whose cells hold an inline picture and a nested table.

    Replacing either cell's `Range.Text` destroys content a text revert cannot
    restore, so both are guard surfaces. A plain table is the control: its cells
    have no nested content and must still be writable without confirm.
    """
    from docx import Document
    from docx.shared import Inches

    png = path.parent / f"{path.stem}.png"
    png.write_bytes(DOT_PNG)
    doc = Document()
    doc.add_heading("Cell safety", level=1)
    doc.add_paragraph("Before the guarded table.")

    guarded = doc.add_table(rows=2, cols=1)
    guarded.style = "Table Grid"
    picture_cell = guarded.cell(0, 0)
    picture_cell.paragraphs[0].add_run().add_picture(str(png), width=Inches(0.05))
    nested_cell = guarded.cell(1, 0)
    nested_cell.text = ""
    nested = nested_cell.add_table(rows=1, cols=1)
    nested.cell(0, 0).text = "nested"

    doc.add_paragraph("Between the tables.")
    plain = doc.add_table(rows=1, cols=1)
    plain.style = "Table Grid"
    plain.cell(0, 0).text = "plain"

    doc.save(path)
    png.unlink(missing_ok=True)
    return {
        "tables": 2,
        "picture_cell": [1, 1],
        "nested_cell": [2, 1],
        "plain_cell": [1, 1],
        "plain_table": 2,
    }


@pytest.fixture()
def cell_safety_document(word_app, tmp_path) -> LiveDocument:
    """A fresh guarded-cell document per test: each write may remove content."""
    path = tmp_path / f"word-mcp-cells-{uuid.uuid4().hex[:8]}.docx"
    manifest = build_cell_safety(path)
    session = _attach(word_app, path)
    try:
        yield LiveDocument(session=session, path=path, name=path.name, manifest=manifest)
    finally:
        _detach(word_app, session, path)


def build_sections(path: Path) -> dict:
    """A document with duplicate headings, table decoys and a section break.

    The table cells carry Heading 2 paragraphs on purpose: they are headings in
    Word's paragraph list, so they prove the body-heading filter. `Final` is the
    last paragraph, which has no body.
    """
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.enum.style import WD_STYLE_TYPE

    doc = Document()
    doc.add_heading("Alpha", level=1)
    doc.add_paragraph("Alpha body one.")
    doc.add_paragraph("Alpha body two.")
    doc.add_section(WD_SECTION.NEW_PAGE)
    doc.add_heading("Beta", level=1)
    doc.add_paragraph("Beta body.")
    doc.add_paragraph("Bullet item", style="List Bullet")
    doc.add_paragraph("Number item", style="List Number")
    doc.add_paragraph("Quoted line", style="Quote")
    code = doc.styles.add_style("Code", WD_STYLE_TYPE.PARAGRAPH)
    code.base_style = doc.styles["Normal"]
    doc.add_paragraph("code line", style=code)

    doc.add_heading("Overview", level=2)
    doc.add_paragraph("First overview body.")
    doc.add_heading("Overview", level=2)
    doc.add_paragraph("Second overview body.")

    table = doc.add_table(rows=2, cols=1)
    table.style = "Table Grid"
    for row, text in enumerate(("Overview", "Decoy")):
        cell = table.cell(row, 0)
        cell.text = ""
        paragraph = cell.paragraphs[0]
        paragraph.style = doc.styles["Heading 2"]
        paragraph.add_run(text)

    doc.add_heading("Overview of risks", level=2)
    doc.add_paragraph("Risks body.")
    doc.add_paragraph("A caption line.", style="Caption")
    doc.add_heading("Final", level=2)
    doc.save(path)
    return {
        "duplicates": 2,
        "table_decoys": 2,
        "sections": 2,
        "final_heading": "Final",
    }


@pytest.fixture()
def sections_document(word_app, tmp_path) -> LiveDocument:
    """A code-built document for Task 6's boundaries and style roles.

    Function-scoped so the style-copy test cannot change the roles another test
    observes.
    """
    path = tmp_path / f"word-mcp-sections-{uuid.uuid4().hex[:8]}.docx"
    manifest = build_sections(path)
    session = _attach(word_app, path)
    try:
        yield LiveDocument(session=session, path=path, name=path.name, manifest=manifest)
    finally:
        _detach(word_app, session, path)


def build_header_footer(path: Path) -> dict:
    """A body plus a header holding a picture and a PAGE field, and a footer.

    Replacing either story's `Range.Text` deletes those objects, which is what
    the header/footer removal guard must refuse without `confirm`.
    """
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches

    png = path.parent / f"{path.stem}.png"
    png.write_bytes(DOT_PNG)
    doc = Document()
    doc.add_paragraph("Note anchor line.")
    doc.add_paragraph("Second body line.")

    section = doc.sections[0]
    header = section.header.paragraphs[0]
    header.add_run("Header ")
    header.add_run().add_picture(str(png), width=Inches(0.05))
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), " PAGE ")
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = "1"
    run.append(text)
    field.append(run)
    header._p.append(field)

    footer = section.footer.paragraphs[0]
    footer.add_run("Footer ")
    footer.add_run().add_picture(str(png), width=Inches(0.05))

    doc.save(path)
    png.unlink(missing_ok=True)
    return {
        "anchor": "Note anchor line.",
        "header_images": 1,
        "header_fields": 1,
        "footer_images": 1,
    }


@pytest.fixture()
def header_footer_document(word_app, tmp_path) -> LiveDocument:
    """A fresh document per test: each header/footer write mutates it."""
    path = tmp_path / f"word-mcp-header-{uuid.uuid4().hex[:8]}.docx"
    manifest = build_header_footer(path)
    session = _attach(word_app, path)
    try:
        yield LiveDocument(session=session, path=path, name=path.name, manifest=manifest)
    finally:
        _detach(word_app, session, path)


def build_linked_header_footer(path: Path) -> dict:
    """Two sections; section 2's primary header links to section 1's.

    Section 1's header holds a picture and a PAGE field, and section 2 declares
    no header part of its own, which is how Word represents "link to previous".
    Writing section 2's header therefore reaches the same story object and would
    edit section 1, which the conservative refusal must prevent.
    """
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches

    png = path.parent / f"{path.stem}.png"
    png.write_bytes(DOT_PNG)
    doc = Document()
    doc.add_paragraph("First section body.")

    header = doc.sections[0].header.paragraphs[0]
    header.add_run("Previous header ")
    header.add_run().add_picture(str(png), width=Inches(0.05))
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), " PAGE ")
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = "1"
    run.append(text)
    field.append(run)
    header._p.append(field)

    doc.add_section(WD_SECTION.NEW_PAGE)
    doc.add_paragraph("Second section body.")
    doc.save(path)
    png.unlink(missing_ok=True)
    return {
        "sections": 2,
        "previous_header_text": "Previous header ",
        "header_images": 1,
        "header_fields": 1,
    }


@pytest.fixture()
def linked_header_footer_document(word_app, tmp_path) -> LiveDocument:
    """A fresh two-section document whose second header links to the first."""
    path = tmp_path / f"word-mcp-linked-header-{uuid.uuid4().hex[:8]}.docx"
    manifest = build_linked_header_footer(path)
    session = _attach(word_app, path)
    try:
        yield LiveDocument(session=session, path=path, name=path.name, manifest=manifest)
    finally:
        _detach(word_app, session, path)
