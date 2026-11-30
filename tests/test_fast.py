"""Focused checks for the fast-path fixes. No Word required."""

import pytest

from word_mcp import errors
from word_mcp.comfast import raw_items
from word_mcp.docindex import StructureIndex
from word_mcp.errors import MacrosUnavailable


def test_denial_text_variants_map_to_macros_unavailable():
    assert errors.map_com_error(
        Exception("Cannot run the macro 'X'. The macro may not be available.")
    ).code == "macros_unavailable"
    assert errors.map_com_error(
        Exception("Programmatic access to Visual Basic Project is not trusted.")
    ).code == "macros_unavailable"


def test_denial_word_scode_maps_to_macros_unavailable():
    class _Err(Exception):
        # What pywin32 actually raises for a VBOM denial: DISP_E_EXCEPTION with
        # the Word code 6068 in excepinfo[5], and a localized description.
        excepinfo = (0, "Microsoft Word", "Zugriff verweigert.", None, 0, -2146822220)

    assert errors.map_com_error(_Err("Exception occurred.")).code == "macros_unavailable"


class _StubSession:
    """Just enough session for StructureIndex.build."""

    def __init__(self, macro):
        self._macro = macro
        self.dropped = False

    def macro_available(self):
        return self._macro

    def drop_macro(self):
        self.dropped = True

    def guard(self, fn):
        return fn()


def _index(source="com"):
    return StructureIndex(1, [0], [], [], [], [], 1, source=source)


def test_build_uses_vba_and_does_not_drop(monkeypatch):
    s = _StubSession(macro=True)
    monkeypatch.setattr(StructureIndex, "build_macro", classmethod(lambda cls, *a: _index("vba")))
    assert StructureIndex.build(s, 1, 1).source == "vba"
    assert s.dropped is False


def test_build_drops_only_on_denial(monkeypatch):
    def deny(cls, *a):
        raise MacrosUnavailable("nope")

    s = _StubSession(macro=True)
    monkeypatch.setattr(StructureIndex, "build_macro", classmethod(deny))
    monkeypatch.setattr(StructureIndex, "build_com", classmethod(lambda cls, *a: _index("com")))
    assert StructureIndex.build(s, 1, 1).source == "com"
    assert s.dropped is True


def test_build_falls_back_on_scan_fault_without_dropping(monkeypatch):
    def fault(cls, *a):
        raise RuntimeError("ragged array")

    s = _StubSession(macro=True)
    monkeypatch.setattr(StructureIndex, "build_macro", classmethod(fault))
    monkeypatch.setattr(StructureIndex, "build_com", classmethod(lambda cls, *a: _index("com")))
    assert StructureIndex.build(s, 1, 1).source == "com"
    assert s.dropped is False


def test_raw_items_requests_batches():
    seen = []

    class _Iter:
        def Next(self, celt):
            seen.append(celt)
            batches = [(object(), object()), (object(),), ()]
            return batches[len(seen) - 1]

    class _Enum:
        def QueryInterface(self, iid):
            return _Iter()

    class _Ole:
        def Invoke(self, *a):
            return _Enum()

    class _Collection:
        _oleobj_ = _Ole()

    items = raw_items(_Collection(), celt=2)
    assert len(items) == 3
    assert seen == [2, 2]


def test_manage_style_list_reuses_inventory(monkeypatch):
    from word_mcp import inspect
    from word_mcp.operations import styles as styles_ops

    class _Doc:
        ReadOnly = False
        ProtectionType = -1

    class _Session:
        def doc(self):
            return _Doc()

    monkeypatch.setattr(
        inspect, "inspect_document",
        lambda session, refresh=False: {
            "styles": [{"name": "Normal", "built_in": True, "type": 1, "in_use": True}]
        },
    )
    result = styles_ops.manage_style(_Session(), None, None, action="list")
    assert result == {"styles": [{"name": "Normal", "built_in": True, "in_use": True}]}


def test_registered_tools_match_the_documented_set():
    from word_mcp.server import mcp

    names = {t.name for t in mcp._tool_manager.list_tools()}
    expected = {
        "list_open_documents", "connect_document", "disconnect_document",
        "document_outline", "read_range", "get_formatting", "find_text",
        "inspect_document", "get_ooxml", "edit_text", "format_text", "apply_edits",
        "revert_change", "save_document", "set_document_properties", "manage_style",
        "manage_list", "edit_table", "edit_page_layout", "edit_fields", "edit_media",
        "edit_links", "edit_content_controls", "edit_annotations", "insert_ooxml",
        "insert_markdown", "replace_section", "read_tables", "set_cell",
        "replace_all", "document_context", "read_paragraphs", "document_changes",
        "document_images", "get_image", "page_image", "document_comments",
        "document_revisions", "document_layout",
        "create_document", "open_document", "activate_document", "close_document",
        "save_document_as", "export_pdf", "document_status", "set_autosave",
        "get_selection", "navigate_selection",
        "batch_edit", "undo_document", "redo_document",
    }
    assert len(names) == 52
    assert names == expected


def test_skill_md_lists_every_tool():
    import re
    from pathlib import Path

    from word_mcp.server import mcp

    names = {t.name for t in mcp._tool_manager.list_tools()}
    skill = Path("skills/word-document-editing/SKILL.md").read_text(encoding="utf-8")
    description = skill.split("---", 2)[1]
    for text in (skill, description,
                 Path("skills/word-document-editing/REFERENCE.md").read_text(encoding="utf-8"),
                 Path("README.md").read_text(encoding="utf-8")):
        assert sorted(name for name in names if not re.search(rf"\b{re.escape(name)}\b", text)) == []


def test_public_mcp_registry_matches_local_registry():
    import asyncio

    from word_mcp.server import mcp

    public = asyncio.run(mcp.list_tools())
    assert {tool.name for tool in public} == {tool.name for tool in mcp._tool_manager.list_tools()}
    assert len(public) == 52


def test_target_spec_rejects_unknown_keys_and_container():
    from word_mcp.addressing import TargetSpec
    from word_mcp.errors import InvalidArgument

    assert TargetSpec.from_dict({"text": "x"}).text == "x"
    with pytest.raises(InvalidArgument):
        TargetSpec.from_dict({"text": "x", "bogus": 1})
    with pytest.raises(InvalidArgument):
        TargetSpec.from_dict({"text": "x", "container": "nope"})


def test_change_stack_clear():
    from word_mcp.history import ChangeStack

    stack = ChangeStack()
    stack._items.append(object())
    stack.clear()
    assert stack.newest() is None


def test_guard_retries_while_busy(monkeypatch):
    from pythoncom import com_error

    from word_mcp import session as session_mod

    monkeypatch.setattr(session_mod, "RETRY_SECONDS", 0)
    session = session_mod.ComWordSession()
    calls = {"n": 0}

    def flaky():
        calls["n"] += 1
        if calls["n"] < 2:
            raise com_error(-2147418111, "busy", None, None)
        return "ok"

    assert session.guard(flaky) == "ok"
    assert calls["n"] == 2


def test_guard_times_out_when_always_busy(monkeypatch):
    from pythoncom import com_error

    from word_mcp import session as session_mod
    from word_mcp.errors import WordBusy

    monkeypatch.setattr(session_mod, "RETRY_SECONDS", 0)
    monkeypatch.setattr(session_mod, "CALL_TIMEOUT_SECONDS", 0)
    session = session_mod.ComWordSession()

    def always_busy():
        raise com_error(-2147418111, "busy", None, None)

    with pytest.raises(WordBusy):
        session.guard(always_busy)


def test_macro_denial_is_cached(monkeypatch):
    from word_mcp import macroscan
    from word_mcp import session as session_mod
    from word_mcp.errors import MacrosUnavailable

    session = session_mod.ComWordSession()
    calls = {"n": 0}

    def deny(_session):
        calls["n"] += 1
        raise MacrosUnavailable("no")

    monkeypatch.setattr(macroscan, "probe", deny)
    assert session.macro_available() is False
    assert session.macro_available() is False
    assert calls["n"] == 1
    assert session.macro_denied() is True


def test_pick_indexes_instead_of_enumerating():
    from word_mcp.errors import TargetNotFound
    from word_mcp.operations import pick

    class _Session:
        def guard(self, fn):
            return fn()

    class _Collection:
        Count = 3

        def __call__(self, index):
            if index < 1 or index > 3:
                raise IndexError(index)
            return f"item-{index}"

        def __iter__(self):
            raise AssertionError("pick enumerated the collection instead of indexing it")

    session = _Session()
    assert pick(session, _Collection(), 2, "table", "tables") == "item-2"
    with pytest.raises(TargetNotFound) as exc:
        pick(session, _Collection(), 4, "table", "tables")
    assert exc.value.to_dict()["tables"] == 3


def test_doc_validates_once_per_call():
    from word_mcp import session as session_mod
    from word_mcp.errors import DocumentNotFound

    session = session_mod.ComWordSession()

    class _Doc:
        FullName = "C:/tmp/a.docx"

    session._doc = _Doc()
    session._info = session_mod.DocumentInfo(
        name="a.docx", path="C:/tmp/a.docx", read_only=False, protected=False
    )
    reads = {"n": 0}

    def counting_guard(fn):
        reads["n"] += 1
        return fn()

    session.guard = counting_guard

    # Two doc() calls in one tool call cost one FullName read.
    session.begin_call()
    first, second = session.call_operation(lambda: (session.doc(), session.doc()))
    assert first is session._doc
    assert second is session._doc
    assert reads["n"] == 1

    # A renamed document still fails the first doc() of the next call.
    session._doc.FullName = "C:/tmp/b.docx"
    session.begin_call()
    with pytest.raises(DocumentNotFound):
        session.call_operation(lambda: session.doc())


def test_doc_raises_when_unpinned():
    from word_mcp import session as session_mod
    from word_mcp.errors import DocumentNotFound

    session = session_mod.ComWordSession()
    session.begin_call()
    with pytest.raises(DocumentNotFound):
        session.call_operation(lambda: session.doc())


def test_split_container_defaults_to_section_one():
    from word_mcp.addressing import split_container

    assert split_container("body") == ("body", 1)
    assert split_container("header") == ("header", 1)
    assert split_container("header:2") == ("header", 2)
    assert split_container("footer:12") == ("footer", 12)


def test_split_container_rejects_a_bad_section():
    from word_mcp.addressing import split_container
    from word_mcp.errors import InvalidArgument

    for bad in ("header:0", "header:-1", "header:x", "header:"):
        with pytest.raises(InvalidArgument):
            split_container(bad)


def test_target_spec_accepts_a_sectioned_container():
    from word_mcp.addressing import TargetSpec
    from word_mcp.errors import InvalidArgument

    assert TargetSpec.from_dict({"text": "x", "container": "header:2"}).container == "header:2"
    with pytest.raises(InvalidArgument):
        TargetSpec.from_dict({"text": "x", "container": "nope:2"})
    with pytest.raises(InvalidArgument):
        TargetSpec.from_dict({"text": "x", "container": "header:0"})


def test_deviations_reads_the_matching_style_snapshot():
    from word_mcp.inspect import deviations

    class _Session:
        def guard(self, fn):
            return fn()

    class _Style:
        class Font:
            Bold = 0
            Size = 9.0

        class ParagraphFormat:
            Alignment = 1
            LeftIndent = 18.0

    out = deviations(
        _Session(),
        {"Bold": -1, "Size": 14.0},
        {"Alignment": 0, "LeftIndent": 0.0},
        _Style(),
    )
    assert out["Bold"]["style"] == 0
    assert out["Size"]["style"] == 9.0
    # Paragraph properties read the paragraph format, not the font. Reading the
    # font for both reported None here.
    assert out["Alignment"]["style"] == 1
    assert out["LeftIndent"]["style"] == 18.0


def test_settle_keeps_the_index_for_a_non_body_change():
    from word_mcp import session as session_mod
    from word_mcp.docindex import StructureIndex

    session = session_mod.ComWordSession()

    class _Doc:
        class Content:
            End = 100

    session._doc = _Doc()
    session._validated = True
    session.guard = lambda fn: fn()
    index = StructureIndex.__new__(StructureIndex)
    index.fingerprint = 100
    session._index = index

    session.begin_change("structure")
    session._end_before = 100
    session.note_change(0, 7, container="header:2")
    session.call_operation(session._settle)
    assert session._index is index, "a header change dropped the body index"

    # A body change whose pre-edit fingerprint is stale still drops it.
    session.begin_change("structure")
    session._end_before = 999
    session.note_change(0, 7, container="body")
    session.call_operation(session._settle)
    assert session._index is None

def test_peek_index_never_builds_and_drops_a_stale_index(monkeypatch):
    from types import SimpleNamespace

    from word_mcp.session import ComWordSession

    built = []
    monkeypatch.setattr(
        "word_mcp.session.StructureIndex.build",
        classmethod(lambda cls, *a: built.append(a)),
    )

    def session_with(end, fingerprint):
        s = ComWordSession()
        s._index = SimpleNamespace(fingerprint=fingerprint)
        s._doc = SimpleNamespace(Content=SimpleNamespace(End=end))
        s._validated = True
        return s

    warm = session_with(100, 100)
    assert warm.peek_index() is warm._index

    stale = session_with(101, 100)
    assert stale.peek_index() is None
    assert stale._index is None, "a stale index is dropped, so outline rebuilds"
    assert built == [], "peek_index never builds"

def test_at_is_best_effort(monkeypatch):
    import json

    from word_mcp import server
    from word_mcp.errors import WordMcpError

    class Stub:
        def __init__(self, stash):
            self.stash = stash

        def begin_call(self):
            pass

        def call_operation(self, fn):
            return fn()

        def begin_undo(self, label="word-mcp"):
            return True

        def end_undo(self, opened):
            return True

        def begin_change(self, effect="structure"):
            pass

        def settle_index(self):
            pass

        def advance_context_baseline(self):
            pass

        def take_result_range(self):
            return self.stash

    class FakeMatch:
        def describe(self):
            return {"token": "t"}

    monkeypatch.setattr(server, "SESSION", Stub((object(), "body")))
    monkeypatch.setattr(server.inspect, "anchor", lambda *a: FakeMatch())
    out = json.loads(server.mutate(lambda: {"operation_id": 1}))
    assert out["at"] == {"token": "t"}

    monkeypatch.setattr(server, "SESSION", Stub((object(), "body")))

    def boom(*a):
        raise WordMcpError("no context")

    monkeypatch.setattr(server.inspect, "anchor", boom)
    out = json.loads(server.mutate(lambda: {"operation_id": 1}))
    assert "at" not in out, "a label failure must not fail a committed edit"

    monkeypatch.setattr(server, "SESSION", Stub((object(), "body")))
    out = json.loads(
        server.mutate(lambda: {"applied": [], "error": {"code": "batch_stopped"}})
    )
    assert "at" not in out, "a partial batch has no unambiguous at"

    monkeypatch.setattr(server.inspect, "anchor", lambda *a: FakeMatch())
    out = json.loads(
        server.mutate(lambda: {"applied": [{"operation_id": 1}], "error": None})
    )
    assert out["at"] == {"token": "t"}, "a successful batch names its last edit"
