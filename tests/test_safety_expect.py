import pytest
from pythoncom import com_error

from word_mcp.errors import (
    DISP_E_MEMBERNOTFOUND,
    ContentLossRefused,
    ExpectMismatch,
    WordMcpError,
)
from word_mcp.operations import check_expect, inspect_removal


class _Coll:
    def __init__(self, count=0):
        self.Count = count


class _Rng:
    StoryType = 1  # wdMainTextStory: the comment guard applies

    def __init__(self, text, **collections):
        self.Text = text
        # A real Word Range exposes every one of these; only ShapeRange is
        # optional on some builds, and a test that removes it says so.
        for name in ("InlineShapes", "ShapeRange", "Comments", "Tables", "Fields"):
            setattr(self, name, _Coll())
        for name, count in collections.items():
            setattr(self, name, _Coll(count))


class _Session:
    def guard(self, fn):
        return fn()


def test_expect_normalises_whitespace_and_quotes():
    rng = _Rng("Total  \u201criders\u201d\r")
    check_expect(_Session(), rng, 'Total "riders"')
    with pytest.raises(ExpectMismatch) as exc:
        check_expect(_Session(), rng, "Total horses")
    assert exc.value.details["actual"].startswith("Total")


def test_section_break_is_refused_even_with_confirm():
    rng = _Rng("before\x0cafter")
    with pytest.raises(ContentLossRefused) as exc:
        inspect_removal(_Session(), rng, confirm=True)
    assert exc.value.details["section_breaks"] == 1


def test_protected_objects_need_confirmation():
    rng = _Rng("text", InlineShapes=1, Comments=2)
    with pytest.raises(ContentLossRefused) as exc:
        inspect_removal(_Session(), rng, confirm=False)
    assert exc.value.details["images"] == 1
    assert exc.value.details["comments"] == 2
    summary = inspect_removal(_Session(), rng, confirm=True)
    assert summary["characters"] == 4


def test_plain_text_needs_no_confirmation():
    assert inspect_removal(_Session(), _Rng("plain\r"))["images"] == 0


def test_a_range_without_the_optional_shape_range_still_works():
    """ShapeRange is the one optional collection; its absence means no floating
    shapes, not an unreadable range."""
    rng = _Rng("plain\r")
    del rng.ShapeRange
    assert inspect_removal(_Session(), rng)["images"] == 0


def test_a_missing_required_collection_refuses_the_removal():
    """Every other collection is required. If it cannot be read, the guard must
    refuse rather than assume the range is empty."""
    rng = _Rng("plain\r")
    del rng.Comments
    with pytest.raises(WordMcpError):
        inspect_removal(_Session(), rng, confirm=True)


def test_a_failed_protected_collection_probe_refuses_the_removal():
    """If Word cannot report what a range holds, the guard must not assume it is
    empty: treating the failure as zero let a real image or table be deleted."""
    class _Broken:
        @property
        def Count(self):
            raise RuntimeError("Word could not answer")

    rng = _Rng("text")
    rng.Comments = _Broken()
    with pytest.raises(WordMcpError) as exc:
        inspect_removal(_Session(), rng, confirm=True)
    assert "Could not inspect" in exc.value.message


def test_an_absent_optional_shape_range_counts_as_zero():
    """``Range.ShapeRange`` is optional on some builds; a missing member there
    means no floating shapes, not an unreadable range."""
    class _Missing:
        @property
        def Count(self):
            raise com_error(
                DISP_E_MEMBERNOTFOUND, "Member not found", None, None
            )

    rng = _Rng("text")
    rng.ShapeRange = _Missing()
    assert inspect_removal(_Session(), rng, confirm=True)["images"] == 0


def test_a_missing_required_collection_is_not_treated_as_empty():
    class _Missing:
        @property
        def Count(self):
            raise com_error(
                DISP_E_MEMBERNOTFOUND, "Member not found", None, None
            )

    rng = _Rng("text")
    rng.Comments = _Missing()
    with pytest.raises(WordMcpError):
        inspect_removal(_Session(), rng, confirm=True)


def test_a_busy_protected_collection_probe_refuses_the_removal():
    from word_mcp.errors import WordBusy

    class _Busy:
        @property
        def Count(self):
            raise WordBusy("Word is busy; usually mid-edit or behind a dialog.")

    rng = _Rng("text")
    rng.InlineShapes = _Busy()
    with pytest.raises(WordBusy):
        inspect_removal(_Session(), rng, confirm=True)


def test_an_unexpected_mutation_error_drops_the_caches():
    """A write can fail after changing the document; a cached index or inventory
    from before it is then a lie. Only domain errors invalidated them before."""
    import pytest as _pytest

    from word_mcp import server

    class _Stub:
        def __init__(self):
            self.invalidated = 0
            self.undo_closed = 0
            self.baseline_advanced = 0

        def begin_call(self):
            pass

        def call_operation(self, fn):
            return fn()

        def begin_change(self, effect="structure"):
            pass

        def begin_undo(self, label="word-mcp"):
            return True

        def end_undo(self, opened):
            self.undo_closed += 1
            return True

        def invalidate_index(self):
            self.invalidated += 1

        def advance_context_baseline(self):
            self.baseline_advanced += 1

    stub = _Stub()
    original = server.SESSION
    server.SESSION = stub
    try:
        with _pytest.raises(RuntimeError):
            server.mutate(lambda: (_ for _ in ()).throw(RuntimeError("boom")))
    finally:
        server.SESSION = original
    assert stub.invalidated == 1, "an uncertain write must not leave a cached read"
    assert stub.baseline_advanced == 1, (
        "a partial agent edit must not reappear as a user change"
    )
    assert stub.undo_closed == 1


def test_a_pre_write_refusal_keeps_the_change_baseline():
    """Expectation and confirmation failures write nothing, so advancing the
    baseline would consume a user edit the caller has not seen."""
    import json

    from word_mcp import server
    from word_mcp.errors import ExpectMismatch

    class _Stub:
        def __init__(self):
            self.invalidated = 0
            self.baseline_advanced = 0
            self.undo_closed = 0

        def begin_call(self):
            pass

        def call_operation(self, fn):
            return fn()

        def begin_change(self, effect="structure"):
            pass

        def begin_undo(self, label="word-mcp"):
            return True

        def end_undo(self, opened):
            self.undo_closed += 1
            return True

        def invalidate_index(self):
            self.invalidated += 1

        def advance_context_baseline(self):
            self.baseline_advanced += 1

    stub = _Stub()
    original = server.SESSION
    server.SESSION = stub
    try:
        payload = json.loads(server.mutate(
            lambda: (_ for _ in ()).throw(ExpectMismatch("changed"))
        ))
    finally:
        server.SESSION = original
    assert payload["error"]["code"] == "expect_mismatch"
    assert stub.invalidated == 1
    assert stub.baseline_advanced == 0
    assert stub.undo_closed == 1


def test_a_partial_invalid_argument_advances_the_change_baseline():
    """Some refusals carry `invalid_argument` after part of the write landed
    (a failed row-span delete, a marker lost after the blocks were written).
    Those are uncertain, not pre-write: the baseline must move past them."""
    import json

    from word_mcp import server
    from word_mcp.errors import InvalidArgument

    class _Stub:
        def __init__(self):
            self.baseline_advanced = 0

        def begin_call(self):
            pass

        def call_operation(self, fn):
            return fn()

        def begin_change(self, effect="structure"):
            pass

        def begin_undo(self, label="word-mcp"):
            return True

        def end_undo(self, opened):
            return True

        def invalidate_index(self):
            pass

        def advance_context_baseline(self):
            self.baseline_advanced += 1

    stub = _Stub()
    original = server.SESSION
    server.SESSION = stub
    try:
        payload = json.loads(server.mutate(
            lambda: (_ for _ in ()).throw(
                InvalidArgument("half deleted", partial=True)
            )
        ))
    finally:
        server.SESSION = original
    assert payload["error"]["code"] == "invalid_argument"
    assert payload["error"]["partial"] is True
    assert stub.baseline_advanced == 1, (
        "a partial write must not be reported as a pre-write refusal"
    )


def test_a_plain_invalid_argument_keeps_the_change_baseline():
    """A validation refusal that never wrote must not consume a user edit."""
    import json

    from word_mcp import server
    from word_mcp.errors import InvalidArgument

    class _Stub:
        def __init__(self):
            self.baseline_advanced = 0

        def begin_call(self):
            pass

        def call_operation(self, fn):
            return fn()

        def begin_change(self, effect="structure"):
            pass

        def begin_undo(self, label="word-mcp"):
            return True

        def end_undo(self, opened):
            return True

        def invalidate_index(self):
            pass

        def advance_context_baseline(self):
            self.baseline_advanced += 1

    stub = _Stub()
    original = server.SESSION
    server.SESSION = stub
    try:
        payload = json.loads(server.mutate(
            lambda: (_ for _ in ()).throw(InvalidArgument("bad argument"))
        ))
    finally:
        server.SESSION = original
    assert payload["error"]["code"] == "invalid_argument"
    assert stub.baseline_advanced == 0


def test_an_uncertain_word_error_advances_the_change_baseline():
    import json

    from word_mcp import server
    from word_mcp.errors import WordBusy

    class _Stub:
        def __init__(self):
            self.baseline_advanced = 0

        def begin_call(self):
            pass

        def call_operation(self, fn):
            return fn()

        def begin_change(self, effect="structure"):
            pass

        def begin_undo(self, label="word-mcp"):
            return True

        def end_undo(self, opened):
            return True

        def invalidate_index(self):
            pass

        def advance_context_baseline(self):
            self.baseline_advanced += 1

    stub = _Stub()
    original = server.SESSION
    server.SESSION = stub
    try:
        payload = json.loads(server.mutate(
            lambda: (_ for _ in ()).throw(WordBusy("busy"))
        ))
    finally:
        server.SESSION = original
    assert payload["error"]["code"] == "word_busy"
    assert stub.baseline_advanced == 1


def _run_refused_mutation(exc):
    """Run a mutation that raises `exc`, returning its payload and stub state."""
    import json

    from word_mcp import server

    class _Stub:
        def __init__(self):
            self.invalidated = 0
            self.baseline_advanced = 0
            self.undo_closed = 0

        def begin_call(self):
            pass

        def call_operation(self, fn):
            return fn()

        def begin_change(self, effect="structure"):
            pass

        def begin_undo(self, label="word-mcp"):
            return True

        def end_undo(self, opened):
            self.undo_closed += 1
            return True

        def invalidate_index(self):
            self.invalidated += 1

        def advance_context_baseline(self):
            self.baseline_advanced += 1

    stub = _Stub()
    original = server.SESSION
    server.SESSION = stub
    try:
        payload = json.loads(server.mutate(lambda: (_ for _ in ()).throw(exc)))
    finally:
        server.SESSION = original
    return payload, stub


def test_a_linked_story_refusal_keeps_the_change_baseline():
    """A linked header/footer is refused before the shared story is read or
    touched, so it must not consume a user edit the caller has not seen."""
    from word_mcp.errors import LinkedStoryRefused

    payload, stub = _run_refused_mutation(
        LinkedStoryRefused("linked", section=2, previous_section=1)
    )

    assert payload["error"]["code"] == "linked_story_refused"
    assert stub.invalidated == 1, "the cached index is still dropped"
    assert stub.baseline_advanced == 0


def test_an_insert_ooxml_format_refusal_that_changed_nothing_keeps_the_baseline():
    """Word refuses the fragment and the target text is unchanged: that is a
    pre-write refusal, so the caller's next read still sees their own edit."""
    from word_mcp.errors import UnsupportedOnThisBuild

    payload, stub = _run_refused_mutation(
        UnsupportedOnThisBuild(
            "refused", text_changed=False, before_characters=5,
            after_characters=5,
        )
    )

    assert payload["error"]["code"] == "unsupported_on_this_build"
    assert payload["error"]["text_changed"] is False
    assert stub.baseline_advanced == 0


def test_an_insert_ooxml_refusal_that_changed_the_text_advances_the_baseline():
    """The same error code with `text_changed=true` is a partial write; the
    baseline must move or the damage reappears as a user change."""
    from word_mcp.errors import UnsupportedOnThisBuild

    payload, stub = _run_refused_mutation(
        UnsupportedOnThisBuild(
            "refused", text_changed=True, before_characters=5,
            after_characters=1,
        )
    )

    assert payload["error"]["code"] == "unsupported_on_this_build"
    assert payload["error"]["text_changed"] is True
    assert stub.baseline_advanced == 1


def test_an_unsupported_refusal_without_a_text_change_flag_stays_uncertain():
    """Other `unsupported_on_this_build` paths do not measure the target text,
    so they keep the old uncertain treatment rather than claiming no write."""
    from word_mcp.errors import UnsupportedOnThisBuild

    payload, stub = _run_refused_mutation(
        UnsupportedOnThisBuild("an image could not be re-read")
    )

    assert payload["error"]["code"] == "unsupported_on_this_build"
    assert stub.baseline_advanced == 1


def test_a_worker_timeout_does_not_mutate_caches_from_the_transport_thread():
    """The outer catch runs on the transport thread while the operation may
    still be running, so it must only report the error, never change state."""
    import json

    from word_mcp import server
    from word_mcp.errors import WordBusy

    class _Stub:
        def __init__(self):
            self.invalidated = 0

        def call_operation(self, fn):
            raise WordBusy("Word did not finish before the deadline.", outcome="unknown")

        def invalidate_index(self):
            self.invalidated += 1

    stub = _Stub()
    original = server.SESSION
    server.SESSION = stub
    try:
        payload = json.loads(server.mutate(lambda: {"operation_id": 1}))
    finally:
        server.SESSION = original
    assert payload["error"]["code"] == "word_busy"
    assert payload["error"]["outcome"] == "unknown"
    assert stub.invalidated == 0


def test_failed_undo_grouping_is_reported_not_hidden():
    """A write Word did not group must still say so in the response."""
    import json

    from word_mcp import server

    class _Stub:
        def begin_call(self):
            pass

        def call_operation(self, fn):
            return fn()

        def begin_change(self, effect="structure"):
            pass

        def begin_undo(self, label="word-mcp"):
            return True

        def end_undo(self, opened):
            return False

        def settle_index(self):
            pass

        def advance_context_baseline(self):
            pass

        def take_result_range(self):
            return None

        def invalidate_index(self):
            pass

    class _Monkey:
        SESSION = _Stub()

    original = server.SESSION
    server.SESSION = _Monkey.SESSION
    try:
        out = json.loads(server.mutate(lambda: {"operation_id": 1}))
    finally:
        server.SESSION = original
    assert out["undo_grouped"] is False, "an ungrouped write must be disclosed"
    assert out["operation_id"] == 1, "the write itself still succeeded"


def test_insert_ooxml_passes_expect_to_the_operation(monkeypatch):
    """The escape hatch can replace its target, so the tool must expose and
    forward the same precondition every other write accepts."""
    from word_mcp import server
    from word_mcp.operations import ooxml as ooxml_ops

    seen = {}

    def fake_insert(session, stack, resolve, spec, markup, confirm=False, expect=None):
        seen.update(markup=markup, confirm=confirm, expect=expect)
        return {"operation_id": 1}

    monkeypatch.setattr(ooxml_ops, "insert_ooxml", fake_insert)
    monkeypatch.setattr(server, "mutate", lambda fn, **kw: fn())

    class _Spec:
        @classmethod
        def from_dict(cls, value):
            return value

    monkeypatch.setattr(server.inspect.TargetSpec, "from_dict", _Spec.from_dict)
    server.insert_ooxml({"text": "Target"}, "<w:p/>", confirm=True, expect="Target")

    assert seen == {"markup": "<w:p/>", "confirm": True, "expect": "Target"}


def test_insert_ooxml_schema_exposes_expect():
    import asyncio

    from word_mcp.server import mcp

    tools = asyncio.run(mcp.list_tools())
    tool = next(t for t in tools if t.name == "insert_ooxml")
    assert "expect" in tool.inputSchema["properties"]
