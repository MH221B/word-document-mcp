import pytest

from word_mcp import addressing
from word_mcp.addressing import TargetSpec, TokenStore, normalise
from word_mcp.errors import AmbiguousTarget, StaleToken, TargetNotFound
from tests.fake_session import FakePara, FakeSession


def test_normalise_collapses_whitespace_and_quotes():
    assert normalise('He said \u201chi\nthere\u201d') == 'He said "hi there"'


def test_smart_quotes_match_straight_quotes():
    session = FakeSession([FakePara('The "Risks" section')])
    found = session.locate(TargetSpec(text='The "Risks" section'))
    assert len(found) == 1


def test_multiple_matches_return_candidates_not_a_guess():
    session = FakeSession([FakePara("Total 5"), FakePara("Total 7")])
    with pytest.raises(AmbiguousTarget) as exc:
        addressing.choose("Total", session.locate(TargetSpec(text="Total")), None)
    assert len(exc.value.details["candidates"]) == 2


def test_occurrence_selects_one():
    session = FakeSession([FakePara("Total 5"), FakePara("Total 7")])
    picked = addressing.choose("Total", session.locate(TargetSpec(text="Total")), 1)
    assert picked[0].text == "Total 7"


def test_no_match_reports_not_found():
    session = FakeSession([FakePara("Nothing here")])
    with pytest.raises(TargetNotFound):
        addressing.choose("Total", session.locate(TargetSpec(text="Total")), None)


def test_heading_path_narrows_matches():
    session = FakeSession(
        [
            FakePara("Overview", outline_level=1),
            FakePara("Total 5"),
            FakePara("Risks", outline_level=1),
            FakePara("Total 9"),
        ]
    )
    found = session.locate(TargetSpec(text="Total", heading_path="Risks"))
    assert [m.text for m in found] == ["Total 9"]


def test_token_round_trip_and_unknown_token():
    store = TokenStore()
    session = FakeSession([FakePara("Total 5")])
    match = session.locate(TargetSpec(text="Total"))[0]
    token = store.add(match)
    assert store.get(token).text == "Total 5"
    with pytest.raises(StaleToken):
        store.get("nope")


def test_token_with_deleted_range_is_stale():
    store = TokenStore()
    session = FakeSession([FakePara("Total 5")])
    match = session.locate(TargetSpec(text="Total"))[0]
    token = store.add(match)
    match.handle.Start, match.handle.End = 5, 1
    with pytest.raises(StaleToken):
        store.get(token)


def test_a_busy_word_does_not_make_a_token_stale():
    """Word being mid-edit says nothing about the anchor's text, so a retry must
    still be able to use the token. Reporting stale_token forced a full re-read
    of an unchanged document."""
    from word_mcp.errors import WordBusy

    store = TokenStore()
    session = FakeSession([FakePara("Total 5")])
    match = session.locate(TargetSpec(text="Total"))[0]
    token = store.add(match)

    class _BusyHandle:
        Text = "Total 5"
        End = match.handle.End

        @property
        def Start(self):
            raise WordBusy("Word is busy; usually mid-edit or behind a dialog.")

    match.handle = _BusyHandle()
    with pytest.raises(WordBusy):
        store.get(token)
    assert token in store._items, "a busy read must not evict the anchor"

    match.handle = session.locate(TargetSpec(text="Total"))[0].handle
    assert store.get(token).text == "Total 5", "the token still works after the retry"


def test_a_raw_rejected_com_call_is_busy_not_stale():
    from pythoncom import com_error

    from word_mcp.errors import WordBusy

    store = TokenStore()
    session = FakeSession([FakePara("Total 5")])
    match = session.locate(TargetSpec(text="Total"))[0]
    token = store.add(match)

    class _RejectingHandle:
        Text = "Total 5"
        End = match.handle.End

        @property
        def Start(self):
            raise com_error(-2147418111, "Call was rejected by callee.", None, None)

    match.handle = _RejectingHandle()
    with pytest.raises(WordBusy):
        store.get(token)
    assert token in store._items


def test_a_failed_handle_read_is_typed_and_keeps_the_token():
    """An unexpected exception is a server problem, not proof the anchor moved.
    It must surface typed, and the token must survive for a retry."""
    from word_mcp.errors import WordMcpError

    store = TokenStore()
    session = FakeSession([FakePara("Total 5")])
    match = session.locate(TargetSpec(text="Total"))[0]
    token = store.add(match)

    class _BrokenHandle:
        @property
        def Start(self):
            raise RuntimeError("the range read failed")

    match.handle = _BrokenHandle()
    with pytest.raises(WordMcpError) as exc:
        store.get(token)
    assert "Could not validate anchor" in exc.value.message
    assert token in store._items, "an unclassified failure must not evict"


def test_a_missing_range_member_is_stale_and_evicted():
    from pythoncom import com_error

    from word_mcp.errors import DISP_E_MEMBERNOTFOUND

    store = TokenStore()
    session = FakeSession([FakePara("Total 5")])
    match = session.locate(TargetSpec(text="Total"))[0]
    token = store.add(match)

    class _GoneHandle:
        @property
        def Start(self):
            raise com_error(DISP_E_MEMBERNOTFOUND, "Member not found", None, None)

    match.handle = _GoneHandle()
    with pytest.raises(StaleToken):
        store.get(token)
    assert token not in store._items, "a provably absent range is evicted"


def test_validation_uses_the_session_guard_for_busy_retries():
    from word_mcp.errors import WordBusy

    store = TokenStore()
    session = FakeSession([FakePara("Total 5")])
    match = session.locate(TargetSpec(text="Total"))[0]
    token = store.add(match)
    calls = []

    def guard(fn):
        calls.append(fn)
        raise WordBusy("Word is busy; usually mid-edit or behind a dialog.")

    with pytest.raises(WordBusy):
        store.get(token, guard=guard)
    assert calls, "token reads must go through the session's retrying guard"
    assert token in store._items


def test_token_store_evicts_the_oldest():
    from word_mcp.addressing import Match, TokenStore

    store = TokenStore(limit=3)
    for i in range(5):
        store.add(
            Match(
                token=f"t{i}", text=str(i), paragraph_index=i, heading_path="",
                style="", container="body", snippet="", handle=None,
            )
        )
    assert sorted(store._items) == ["t2", "t3", "t4"]
