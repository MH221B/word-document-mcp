"""The two read caches are keyed to the document revision each describes."""

from types import SimpleNamespace

from word_mcp import inspect
from word_mcp.operations import content
from word_mcp.session import ComWordSession


def _rev(
    end: int, comments: int = 0, bookmarks: int = 0, revisions: int = 0,
    track: bool = False, protection: int = -1, controls: int = 0,
) -> tuple:
    """The cheap scalars the inventory fingerprint is built from."""
    return (end, comments, bookmarks, revisions, track, protection, controls)


class _Controls:
    """A content-control collection: a count and the live controls."""

    def __init__(self, *items: SimpleNamespace) -> None:
        self._items = list(items)

    @property
    def Count(self) -> int:
        return len(self._items)

    def __iter__(self):
        return iter(self._items)


class _Unreadable:
    """A collection that fails the test if it is enumerated."""

    Count = 1

    def __iter__(self):
        raise AssertionError("the live collection was read for a current cache")


def _control(
    typ: int = 1, tag: str = "tag", title: str = "Title", text: str = "text",
) -> SimpleNamespace:
    return SimpleNamespace(
        Type=typ, Tag=tag, Title=title, Range=SimpleNamespace(Text=text)
    )


def _session(
    end: int, index_fingerprint: int | None = None,
    inventory_fingerprint: tuple | None = None,
    comments: int = 0, bookmarks: int = 0, revisions: int = 0,
    track: bool = False, protection: int = -1, controls: int = 0,
) -> ComWordSession:
    session = ComWordSession()
    session._doc = SimpleNamespace(
        Content=SimpleNamespace(End=end),
        Paragraphs=SimpleNamespace(Count=1),
        Comments=SimpleNamespace(Count=comments),
        Bookmarks=SimpleNamespace(Count=bookmarks),
        Revisions=SimpleNamespace(Count=revisions),
        TrackRevisions=track,
        ProtectionType=protection,
        ContentControls=_Controls(*[_control()] * controls),
    )
    session._validated = True
    if index_fingerprint is not None:
        session._index = SimpleNamespace(fingerprint=index_fingerprint)
    if inventory_fingerprint is not None:
        session._inventory = {"styles": ["cached"]}
        session._inventory_fingerprint = inventory_fingerprint
    return session


def _fake_build(monkeypatch, fingerprint: int):
    monkeypatch.setattr(
        "word_mcp.session.StructureIndex.build",
        classmethod(lambda cls, *_args: SimpleNamespace(fingerprint=fingerprint)),
    )


def test_inventory_revision_tracks_non_body_scalars():
    session = _session(
        end=100, comments=2, bookmarks=3, revisions=4, track=True, protection=2,
        controls=6,
    )
    assert session.call_operation(session.inventory_revision) == (
        100, 2, 3, 4, True, 2, 6,
    )


def test_a_stale_index_rebuild_keeps_an_inventory_for_the_live_revision(monkeypatch):
    """A hand restyle changes the index fingerprint; if the inventory was read
    after that change, rebuilding the index must not force another slow read."""
    session = _session(
        end=200, index_fingerprint=100,
        inventory_fingerprint=_rev(200, comments=1),
        comments=1,
    )
    _fake_build(monkeypatch, 200)

    session.call_operation(lambda: session.index())

    assert session.inventory() == {"styles": ["cached"]}
    assert session.inventory_fingerprint() == _rev(200, comments=1)


def test_a_stale_index_rebuild_drops_an_inventory_from_an_older_revision(monkeypatch):
    session = _session(
        end=200, index_fingerprint=100, inventory_fingerprint=_rev(100)
    )
    _fake_build(monkeypatch, 200)

    session.call_operation(lambda: session.index())

    assert session.inventory() is None
    assert session.inventory_fingerprint() is None


def test_a_cold_index_build_keeps_a_matching_inventory(monkeypatch):
    """Outline-after-inspect must not cost a full inventory re-read."""
    session = _session(end=200, inventory_fingerprint=_rev(200))
    _fake_build(monkeypatch, 200)

    session.call_operation(lambda: session.index())

    assert session.inventory() == {"styles": ["cached"]}


def test_a_cold_index_build_drops_an_inventory_changed_outside_the_body(monkeypatch):
    """Same body length, different comments: the inventory is stale."""
    session = _session(
        end=200, inventory_fingerprint=_rev(200), comments=1
    )
    _fake_build(monkeypatch, 200)

    session.call_operation(lambda: session.index())

    assert session.inventory() is None


def test_a_cold_index_build_drops_a_stale_inventory(monkeypatch):
    session = _session(end=200, inventory_fingerprint=_rev(100))
    _fake_build(monkeypatch, 200)

    session.call_operation(lambda: session.index())

    assert session.inventory() is None


def test_a_warm_unchanged_index_keeps_the_inventory(monkeypatch):
    session = _session(
        end=100, index_fingerprint=100, inventory_fingerprint=_rev(100)
    )
    built = []
    monkeypatch.setattr(
        "word_mcp.session.StructureIndex.build",
        classmethod(lambda cls, *_args: built.append(True)),
    )

    session.call_operation(lambda: session.index())

    assert session.inventory() == {"styles": ["cached"]}
    assert built == [], "an unchanged index is not rebuilt"


def test_peek_index_drops_only_the_cache_that_is_stale():
    current = _session(
        end=101, index_fingerprint=100, inventory_fingerprint=_rev(101)
    )
    assert current.call_operation(lambda: current.peek_index()) is None
    assert current.inventory() == {"styles": ["cached"]}, (
        "an inventory for the live revision survives a stale index"
    )

    stale = _session(
        end=101, index_fingerprint=100, inventory_fingerprint=_rev(100)
    )
    assert stale.call_operation(lambda: stale.peek_index()) is None
    assert stale.inventory() is None
    assert stale.inventory_fingerprint() is None


def test_a_settled_index_moves_the_inventory_fingerprint_forward():
    """An agent edit that keeps the inventory must not look like an external
    edit on the next inspect_document."""
    session = _session(
        end=110, index_fingerprint=100,
        inventory_fingerprint=_rev(100, comments=1),
        comments=1,
    )
    session._index = SimpleNamespace(fingerprint=110)
    session.call_operation(session._touch_inventory_fingerprint)
    assert session.inventory_fingerprint() == _rev(110, comments=1)
    assert session.inventory() == {"styles": ["cached"]}


def test_a_cold_index_never_stamps_a_stale_inventory_after_a_mutation():
    """The exact failure: inventory read, hand edit, then an agent write while
    the index is cold. Stamping the new length would hide the hand edit."""
    session = _session(
        end=100, inventory_fingerprint=_rev(100, comments=0)
    )
    # The user edits in Word before the agent's write: body length and comments
    # both move, while the index is still cold.
    session._doc.Content.End = 120
    session._doc.Comments.Count = 1
    # The agent write now settles; there is no index to prove the revision.
    session._doc.Content.End = 130
    session.call_operation(session.settle_index)

    assert session.inventory() is None, "a cold index cannot certify the new revision"
    assert session.inventory_fingerprint() is None


def test_clearing_the_inventory_clears_its_fingerprint():
    session = _session(end=100, inventory_fingerprint=_rev(100))
    session.set_inventory(None)
    assert session.inventory() is None
    assert session.inventory_fingerprint() is None


def test_inspect_document_sees_an_external_edit(monkeypatch):
    """The inventory fingerprint, not just the index, must detect a hand edit."""
    session = _session(end=100, inventory_fingerprint=_rev(100))
    reads = []
    monkeypatch.setattr(
        inspect, "_read_inventory", lambda s: reads.append(s) or {"styles": ["new"]}
    )

    assert session.call_operation(lambda: inspect.inspect_document(session)) == {
        "styles": ["cached"]
    }
    assert reads == [], "an unchanged revision is served from cache"

    session._doc.Content.End = 120  # the user typed in Word
    assert session.call_operation(lambda: inspect.inspect_document(session)) == {
        "styles": ["new"]
    }
    assert reads == [session]
    assert session.inventory_fingerprint() == _rev(120)


def test_inspect_document_does_not_cache_a_mixed_revision_scan(monkeypatch):
    """A hand edit during the slow styles scan makes the payload half old and
    half new. Stamping the post-scan revision would make the next read trust it
    forever; a moved revision must leave the cache empty."""
    session = _session(end=100)

    def read_during_an_edit(s):
        s._doc.Content.End = 120  # the user typed while the scan was running
        return {"styles": ["mixed"]}

    monkeypatch.setattr(inspect, "_read_inventory", read_during_an_edit)

    payload = session.call_operation(lambda: inspect.inspect_document(session))

    assert payload == {"styles": ["mixed"]}
    assert session.inventory() is None
    assert session.inventory_fingerprint() is None


def test_inspect_document_sees_same_length_non_body_edits(monkeypatch):
    """Body length is not enough: comments, bookmarks, revisions, track changes,
    and protection can change without moving a single body character."""
    session = _session(end=100, inventory_fingerprint=_rev(100))
    reads = []
    monkeypatch.setattr(
        inspect, "_read_inventory", lambda s: reads.append(s) or {"styles": ["new"]}
    )
    changes = [
        lambda s: setattr(s._doc.Comments, "Count", 1),
        lambda s: setattr(s._doc.Bookmarks, "Count", 1),
        lambda s: setattr(s._doc.Revisions, "Count", 1),
        lambda s: setattr(s._doc, "TrackRevisions", True),
        lambda s: setattr(s._doc, "ProtectionType", 2),
    ]
    for change in changes:
        change(session)
        before = len(reads)
        session.call_operation(lambda: inspect.inspect_document(session))
        assert len(reads) == before + 1, "a same-length fingerprint change re-reads"
        assert session._doc.Content.End == 100, "the body length did not move"


def test_inspect_document_sees_a_content_control_count_change(monkeypatch):
    """The fingerprint includes the control count, so a control-count change
    invalidates the inventory even when the body length does not move."""
    session = _session(end=100, inventory_fingerprint=_rev(100))
    reads = []
    monkeypatch.setattr(
        inspect, "_read_inventory", lambda s: reads.append(s) or {"styles": ["new"]}
    )

    session._doc.ContentControls = _Controls(_control())
    payload = session.call_operation(lambda: inspect.inspect_document(session))

    assert payload == {"styles": ["new"]}
    assert reads == [session]
    assert session.inventory_fingerprint() == _rev(100, controls=1)


def test_content_control_list_does_not_serve_a_stale_inventory():
    """The cached list carries indices. A hand-added control changes them, so
    the list must re-read instead of repeating the old ones."""
    session = _session(end=100, inventory_fingerprint=_rev(100))
    session._inventory = {"content_controls": [{"index": 1, "title": "old"}]}
    session._doc.ContentControls = _Controls(_control(1, "added", "Added"))

    payload = session.call_operation(
        lambda: content.edit_content_controls(session, None, action="list")
    )

    assert payload == {
        "content_controls": [
            {"index": 1, "type": 1, "tag": "added", "title": "Added", "text": "text"}
        ]
    }
    assert session.inventory() is None, "a provably stale inventory is dropped"


def test_content_control_list_reuses_an_inventory_for_the_live_revision():
    session = _session(end=100, inventory_fingerprint=_rev(100, controls=1), controls=1)
    session._inventory = {"content_controls": [{"index": 1, "title": "cached"}]}
    session._doc.ContentControls = _Unreadable()

    payload = session.call_operation(
        lambda: content.edit_content_controls(session, None, action="list")
    )

    assert payload == {"content_controls": [{"index": 1, "title": "cached"}]}


def test_metadata_changes_need_an_explicit_refresh(monkeypatch):
    """Title, Author, and the attached template are not in the cheap revision:
    a hand change to only those is invisible until refresh=true. This is the
    documented contract, not an accident of the cache."""
    session = _session(end=100, inventory_fingerprint=_rev(100))
    reads = []
    monkeypatch.setattr(
        inspect, "_read_inventory", lambda s: reads.append(s) or {"styles": ["new"]}
    )

    assert session.call_operation(
        lambda: inspect.inspect_document(session)
    ) == {"styles": ["cached"]}
    assert reads == [], "the cheap revision cannot see metadata"

    assert session.call_operation(
        lambda: inspect.inspect_document(session, refresh=True)
    ) == {"styles": ["new"]}
    assert reads == [session]
