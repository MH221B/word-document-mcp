from types import SimpleNamespace as NS

from word_mcp.review_index import comment_threads, revision_list, MAX_THREADS, MAX_REVISIONS


class Session:
    def __init__(self, doc):
        self.document = doc

    def doc(self):
        return self.document

    def guard(self, fn):
        return fn()


def comment(text, done=False, ancestor=None, replies=None):
    return NS(Range=NS(Text=text), Scope=NS(Text=text), Author="A", Done=done,
              Ancestor=ancestor, Replies=replies or [])


def test_threads_fold_top_level_replies_and_filter_resolved():
    root = comment("root")
    reply = comment("reply", ancestor=root)
    root.Replies = [reply]
    session = Session(NS(Comments=[root, reply, comment("done", done=True)]))
    result = comment_threads(session, include_resolved=False)
    assert len(result["threads"]) == 1
    assert result["threads"][0]["replies"][0]["text"] == "reply"


def test_inventory_caps_and_revision_types():
    rev = NS(Type=2, Author="A", Date="today", Range=NS(Text="x"))
    doc = NS(Comments=[comment("x") for _ in range(MAX_THREADS + 1)],
             Revisions=[rev] * (MAX_REVISIONS + 1), TrackRevisions=True)
    assert len(comment_threads(Session(doc))["threads"]) == MAX_THREADS
    result = revision_list(Session(doc))
    assert result["count"] == MAX_REVISIONS + 1
    assert len(result["revisions"]) == MAX_REVISIONS
    assert result["revisions"][0]["type"] == 2
    assert result["track_revisions"] is True


def test_reply_collection_may_include_root():
    root = comment("root")
    root.Index = 1
    root_copy = comment("root")
    root_copy.Index = 1
    reply = comment("reply", ancestor=root)
    reply.Index = 2
    root.Replies = [root_copy, reply]
    result = comment_threads(Session(NS(Comments=[root, reply])))
    assert [r["text"] for r in result["threads"][0]["replies"]] == ["reply"]
