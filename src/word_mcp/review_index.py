"""Bounded comment-thread and revision inventories."""

MAX_THREADS = 200
MAX_REVISIONS = 500


def _safe(session, fn, default=None):
    try:
        return session.guard(fn)
    except Exception:
        return default


def thread_replies(session, root):
    """Some Word builds include the root itself in its Replies collection."""
    replies = session.guard(lambda: list(root.Replies))
    root_index = _safe(session, lambda: int(root.Index))
    return [
        reply for reply in replies
        if reply is not root
        and (root_index is None or _safe(session, lambda: int(reply.Index)) != root_index)
    ]


def comment_threads(session, include_resolved=True):
    comments = session.guard(lambda: list(session.doc().Comments))
    threads = []
    for index, comment in enumerate(comments, 1):
        if _safe(session, lambda: comment.Ancestor) is not None:
            continue
        done = _safe(session, lambda: bool(comment.Done))
        if done is True and not include_resolved:
            continue
        replies = _safe(session, lambda: thread_replies(session, comment))
        rows = []
        for position, reply in enumerate(replies or [], 1):
            rows.append({
                "reply_index": position,
                "author": str(_safe(session, lambda: reply.Author, "")),
                "text": str(_safe(session, lambda: reply.Range.Text, "")).strip(),
                "done": _safe(session, lambda: bool(reply.Done)),
            })
        threads.append({
            "comment_index": index,
            "author": str(_safe(session, lambda: comment.Author, "")),
            "text": str(_safe(session, lambda: comment.Range.Text, "")).strip(),
            "scope": str(_safe(session, lambda: comment.Scope.Text, ""))[:200],
            "done": done,
            "replies": rows,
        })
        if len(threads) >= MAX_THREADS:
            break
    support = None if not comments else _safe(
        session, lambda: comments[0].Replies is not None, False
    )
    return {"threads": threads, "total_comments": len(comments),
            "threads_capped_at": MAX_THREADS, "build_supports_replies": support}


def revision_list(session):
    doc = session.doc()
    revisions = session.guard(lambda: list(doc.Revisions))
    rows = []
    for index, revision in enumerate(revisions[:MAX_REVISIONS], 1):
        rows.append({
            "revision_index": index,
            "type": int(_safe(session, lambda: revision.Type, -1)),
            "author": str(_safe(session, lambda: revision.Author, "")),
            "date": str(_safe(session, lambda: revision.Date, "")),
            "text": str(_safe(session, lambda: revision.Range.Text, ""))[:200],
        })
    return {"revisions": rows, "count": len(revisions), "capped_at": MAX_REVISIONS,
            "track_revisions": bool(session.guard(lambda: doc.TrackRevisions))}
