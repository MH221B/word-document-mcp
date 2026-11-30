"""Comments and revisions."""

from __future__ import annotations

from word_mcp.errors import InvalidArgument, TargetNotFound, UnsupportedOnThisBuild
from word_mcp.operations import pick, require_confirm
from word_mcp.review_index import thread_replies


def edit_annotations(
    session,
    resolve,
    action: str,
    spec=None,
    text: str = "",
    comment_index: int = 1,
    done: bool = True,
    mode: str = "",
    confirm: bool = False,
    reply_index: int = 0,
) -> dict:
    doc = session.doc()
    session.require_writable()

    if action == "add_comment":
        if not text:
            raise InvalidArgument("action='add_comment' needs text.")
        match = resolve(session, spec)
        comment = session.guard(lambda: doc.Comments.Add(Range=match.handle, Text=text))
        return {
            "comment": text,
            "author": str(session.guard(lambda: comment.Author)),
            "at": match.describe(),
        }

    if action == "reply_comment":
        comment = _comment(session, doc, comment_index, reply_index)
        if not text:
            raise InvalidArgument("action='reply_comment' needs text.")
        try:
            replies = session.guard(lambda: comment.Replies)
            session.guard(lambda: replies.Add(Text=text))
        except Exception:
            try:
                session.guard(lambda: comment.Replies.Add(comment.Scope, text))
            except Exception as exc:
                raise UnsupportedOnThisBuild("Word could not add the reply.") from exc
        return {"reply": text, "to_comment": comment_index}

    if action == "edit_comment":
        if not text:
            raise InvalidArgument("action='edit_comment' needs text.")
        comment = _comment(session, doc, comment_index, reply_index)
        session.guard(lambda: setattr(comment.Range, "Text", text))
        return {"comment": comment_index, "reply_index": reply_index, "text": text}

    if action == "resolve_comment":
        comment = _comment(session, doc, comment_index, reply_index)
        try:
            root = session.guard(lambda: comment.Ancestor)
            if reply_index and root is None:
                raise UnsupportedOnThisBuild("Word did not expose the reply's root.")
            target = root if root is not None else comment
            session.guard(lambda: setattr(target, "Done", done))
            actual = bool(session.guard(lambda: target.Done))
            if actual != done:
                raise UnsupportedOnThisBuild("Word did not apply the requested thread state.")
        except UnsupportedOnThisBuild:
            raise
        except Exception as exc:
            raise UnsupportedOnThisBuild("Word cannot resolve this comment thread.") from exc
        return {"comment": comment_index, "done": actual, "resolved_at_root": root is not None}

    if action == "delete_comment":
        comment = _comment(session, doc, comment_index)
        session.guard(lambda: comment.Delete())
        return {"deleted_comment": comment_index}

    if action == "track_changes":
        if mode not in ("on", "off", "mine"):
            raise InvalidArgument(f"Unknown mode {mode!r}.", allowed=["on", "off", "mine"])
        if mode == "on":
            session.guard(lambda: setattr(doc, "TrackRevisions", True))
        elif mode == "off":
            session.guard(lambda: setattr(doc, "TrackRevisions", False))
        else:
            session.guard(lambda: setattr(doc, "TrackRevisions", True))
            session.guard(lambda: setattr(doc, "TrackMoves", True))
        return {"track_changes": mode}

    if action == "accept_all" or action == "reject_all":
        require_confirm(confirm, f"{action} revisions")
        count = int(session.guard(lambda: doc.Revisions.Count))
        if action == "accept_all":
            session.guard(lambda: doc.Revisions.AcceptAll())
        else:
            session.guard(lambda: doc.Revisions.RejectAll())
        return {"revisions": count, "action": action}

    raise InvalidArgument(
        f"Unknown action {action!r}.",
        allowed=[
            "add_comment", "reply_comment", "edit_comment", "resolve_comment", "delete_comment",
            "track_changes", "accept_all", "reject_all",
        ],
    )


def _comment(session, doc, index: int, reply_index: int = 0):
    root = pick(session, doc.Comments, index, "comment", "comments")
    if reply_index == 0:
        return root
    if reply_index < 0:
        raise InvalidArgument("reply_index must be nonnegative.")
    try:
        replies = thread_replies(session, root)
    except Exception as exc:
        raise UnsupportedOnThisBuild("Word does not expose comment replies.") from exc
    if reply_index > len(replies):
        raise TargetNotFound("That reply does not exist.", replies=len(replies))
    return replies[reply_index - 1]
