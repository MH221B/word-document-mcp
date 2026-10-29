"""Close ONLY samples/plain.docx, so it can be regenerated.

Authorised one-off reset. Refuses unless exactly one open document has
Name == "plain.docx" and sits in a folder named "samples".

The whole search-then-close runs as one worker operation: a live Word proxy
must never be handed to this script's own thread.
"""

import os
import sys

from word_mcp.session import ComWordSession

session = ComWordSession()


def close_only() -> list[str]:
    found = []
    for app in session.applications():
        for doc in session._documents_of(app):
            name = str(doc.Name)
            full = str(doc.FullName)
            if (
                name == "plain.docx"
                and os.path.basename(full).lower() == "plain.docx"
                and os.path.basename(os.path.dirname(full)).lower() == "samples"
            ):
                found.append((doc, full))
    paths = [full for _, full in found]
    if len(paths) == 1:
        doc, full = found[0]
        print("closing only:", full)
        doc.Close(SaveChanges=0)
        print("closed")
    return paths


paths = session.call_operation(close_only)
if len(paths) != 1:
    print("REFUSING: expected exactly one samples/plain.docx, found", len(paths), paths)
    sys.exit(1)
