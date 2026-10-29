"""Close ONLY samples/long.docx, so it can be regenerated.

Mirrors reset_sample.py. Refuses unless exactly one open doc
is named long.docx inside a folder named samples.
Takes --reopen to open it again in the first Word instance.

Every Word call runs as one worker operation: a live Word proxy must never be
handed to this script's own thread.
"""

import os
import sys

from word_mcp.session import ComWordSession

reopen = "--reopen" in sys.argv

session = ComWordSession()


def close_only() -> list[str]:
    found = []
    for app in session.applications():
        for doc in session._documents_of(app):
            name = str(doc.Name)
            full = str(doc.FullName)
            if (
                name == "long.docx"
                and os.path.basename(full).lower() == "long.docx"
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


def reopen_doc() -> str:
    app = session.applications()[0]
    opened = app.Documents.Open(os.path.join(os.getcwd(), "samples", "long.docx"))
    return str(opened.FullName)


paths = session.call_operation(close_only)
if len(paths) != 1:
    print("REFUSING: expected exactly one samples/long.docx, found", len(paths), paths)
    sys.exit(1)

if reopen:
    print("reopened:", session.call_operation(reopen_doc))
