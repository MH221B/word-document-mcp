"""Reopen the regenerated sample so the integration suite can pin it."""

from pathlib import Path

from word_mcp.session import ComWordSession

sample = Path(__file__).with_name("plain.docx")
session = ComWordSession()


def open_sample():
    app = session.applications()[0]
    doc = app.Documents.Open(str(sample))
    return str(doc.Name), str(doc.FullName)


name, full = session.call_operation(open_sample)
print("opened:", name, "|", full)
