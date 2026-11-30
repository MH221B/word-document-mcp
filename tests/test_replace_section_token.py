from word_mcp import server
from word_mcp import sections


def test_replace_section_forwards_heading_token(monkeypatch):
    captured = {}

    def replace(*args, **kwargs):
        captured.update(kwargs)
        return {}

    monkeypatch.setattr(server.markdown_ops, "replace_section", replace)
    monkeypatch.setattr(server, "mutate", lambda fn, **kwargs: fn())
    server.replace_section(heading_token="root-token", markdown_text="body")
    assert captured["heading_token"] == "root-token"


def test_body_style_skips_paragraph_without_style(monkeypatch):
    class Accessor:
        def __init__(self, values):
            self.values = values

        def get(self, obj, name):
            return self.values[(obj, name)]

    monkeypatch.setattr(sections, "raw_items", lambda collection: ["p1", "p2"])
    monkeypatch.setattr(sections, "PARAGRAPH", Accessor({
        ("p1", "OutlineLevel"): 10, ("p1", "Range"): "r1",
        ("p2", "OutlineLevel"): 10, ("p2", "Range"): "r2",
    }))
    monkeypatch.setattr(sections, "RANGE", Accessor({
        ("r1", "Style"): None, ("r2", "Style"): "s2",
    }))
    monkeypatch.setattr(sections, "STYLE", Accessor({("s2", "NameLocal"): "Body Text"}))
    session = type("Session", (), {
        "guard": lambda self, fn: fn(), "macro_available": lambda self: False,
    })()
    doc = type("Document", (), {"Paragraphs": object()})()
    assert sections._body_style(session, doc, {"Normal", "Body Text"}) == "Body Text"


def test_body_style_uses_batched_scan_and_keeps_priority(monkeypatch):
    from word_mcp import macroscan

    monkeypatch.setattr(macroscan, "body_styles", lambda session, doc: {"Normal", "Body Text"}, raising=False)
    monkeypatch.setattr(sections, "raw_items", lambda _: (_ for _ in ()).throw(AssertionError("slow scan")))
    session = type("Session", (), {"macro_available": lambda self: True})()
    assert sections._body_style(session, object(), {"Normal", "Body Text"}) == "Body Text"


def test_body_style_macro_failure_falls_back_to_com(monkeypatch):
    from word_mcp import macroscan

    def fail(*args):
        raise macroscan.ScanFailed("unavailable")

    monkeypatch.setattr(macroscan, "body_styles", fail)
    monkeypatch.setattr(sections, "raw_items", lambda _: [])
    doc = type("Document", (), {"Paragraphs": object()})()
    session = type("Session", (), {
        "macro_available": lambda self: True, "guard": lambda self, fn: fn(),
    })()
    assert sections._body_style(session, doc, {"Normal", "Body Text"}) == "Normal"
