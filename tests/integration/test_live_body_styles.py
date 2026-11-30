import pytest

from word_mcp import macroscan, sections

pytestmark = pytest.mark.integration


def test_batched_body_styles_match_com_scan(markdown_document):
    session = markdown_document.session

    def check():
        if not session.macro_available():
            pytest.skip("Word macros unavailable")
        doc = session.doc()
        names = sections._style_names(session, doc)
        batched = sections._body_style(session, doc, names)

        class ComOnly:
            def macro_available(self):
                return False

            def guard(self, fn):
                return session.guard(fn)

        assert batched == sections._body_style(ComOnly(), doc, names)
        assert isinstance(macroscan.body_styles(session, doc), set)

    session.call_operation(check)
