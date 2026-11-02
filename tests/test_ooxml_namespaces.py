"""`insert_ooxml` must hand Word a namespace-valid fragment.

Word's `Range.InsertXML` takes the children of a `<w:body>` wrapper, so
`insert_ooxml` strips that wrapper. The wrapper is also where a caller
naturally declares `xmlns:w` (and any drawing/VML namespaces), so stripping it
without re-declaring them sends an unbound-prefix fragment to a build that
supports `InsertXML`. A concise bare `<w:p>` is accepted by the documented
contract for the same reason: `validate_ooxml` parses it inside a wrapper that
declares the namespaces, and the emitted string must carry them too.

This build (Word 16.0) refuses `InsertXML` for WordprocessingML fragments, so
the live path is a typed `unsupported_on_this_build`. The refusal is about the
format: Microsoft's documented custom-XML example inserts on the same build, and
this WordprocessingML-only tool refuses that input as `invalid_argument`. These
tests assert what `insert_ooxml` *would* send and that the refusal is typed and
truthful. A set of offline tests drives a fake range that accepts the markup and
changes its text, so the success payload is checked without claiming a live
insertion this build cannot perform.
"""

from __future__ import annotations

from xml.etree import ElementTree

import pytest

from word_mcp.addressing import Match
from word_mcp.errors import (
    InvalidArgument,
    ProtectedDocument,
    UnsupportedOnThisBuild,
    WordBusy,
    WordDisconnected,
    WordMcpError,
)
from word_mcp.history import ChangeStack
from word_mcp.markdown import wrap_fragment
from word_mcp.operations import ooxml as ooxml_ops

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V_NS = "urn:schemas-microsoft-com:vml"


class _Coll:
    def __init__(self, count=0):
        self.Count = count


class _Range:
    """A body range that records the markup Word was given, then refuses it.

    The refusal is this build's real behaviour for WordprocessingML: Word
    reports "XML markup cannot be inserted in the specified location" and
    leaves the text alone. The same build accepts documented custom XML.
    """

    StoryType = 1  # wdMainTextStory

    def __init__(self, doc, text, *, mutate_on_refusal=False):
        self.doc = doc
        self._text = text
        self.mutate_on_refusal = mutate_on_refusal
        self.InlineShapes = _Coll()
        self.ShapeRange = _Coll()
        self.Comments = _Coll()
        self.Tables = _Coll()
        self.Fields = _Coll()

    @property
    def Text(self):
        return self._text

    def InsertXML(self, markup):
        self.doc.sent.append(markup)
        if self.mutate_on_refusal:
            self._text = markup
        raise WordMcpError(
            "Word returned an error: XML markup cannot be inserted in the "
            "specified location.",
            hresult=-2147352567,
        )


class _AcceptingRange(_Range):
    """A range on a build that accepts InsertXML and changes its own text.

    It records exactly what `insert_ooxml` handed Word and replaces the target
    text with the inserted content, which is the observable contract the success
    payload has to report. This is an offline stand-in, not a live Word result:
    the installed build refuses every WordprocessingML fragment.
    """

    def __init__(self, doc, text, inserted_text="Inserted\r"):
        super().__init__(doc, text)
        self.inserted_text = inserted_text
        self.Start = 0
        self.End = len(text)

    def InsertXML(self, markup):
        self.doc.sent.append(markup)
        self._text = self.inserted_text


class _Doc:
    def __init__(self, text="Target paragraph.\r"):
        self.text = text
        self.sent: list[str] = []


class _Session:
    def __init__(self, doc):
        self._doc = doc

    def doc(self):
        return self._doc

    def guard(self, fn):
        return fn()

    def require_writable(self):
        pass


def _match(handle):
    return Match(
        token="anchor",
        text="Target",
        paragraph_index=0,
        heading_path=None,
        style="Normal",
        container="body",
        snippet="Target",
        handle=handle,
    )


def _resolve(match):
    return lambda session, spec: match


def _insert(doc, markup):
    handle = _Range(doc, doc.text)
    return ooxml_ops.insert_ooxml(
        _Session(doc), None, _resolve(_match(handle)), object(), markup, confirm=True
    )


def _standalone(markup: str) -> ElementTree.Element:
    """Parse a fragment with no namespace context, as a consumer would.

    Word's fragment parser has no outer document to inherit declarations from;
    a prefix that is unbound here is unbound for `InsertXML` too.
    """
    return ElementTree.fromstring(f"<root>{markup}</root>")


def test_body_wrapper_namespaces_are_carried_to_the_emitted_fragment():
    doc = _Doc()
    markup = (
        f'<w:body xmlns:w="{W_NS}" xmlns:r="{R_NS}">'
        "<w:p><w:r><w:t>Hello</w:t></w:r></w:p>"
        "</w:body>"
    )

    with pytest.raises(UnsupportedOnThisBuild):
        _insert(doc, markup)

    assert len(doc.sent) == 1
    sent = doc.sent[0]
    assert sent.startswith("<w:p"), "the body wrapper itself must not be sent"
    assert "Hello" in sent
    root = _standalone(sent)
    assert root.find(f".//{{{W_NS}}}t").text == "Hello"


@pytest.mark.parametrize("default_uri", [W_NS, W_NS.replace("main", "&#109;ain")])
def test_body_default_namespace_is_preserved_on_each_sibling(default_uri):
    markup = (
        f'<w:body xmlns:w="{W_NS}" xmlns="{default_uri}" xmlns:v="{V_NS}">'
        '<p v:foo="one"><r><t>One</t></r></p>'
        '<p v:foo="two"><r><t>Two</t></r></p>'
        '</w:body>'
    )

    prepared, unwrapped = ooxml_ops.prepare_ooxml(markup)

    assert unwrapped is True
    root = _standalone(prepared)
    assert [child.tag for child in root] == [f"{{{W_NS}}}p"] * 2
    assert [child.get(f"{{{V_NS}}}foo") for child in root] == ["one", "two"]
    assert [child.find(f"{{{W_NS}}}r/{{{W_NS}}}t").text for child in root] == [
        "One", "Two"
    ]


def test_body_default_namespace_respects_local_overrides():
    markup = (
        f'<w:body xmlns:w="{W_NS}" xmlns="{W_NS}">'
        '<w:p><foreign xmlns="urn:foreign"><item/></foreign><r/></w:p>'
        '<foreign xmlns="urn:foreign"><item/></foreign>'
        '<w:p xmlns=""><unqualified/></w:p>'
        '</w:body>'
    )

    prepared, _ = ooxml_ops.prepare_ooxml(markup)
    root = _standalone(prepared)

    assert root[0].find("{urn:foreign}foreign/{urn:foreign}item") is not None
    assert root[0].find(f"{{{W_NS}}}r") is not None
    assert root[1].find("{urn:foreign}item") is not None
    assert root[2].find("unqualified") is not None


def test_a_concise_bare_fragment_is_sent_with_its_namespaces_declared():
    """`<w:p>` without xmlns is documented as valid input; the emitted string
    must declare the prefix rather than rely on Word to guess it."""
    doc = _Doc()
    markup = "<w:p><w:r><w:t>Bare</w:t></w:r></w:p>"

    with pytest.raises(UnsupportedOnThisBuild):
        _insert(doc, markup)

    root = _standalone(doc.sent[0])
    assert root.find(f".//{{{W_NS}}}t").text == "Bare"


def test_declarations_beside_the_body_wrapper_travel_with_the_children():
    """A watermark fragment carries VML on the body wrapper. Unwrapping must
    keep `v:` bound for the children that use it."""
    doc = _Doc()
    markup = (
        f'<w:body xmlns:w="{W_NS}" xmlns:v="{V_NS}">'
        "<w:p><w:r><w:pict><v:rect style=\"width:1pt\"/></w:pict></w:r></w:p>"
        "</w:body>"
    )

    with pytest.raises(UnsupportedOnThisBuild):
        _insert(doc, markup)

    root = _standalone(doc.sent[0])
    assert root.find(f".//{{{V_NS}}}rect") is not None


def test_an_undeclared_prefix_is_refused_by_name_before_word_is_called():
    doc = _Doc()
    markup = "<w:p><v:shape/></w:p>"
    handle = _Range(doc, doc.text)

    with pytest.raises(InvalidArgument) as refused:
        ooxml_ops.insert_ooxml(
            _Session(doc), None, _resolve(_match(handle)), object(), markup,
            confirm=True,
        )

    assert refused.value.details["prefix"] == "v"
    assert doc.sent == [], "the fragment must be refused before InsertXML"


def test_an_already_self_contained_fragment_is_not_rewritten():
    doc = _Doc()
    markup = f'<w:p xmlns:w="{W_NS}"><w:r><w:t>Already</w:t></w:r></w:p>'

    with pytest.raises(UnsupportedOnThisBuild):
        _insert(doc, markup)

    assert doc.sent[0] == markup


def test_each_top_level_sibling_gets_its_own_declarations():
    """A declaration on the first sibling is not in scope for the second."""
    doc = _Doc()
    markup = (
        "<w:p><w:r><w:t>One</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>Two</w:t></w:r></w:p>"
    )

    with pytest.raises(UnsupportedOnThisBuild):
        _insert(doc, markup)

    root = _standalone(doc.sent[0])
    assert [node.text for node in root.iter(f"{{{W_NS}}}t")] == ["One", "Two"]


def test_a_quoted_angle_bracket_does_not_end_the_start_tag():
    """Attribute values may contain `>`; declaration insertion must stay inside
    the real start tag."""
    doc = _Doc()
    markup = (
        f'<w:p xmlns:w="{W_NS}" w:rsidR="a>b">'
        "<w:r><w:t>Quoted</w:t></w:r></w:p>"
    )

    with pytest.raises(UnsupportedOnThisBuild):
        _insert(doc, markup)

    assert doc.sent[0] == markup
    _standalone(doc.sent[0])


def test_the_markdown_body_wrapper_prepares_into_a_standalone_fragment():
    prepared, unwrapped = ooxml_ops.prepare_ooxml(wrap_fragment("<w:p/>"))

    assert unwrapped is True
    assert prepared.startswith("<w:p")
    _standalone(prepared)


def test_a_refusal_that_changed_the_text_is_reported_as_changed():
    doc = _Doc()
    handle = _Range(doc, doc.text, mutate_on_refusal=True)
    markup = f'<w:p xmlns:w="{W_NS}"><w:r><w:t>X</w:t></w:r></w:p>'

    with pytest.raises(UnsupportedOnThisBuild) as refused:
        ooxml_ops.insert_ooxml(
            _Session(doc), None, _resolve(_match(handle)), object(), markup,
            confirm=True,
        )

    assert refused.value.details["text_changed"] is True
    assert refused.value.details["before_characters"] == len("Target paragraph.\r")
    assert refused.value.details["after_characters"] == len(markup)


def test_malformed_markup_is_still_refused_before_any_read():
    doc = _Doc()
    handle = _Range(doc, doc.text)

    with pytest.raises(InvalidArgument):
        ooxml_ops.insert_ooxml(
            _Session(doc), None, _resolve(_match(handle)), object(),
            "<w:p><w:r>", confirm=True,
        )
    assert doc.sent == []


def test_custom_xml_is_refused_as_not_wordprocessingml():
    """`Range.InsertXML` takes custom XML; this tool deliberately does not.

    Microsoft's documented custom-XML example is valid input to Word, but this
    tool's contract is WordprocessingML, so it is an `invalid_argument` before
    Word is called, not the typed build refusal.
    """
    custom_xml = (
        '<?xml version="1.0"?><abc:books xmlns:abc="urn:books"><book>'
        "<title>Migration Paths of the Red Breasted Robin</title>"
        "</book></abc:books>"
    )
    with pytest.raises(InvalidArgument) as refused:
        ooxml_ops.prepare_ooxml(custom_xml)

    assert refused.value.code == "invalid_argument"
    assert "WordprocessingML" in str(refused.value)


# ------------------------------------------------------- accepting fake range


def test_an_accepting_range_receives_the_exact_prepared_fragment():
    """The success path hands Word `prepare_ooxml` output, not the raw input.

    The fake records the string and reports inserted text, so the payload can be
    checked against what actually crossed the COM boundary. This is offline: the
    installed Word build refuses WordprocessingML fragments and no live
    insertion success is claimed.
    """
    doc = _Doc("Old target\r")
    handle = _AcceptingRange(doc, doc.text, inserted_text="One\rTwo\r")
    stack = ChangeStack()
    markup = (
        f'<w:body xmlns:w="{W_NS}" xmlns:r="{R_NS}">'
        "<w:p><w:r><w:t>One</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>Two</w:t></w:r></w:p>"
        "</w:body>"
    )
    prepared, unwrapped = ooxml_ops.prepare_ooxml(markup)

    result = ooxml_ops.insert_ooxml(
        _Session(doc), stack, _resolve(_match(handle)), object(), markup,
        confirm=True,
    )

    assert unwrapped is True
    assert doc.sent == [prepared], "Word receives exactly the prepared string"
    assert result["changed"] is True
    assert result["before_characters"] == len("Old target\r")
    assert result["after_characters"] == len("One\rTwo\r")
    assert result["replaced_characters"] == max(
        0, len("Old target\r") - len("One\rTwo\r")
    )
    assert result["body_wrapper_removed"] is True
    assert result["inserted"] == len(prepared), (
        "inserted counts the markup Word actually received, not the wrapper"
    )
    assert result["removal"]["characters"] == len("Old target\r")
    assert result["at"]["token"] == "anchor"
    change = stack.newest()
    assert change.op_id == result["operation_id"]
    assert (change.start, change.end) == (0, len("Old target\r"))
    assert change.text_before == "Old target\r"
    assert change.text_after == "One\rTwo\r"


def test_each_top_level_sibling_sent_to_an_accepting_range_parses_alone():
    """A declaration on the first sibling is not in scope for the second.

    Word's fragment parser inherits nothing, so each sibling must be parseable
    by itself. Parsing the whole fragment inside one wrapper would hide a
    sibling that lost its declaration.
    """
    doc = _Doc()
    handle = _AcceptingRange(doc, doc.text, inserted_text="One\rTwo\r")
    markup = (
        "<w:p><w:r><w:t>One</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>Two</w:t></w:r></w:p>"
    )

    ooxml_ops.insert_ooxml(
        _Session(doc), ChangeStack(), _resolve(_match(handle)), object(),
        markup, confirm=True,
    )

    sent = doc.sent[0]
    spans = ooxml_ops._top_level_elements(sent)
    assert len(spans) == 2
    siblings = [ElementTree.fromstring(sent[start:end]) for start, end in spans]
    assert [node.tag for node in siblings] == [f"{{{W_NS}}}p"] * 2
    assert [
        node.find(f".//{{{W_NS}}}t").text for node in siblings
    ] == ["One", "Two"]


def test_a_successful_insert_carries_wrapper_namespaces_into_word():
    doc = _Doc()
    handle = _AcceptingRange(doc, doc.text, inserted_text="Watermark\r")
    markup = (
        f'<w:body xmlns:w="{W_NS}" xmlns:v="{V_NS}">'
        '<w:p><w:r><w:pict><v:rect style="width:1pt;height:1pt"/></w:pict>'
        "</w:r></w:p></w:body>"
    )
    prepared, _ = ooxml_ops.prepare_ooxml(markup)

    ooxml_ops.insert_ooxml(
        _Session(doc), ChangeStack(), _resolve(_match(handle)), object(),
        markup, confirm=True,
    )

    assert doc.sent == [prepared]
    assert f'xmlns:v="{V_NS}"' in doc.sent[0]
    root = _standalone(doc.sent[0])
    assert root.find(f".//{{{V_NS}}}rect") is not None


def test_an_attribute_only_prefix_declared_on_the_wrapper_is_carried():
    """A prefix may appear only in an attribute, with no element of that
    namespace. It is still unbound for Word's fragment parser unless the
    wrapper's declaration is carried onto the emitted element."""
    markup = (
        f'<w:body xmlns:w="{W_NS}" xmlns:v="{V_NS}">'
        '<w:p v:foo="bar"><w:r><w:t>Attr</w:t></w:r></w:p>'
        "</w:body>"
    )

    prepared, unwrapped = ooxml_ops.prepare_ooxml(markup)

    assert unwrapped is True
    assert f'xmlns:v="{V_NS}"' in prepared
    root = _standalone(prepared)
    paragraph = root.find(f".//{{{W_NS}}}p")
    assert paragraph.get(f"{{{V_NS}}}foo") == "bar"
    assert root.find(f".//{{{W_NS}}}t").text == "Attr"


def test_an_undeclared_attribute_only_prefix_is_named_before_word():
    """ElementTree reports an unbound attribute prefix as a bare parse error.
    The refusal must still name the prefix, and Word must never be called."""
    doc = _Doc()
    handle = _Range(doc, doc.text)

    with pytest.raises(InvalidArgument) as refused:
        ooxml_ops.insert_ooxml(
            _Session(doc), None, _resolve(_match(handle)), object(),
            '<w:p v:foo="bar"/>', confirm=True,
        )

    assert refused.value.details["prefix"] == "v"
    assert doc.sent == [], "the fragment must be refused before InsertXML"


# ------------------------------------------------- typed InsertXML failures


class _TypedRefusalRange(_Range):
    """A range whose InsertXML fails with a caller-supplied domain error."""

    def __init__(self, doc, text, error):
        super().__init__(doc, text)
        self.error = error

    def InsertXML(self, markup):
        self.doc.sent.append(markup)
        raise self.error


@pytest.mark.parametrize(
    "error",
    [
        WordBusy("Word is busy; usually mid-edit or behind a dialog."),
        WordDisconnected("Word closed or the document was closed."),
        ProtectedDocument("The document has editing restrictions enabled."),
    ],
)
def test_a_typed_word_failure_is_not_relabelled_as_unsupported(error):
    """Only a format refusal is `unsupported_on_this_build`; a busy,
    disconnected, or protected Word keeps its own typed error."""
    doc = _Doc()
    handle = _TypedRefusalRange(doc, doc.text, error)

    with pytest.raises(WordMcpError) as refused:
        ooxml_ops.insert_ooxml(
            _Session(doc), None, _resolve(_match(handle)), object(),
            f'<w:p xmlns:w="{W_NS}"><w:r><w:t>X</w:t></w:r></w:p>',
            confirm=True,
        )

    assert refused.value is error
    assert not isinstance(refused.value, UnsupportedOnThisBuild)


def test_an_unclassified_word_error_is_preserved_not_called_a_format_refusal():
    """A failure that does not name the format is uncertain: it must reach the
    caller with its own code so `mutate` can treat it as possibly written."""
    doc = _Doc()
    error = WordMcpError("Word returned an error: disk full.", hresult=-1)
    handle = _TypedRefusalRange(doc, doc.text, error)

    with pytest.raises(WordMcpError) as refused:
        ooxml_ops.insert_ooxml(
            _Session(doc), None, _resolve(_match(handle)), object(),
            f'<w:p xmlns:w="{W_NS}"><w:r><w:t>X</w:t></w:r></w:p>',
            confirm=True,
        )

    assert refused.value is error
    assert refused.value.code == "word_error"
