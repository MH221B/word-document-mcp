"""The OOXML escape hatch, for watermarks and other constructs with no object model.

COM takes and returns flat WordprocessingML, not the pkg:package wrapper the
Office.js API uses. `Range.InsertXML` is an escape hatch and behaves like one:
it may replace the target range's contents, so the target is checked with
`expect` and inspected for content loss before Word is called, and the result is
measured instead of assumed.

This tool accepts WordprocessingML only. `Range.InsertXML` itself also takes
custom XML: Microsoft documents its argument as "any valid custom XML", and the
documented `abc:books` example inserts on Word 16.0.20430, the build that refuses
every WordprocessingML fragment with "XML markup cannot be inserted in the
specified location". The refusal is about the format, not the build, so a valid
WordprocessingML fragment is reported as `unsupported_on_this_build` while a
custom-XML document is refused here as `invalid_argument` before Word is called.
"""

from __future__ import annotations

import re
from html import unescape
from xml.etree import ElementTree
from xml.sax.saxutils import quoteattr

from word_mcp.errors import (
    InvalidArgument,
    ProtectedDocument,
    ReadOnlyDocument,
    UnsupportedOnThisBuild,
    WordBusy,
    WordDisconnected,
    WordMcpError,
)
from word_mcp.history import ChangeStack
from word_mcp.operations import check_expect, inspect_removal

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CORE_NAMESPACES = {"w": W_NS, "r": R_NS}
BODY_OPEN = re.compile(r"<w:body(?=[\s/>])")
BODY_CLOSE = "</w:body>"
NAMESPACE_DECLARATION = re.compile(
    r"""\bxmlns(?::(?P<prefix>[A-Za-z_][\w.-]*))?\s*=\s*"""
    r"""(?P<quote>['"])(?P<uri>.*?)(?P=quote)""",
    re.DOTALL,
)
ELEMENT_PREFIX_USE = re.compile(r"</?([A-Za-z_][\w.-]*):")
ATTRIBUTE_PREFIX_USE = re.compile(r"\s([A-Za-z_][\w.-]*):[A-Za-z_][\w.-]*\s*=")
# Word's refusal to parse a WordprocessingML fragment in this location. It is
# about the format; a busy, disconnected, or protected Word is a different
# failure and must keep its own typed error.
FORMAT_REFUSAL_PHRASES = (
    "xml markup cannot be inserted",
    "cannot be inserted in the specified location",
)
TYPED_WORD_FAILURES = (
    WordBusy,
    WordDisconnected,
    ProtectedDocument,
    ReadOnlyDocument,
)


def validate_ooxml(ooxml: str) -> None:
    """The one element/namespace check both OOXML entry points use.

    The fragment is parsed inside a root that declares the WordprocessingML
    namespaces, so a bare `<w:p>` is valid while truncated or non-Wordprocessing
    markup is refused before Word sees it.
    """
    text = ooxml.strip()
    if not text.startswith("<"):
        raise InvalidArgument("ooxml must start with an XML element.")
    if "<w:" not in text and "xmlns:w" not in text:
        raise InvalidArgument(
            "ooxml must be WordprocessingML, for example <w:p>...</w:p> with the w namespace."
        )
    wrapped = f'<root xmlns:w="{W_NS}" xmlns:r="{R_NS}">{text}</root>'
    try:
        root = ElementTree.fromstring(wrapped)
    except ElementTree.ParseError as exc:
        undeclared = _undeclared_prefixes(text)
        if undeclared:
            raise InvalidArgument(
                f"ooxml uses the namespace prefix {undeclared[0]!r} without "
                f"declaring it; add xmlns:{undeclared[0]}=\"...\" to the fragment.",
                prefix=undeclared[0],
            ) from exc
        raise InvalidArgument(
            "ooxml is not well formed XML; nothing was written.", cause=str(exc)
        ) from exc
    if len(root) == 0:
        raise InvalidArgument("ooxml contains no elements.")
    if not any(
        isinstance(element.tag, str) and element.tag.startswith(f"{{{W_NS}}}")
        for element in root.iter()
    ):
        raise InvalidArgument(
            "ooxml must contain WordprocessingML elements in the "
            "wordprocessingml/2006/main namespace."
        )


def _without_body_wrapper(
    ooxml: str,
) -> tuple[str, dict[str, str], bool]:
    """Word's COM InsertXML takes the body's children, not a `<w:body>` wrapper.

    The wrapper's namespace declarations are returned too: a caller's natural
    place to declare `xmlns:w` (and any VML or drawing prefixes) is the body
    element, and stripping it without carrying them over leaves unbound
    prefixes in the fragment Word is asked to insert.
    """
    text = ooxml.strip()
    opened = BODY_OPEN.match(text)
    if opened is None:
        return text, {}, False
    open_end = _tag_end(text, opened.start())
    inner = text[open_end:].rstrip()
    if inner.endswith(BODY_CLOSE):
        inner = inner[: -len(BODY_CLOSE)].strip()
    return inner, _declarations(text[opened.start():open_end]), True


def _tag_end(text: str, start: int) -> int:
    """Index just past the `>` of the tag at `start`, ignoring quoted `>`."""
    quote = ""
    index = start + 1
    while index < len(text):
        character = text[index]
        if quote:
            if character == quote:
                quote = ""
        elif character in "\"'":
            quote = character
        elif character == ">":
            return index + 1
        index += 1
    return len(text)


def _skip_construct(text: str, index: int, terminator: str, offset: int) -> int:
    found = text.find(terminator, index + offset)
    return len(text) if found == -1 else found + len(terminator)


def _top_level_elements(text: str) -> list[tuple[int, int]]:
    """The start/end offsets of every top-level element in a fragment.

    A fragment may hold several siblings (`<w:p/><w:tbl/>`), so each one needs
    its own declarations: a namespace declared on the first sibling is not in
    scope for the second.
    """
    elements: list[tuple[int, int]] = []
    depth = 0
    start = -1
    index = 0
    while index < len(text):
        if text[index] != "<":
            index += 1
            continue
        if text.startswith("<!--", index):
            index = _skip_construct(text, index, "-->", 4)
            continue
        if text.startswith("<![CDATA[", index):
            index = _skip_construct(text, index, "]]>", 9)
            continue
        if text.startswith("<?", index):
            index = _skip_construct(text, index, "?>", 2)
            continue
        if text.startswith("<!", index):
            index = _skip_construct(text, index, ">", 2)
            continue
        if text.startswith("</", index):
            depth -= 1
            index = _tag_end(text, index)
            if depth == 0 and start != -1:
                elements.append((start, index))
                start = -1
            continue
        end = _tag_end(text, index)
        if depth == 0:
            start = index
        self_closing = text[end - 2] == "/"
        if not self_closing:
            depth += 1
        index = end
        if self_closing and depth == 0:
            elements.append((start, end))
            start = -1
    return elements


def _declarations(tag: str) -> dict[str, str]:
    return {
        match.group("prefix") or "": match.group("uri")
        for match in NAMESPACE_DECLARATION.finditer(tag)
    }


def _tags(text: str) -> list[str]:
    """Every start, end, or empty tag in `text`, without its text content.

    Scanning tags instead of the whole fragment keeps a literal `v:foo=` in a
    paragraph from being mistaken for a namespace use.
    """
    tags: list[str] = []
    index = 0
    while index < len(text):
        opened = text.find("<", index)
        if opened == -1:
            break
        if text.startswith("<!--", opened):
            closed = text.find("-->", opened + 4)
            index = len(text) if closed == -1 else closed + 3
            continue
        if text.startswith("<![CDATA[", opened):
            closed = text.find("]]>", opened + 9)
            index = len(text) if closed == -1 else closed + 3
            continue
        if text.startswith("<?", opened):
            closed = text.find("?>", opened + 2)
            index = len(text) if closed == -1 else closed + 2
            continue
        end = _tag_end(text, opened)
        tags.append(text[opened:end])
        index = max(end, opened + 1)
    return tags


def _used_prefixes(text: str) -> set[str]:
    """Prefixes used by element names or attribute names in `text`.

    An attribute is a use too: `<w:p v:foo="bar">` binds `v` even though no
    element name carries it, and Word's fragment parser still rejects the
    fragment if `v` is not declared on the element it receives.
    """
    used: set[str] = set()
    for tag in _tags(text):
        used.update(ELEMENT_PREFIX_USE.findall(tag))
        used.update(ATTRIBUTE_PREFIX_USE.findall(tag))
    used.discard("xmlns")
    return used


def _undeclared_prefixes(text: str) -> list[str]:
    """Prefixes used in `text` that no declaration or core binding covers.

    The validation wrapper supplies `w` and `r`; every other prefix has to come
    from the fragment itself. Naming it is more useful than ElementTree's
    "unbound prefix" line and column.
    """
    used = _used_prefixes(text)
    declared = set(_declarations(text)) | set(CORE_NAMESPACES)
    return sorted(used - declared - {"xml"})


def _declare_namespaces(fragment: str, inherited: dict[str, str]) -> str:
    """Carry the namespaces a fragment uses onto each top-level element.

    The concise `<w:p>` form is valid input, and a body wrapper carries the
    declarations a caller would otherwise repeat. Word parses the fragment with
    no outer context, so both need the declaration on the element itself. A
    prefix this function cannot bind is named in the refusal instead of becoming
    a Word parse error.
    """
    known = {**CORE_NAMESPACES, **inherited}
    pieces: list[str] = []
    last = 0
    for start, end in _top_level_elements(fragment):
        element = fragment[start:end]
        head_end = _tag_end(fragment, start)
        head = fragment[start:head_end]
        used = _used_prefixes(element)
        declared = set(_declarations(element))
        needed = used - declared - {"xml"}
        unknown = sorted(prefix for prefix in needed if prefix not in known)
        if unknown:
            raise InvalidArgument(
                f"ooxml uses the namespace prefix {unknown[0]!r} without "
                f"declaring it; add xmlns:{unknown[0]}=\"...\" to the fragment.",
                prefix=unknown[0],
            )
        additions = {prefix: known[prefix] for prefix in needed}
        if "" in inherited and "" not in _declarations(head):
            additions[""] = unescape(inherited[""])
        if not additions:
            continue
        insertion = "".join(
            f" xmlns{':' + prefix if prefix else ''}={quoteattr(uri)}"
            for prefix, uri in sorted(additions.items())
        )
        offset = (head_end - start) - (2 if head.endswith("/>") else 1)
        pieces.append(fragment[last:start])
        pieces.append(head[:offset] + insertion + head[offset:])
        pieces.append(fragment[head_end:end])
        last = end
    if not pieces:
        return fragment
    pieces.append(fragment[last:])
    return "".join(pieces)


def _require_namespace_complete(fragment: str) -> None:
    """A fragment Word receives must parse without inheriting declarations."""
    try:
        ElementTree.fromstring(f"<root>{fragment}</root>")
    except ElementTree.ParseError as exc:
        raise InvalidArgument(
            "ooxml has an unbound or invalid namespace after the body wrapper "
            "was removed; declare every prefix on the fragment itself.",
            cause=str(exc),
        ) from exc


def prepare_ooxml(ooxml: str) -> tuple[str, bool]:
    """The exact string InsertXML receives, and whether a body wrapper was removed.

    `validate_ooxml` checks the fragment inside a wrapper that declares the
    WordprocessingML namespaces, so the concise `<w:p>` form is valid input.
    Word gets a fragment, not the wrapper, and has no outer document to inherit
    declarations from: every prefix the fragment uses must be declared on it.
    """
    validate_ooxml(ooxml)
    fragment, inherited, unwrapped = _without_body_wrapper(ooxml)
    fragment = _declare_namespaces(fragment, inherited)
    _require_namespace_complete(fragment)
    return fragment, unwrapped



def _is_format_refusal(exc: WordMcpError) -> bool:
    """Whether Word refused the fragment's format, not the document or Word.

    `insert_ooxml` only translates that one refusal into
    `unsupported_on_this_build`. A busy or disconnected Word, a protected
    document, or an unclassified COM failure keeps its own typed error: the
    caller must be able to tell "this build will not take this markup" from
    "try again" or "the document is locked".
    """
    if isinstance(exc, TYPED_WORD_FAILURES):
        return False
    text = str(exc).casefold()
    return any(phrase in text for phrase in FORMAT_REFUSAL_PHRASES)


def insert_ooxml(
    session,
    stack: ChangeStack,
    resolve,
    spec,
    ooxml: str,
    confirm: bool = False,
    expect: str | None = None,
) -> dict:
    doc = session.doc()
    session.require_writable()
    fragment, unwrapped = prepare_ooxml(ooxml)
    match = resolve(session, spec)
    handle = match.handle
    before = str(session.guard(lambda: handle.Text))
    check_expect(session, handle, expect)
    removed = inspect_removal(session, handle, confirm)
    try:
        session.guard(lambda: handle.InsertXML(fragment))
    except WordMcpError as exc:
        if not _is_format_refusal(exc):
            raise
        after_error = str(session.guard(lambda: handle.Text))
        raise UnsupportedOnThisBuild(
            "Word refused this WordprocessingML fragment at this target; the "
            "document was not changed."
            if after_error == before
            else "Word refused this WordprocessingML fragment, but the target "
            "text changed; reread the document before writing again.",
            at=match.describe(),
            text_changed=after_error != before,
            before_characters=len(before),
            after_characters=len(after_error),
            cause=exc.to_dict(),
        ) from exc
    after = str(session.guard(lambda: handle.Text))
    change = stack.record(
        "text", "insert ooxml", handle, container=match.container,
        text_before=before, text_after=after,
    )
    return {
        "operation_id": change.op_id,
        "inserted": len(fragment),
        "changed": after != before,
        "before_characters": len(before),
        "after_characters": len(after),
        "replaced_characters": max(0, len(before) - len(after)),
        "body_wrapper_removed": unwrapped,
        "removal": removed,
        "at": match.describe(),
        "note": (
            "Inserted content takes the destination section's properties unless "
            "the fragment carries its own sectPr."
        ),
    }
