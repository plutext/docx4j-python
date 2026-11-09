"""A part whose prolog holds a document type declaration: refused when read, as a part not well formed is.

CR-031 section 14. Word 365 reads a part with a DOCTYPE as a part not well formed, whatever the DOCTYPE holds: bare,
an empty subset, an element or attribute declaration, an entity used or not, an external DTD (the portfolio's
``dtd-word-check`` round, 2026-11-10, ``tests/fixtures/dtd/``). A main part or a header with one, the content types
or the package relationships, and Word won't open the file. Styles, settings, the core properties or a custom XML
store with one, and Word repairs the file and reads the part as absent. A part's relationships with one, and Word's
repair keeps none of them.

libxml2 (2.14, under lxml 6.1) reads a DOCTYPE instead, and at lxml's default, which the fork's ``iterparse`` takes,
it expands every use of an internal entity. With ``resolve_entities=False`` it keeps a use in content as an entity
node, and still expands one in an attribute value. A save then wrote the expanded text without the DOCTYPE.

So the read that meets a DOCTYPE refuses the part: :class:`DoctypeDeclared`, an lxml ``XMLSyntaxError``. Every path
that reads CR-031's refusal reads this one the same way: :func:`~docx4j_py.openpackaging.parts.xml_part.syntax_error_of`,
the validator's ``part.not_well_formed``, the text model's REQ-801 refusal and ``part.not_read``, and the numbering
emulator's. The predefined entities and character references need no DOCTYPE, and are read as ever.

The test is libxml2's own: the document has an internal subset node from its DOCTYPE on, read by the root's start
tag (:func:`doctype_of`). So a sniff to that tag finds it before any entity is expanded (:func:`sniff`), and a parse
that builds a whole tree is checked after it (:func:`refuse`).
"""

from __future__ import annotations

from typing import Any

from lxml import etree

__all__ = ["DoctypeDeclared", "doctype_of", "refusal", "refuse", "sniff"]

#: How many of the entities' names the message gives before it counts the rest.
_NAMED = 5

#: The DOCTYPE's start, as an ASCII-compatible encoding writes it: where the refusal points.
_DOCTYPE = b"<!DOCTYPE"


class DoctypeDeclared(etree.XMLSyntaxError):
    """A part has a document type declaration, which Word reads as a part not well formed (CR-031 section 14).

    Its ``msg`` is the reason, ``"it has a document type declaration (DOCTYPE), which Word reads as a part not well
    formed"``, naming the entities the DTD declares where it declares any. Its ``position`` is the DOCTYPE's line and
    column, 1-based, or (1, 1) where the bytes aren't in an ASCII-compatible encoding.

    Attributes:
        entities: the entities the DTD declares, in its order; empty for none.
    """

    def __init__(self, entities: tuple[str, ...] = (), line: int = 1, column: int = 1) -> None:
        """The refusal of a DOCTYPE declaring `entities`, at `line` and `column`."""
        super().__init__(_message(entities), etree.ErrorTypes.ERR_ENTITY_PROCESSING, line, column)
        self.entities = entities

    def __reduce__(self) -> tuple[Any, ...]:
        """Pickled by its entities and position, as the constructor takes them."""
        return (type(self), (self.entities, *self.position))


def _message(entities: tuple[str, ...]) -> str:
    declaring = ""
    if len(entities) == 1:
        declaring = f" declaring an entity ({entities[0]})"
    elif entities:
        more = f" and {len(entities) - _NAMED} more" if len(entities) > _NAMED else ""
        declaring = f" declaring {len(entities)} entities ({', '.join(entities[:_NAMED])}{more})"
    return f"it has a document type declaration (DOCTYPE){declaring}, which Word reads as a part not well formed"


def doctype_of(node: Any) -> tuple[str, ...] | None:
    """None where `node`'s document has no DOCTYPE; else the names of the entities its DTD declares, in order.

    `node` is any element of a tree lxml has parsed, or the root at a parse's first ``start`` event, by which libxml2
    has read the whole DOCTYPE. Each name is given once; a DOCTYPE that declares none gives ``()``.
    """
    dtd = node.getroottree().docinfo.internalDTD
    if dtd is None:
        return None
    return tuple(dict.fromkeys(entity.name for entity in dtd.iterentities()))


def sniff(data: bytes) -> tuple[str, ...] | None:
    """:func:`doctype_of` the document `data` holds, read to its root's start tag and no further.

    Fed 2 KB at a time, as :func:`~docx4j_py.openpackaging.parts.xml_part._root_tag` is, so that a part with no
    DOCTYPE pays the parse of its first start tag. None where that tag can't be read: the parse that reads the part
    then refuses it with lxml's reason.
    """
    parser = etree.XMLPullParser(
        events=("start",), resolve_entities=False, no_network=True, load_dtd=False, huge_tree=True
    )
    try:
        for start in range(0, len(data), 2048):
            parser.feed(data[start : start + 2048])
            for _event, element in parser.read_events():
                return doctype_of(element)
        parser.close()  # a short part's start tag waits in the parser until it ends
    except etree.XMLSyntaxError:
        pass  # an error after the start tag leaves its event queued, and one before leaves none
    for _event, element in parser.read_events():
        return doctype_of(element)
    return None


def refusal(data: bytes | None, entities: tuple[str, ...] = ()) -> DoctypeDeclared:
    """The :class:`DoctypeDeclared` for `data`, whose DTD declares `entities`: positioned at its DOCTYPE where it finds one."""
    index = data.find(_DOCTYPE) if data else -1
    if index < 0:
        return DoctypeDeclared(entities)
    line_start = data.rfind(b"\n", 0, index) + 1  # type: ignore[union-attr]
    return DoctypeDeclared(entities, data.count(b"\n", 0, index) + 1, index - line_start + 1)  # type: ignore[union-attr]


def refuse(node: Any, data: bytes | None = None) -> Any:
    """`node`, a tree lxml has parsed from `data`, unless its document has a DOCTYPE.

    For a parse that builds the whole tree before anything reads it: the check costs one look at the document.

    Raises:
        DoctypeDeclared: it has one, an ``XMLSyntaxError``, so that a caller's refusal of XML not well formed takes it.
    """
    entities = doctype_of(node)
    if entities is not None:
        raise refusal(data, entities)
    return node
