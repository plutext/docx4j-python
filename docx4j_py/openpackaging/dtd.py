"""A part whose document type declaration declares an entity: refused when read, as a part not well formed is.

CR-031 section 14. Word won't open a main part whose DTD declares an internal entity and uses it, and docx4j refuses
one at reading (WD REQ-801): its StAX reader ignores the DTD (``XMLInputFactory.SUPPORT_DTD`` false), so that a use
fails as undeclared, and its DOM parser refuses any DOCTYPE. libxml2 (2.14, under lxml 6.1) reads the declarations
instead. At lxml's default, which the fork's ``iterparse`` takes, it expands every use; with ``resolve_entities=False``
it keeps a use in content as an entity node, which a reader of ``.text`` reads around, and still expands one in an
attribute value. Neither is Word's reading, and a save wrote the expanded text without the DTD.

So a part whose DTD declares an entity is refused when its content is read, by the read that meets it:
:class:`EntityDeclared`. Any entity counts, general or parameter, internal or external, used or not. libxml2 lists
both kinds alike, and a parameter entity can declare a general one. It is an lxml ``XMLSyntaxError``, so that every
path that reads CR-031's refusal reads this one the same way. That covers
:func:`~docx4j_py.openpackaging.parts.xml_part.syntax_error_of`, the validator's ``part.not_well_formed``, the text
model's REQ-801 refusal and ``part.not_read``, and the numbering emulator's.

Not refused: a DOCTYPE that declares no entity (``<!DOCTYPE w:document>``, or one naming an external subset, which is
never loaded, so a use of an entity it might declare fails as undeclared). That is read as before, and whether Word
opens it is unmeasured. The predefined entities and character references are declared by nobody and read as ever.

The test is libxml2's own reading of the internal subset, which it has read by the root's start tag
(:func:`entities_of`). So a sniff to that tag finds the declarations before any use is expanded
(:func:`declared_entities`), and a parse that builds a whole tree is checked after it (:func:`refuse`).
"""

from __future__ import annotations

from typing import Any

from lxml import etree

__all__ = ["EntityDeclared", "declared_entities", "entities_of", "refusal", "refuse"]

#: How many of the entities' names the message gives before it counts the rest.
_NAMED = 5

#: The DOCTYPE's start, as an ASCII-compatible encoding writes it: where the refusal points.
_DOCTYPE = b"<!DOCTYPE"


class EntityDeclared(etree.XMLSyntaxError):
    """A part's DTD declares an entity, which Word won't open: refused as XML not well formed is (CR-031 section 14).

    Its ``msg`` is the reason, ``"its DTD declares an entity (bp), which Word won't open"``, and its ``position`` is
    the DOCTYPE's line and column, 1-based, or (1, 1) where the bytes aren't in an ASCII-compatible encoding.

    Attributes:
        names: the entities declared, in the DTD's order.
    """

    def __init__(self, names: tuple[str, ...], line: int = 1, column: int = 1) -> None:
        """The refusal of a DTD declaring `names`, the DOCTYPE at `line` and `column`."""
        super().__init__(_message(names), etree.ErrorTypes.ERR_ENTITY_PROCESSING, line, column)
        self.names = names

    def __reduce__(self) -> tuple[Any, ...]:
        """Pickled by its names and position, as the constructor takes them."""
        return (type(self), (self.names, *self.position))


def _message(names: tuple[str, ...]) -> str:
    if len(names) == 1:
        return f"its DTD declares an entity ({names[0]}), which Word won't open"
    shown = ", ".join(names[:_NAMED])
    more = f" and {len(names) - _NAMED} more" if len(names) > _NAMED else ""
    return f"its DTD declares {len(names)} entities ({shown}{more}), which Word won't open"


def entities_of(node: Any) -> tuple[str, ...]:
    """The names of the entities the DTD of `node`'s document declares, in order; empty for none and for no DTD.

    `node` is any element of a tree lxml has parsed, or the root at a parse's first ``start`` event, by which libxml2
    has read the whole internal subset. Each name is given once.
    """
    dtd = node.getroottree().docinfo.internalDTD
    if dtd is None:
        return ()
    return tuple(dict.fromkeys(entity.name for entity in dtd.iterentities()))


def declared_entities(data: bytes) -> tuple[str, ...]:
    """:func:`entities_of` the document `data` holds, read to its root's start tag and no further.

    Fed 2 KB at a time, as :func:`~docx4j_py.openpackaging.parts.xml_part._root_tag` is, so that a part with no DTD
    pays the parse of its first start tag. Empty where that tag can't be read: the parse that reads the part then
    refuses it with lxml's reason.
    """
    parser = etree.XMLPullParser(
        events=("start",), resolve_entities=False, no_network=True, load_dtd=False, huge_tree=True
    )
    try:
        for start in range(0, len(data), 2048):
            parser.feed(data[start : start + 2048])
            for _event, element in parser.read_events():
                return entities_of(element)
        parser.close()  # a short part's start tag waits in the parser until it ends
    except etree.XMLSyntaxError:
        pass  # an error after the start tag leaves its event queued, and one before leaves none
    for _event, element in parser.read_events():
        return entities_of(element)
    return ()


def refusal(data: bytes | None, names: tuple[str, ...]) -> EntityDeclared:
    """The :class:`EntityDeclared` for `data`, whose DTD declares `names`: positioned at its DOCTYPE where it finds one."""
    index = data.find(_DOCTYPE) if data else -1
    if index < 0:
        return EntityDeclared(names)
    line_start = data.rfind(b"\n", 0, index) + 1  # type: ignore[union-attr]
    return EntityDeclared(names, data.count(b"\n", 0, index) + 1, index - line_start + 1)  # type: ignore[union-attr]


def refuse(node: Any, data: bytes | None = None) -> Any:
    """`node`, a tree lxml has parsed from `data`, unless its DTD declares an entity.

    For a parse that builds the whole tree before anything reads it: the check costs one look at the document's DTD.

    Raises:
        EntityDeclared: it does, an ``XMLSyntaxError``, so that a caller's refusal of XML not well formed takes it.
    """
    names = entities_of(node)
    if names:
        raise refusal(data, names)
    return node
