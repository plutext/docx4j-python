"""An ``mc:AlternateContent`` in run properties, resolved on load as Word reads it (CR-042; docx4j CR-091; WD REQ-302).

Word writes one inside ``w:rPr`` on every run holding an emoji (the run's ``w:rFonts`` twice, in a ``Choice`` requiring
``w16se`` and in a ``Fallback``), and reads one in any run properties, for any property: the branch REQ-302 selects,
the first ``mc:Choice`` whose namespaces it understands, else the ``mc:Fallback``, as if the element were replaced,
where it stands, by that branch's children (the Word bridge's sets symex1 to symex4, the portfolio's ``mcvanish1``,
core-ts's check 86 and docx4j's round ``reparts-w1``). The model has no slot for the element there, so without this the
fork's parse skips it: every reader went without the branch's properties, ``strict=True`` refused the document, and an
edited save raised ``SaveLossError``.

**The pass** is an XML-to-XML one on a part's bytes, **before** the fork's parse (CR-042 section 4.1, Q1 (a)), behind a
byte gate (:func:`gate`). lxml parses the bytes, and each ``mc:AlternateContent`` whose nearest ancestor outside the
``mc`` elements is a ``w:rPr`` (a run's, a paragraph mark's, a style's, the defaults', a numbering level's, a tracked
change's original's, math's) is replaced in place by the children of the branch :func:`~docx4j_py.openpackaging.mce.choose_branch`
selects over the understood set, so that REQ-302 has one implementation. **Innermost first**: an element nested in a
branch is decided where it was written, its ``Requires`` prefixes in the scope of the outer element's declarations, which
moving it out would lose (core-ts CR-034 section 2.2), and the result is check 86's level-by-level reading. One that
selects nothing gives nothing (REQ-305, check 86's N5), silently.

**Each ``w:rPr`` that held one is then read as one** (section 4.2, Q4 and Q6): each child it now holds more than once,
plainly and from a branch or twice in a branch, applied in order to one object, the later winning, a ``w:rFonts``,
``w:sz`` or ``w:u`` merged attribute by attribute (REQ-322's rule,
:func:`~docx4j_py.openpackaging.repeated.read_as_one_in_all`). That is symex4's "the later in document order wins", in
every part and in the two tracked-original forms, where the original's own items outside the element are merged too
(``reparts-w1`` T1 and T3; a departure from docx4j, which leaves them, CR-042 section 4.7).

**What a load says** (Q3 (a)): nothing. Each element resolved is a :class:`ResolvedInRunProperties` on
``part.resolved_alternate_content``; nothing goes on ``part.skipped``, so ``strict=True`` loads. A ``w:rPr`` the merge
changes is CR-039's case and is reported as it reports one: a ``part.read_as_word`` with the count, and a value replaced
listed as :class:`~docx4j_py.openpackaging.breaks.TakenAsWord`.

The element is resolved wherever its ``w:rPr`` stands, in a branch of a content-level ``mc:AlternateContent`` too, which
CR-012's rules keep whole by mode. An element in ``w:pPr``, ``w:tblPr``, ``w:trPr``, ``w:tcPr`` or ``w:sectPr`` is not
measured and stays the fork's to skip and report (section 4.6).

This module imports no model class (``tests/openpackaging/test_threads_and_import.py``).
"""

from __future__ import annotations

import re
from typing import Any

from docx4j_xsdata.formats.dataclass.parsers.skipped import SkippedNode
from lxml import etree

from docx4j_py.openpackaging import breaks, repeated
from docx4j_py.openpackaging.mce import choose_branch

__all__ = ["RUN_PROPERTIES", "ResolvedInRunProperties", "gate", "resolve", "resolve_bytes"]

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_RPR = f"{{{_W}}}rPr"
_AC = f"{{{_MC}}}AlternateContent"
_CHOICE = f"{{{_MC}}}Choice"
_FALLBACK = f"{{{_MC}}}Fallback"
_MC_WRAPPERS = frozenset({_AC, _CHOICE, _FALLBACK})

#: A record's ``level``: the element stood in run properties, not in content (CR-012's ``block``, ``row``, ``cell``).
RUN_PROPERTIES = "run-properties"

#: The substring a part must hold for the gate to look further.
_MARKER = b"AlternateContent"
#: The start tag of an ``mc:AlternateContent``, under any prefix.
_START = re.compile(rb"<(?:[\w.-]+:)?AlternateContent[\s/>]")
#: What may stand between an element's start tag and the element: whitespace and empty elements.
_SPACE = b" \t\r\n"


def gate(data: bytes) -> bool:
    """Whether `data` may hold an ``mc:AlternateContent`` in run properties: the pass runs where this is true.

    A substring test, then, for each of the element's start tags, a look back at what stands before it: over
    whitespace, empty elements, comments and processing instructions to the tag that opens or ends the element before.
    Its parent is a ``w:rPr``, or may be, unless that tag is plainly something else's: the start tag of a parent with
    another name (a drawing's ``w:r``), or the end of a sibling ``w:rPr`` (a drawing run's own run properties).
    Anything this can't read so cheaply --- text, a ``>`` in an attribute's value, an end tag of another name ---
    answers yes, which costs a pass that changes nothing; a no is given only where the parent is plainly not a
    ``w:rPr``, since the pass not run leaves an element to the fork to skip. CR-042 section 4.1's narrowed gate: a part
    whose elements are all a drawing's pays the substring test and a look back at each, not a parse.
    """
    at = data.find(_MARKER)
    while at >= 0:
        # a start tag's name, under any prefix; an end tag, or the word in text or a value, passes by
        lt = data.rfind(b"<", max(0, at - 64), at)
        if lt >= 0 and _START.match(data, lt) is not None and _may_hold(data, lt):
            return True
        at = data.find(_MARKER, at + len(_MARKER))
    return False


def _may_hold(data: bytes, at: int) -> bool:
    """Whether the element whose start tag begins at `at` may stand in a ``w:rPr``, read back from `at`."""
    end = at
    while True:
        # what stands before must be whitespace up to a tag's end
        stop = end
        while stop > 0 and data[stop - 1] in _SPACE:
            stop -= 1
        if stop == 0 or data[stop - 1] != 0x3E:  # '>': text, or the start of the part
            return True
        if data.endswith((b"-->", b"?>"), 0, stop):
            # a comment or a processing instruction: no sibling, so look further back (a comment holds no "--")
            start = data.rfind(b"<!--" if data[stop - 2] == 0x2D else b"<?", 0, stop)
            if start < 0:
                return True
            end = start
            continue
        start = data.rfind(b"<", 0, stop)
        if start < 0:
            return True
        tag = data[start:stop]
        if tag.startswith((b"<!", b"<?")) or b">" in tag[:-1]:
            return True  # a comment, a processing instruction, or a '>' in an attribute value: not read here
        if tag.endswith(b"/>"):
            end = start  # an empty sibling: look further back
            continue
        name = _local(tag[2:] if tag.startswith(b"</") else tag[1:])
        if tag.startswith(b"</"):
            # a sibling with content ends here: a w:rPr is never a run property's sibling (rPrChange's own ends in it)
            return name != b"rPr"
        return name == b"rPr"


def _local(rest: bytes) -> bytes:
    """The local name at the start of a tag's text, after its ``<`` or ``</``."""
    name = re.match(rb"[\w.:-]+", rest)
    if name is None:
        return b""
    return name.group().rpartition(b":")[2]


def _container(element: etree._Element) -> etree._Element | None:
    """The nearest ancestor of `element` that isn't ``mc:AlternateContent``, ``mc:Choice`` or ``mc:Fallback``."""
    node = element.getparent()
    while node is not None and node.tag in _MC_WRAPPERS:
        node = node.getparent()
    return node


def resolve(
    root: etree._Element, dropped: list[SkippedNode] | None = None, known: frozenset[str] | None = None
) -> tuple[list[ResolvedInRunProperties], int]:
    """Each ``mc:AlternateContent`` in run properties under `root` replaced by its branch, in place, and the
    ``w:rPr`` that held one read as one.

    Args:
        root: the part's root element.
        dropped: given a list, receives a :class:`~docx4j_py.openpackaging.breaks.TakenAsWord` for each value the
            merge replaced with another, as CR-039 lists one.
        known: the namespace URIs understood; docx4j's published understood set by default (WD REQ-306).

    Returns:
        ``(records, merged)``: a record of each element that stood directly in a ``w:rPr``, in document order (one
        nested in it is part of its record), and how many children the merge read as one.
    """
    if known is None:
        from docx4j_py.child import understood_namespaces

        known = understood_namespaces()
    found = [ac for ac in root.iter(_AC) if (holder := _container(ac)) is not None and holder.tag == _RPR]
    if not found:
        return [], 0
    records: dict[etree._Element, ResolvedInRunProperties] = {}
    holders: dict[etree._Element, None] = {}
    indexes: dict[etree._Element, dict[etree._Element, int]] = {}
    for ac in found:
        holder = ac.getparent()
        if holder is not None and holder.tag == _RPR:
            # recorded as read, before any element nested in it is resolved
            branch = choose_branch(ac, known)
            position = None if branch is None else _branches(ac).index(branch)
            records[ac] = ResolvedInRunProperties(
                etree.tostring(ac, with_tail=False), position, "w:rPr", _address(holder, indexes), _index(holder, ac)
            )
            holders[holder] = None
    for ac in reversed(found):  # innermost first: each decided where it was written
        promoted = _replace(ac, choose_branch(ac, known))
        record = records.get(ac)
        if record is not None:
            record.promoted = promoted
    merged = sum(repeated.read_as_one_in_all(holder, dropped) for holder in holders)
    return list(records.values()), merged


def _branches(ac: etree._Element) -> list[etree._Element]:
    """`ac`'s branches, its Choices and then its first Fallback, as the record's typed element orders them."""
    choices = [child for child in ac if child.tag == _CHOICE]
    fallback = next((child for child in ac if child.tag == _FALLBACK), None)
    return [*choices, *([fallback] if fallback is not None else [])]


def _replace(ac: etree._Element, branch: etree._Element | None) -> int:
    """`ac` replaced in its parent by `branch`'s child elements, its tail kept: how many it put there."""
    parent = ac.getparent()
    if parent is None:  # pragma: no cover - a root is never in run properties
        return 0
    index = parent.index(ac)
    children = [child for child in branch if isinstance(child.tag, str)] if branch is not None else []
    for offset, child in enumerate(children):
        child.tail = None
        parent.insert(index + offset, child)
    tail = ac.tail
    parent.remove(ac)
    if tail:
        at = index + len(children)
        previous = parent[at - 1] if at > 0 else None
        if previous is not None:
            previous.tail = (previous.tail or "") + tail
        else:
            parent.text = (parent.text or "") + tail
    return len(children)


def _index(holder: etree._Element, ac: etree._Element) -> int:
    """`ac`'s index among `holder`'s child elements."""
    return next(index for index, child in enumerate(holder.iterchildren(etree.Element)) if child is ac)


def _address(holder: etree._Element, indexes: dict[etree._Element, dict[etree._Element, int]]) -> str:
    """The ``w:rPr``'s address from the part's root: a content element by its index among its parent's content, a
    property element (``w:rPr``, ``w:pPr``, ``w:rPrChange``, ``w:rPrDefault``...) by its name alone.

    `indexes` keeps each parent's content indexes once counted, so that a part with an element on every hundredth of
    five thousand paragraphs counts the body once, not once a record (CR-042 Phase A's measurement).
    """
    from docx4j_py.openpackaging.mc_load_mode import _PROPERTIES, _prefixed

    steps: list[str] = []
    node: etree._Element | None = holder
    while node is not None:
        parent = node.getparent()
        name = _prefixed(node.tag)
        if parent is None or node.tag in _PROPERTIES or node.tag in _PROPERTY_HOLDERS:
            steps.append(name)
        else:
            counted = indexes.get(parent)
            if counted is None:
                counted = indexes[parent] = _content_indexes(parent)
            steps.append(f"{name}[{counted.get(node, -1)}]")
        node = parent
    return "/".join(reversed(steps))


def _content_indexes(parent: etree._Element) -> dict[etree._Element, int]:
    """Each content child of `parent` by its index among them, property elements left out (CR-012's address)."""
    from docx4j_py.openpackaging.mc_load_mode import _PROPERTIES

    out: dict[etree._Element, int] = {}
    for child in parent.iterchildren(etree.Element):
        if child.tag not in _PROPERTIES:
            out[child] = len(out)
    return out


#: Elements that hold run properties without being content: named alone in an address.
_PROPERTY_HOLDERS = frozenset(
    f"{{{_W}}}{local}" for local in ("rPrChange", "rPrDefault", "docDefaults", "pPrChange", "pPrDefault")
)


def resolve_bytes(
    data: bytes, dropped: list[SkippedNode] | None = None
) -> tuple[bytes, list[ResolvedInRunProperties], int]:
    """A part's bytes with each ``mc:AlternateContent`` in run properties resolved, as :func:`resolve` does.

    Returns:
        ``(bytes, records, merged)``: `data` itself where the gate or the pass found nothing, else the rewritten part
        (:func:`~docx4j_py.openpackaging.breaks.write`); a record of each element resolved; the merge's count.

    Raises:
        etree.XMLSyntaxError: `data` isn't well formed.
    """
    if not gate(data):
        return data, [], 0
    root = breaks.parse(data)
    records, merged = resolve(root, dropped)
    if not records:
        return data, [], 0
    return breaks.write(root), records, merged


class ResolvedInRunProperties:
    """An ``mc:AlternateContent`` a load resolved in run properties (CR-042): on ``part.resolved_alternate_content``.

    The same attributes as CR-012's :class:`~docx4j_py.openpackaging.mc_load_mode.ResolvedAlternateContent`, beside
    which it stands on that list, so that a reader of the list reads both. The typed element is parsed from the bytes
    kept when it is first asked for, since Word's output carries one on every emoji run and a load reads none.

    Attributes:
        container_name: ``"w:rPr"``.
        level: :data:`RUN_PROPERTIES`, ``"run-properties"``.
        address: the ``w:rPr``'s address from the part's root, each content element with its index among its parent's
            content, each property element by its name alone
            (``"w:document/w:body[0]/w:p[3]/w:r[1]/w:rPr"``, ``"w:styles/w:style[4]/w:rPr"``).
        index: the element's index among the ``w:rPr``'s child elements as read.
        promoted: how many elements its branch put in its place (0 where it selected nothing).
    """

    __slots__ = ("_branch_index", "_parsed", "address", "container_name", "index", "level", "promoted", "xml")

    def __init__(self, xml: bytes, branch_index: int | None, container_name: str, address: str, index: int) -> None:
        """A record of the element `xml`, its branch the `branch_index`-th (choices then the fallback), or None."""
        self.xml = xml
        self._branch_index = branch_index
        self.container_name = container_name
        self.level = RUN_PROPERTIES
        self.address = address
        self.index = index
        self.promoted = 0
        self._parsed: Any = None

    @property
    def element(self) -> Any:
        """The element taken out, whole, every branch: a typed ``docx4j_py.mce.AlternateContent`` parsed on its own."""
        if self._parsed is None:
            from docx4j_py.mce import AlternateContent
            from docx4j_py.runtime import parser

            self._parsed = parser(lenient=True, skipped_report=False).from_bytes(self.xml, AlternateContent)
        return self._parsed

    @property
    def branch(self) -> Any:
        """The branch of :attr:`element` whose children took its place, or None where it selected nothing."""
        if self._branch_index is None:
            return None
        element = self.element
        branches = [*element.choice, *([element.fallback] if element.fallback is not None else [])]
        return branches[self._branch_index]

    def __repr__(self) -> str:
        """``mc:AlternateContent at w:document/w:body[0]/w:p[1]/w:r[0]/w:rPr index 0: Choice Requires="w16se", 1 promoted``."""
        if self._branch_index is None:
            which = "none (removed)"
        else:
            root = etree.fromstring(self.xml)
            branch = _branches(root)[self._branch_index]
            which = f'Choice Requires="{branch.get("Requires")}"' if branch.tag == _CHOICE else "Fallback"
        return f"mc:AlternateContent at {self.address} index {self.index}: {which}, {self.promoted} promoted"
