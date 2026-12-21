"""A main part's root, and a child given more than once, read as Word reads them (CR-039).

Word 365 opens a ``word/document.xml`` whose root isn't ``w:document`` more often than
a parse does, with no one rule for it. Measured through the Word bridge on
16.0.20326.20232 (CR-039 sections 2 and 8.5), and read here as WD REQ-317 to REQ-320 say:

* ``mc:AlternateContent``: the branch Word takes
  (:func:`~docx4j_py.openpackaging.mc_load_mode.branch_taken`). A ``w:document`` it
  holds becomes the root, and two are joined as two ``w:body`` are. Nothing selected
  is an empty document. What else it holds is read by the rows below, as it would be
  at the root.
* The roots Word refuses (REQ-318): ``w:footnotes``, ``w:endnotes``, ``w:tc``, ``w:txbxContent``,
  Word 2003's ``wordDocument``, Flat OPC's ``pkg:package``; an unknown ``w:`` root holding a
  ``w:document`` or, directly, a ``w:r`` or a run-level ``w:sdt``; a ``w:sdtContent`` holding
  a ``w:tr`` or a row-level ``w:sdt``; a root in no namespace, or one neither understood nor
  in its ``mc:Ignorable``, holding a ``w:document`` or a ``w:p``. :class:`RootRefused`, so
  the part is refused as one that isn't well formed is (CR-031).
* The roots Word reads (REQ-319): a ``w:body``, a ``w:p``, a ``w:sdtContent``, a block
  ``w:sdt``, and an unknown ``w:`` root holding ``w:p``, ``w:tbl``, a block ``w:sdt``, an
  ``mc:AlternateContent`` or a further unknown element, wrapped so that CR-037's pass takes
  its tags off, an ``mc:AlternateContent`` then read where it stands as every block-level
  one is. A ``w:sectPr`` directly in it has no effect, a ``w:body`` in it is the body, and
  empty it is an empty document. A ``w:sdt``'s level is what its ``w:sdtContent`` holds
  directly: a ``w:r`` makes it run-level, a ``w:tr`` row-level, a ``w:tc`` cell-level, and
  anything else block-level (``rq-*``, WD 0.103).
* Any other root yields nothing (REQ-320): a ``w:document`` with no body, what the root
  held in ``part.skipped``, and :class:`UnexpectedRoot` to say so. A header's words in
  a footnote's separator aren't a reading to copy.

Only the main part is measured, so only it asks (``XmlPart.reads_root``). Eight other parts read an
``mc:AlternateContent`` root (:func:`read_part_root`, REQ-317), the part's own root in the branch Word takes.

**A child given more than once** (REQ-322). The fork keeps the first and reports the
rest, so the skipped report triggers :func:`repair`, inside
:func:`~docx4j_py.openpackaging.read_through.repair_bytes`'s one repair and one reparse.
``w:body``, and ``w:sdtContent`` in a control at any level, are joined in order; a ``w:body`` in a
``w:body`` gives way to what it holds. Word applies each copy of ``w:pPr``, ``w:rPr``,
``w:sectPr``, ``w:tblPr``, ``w:tcPr``, ``w:trPr`` and ``w:sdtPr``, and within them of ``w:ind``, ``w:spacing``,
``w:rFonts``, ``w:pgSz``, ``w:pgMar``, ``w:cols``, ``w:numPr``, ``w:jc``, ``w:sz`` and ``w:u``, in order to one object: what a copy
states wins, for attributes and child elements alike, and what it doesn't state stays
(``sm-*``, 40 files), whether the copies are siblings in one parent or in two copies of it (``op-*``), so
``w:orient`` outlives a later ``w:pgSz`` that leaves it out, and
joined bodies' final sections are read the same way. Of ``w:b`` and ``w:vanish`` the last
element decides, since an on/off element with no ``w:val`` states on (``sm-81``). A later
copy's ``w:headerReference`` or ``w:footerReference`` is ignored, whatever its ``w:type``, the first
copy's standing, and a first copy with none leaves none (``sm-41``, ``sm-42``, ``ft-*``). Any other child two copies
both state is the later's, whole, ``w:tblW`` among them (``sm-61`` fits neither reading). Of ``w:tabs`` the tab
stops are joined, a later one at a position an earlier states taking its place, in position order. Given twice in
one parent, ``w:tcW``, ``w:shd``, ``w:color``, ``w:pStyle`` and ``w:rStyle`` are the later copy, whole, and
``w:shd`` and ``w:color`` are across two copies too (``ur-*``, CR-039 section 9.13). Nothing else is measured, so a
second ``w:txbxContent`` or ``w:tblGrid``, which Word's save builds again from the content, stays as it was, the
first kept and the rest listed. In any other part (a style, the defaults, a header, a note, a numbering level), the
children of each ``w:pPr`` and ``w:rPr`` are read the same way, and nothing else (CR-042 Q7, docx4j's round
``reparts-w1``); a ``w:rPr`` that held an ``mc:AlternateContent`` in run properties is read as one whatever its children
are (:func:`read_as_one_in_all`, CR-042 section 4.2).

**The report** is core-ts CR-028 section 3.3's. A part read as Word reads it has lost
nothing, so it gets one :class:`ReadAsWord` with a count. What goes goes in
``part.skipped`` beside it, a value replaced, a later header reference or a branch not
taken, so ``strict=True`` refuses those and a part that only joined loads.
``part.read_as_word`` is a proposal for core-ts's D8.
"""

from __future__ import annotations

import dataclasses
from collections.abc import Iterable
from typing import Any, ClassVar

from docx4j_xsdata.formats.dataclass.parsers.skipped import SkippedNode
from lxml import etree

from docx4j_py.el_index import WML_ELEMENTS
from docx4j_py.openpackaging import breaks
from docx4j_py.openpackaging.mc_load_mode import branch_taken, required_namespaces

__all__ = ["ReadAsWord", "RootRefused", "UnexpectedRoot", "read_part_root", "read_root", "repair", "triggers", "with_root"]

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"


def _w(local: str) -> str:
    return f"{{{_W}}}{local}"


_DOCUMENT = _w("document")
_BODY = _w("body")
_SECT_PR = _w("sectPr")
_P = _w("p")
_R = _w("r")
_TBL = _w("tbl")
_TC = _w("tc")
_TR = _w("tr")
_SDT = _w("sdt")
_SDT_CONTENT = _w("sdtContent")
_PPR = _w("pPr")
_RPR = _w("rPr")
_TBL_PR = _w("tblPr")
_TC_PR = _w("tcPr")
_TR_PR = _w("trPr")
_SDT_PR = _w("sdtPr")
_TABS = _w("tabs")
_TAB = _w("tab")
_JC = _w("jc")
_ALTERNATE_CONTENT = f"{{{_MC}}}AlternateContent"
_IGNORABLE = f"{{{_MC}}}Ignorable"

#: What an unknown ``w:`` root reads through to, with a further unknown element (REQ-319; ``rq-10``).
_READ_IN_AN_UNKNOWN_ROOT = frozenset({_P, _TBL, _SDT, _ALTERNATE_CONTENT})
#: Who may hold which child more than once, and have it read as one (REQ-322's table).
_READ_AS_ONE: dict[str, frozenset[str]] = {
    _BODY: frozenset({_SECT_PR}),
    _P: frozenset({_PPR}),
    _R: frozenset({_RPR}),
    _TBL: frozenset({_TBL_PR}),
    _TC: frozenset({_TC_PR}),
    _TR: frozenset({_TR_PR}),
    _SDT: frozenset({_SDT_PR}),
    _PPR: frozenset({_JC, _w("ind"), _w("spacing"), _w("numPr"), _RPR, _SECT_PR, _TABS, _w("shd"), _w("pStyle")}),
    _RPR: frozenset({_w("b"), _w("sz"), _w("vanish"), _w("rFonts"), _w("color"), _w("u"), _w("rStyle")}),
    _SECT_PR: frozenset({_w("pgSz"), _w("pgMar"), _w("cols")}),
    _TBL_PR: frozenset({_JC}),
    _TC_PR: frozenset({_w("tcW")}),
}
#: Of those, wherever they stand, each applied to one object. ``w:b`` and ``w:vanish`` aren't: the last element decides.
#: Nor are ``w:tcW``, ``w:shd``, ``w:color``, ``w:pStyle`` and ``w:rStyle``: the later copy stands whole (``ur-*``).
_APPLIED = frozenset(
    {
        _PPR, _RPR, _SECT_PR, _TBL_PR, _TC_PR, _TR_PR, _SDT_PR, _JC,
        *(_w(local) for local in ("ind", "spacing", "rFonts", "pgSz", "pgMar", "cols", "numPr", "sz", "u")),
    }
)
#: Joined, a later item at a position an earlier states taking its place (``ur-20``, ``ur-25``).
_JOINED = frozenset({_TABS})
#: A later copy of a ``w:sectPr`` states none of these (``sm-41``, ``sm-42``, ``ft-*``).
_REFERENCES = frozenset({_w("headerReference"), _w("footerReference")})
#: The children REQ-322 reads, the ones the skipped report triggers on.
_MEASURED = frozenset({_BODY, _SDT_CONTENT}).union(*_READ_AS_ONE.values())

#: Refused by name (``or-12``, ``or-13``, ``or-15``, ``mr-31``, ``rw-30``, ``rw-31``, ``rq-31``). What a root holds is
#: the other rows.
_REFUSED = frozenset(
    {
        _w("footnotes"),
        _w("endnotes"),
        _TC,
        _w("txbxContent"),
        "{http://schemas.microsoft.com/office/word/2003/wordml}wordDocument",
        "{http://schemas.microsoft.com/office/2006/xmlPackage}package",
    }
)


class RootRefused(ValueError):
    """A root Word refuses to open. ``XmlPart`` turns it into the part's ``Docx4JException``."""


@dataclasses.dataclass(frozen=True, slots=True)
class ReadAsWord:
    """A part read as Word reads it, though it isn't as written: ``part.read_as_word``, one per part.

    Attributes:
        part_name: the part, ``/word/document.xml``.
        root: the root as written, where it wasn't ``w:document``.
        children: the repeated children read as one.
        nothing_selected: the namespaces an ``mc:AlternateContent`` root required, as URIs,
            where it selected nothing (REQ-305), which the text model raises as
            ``mce.nothing_selected``.
    """

    code: ClassVar[str] = "part.read_as_word"

    part_name: str
    root: str | None
    children: int
    nothing_selected: str | None = None

    @property
    def message(self) -> str:
        """``/word/document.xml: root mc:AlternateContent, 1 repeated children; read as Word reads them``."""
        said = [f"root {self.root}"] if self.root else []
        said += [f"{self.children} repeated children"] if self.children else []
        return f"{self.part_name}: {', '.join(said)}; read as Word reads them"

    def to_dict(self) -> dict[str, Any]:
        """The JSON-ready view, for the MCP server: ``code``, the three fields and ``message``."""
        return {
            "code": self.code,
            "part_name": self.part_name,
            "root": self.root,
            "children": self.children,
            "nothing_selected": self.nothing_selected,
            "message": self.message,
        }


@dataclasses.dataclass(frozen=True, slots=True)
class UnexpectedRoot:
    """A part whose root isn't one it can read, left as it is: ``part.unexpected_root``, one per part.

    Attributes:
        part_name: the part, ``/word/document.xml``.
        root: the root, or what Word's branch of an ``mc:AlternateContent`` root held.
    """

    code: ClassVar[str] = "part.unexpected_root"

    part_name: str
    root: str

    @property
    def message(self) -> str:
        """``/word/document.xml: root w:hdr, not w:document; what it holds isn't read``."""
        return f"{self.part_name}: root {self.root}, not w:document; what it holds isn't read"

    def to_dict(self) -> dict[str, Any]:
        """The JSON-ready view, for the MCP server: ``code``, the two fields and ``message``."""
        return {"code": self.code, "part_name": self.part_name, "root": self.root, "message": self.message}


def _name(tag: str) -> str:
    """`tag` as a reader knows it: ``w:hdr``, ``mc:AlternateContent``, ``foo``, else its Clark name."""
    if tag.startswith(f"{{{_W}}}"):
        return f"w:{etree.QName(tag).localname}"
    if tag.startswith(f"{{{_MC}}}"):
        return f"mc:{etree.QName(tag).localname}"
    return tag


def _elements(parent: etree._Element) -> list[etree._Element]:
    """`parent`'s child elements, without its comments and processing instructions."""
    return list(parent.iterchildren(etree.Element))


def _drop(parent: etree._Element, element: etree._Element, dropped: list[SkippedNode] | None) -> None:
    """`element` taken out of `parent`, and listed: it went whole."""
    if dropped is not None:
        dropped.append(breaks.skipped_node(element))
    parent.remove(element)


def _same(one: etree._Element, other: etree._Element) -> bool:
    """Whether a copy says what `one` says, so that replacing it loses nothing."""
    return etree.tostring(one, method="c14n") == etree.tostring(other, method="c14n")


def _apply(first: etree._Element, later: etree._Element, dropped: list[SkippedNode] | None) -> None:
    """`later` applied to `first`: what it states wins and what it doesn't stays, attributes and children alike."""
    if dropped is not None and any(first.get(name, value) != value for name, value in later.attrib.items()):
        dropped.append(breaks.skipped_node(first))
    first.attrib.update(later.attrib)
    for child in _elements(later):
        if later.tag == _SECT_PR and child.tag in _REFERENCES:
            _drop(later, child, dropped)
        else:
            _state(first, child, dropped)


def _state(holder: etree._Element, child: etree._Element, dropped: list[SkippedNode] | None) -> None:
    """`child`, from a later copy, stated in `holder`: new, applied to what stands, or in its place."""
    earlier = holder.find(child.tag)
    if earlier is not None and child.tag in _APPLIED:
        _apply(earlier, child, dropped)
        return
    if earlier is not None and child.tag in _JOINED:
        _join_tabs(earlier, child, dropped)
        return
    if earlier is None:
        holder.append(child)
        return
    # in the earlier's place, which keeps a list such as ``w:sdtPr``'s in its order (``ur-13``)
    if dropped is not None and not _same(earlier, child):
        dropped.append(breaks.skipped_node(earlier))
    holder.replace(earlier, child)


def _join_tabs(first: etree._Element, later: etree._Element, dropped: list[SkippedNode] | None) -> None:
    """`later`'s tab stops joined to `first`'s, in position order: one at a position `first` states takes its place."""
    stops: dict[str, etree._Element] = {}
    for tab in [*first.findall(_TAB), *later.findall(_TAB)]:
        position = tab.get(f"{{{_W}}}pos", "")
        if position in stops and dropped is not None and not _same(stops[position], tab):
            dropped.append(breaks.skipped_node(stops[position], as_word=False))  # one position twice: unmeasured
        stops[position] = tab
    for tab in first.findall(_TAB):
        first.remove(tab)

    def place(position: str) -> tuple[int, int | str]:
        try:
            return (0, int(position))
        except ValueError:
            return (1, position)

    for position in sorted(stops, key=place):
        first.append(stops[position])

def _read_as_one_in(parent: etree._Element, dropped: list[SkippedNode] | None) -> int:
    """Each child of `parent` REQ-322 reads as one, its copies applied in order, their own first: how many."""
    tags = _READ_AS_ONE[parent.tag]
    seen: set[str] = set()
    read_as_one = 0
    for child in _elements(parent):
        if child.tag not in tags:
            continue
        if child.tag in _READ_AS_ONE:
            read_as_one += _read_as_one_in(child, dropped)
        if child.tag in seen:
            parent.remove(child)
            _state(parent, child, dropped)
            read_as_one += 1
        seen.add(child.tag)
    return read_as_one


def read_as_one_in_all(parent: etree._Element, dropped: list[SkippedNode] | None) -> int:
    """Each child of `parent` given more than once read as one, whatever its name: how many (CR-042 section 4.2).

    For a ``w:rPr`` that held an ``mc:AlternateContent``: a property given both plainly and in the branch Word reads,
    or twice in the branch, is applied in order to one object, as REQ-322 reads a measured child: the later wins, and
    a ``w:rFonts``, ``w:sz`` or ``w:u`` is merged attribute by attribute (symex4, check 86, ``reparts-w1``). Not only
    the children of REQ-322's table: symex4's rule is the later in document order, for any property (CR-042 section 3),
    which is docx4j's too. A value replaced is listed as :func:`_state` lists one.
    """
    seen: set[str] = set()
    read_as_one = 0
    for child in _elements(parent):
        if child.tag in seen:
            parent.remove(child)
            _state(parent, child, dropped)
            read_as_one += 1
        seen.add(child.tag)
    return read_as_one


def _flatten(body: etree._Element) -> int:
    """Each ``w:body`` in `body`, at any depth, given way to what it holds, in place: how many (``nd-20`` to ``nd-24``)."""
    flattened = 0
    while (inner := body.find(_BODY)) is not None:
        index = body.index(inner)
        body[index : index + 1] = _elements(inner)
        flattened += 1
    return flattened


def _join_bodies(document: etree._Element, dropped: list[SkippedNode] | None) -> int:
    """Each ``w:body`` of `document` joined to its first, their final sections read as one, at the end: how many read as one."""
    bodies = document.findall(_BODY)
    if not bodies:
        return 0
    first, *later = bodies
    for body in later:
        first.extend(_elements(body))
        document.remove(body)
    read_as_one = len(later) + _flatten(first) + _read_as_one_in(first, dropped)
    section = first.find(_SECT_PR)
    if section is not None:
        first.append(section)
    return read_as_one


def _join_contents(sdt: etree._Element) -> int:
    """Each ``w:sdtContent`` of `sdt` joined to its first: how many joined."""
    first, *later = sdt.findall(_SDT_CONTENT) or [None]
    for content in later:
        first.extend(_elements(content))
        sdt.remove(content)
    return len(later)


def _join_documents(documents: list[etree._Element], dropped: list[SkippedNode]) -> tuple[etree._Element, int]:
    """`documents` as the first, every ``w:body`` joined: it, and how many read as one."""
    first, *later = documents
    for document in later:
        for child in _elements(document):
            if child.tag == _BODY:
                first.append(child)
            else:
                # Word keeps a later document's w:background (c79-21): not a reading to call Word's
                dropped.append(breaks.skipped_node(child, as_word=False))
    return first, _join_bodies(first, dropped)


def _empty_document() -> etree._Element:
    """Word's reading of a root with nothing selected (``rw-24``) and of an empty unknown root (``mr-16``)."""
    document = etree.Element(_DOCUMENT, nsmap={"w": _W})
    etree.SubElement(document, _BODY)
    return document


def _taken(root: etree._Element, dropped: list[SkippedNode], required: list[str]) -> tuple[etree._Element, int]:
    """What `root` comes to once an ``mc:AlternateContent`` is read: the element, and how many read as one.

    `required` gets the namespaces of one that selects nothing (REQ-305).
    """
    if root.tag != _ALTERNATE_CONTENT:
        return root, 0
    branch = branch_taken(root)
    dropped.extend(breaks.skipped_node(child) for child in _elements(root) if child is not branch)
    if branch is None and _elements(root):
        required.append(required_namespaces(root))
    held = [] if branch is None else _elements(branch)
    if not held:
        return _empty_document(), 0
    documents = [child for child in held if child.tag == _DOCUMENT]
    if documents:
        return _join_documents(documents, dropped)
    dropped.extend(breaks.skipped_node(child, as_word=False) for child in held[1:])  # no Word file
    return _taken(held[0], dropped, required)


def _wrapped(element: etree._Element) -> etree._Element:
    """A bare ``w:body`` in a ``w:document``, any other element in a ``w:body`` too."""
    document = etree.Element(_DOCUMENT, nsmap=element.nsmap)
    (document if element.tag == _BODY else etree.SubElement(document, _BODY)).append(element)
    return document


def _level(sdt: etree._Element) -> str:
    """A ``w:sdt``'s level, by what its ``w:sdtContent`` holds directly: ``run``, ``row``, ``cell`` or ``block``."""
    content = sdt.find(_SDT_CONTENT)
    if content is not None:
        for tag, level in ((_R, "run"), (_TR, "row"), (_TC, "cell")):
            if content.find(tag) is not None:
                return level
    return "block"


def _read_through(element: etree._Element, dropped: list[SkippedNode]) -> tuple[etree._Element | None, int]:
    """`element` as the ``w:document`` Word reads it as (REQ-319), or None, and how many read as one."""
    if element.tag in (_BODY, _P) or (element.tag == _SDT and _level(element) == "block"):
        return _wrapped(element), 0
    if element.tag == _SDT_CONTENT:
        element.tag = _BODY
        return _wrapped(element), 0
    if not _unknown(element.tag):
        return None, 0
    held = _elements(element)
    if not held:
        return _empty_document(), 0
    if any(child.tag == _BODY for child in held):
        document = etree.Element(_DOCUMENT, nsmap=element.nsmap)
        for child in held:
            if child.tag == _BODY:
                document.append(child)
            else:
                dropped.append(breaks.skipped_node(child, as_word=False))  # beside the body: unmeasured
        return document, _join_bodies(document, dropped)
    if not any(child.tag in _READ_IN_AN_UNKNOWN_ROOT or _unknown(child.tag) for child in held):
        return None, 0
    for section in element.findall(_SECT_PR):
        _drop(element, section, dropped)
    return _wrapped(element), 0


def _written(element: etree._Element) -> bytes:
    """`element` as a part's bytes, whatever it stood in, with the declarations it inherited."""
    element.tail = None
    return breaks.write(element)


def read_root(data: bytes, part_name: str) -> tuple[bytes, Any, list[SkippedNode]]:
    """A main part's bytes as Word reads its root, and what to say of that.

    Args:
        data: the part's bytes.
        part_name: the part, for the warning.

    Returns:
        ``(bytes, warning, dropped)``: `data` itself where the root is
        ``w:document``; a :class:`ReadAsWord`, an :class:`UnexpectedRoot` or None;
        and a ``SkippedNode`` for what went whole.

    Raises:
        RootRefused: a root Word refuses.
        etree.XMLSyntaxError: `data` isn't well formed.
    """
    root = breaks.parse(data)
    if root.tag == _DOCUMENT:
        return data, None, []
    dropped: list[SkippedNode] = []
    written = _name(root.tag)
    required: list[str] = []
    element, read_as_one = _taken(root, dropped, required)
    if element.tag != _DOCUMENT:
        if _refused(element):
            raise RootRefused(f"its root is {_name(element.tag)}, which Word refuses to open")
        document, more = _read_through(element, dropped)
        if document is None:
            # REQ-320: no reading to copy, since Word's save moves a header's words into the separator footnote
            dropped.extend(breaks.skipped_node(child, as_word=False) for child in _elements(element))
            empty = etree.Element(_DOCUMENT, nsmap={"w": _W})
            return breaks.write(empty), UnexpectedRoot(part_name, _name(element.tag)), dropped
        element, read_as_one = document, read_as_one + more
    return _written(element), ReadAsWord(part_name, written, read_as_one, required[0] if required else None), dropped


def read_part_root(data: bytes, part_name: str, expected: str) -> tuple[bytes, Any, list[SkippedNode]]:
    """A header, footer, notes, comments, styles, numbering or settings part's ``mc:AlternateContent`` root (REQ-317).

    `data` as what Word's branch holds, the `expected` root (``c79-10`` to ``c79-18``). What a selected branch holds
    beyond that is listed, and where nothing is selected, or an empty branch is, the part is empty, as a main part is.
    A branch holding anything else is unmeasured, so `data` stays as it is, its root's children listed by the parse.

    Args:
        data: the part's bytes.
        part_name: the part, for the warning.
        expected: the root the part should have, as a Clark name.

    Returns:
        ``(bytes, warning, dropped)``, as :func:`read_root`.

    Raises:
        etree.XMLSyntaxError: `data` isn't well formed.
    """
    element = breaks.parse(data)
    written = _name(element.tag)
    dropped: list[SkippedNode] = []
    required: list[str] = []
    while element.tag == _ALTERNATE_CONTENT:
        branch = branch_taken(element)
        dropped.extend(breaks.skipped_node(child) for child in _elements(element) if child is not branch)
        if branch is None and _elements(element):
            required.append(required_namespaces(element))
        held = [] if branch is None else _elements(branch)
        if not held:
            empty = etree.Element(expected, nsmap=element.nsmap)
            return breaks.write(empty), ReadAsWord(part_name, written, 0, required[0] if required else None), dropped
        dropped.extend(breaks.skipped_node(child, as_word=False) for child in held[1:])  # unmeasured
        element = held[0]
    if element.tag != expected:
        return data, None, []
    return _written(element), ReadAsWord(part_name, written, 0), dropped


def _unknown(tag: Any) -> bool:
    """Whether `tag` is a ``w:`` name the model doesn't hold, CR-037's meaning."""
    return isinstance(tag, str) and tag.startswith(f"{{{_W}}}") and etree.QName(tag).localname not in WML_ELEMENTS


def _refused(root: etree._Element) -> bool:
    """Whether Word refuses `root`, by name or by what it holds (WD REQ-318)."""
    from docx4j_py.child import understood_namespaces

    if root.tag in _REFUSED:
        return True
    if root.tag == _SDT_CONTENT:  # rq-21, rq-22
        return root.find(_TR) is not None or any(_level(sdt) == "row" for sdt in root.findall(_SDT))
    holds_a_document = root.find(_DOCUMENT) is not None
    if _unknown(root.tag):  # rq-11: a run-level control as a run
        return holds_a_document or root.find(_R) is not None or any(_level(sdt) == "run" for sdt in root.findall(_SDT))
    namespace = etree.QName(root).namespace
    ignorable = {root.nsmap.get(prefix) for prefix in root.get(_IGNORABLE, "").split()}
    foreign = namespace is None or (namespace not in understood_namespaces() and namespace not in ignorable)
    return foreign and (holds_a_document or root.find(_P) is not None)


def triggers(skipped: Iterable[Any]) -> bool:
    """Whether the fork's skipped report names a child REQ-322 reads. A part that holds one only once changes nothing."""
    return any(getattr(item, "qname", None) in _MEASURED for item in skipped)


def repair(root: etree._Element, dropped: list[SkippedNode] | None = None) -> int:
    """Each child of a main part's `root` given more than once read as one, in place (REQ-322): how many read as one.

    In any other part, the children of each ``w:pPr`` and ``w:rPr`` alone (CR-042 Q7 (a), ``reparts-w1``'s plain
    cases: a style, the defaults, a header, a footnote, a numbering level): what CR-039 reads in the main part, but
    none of its joins, nor a ``w:p``'s or ``w:r``'s own properties given twice, which Word reads otherwise in a header
    (CR-039 section 10).
    """
    if root.tag != _DOCUMENT:
        return sum(_read_as_one_in(parent, dropped) for parent in list(root.iter(_PPR, _RPR)))
    read_as_one = _join_bodies(root, dropped)
    for sdt in list(root.iter(_SDT)):
        read_as_one += _join_contents(sdt)
    for parent in list(root.iter(*_READ_AS_ONE.keys() - {_BODY})):
        if parent.getparent() is not None:
            read_as_one += _read_as_one_in(parent, dropped)
    return read_as_one


def with_root(root: Any, warnings: list[Any]) -> list[Any]:
    """`warnings` with the root's first, one :class:`ReadAsWord` a part however many passes made one."""
    if not isinstance(root, ReadAsWord):
        return [root, *warnings]
    read_as_one = sum(warning.children for warning in warnings if isinstance(warning, ReadAsWord))
    rest = [warning for warning in warnings if not isinstance(warning, ReadAsWord)]
    return [dataclasses.replace(root, children=root.children + read_as_one), *rest]
