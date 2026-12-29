"""Walking a tree and reading its text: ``TraversalUtil``, ``ClassFinder``, ``TextUtils``.

CR-001 section 6.2. Three docx4j utilities, none of them with any per-class
code: the enumeration of a node's children is
:func:`docx4j_py.child.iter_children`, which reads the ``XmlContext`` metadata,
and it is the same enumeration :func:`docx4j_py.child.link_parents` uses.

``walk(root, visitor)``
    docx4j ``TraversalUtil``: pre-order over every typed node. The visitor is
    called with ``(node, parent, element name)``; returning ``False`` stops the
    walk descending into that node, everything else continues.
``iter_nodes(root)``
    the same traversal as a generator, for when a callback is in the way.
``find(root, P)`` / ``find(root, (P, Tbl))``
    docx4j ``ClassFinder``, with ``isinstance`` rather than ``getClass() ==``,
    so the element-specific subclasses of CR-001 decided question 2 match their
    base: ``find(root, CTTrackChange)`` finds every ``RunIns`` and ``RunDel``.
``text_of(obj)``
    docx4j ``TextUtils``.
``walk_all(root, visitor, wildcard_visitor)``
    ``walk`` that also hands over the ``AnyElement`` wildcard nodes, for
    anything that reads or rewrites what is on them (CR-003 Phase A).
``run_items_of(holder)``
    the run-level list of a ``w:p``, a ``w:hyperlink``, a revision holder, a
    smart tag, custom XML, a field or a content control (CR-003 Phase A).
``misplaced(root)``
    the validator (CR-020 Phase B, :mod:`docx4j_py.validator`): misplaced
    content, a table cell that does not end with a paragraph, an integer
    measurement past what Word stores, in a tree, a part or a package.

``element_name(obj)`` is the piece that makes ``text_of`` possible at all: 72 of
the generated classes (CR-001 section 13.3) have no element name of their own,
so the name a node is written under comes from the *parent's* metadata. Where
there is no parent to ask --- the root of the walk --- the generated ``el``
module's ``CLASS_TO_QNAME`` answers instead.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Iterator
from importlib import import_module
from typing import Any

from docx4j_py.child import (
    MCE_NS,
    is_alternate_content,
    is_any_element,
    iter_children,
    mce_branch,
    mce_branch_content,
)
from docx4j_py.namespaces import WML_NS

__all__ = [
    "RUN_HOLDERS",
    "SYMEX",
    "W16SE_NS",
    "element_name",
    "emoji_text",
    "find",
    "iter_nodes",
    "misplaced",
    "run_items_of",
    "symex_character",
    "symex_text",
    "text_of",
    "walk",
    "walk_all",
]


# ---------------------------------------------------------------------------
# element names
# ---------------------------------------------------------------------------

_class_qnames: dict[str, dict[type, str]] = {}


def _module_qnames(module: str) -> dict[type, str]:
    """``CLASS_TO_QNAME`` of the ``el`` module belonging to a model module."""
    try:
        return _class_qnames[module]
    except KeyError:
        pass
    try:
        table = import_module(f"{module}.el").CLASS_TO_QNAME
    except ModuleNotFoundError:
        # a permanent answer: ``builtins``, ``docx4j_py.child`` and the other
        # modules in a class's MRO have no ``el``
        _class_qnames[module] = {}
        return {}
    except Exception:  # noqa: BLE001 - transient (a partially imported module)
        return {}
    _class_qnames[module] = table
    return table


def element_name(obj_or_class: Any) -> str | None:
    """The qualified name a node is written under, as far as it can be known.

    Two sources, in this order:

    1. the generated ``el`` table (``CLASS_TO_QNAME``), which knows the one
       element name a class stands for where there is only one --- the answer
       for the type classes (``Tbl`` is ``w:tbl``) and for the 72 intermediate
       choice classes, which have no name of their own at all (``RT`` is
       ``w:t`` only because ``R.content`` says so);
    2. the class's own ``Meta``, when it declares a ``namespace`` as well as a
       ``name``: that is exactly what xsdata emits for a **global element**
       declaration (``Document`` is ``{...}document``, ``RunIns`` is
       ``{...}ins``) and never for a type.

    ``XmlMeta.qname`` is deliberately *not* consulted: xsdata builds a type
    class's qname against whatever parent namespace it first met the class in
    and caches it, so the same class reads ``CT_PPr`` before a parse and
    ``{...}CT_PPr`` after one. ``Meta`` is stable.

    Returns None for a class that stands for several element names
    (``TblWidth`` is ``w:left``, ``w:right``, ``w:tblCellSpacing`` and five
    more): there is no answer without a scope.
    """
    cls = obj_or_class if isinstance(obj_or_class, type) else obj_or_class.__class__
    for klass in cls.__mro__:
        name = _module_qnames(klass.__module__).get(klass)
        if name is not None:
            return name
        meta = vars(klass).get("Meta")
        if meta is not None:
            namespace = getattr(meta, "namespace", None)
            local = getattr(meta, "name", None)
            if namespace and local:
                return f"{{{namespace}}}{local}"
    return None


# ---------------------------------------------------------------------------
# traversal
# ---------------------------------------------------------------------------


def walk(
    root: Any,
    visitor: Callable[[Any, Any, str | None], bool | None],
    *,
    context: Any = None,
    mce: str = "resolve",
) -> None:
    """Visit `root` and everything below it, pre-order (docx4j ``TraversalUtil``).

    Args:
        root: the node to start at; it is visited first.
        visitor: called ``visitor(node, parent, element_name)``. Return ``False``
            to stop descending into that node; anything else (``None``
            included) descends.
        context: an ``XmlContext`` to read the metadata from; the shared one by
            default.
        mce: how to treat ``mc:AlternateContent`` --- ``"resolve"`` (the
            default, the view Word takes), ``"all"`` or ``"none"``. See
            :func:`docx4j_py.child.iter_children` and CR-002 section 5.6.

    A node reached twice --- which a hand-built tree can arrange --- is visited
    once.
    """
    if context is None:
        from docx4j_py.runtime import context as shared

        context = shared()

    seen: set[int] = set()
    stack: list[tuple[Any, Any, str | None]] = [(root, None, element_name(root))]
    while stack:
        node, parent, name = stack.pop()
        key = id(node)
        if key in seen:
            continue
        seen.add(key)
        if visitor(node, parent, name) is False:
            continue
        children = list(iter_children(node, context=context, mce=mce))
        children.reverse()
        stack.extend((child, node, qname) for qname, child in children)


def walk_all(
    root: Any,
    visitor: Callable[[Any, Any, str | None], bool | None],
    wildcard_visitor: Callable[[Any, Any, str | None], bool | None] | None = None,
    *,
    context: Any = None,
    mce: str = "all",
) -> None:
    """:func:`walk`, and into the wildcard content as well.

    ``walk`` visits the typed tree. A document also holds content the schema
    declares as ``xsd:any``, which the parser keeps as xsdata ``AnyElement``
    nodes: the shape inside an ``mc:Choice``, a ``pic:pic`` inside
    ``a:graphicData``, a custom XML part. ``walk`` descends *through* those to
    the typed objects below them but never hands one to the visitor, so
    anything that has to read or rewrite what is on the wildcard node itself
    --- its attributes above all, which is where a stray ``r:embed`` or
    ``r:id`` hides --- cannot use it. This is the walk that does: the typed
    nodes go to `visitor` and the wildcard nodes to `wildcard_visitor`, each
    with its parent and the element name it is written under, and each
    wildcard node carries its own ``attributes`` dict and ``children`` list.

    CR-003 section 4: ``insert_ooxml`` rewrites relationship references "by
    attribute name and only when the incoming package really has a
    relationship of that id", and "the walk enters wildcard content".

    Args:
        root: the node to start at, typed or a wildcard.
        visitor: ``visitor(node, parent, element_name)`` for every typed node;
            return ``False`` to stop descending into it.
        wildcard_visitor: ``wildcard_visitor(any_element, parent, qname)`` for
            every wildcard node; ``False`` prunes it too. When None the
            wildcard nodes are still descended into, they are just not
            reported --- which makes this ``walk`` reaching the typed objects
            inside wildcards.
        context: an ``XmlContext``; the shared one by default.
        mce: how to treat ``mc:AlternateContent``. **``"all"`` by default**,
            unlike :func:`walk`, because a caller that rewrites references has
            to reach the branch a consumer would ignore as well: it is written
            back on save.
    """
    if context is None:
        from docx4j_py.runtime import context as shared

        context = shared()

    seen: set[int] = set()
    start_name = root.qname if is_any_element(root) else element_name(root)
    stack: list[tuple[Any, Any, str | None]] = [(root, None, start_name)]
    while stack:
        node, parent, name = stack.pop()
        key = id(node)
        if key in seen:
            continue
        seen.add(key)

        if is_any_element(node):
            if wildcard_visitor is not None and wildcard_visitor(node, parent, name) is False:
                continue
        elif visitor(node, parent, name) is False:
            continue

        children = list(iter_children(node, context=context, mce=mce, wildcards=True))
        children.reverse()
        stack.extend((child, node, qname) for qname, child in children)


def iter_nodes(root: Any, *, context: Any = None, mce: str = "resolve") -> Iterator[Any]:
    """Yield `root` and every node below it, pre-order.

    The generator form of :func:`walk`, for the common case of a filter that
    never wants to prune. `mce` is as :func:`walk`'s.
    """
    if context is None:
        from docx4j_py.runtime import context as shared

        context = shared()

    seen: set[int] = set()
    stack: list[Any] = [root]
    while stack:
        node = stack.pop()
        key = id(node)
        if key in seen:
            continue
        seen.add(key)
        yield node
        children = [child for _q, child in iter_children(node, context=context, mce=mce)]
        children.reverse()
        stack.extend(children)


def find(
    root: Any,
    cls_or_tuple: type | tuple[type, ...],
    *,
    context: Any = None,
    mce: str = "resolve",
) -> list[Any]:
    """Every node below `root`, `root` included, that is an instance of the class.

    docx4j's ``ClassFinder``. ``isinstance`` rather than an exact class test, so
    a base class finds the element-specific subclasses xsdata generates
    (CR-001 decided question 2): ``find(doc, CTTrackChange)`` returns the
    ``RunIns`` and ``RunDel`` nodes, and ``find(doc, Text)`` the ``RT`` ones.

    ``mce`` is as :func:`walk`'s: by default the branch of an
    ``mc:AlternateContent`` a consumer would ignore is not searched, which is
    the answer a caller asking "what is in this document" wants. Pass
    ``mce="all"`` to search both branches.
    """
    return [
        node
        for node in iter_nodes(root, context=context, mce=mce)
        if isinstance(node, cls_or_tuple)
    ]


def misplaced(root: Any, *, unmarshalled_only: bool = False) -> list[Any]:
    """Every finding of the validator in a tree, a part or a package, in document order (CR-020 D7, Q5).

    Four kinds, each a frozen :class:`docx4j_py.validator.Finding` with
    ``to_dict()``, its code, a message, the part's name and a path from the
    part's root (``/w:document/w:body[1]/w:p[3]/w:pPr[1]/w:ind[1]/@w:left``),
    and the content API's address where the part has a body:

    * ``target.misplaced`` (:class:`~docx4j_py.validator.MisplacedContent`):
      an item a typed list, or a single-valued field, cannot hold by CR-020's
      rule (D2), the add-time check's message and hint with it. What gets
      past that check: a plain list assigned whole, a single field assigned,
      ``object.__setattr__``, a tree built under
      :func:`~docx4j_py.child.unchecked`;
    * ``cell.no_end_paragraph``
      (:class:`~docx4j_py.validator.CellWithoutEndParagraph`): a table cell
      whose last block, as Word reads it, is not a paragraph (CR-016);
    * ``value.out_of_range`` (:class:`~docx4j_py.validator.ValueOutOfRange`):
      an integer measurement Word 365 reads otherwise than written (CR-022's
      table, read side), with ``word_reads``, ``storage`` and ``range``;
    * ``part.not_well_formed`` (:class:`~docx4j_py.validator.PartNotWellFormed`):
      a part (of a package, or the part given) whose XML is not well formed,
      so that it could not be read, with lxml's message, ``line`` and
      ``column``; the walk goes on to the next part (CR-031 D9).

    It never raises for a finding and never rewrites anything; a part never
    unmarshalled is read privately, so it is still written byte for byte.
    ``package.save(check=True)`` is where a finding raises.

    Args:
        root: a model object, an ``XmlPart``, or a package.
        unmarshalled_only: for a package, only the parts a save re-marshals.
    """
    from docx4j_py.validator import misplaced as validate

    return validate(root, unmarshalled_only=unmarshalled_only)


# ---------------------------------------------------------------------------
# TextUtils
# ---------------------------------------------------------------------------


def _w(local: str) -> str:
    return f"{{{WML_NS}}}{local}"


#: A run's children that contribute text, and what they contribute.
#: ``w:t`` and ``w:sym`` are computed; the rest are constants. docx4j's
#: ``TextUtils`` writes ``\t`` for a tab and a newline for a break or a carriage
#: return; ``w:noBreakHyphen`` and ``w:softHyphen`` are the Unicode characters
#: Word means by them.
_RUN_TEXT: dict[str, str] = {
    _w("tab"): "\t",
    _w("br"): "\n",
    _w("cr"): "\n",
    _w("noBreakHyphen"): "‑",
    _w("softHyphen"): "­",
}

#: Deliberately absent from ``_RUN_TEXT``: ``w:delText`` is deleted text and
#: ``w:instrText`` / ``w:delInstrText`` are field instructions, neither of which
#: is document text. ``w:del`` is likewise absent from ``_RUN_CONTAINERS``, so a
#: tracked deletion contributes nothing.
_EXCLUDED: frozenset[str] = frozenset(
    {_w("delText"), _w("instrText"), _w("delInstrText"), _w("del")}
)

_RUN = _w("r")
_PARAGRAPH = _w("p")
_TEXT = _w("t")
_SYM = _w("sym")

#: Elements whose children are runs, or more of these. The list is docx4j's
#: (and ``builders/wml.mts``'s): hyperlinks, content controls, smart tags,
#: custom XML, simple fields, bidirectional overrides and *insertions*.
_RUN_CONTAINERS: frozenset[str] = frozenset(
    {
        _w("hyperlink"),
        _w("sdt"),
        _w("sdtContent"),
        _w("smartTag"),
        _w("customXml"),
        _w("ins"),
        _w("moveTo"),
        _w("dir"),
        _w("bdo"),
        _w("fldSimple"),
    }
)


def _sym_text(node: Any) -> str:
    """``w:sym`` as a character, from its hexadecimal ``w:char``."""
    for attr in ("char_value", "char", "char_attribute"):
        value = getattr(node, attr, None)
        if isinstance(value, str) and len(value) == 4:
            try:
                return chr(int(value, 16))
            except ValueError:
                return ""
    # an AnyElement: the attribute is in the dict, under its qualified name
    attributes = getattr(node, "attributes", None)
    if isinstance(attributes, dict):
        value = attributes.get(_w("char")) or attributes.get("char")
        if isinstance(value, str) and len(value) == 4:
            try:
                return chr(int(value, 16))
            except ValueError:
                return ""
    return ""


#: Word's emoji element, ``w16se:symEx`` (WD REQ-601 since 0.104).
W16SE_NS = "http://schemas.microsoft.com/office/word/2015/wordml/symex"
SYMEX = f"{{{W16SE_NS}}}symEx"
_SYMEX_CHAR = f"{{{W16SE_NS}}}char"
_HEX = re.compile(r"[0-9A-Fa-f]+")


def symex_character(code: Any) -> str:
    """The character a ``w16se:symEx``'s ``w16se:char`` names; ``""`` where it names none.

    WD REQ-601 (since 0.104), docx4j ``Extractor.symExText`` (``e84af0b92``):
    the code point in hex, in either case and with leading zeros (``1f600``
    and ``0001F600`` are U+1F600, measured: the bridge's ``symex1`` round); a
    symbol font's private-use code point as it is, the font not consulted.
    Nothing where the value is missing, empty, not hex, a surrogate (D800 to
    DFFF) or past 10FFFF.
    """
    if not isinstance(code, str) or not _HEX.fullmatch(code):
        return ""
    code = code.lstrip("0") or "0"
    if len(code) > 6:
        return ""
    point = int(code, 16)
    if point > 0x10FFFF or 0xD800 <= point <= 0xDFFF:
        return ""
    return chr(point)


def symex_text(node: Any) -> str | None:
    """A ``w16se:symEx``'s character (:func:`symex_character`), typed or wildcard; None for a node that is none."""
    if is_any_element(node):
        if node.qname != SYMEX:
            return None
        return symex_character((node.attributes or {}).get(_SYMEX_CHAR))
    if element_name(node) != SYMEX:
        return None
    return symex_character(getattr(node, "char", None))


def emoji_text(node: Any) -> str | None:
    """The text of a run-level ``mc:AlternateContent`` in Word's form for an emoji; None for any other node.

    Word writes an emoji as an element whose ``Choice Requires="w16se"`` holds
    a ``w16se:symEx`` (two where docx4j wrote them) and whose ``Fallback`` holds
    the character as text (WD REQ-601). Where the branch a reader of text takes
    (:func:`~docx4j_py.child.mce_branch`, REQ-302) holds one or more
    ``w16se:symEx`` and nothing else, this is their characters, in order, ``""``
    where none names one; the element is then one item of its run, as a
    ``w:sym`` is.
    """
    if not is_alternate_content(node):
        return None
    found: list[str] = []
    for child in mce_branch_content(mce_branch(node)):
        if isinstance(child, str):
            continue
        character = symex_text(child)
        if character is None:
            return None
        found.append(character)
    return "".join(found) if found else None


def _text_value(node: Any) -> str:
    """The characters of a ``w:t``, typed (``value``) or wildcard (``text``)."""
    value = getattr(node, "value", None)
    if isinstance(value, str):
        return value
    text = getattr(node, "text", None)
    return text if isinstance(text, str) else ""


def _item_text(qname: str | None, node: Any) -> str:
    if qname == _TEXT:
        return _text_value(node)
    if qname == _SYM:
        return _sym_text(node)
    if qname == SYMEX:
        return symex_text(node) or ""
    if qname is None:
        return ""
    return _RUN_TEXT.get(qname, "")


#: The markup-compatibility wrappers. Under ``mce="resolve"`` the child
#: enumeration never yields them --- the chosen branch's content stands in
#: their place --- so these only matter under ``mce="all"``, where they are
#: transparent: the text of *every* branch is read, which is exactly the
#: double counting ``"resolve"`` exists to avoid.
_MCE_CONTAINERS: frozenset[str] = frozenset(
    {
        f"{{{MCE_NS}}}AlternateContent",
        f"{{{MCE_NS}}}Choice",
        f"{{{MCE_NS}}}Fallback",
    }
)


#: What a content control round part of a table holds: its text is in the paragraphs of the cells (CR-049 section 14).
_TABLE_LEVEL: frozenset[str] = frozenset({_w("tbl"), _w("tr"), _w("tc")})


def _children(node: Any, context: Any, mce: str):
    return iter_children(node, context=context, mce=mce, wildcards=True)


def _run_text(run: Any, context: Any, mce: str) -> str:
    out: list[str] = []
    for qname, child in _children(run, context, mce):
        if qname in _MCE_CONTAINERS:
            out.append(_run_text(child, context, mce))
        else:
            out.append(_item_text(qname, child))
    return "".join(out)


def _inline_text(container: Any, context: Any, mce: str) -> str:
    out: list[str] = []
    for qname, child in _children(container, context, mce):
        if qname in _EXCLUDED:
            continue
        if qname == _RUN:
            out.append(_run_text(child, context, mce))
        elif qname in _RUN_CONTAINERS or qname == _PARAGRAPH or qname in _MCE_CONTAINERS:
            out.append(_inline_text(child, context, mce))
    return "".join(out)


def _holds_cells(container: Any, context: Any, mce: str) -> bool:
    """Whether a content control or custom XML is round a table, a row or a cell, through any others inside it."""
    for qname, child in _children(container, context, mce):
        if qname in _TABLE_LEVEL:
            return True
        if (qname in _RUN_CONTAINERS or qname in _MCE_CONTAINERS) and _holds_cells(child, context, mce):
            return True
    return False


def _block_texts(node: Any, qname: str | None, context: Any, out: list[str], mce: str) -> None:
    if qname in _EXCLUDED:
        return
    if qname == _RUN:
        out.append(_run_text(node, context, mce))
        return
    if qname == _PARAGRAPH or (qname in _RUN_CONTAINERS and not _holds_cells(node, context, mce)):
        out.append(_inline_text(node, context, mce))
        return
    for child_qname, child in _children(node, context, mce):
        _block_texts(child, child_qname, context, out, mce)


def text_of(obj: Any, *, context: Any = None, mce: str = "resolve") -> str:
    """The text of a run, a paragraph or anything that holds them.

    docx4j's ``TextUtils``, and the same rules as ``builders/wml.mts``'s
    ``textOf``. It is not the text model (CR-011), and it is not deprecated:
    it is the counterpart of core-ts's ``textOf``, which stays (Jason,
    2026-10-19; CR-011 Q4), and the Office JS readers' text. The text model,
    which every reader of a document's text reads (views by resolution, text
    boxes, notes, hidden text left out), is :func:`docx4j_py.model.text.extract`.
    The rules:

    * ``w:t`` contributes its value, ``w:tab`` a tab, ``w:br`` and ``w:cr`` a
      newline, ``w:noBreakHyphen`` U+2011, ``w:softHyphen`` U+00AD, ``w:sym``
      the character its ``w:char`` names and ``w16se:symEx``, Word's emoji, the
      one its ``w16se:char`` names (:func:`symex_character`, WD REQ-601);
    * runs inside hyperlinks, content controls, smart tags, custom XML, simple
      fields and *insertions* are read;
    * ``w:del`` (a tracked deletion) and its ``w:delText`` are skipped, and so
      are the field instructions ``w:instrText`` and ``w:delInstrText``;
    * every paragraph, and every run found outside one, is a line: the pieces
      are joined with a newline. A content control round a table, a row or a
      cell gives its cells' paragraphs so; one round paragraphs alone is one
      line, as core-ts has it.

    ``mc:AlternateContent`` is **resolved** by default (CR-002 section 5.6):
    only the branch a consumer that understands
    :data:`docx4j_py.namespaces.UNDERSTOOD` would take contributes, so a
    document whose text box is written once as a ``wps`` shape and once as a
    VML fallback is not counted twice, which is the view Word's own text
    extraction takes. ``mce="all"`` counts every branch; ``mce="none"`` counts
    none of them.

    Unlike ``walk`` and ``find``, this reads wildcard (``AnyElement``) content
    as well as model objects: the content of an ``mc:Choice`` is a wildcard
    tree in this model, and the text in it is real text.
    """
    if context is None:
        from docx4j_py.runtime import context as shared

        context = shared()

    out: list[str] = []
    _block_texts(obj, element_name(obj), context, out, mce)
    return "\n".join(out)


# ---------------------------------------------------------------------------
# run-level content, by holder
# ---------------------------------------------------------------------------

_SDT = _w("sdt")

#: Every element whose children are run-level items, and which this module can
#: therefore hand back as a list. Their runs are what a content API splits,
#: formats and reads: ``w:p`` and ``w:hyperlink``, the four revision holders
#: ``w:ins`` / ``w:del`` / ``w:moveFrom`` / ``w:moveTo``, the two markup
#: holders ``w:smartTag`` and ``w:customXml``, a simple field, the two
#: bidirectional overrides, and a content control's ``w:sdtContent``.
RUN_HOLDERS: frozenset[str] = frozenset(
    {
        _PARAGRAPH,
        _w("hyperlink"),
        _w("ins"),
        _w("del"),
        _w("moveFrom"),
        _w("moveTo"),
        _w("smartTag"),
        _w("customXml"),
        _w("fldSimple"),
        _w("dir"),
        _w("bdo"),
        _w("sdtContent"),
        _SDT,
    }
)


def run_items_of(holder: Any) -> list[Any] | None:
    """The run-level list a holder keeps, or None if it keeps none.

    ``docx4j-generated-objects-ts``'s ``runItemsOf``, and the thing a content
    API needs before it can split a run, insert one or read a revision: given
    a ``w:p``, a ``w:hyperlink``, a ``w:ins``, a ``w:del``, a ``w:moveFrom``, a
    ``w:moveTo``, a ``w:smartTag``, a ``w:customXml``, a ``w:fldSimple``, a
    ``w:dir``, a ``w:bdo`` or a ``w:sdtContent``, the list its children live
    in; given a ``w:sdt``, its ``w:sdtContent``'s list, so that a caller with
    the control does not have to reach through it.

    It is **structural**: the live list is returned, in document order, with
    nothing filtered out --- a deletion's runs and a ``w:moveFrom``'s are in it,
    because a caller reading the original view of a revision needs them.
    Filtering is :func:`text_of`'s job.

    In this model every one of these holders keeps its children under the same
    field name, ``content``, so the mapping is one element-name test rather
    than the three property names the TypeScript engine has to know
    (``content``, ``customXmlOrSmartTagOrSdt``, ``accOrBarOrBox``); CR-003
    Phase A's notes record that.

    A block-, row- or cell-level ``w:sdtContent`` (or the ``w:sdt`` holding
    one) keeps no runs, and answers None as any holder that keeps none does
    (CR-020 section 4.8): its list takes paragraphs, rows or cells, and
    refuses a run (:class:`~docx4j_py.model.content.errors.MisplacedContentError`).
    Its block-level list is :func:`docx4j_py.model.content.text_model.block_children_of`'s.

    Returns:
        The holder's own list (mutating it mutates the document), or None for
        anything that is not a run holder --- a ``w:tbl``, a ``w:r``, a
        ``w:body``, a block-level content control.
    """
    name = element_name(holder)
    if name not in RUN_HOLDERS:
        return None
    if name == _SDT:
        inner = getattr(holder, "sdt_content", None)
        if inner is None:
            return None
        holder = inner
        name = _SDT_CONTENT
    if name == _SDT_CONTENT and not _keeps_runs(holder):
        return None
    items = getattr(holder, "content", None)
    return items if isinstance(items, list) else None


_SDT_CONTENT = _w("sdtContent")
_keeps_runs_cache: dict[type, bool] = {}


def _keeps_runs(content: Any) -> bool:
    """Whether a ``w:sdtContent``'s list takes ``w:r``: the run form's does, the other three's do not."""
    cls = content.__class__
    try:
        return _keeps_runs_cache[cls]
    except KeyError:
        pass
    from docx4j_py import placement

    found = placement.entry(cls, "content")
    keeps = found is None or _w("r") in found.by_name
    _keeps_runs_cache[cls] = keeps
    return keeps
