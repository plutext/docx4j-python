"""A data-bound control's bound value, and what Word shows for it (WD REQ-509). CR-011 section 6, CR-014 phase 1d.

docx4j's ``org.docx4j.model.text.BoundValues``: ``BindingTraverser``'s rule,
read-only. The binding's XPath is evaluated, with its own prefix mappings,
against the custom XML part its ``w:storeItemID`` names (through the content
API's :mod:`docx4j_py.model.customxml`, whose parts parse without being
modified), or where that names no part the one its XPath fits, as Word repairs it
(CR-014 phase 1c, :mod:`~docx4j_py.model.customxml.store_items`; docx4j CR-058 D4;
this writes nothing back), or against the core or application properties by their
well-known store item ids (their bytes as they would be saved, parsed privately);
the value is the string value of the first node selected. A binding resolves when
a part is found and the XPath selects a node; one that does not resolve gives
None, and the control's surface is read instead.

What Word shows for a value is the control's type's to say (:func:`text_binding`,
:meth:`BoundValues.shown`; docx4j CR-072, ``ff218c2e7``): the value itself for
``w:text``, ``w:richText`` and no type, all of which Word binds as plain text; a
date in its format; a list's item by its display text; a check box's character.
A rich-text control bound by ``w15:dataBinding`` holds a document
(:func:`document_binding`), its node's value a flat OPC package.

A control in an item of a repeating section that the document doesn't store is
bound within that item's node (:class:`RepeatedItem`). docx4j rewrites its XPath
to the node's position; here the part of the XPath after the section's is
evaluated from the node, so that an item costs what it holds, however many there are.

The content API's ``XmlMapping.custom_xml_part`` deliberately does not
special-case the two property stores (CR-003 section 4); docx4j's reading of
a bound value does, because Word shows them, so this does too.
"""

from __future__ import annotations

from collections.abc import Sequence
from typing import Any

from docx4j_py.wml.sdt import W15_NS, W_NS, _properties, is_position_condition

__all__ = [
    "CORE_PROPERTIES_STORE_ITEM_ID",
    "EXTENDED_PROPERTIES_STORE_ITEM_ID",
    "FLAT_OPC_NS",
    "BoundValues",
    "RepeatedItem",
    "document_binding",
    "holds_rich_content",
    "repeat_base",
    "text_binding",
]

#: docx4j ``BindingHandler.CORE_PROPERTIES_STOREITEMID``.
CORE_PROPERTIES_STORE_ITEM_ID = "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"
#: docx4j ``BindingHandler.EXTENDED_PROPERTIES_STOREITEMID``.
EXTENDED_PROPERTIES_STORE_ITEM_ID = "{6668398D-A668-4E3E-A5EB-62B293D839F1}"
#: What a flat OPC package's root is in: a rich-text binding's value holds it.
FLAT_OPC_NS = "http://schemas.microsoft.com/office/2006/xmlPackage"

#: The types whose content isn't a value's text (docx4j ``BoundValues.NOT_TEXT``).
_NOT_TEXT = frozenset(
    {
        "picture",
        "group",
        "docPartObj",
        "docPartList",
        "citation",
        "bibliography",
        "equation",
        "repeatingSection",
        "repeatingSectionItem",
        "entityPicker",
    }
)
#: The types with a text of their own for a value.
_TYPED = frozenset({"text", "date", "dropDownList", "comboBox", "checkbox"})


def _binding_of(sdt_pr: Any) -> tuple[Any, bool]:
    """A control's binding where it shows its node's value, and whether that is a document; else None.

    None for one of :data:`_NOT_TEXT`'s types, for one whose tag says it holds
    OpenDoPE's XHTML or flat OPC, where the tag decides (WD REQ-509), and for
    an ``od:RptPosCon``, whose binding is a condition (WD REQ-525).
    """
    binding = tag = None
    w15 = typed = False
    for qname, child in _properties(sdt_pr):
        if not isinstance(qname, str):
            continue
        uri, _, name = qname.rpartition("}")
        if name in _NOT_TEXT:
            return None, False
        if name in _TYPED:
            typed = True
        elif name == "dataBinding" and binding is None and uri[1:] in (W_NS, W15_NS):
            binding, w15 = child, uri[1:] == W15_NS
        elif name == "tag":
            tag = getattr(child, "val", None)
    if binding is None or (tag and "od:" in tag and (holds_rich_content(tag) or is_position_condition(sdt_pr))):
        return None, False
    return binding, w15 and not typed


def holds_rich_content(tag: str | None) -> bool:
    """Whether an OpenDoPE tag (``od:xpath=x1&od:progid=Word.Document``) says its control holds XHTML or flat OPC."""
    if not tag or "od:" not in tag:
        return False
    said = dict(pair.partition("=")[::2] for pair in tag.split("&"))
    return said.get("od:ContentType") == "application/xhtml+xml" or said.get("od:progid") == "Word.Document"


def text_binding(sdt_pr: Any) -> Any:
    """The binding of a control that shows its bound value as text, or None. docx4j ``BoundValues.showsText``."""
    binding, document = _binding_of(sdt_pr)
    return None if document else binding


def document_binding(sdt_pr: Any) -> Any:
    """The ``w15:dataBinding`` of a rich-text control, whose value is a document (Word 2013's rich-text binding), or None."""
    binding, document = _binding_of(sdt_pr)
    return binding if document else None


def repeat_base(xpath: str) -> str:
    """A repeating section's XPath without the ``/`` or ``[1]`` it may end with. docx4j ``getRepeatXpathBase``."""
    return xpath[:-1] if xpath.endswith("/") else xpath.removesuffix("[1]")


class RepeatedItem:
    """An item of a repeating section being read for a node the document stores no item for."""

    __slots__ = ("base", "node", "root")

    def __init__(self, base: str, root: Any, node: Any) -> None:
        """An item.

        Args:
            base: its section's XPath (:func:`repeat_base`), as the document has it.
            root: the root of the store the section is bound to.
            node: the node the item is for.
        """
        self.base = base
        self.root = root
        self.node = node

    def within(self, xpath: str, root: Any) -> str | None:
        """An XPath of the first item's, from this item's node; None where it isn't in the item.

        docx4j's ``XPathEnhancerParser.enhanceXPath``: not where the item is
        addressed by ``position()`` or ``last()``, which says which one is
        meant. A name that only starts as the section's ends (``/a/in`` under
        ``/a/i``) isn't in it.
        """
        if root is not self.root or not xpath.startswith(self.base):
            return None
        rest = xpath[len(self.base) :]
        if (rest and rest[0] not in "/[") or _by_position(rest):
            return None
        return f"self::node(){rest}"


def _by_position(rest: str) -> bool:
    """Whether the predicates a path starts with use ``position()`` or ``last()``. docx4j ``positionFunctionPredicateFollows``."""
    at = 0
    while rest[at : at + 1] == "[":
        start, depth = at, 0
        while at < len(rest):
            c = rest[at]
            if c in "'\"":
                at = rest.find(c, at + 1)
                if at < 0:
                    return False
            elif c == "[":
                depth += 1
            elif c == "]":
                depth -= 1
            at += 1
            if depth == 0:
                break
        if depth:
            return False
        if "position(" in rest[start:at] or "last(" in rest[start:at]:
            return True
    return False


class BoundValues:
    """Bound values of one package, each store's tree read once."""

    __slots__ = ("_found", "_language", "_roots", "package")

    def __init__(self, package: Any) -> None:
        """A reader over a package."""
        self.package = package
        self._roots: dict[Any, Any] = {}
        #: What an XPath selects from a store's root, kept while repeated items are read: they may ask it each time.
        self._found: dict[tuple[int, str, str | None], list[Any] | None] = {}
        #: The document's default language, once a date has asked for it: a list of one.
        self._language: list[str | None] = []

    # -- the value ----------------------------------------------------------------

    def value(self, binding: Any, items: Sequence[RepeatedItem] = ()) -> str | None:
        """The bound value of a ``w:dataBinding``, or None where the binding does not resolve.

        Args:
            binding: the ``w:dataBinding`` or ``w15:dataBinding``.
            items: the items being read that the document doesn't store, the outermost first.
        """
        nodes = self.nodes(binding, items)
        if not nodes:
            return None
        node = nodes[0]
        if isinstance(node, str):
            return str(node)  # an attribute, a text node or a string result
        if isinstance(node, (bool, float)):
            return None
        return "".join(node.itertext())

    def nodes(self, binding: Any, items: Sequence[RepeatedItem] = (), xpath: str | None = None) -> list[Any] | None:
        """What a binding selects, by its own XPath or `xpath`; None where its store or the XPath can't be read."""
        own = getattr(binding, "xpath", None) if binding is not None else None
        root = self.root(binding)
        if root is None:
            return None
        xpath = xpath or own
        mappings = getattr(binding, "prefix_mappings", None)
        for item in reversed(items):  # the innermost item it is in
            rest = item.within(xpath, root)
            if rest is not None:
                return _select(item.node, rest, mappings)
        if not items:
            return _select(root, xpath, mappings)
        key = (id(root), xpath, mappings)
        if key not in self._found:
            self._found[key] = _select(root, xpath, mappings)
        return self._found[key]

    # -- what the control shows -------------------------------------------------------

    def shown(self, sdt_pr: Any, value: str) -> str | None:
        """What a control shows for a bound value. docx4j ``BoundValues.shown``, by the rules ``apply_bindings`` writes by.

        A check box's character, its own for the state where it declares one
        (:func:`~docx4j_py.model.customxml.kinds.checked_by`; None, its content
        as stored, where Word leaves the box alone); a date in its format and language, its time as stored unless
        ``pkg.bound_dates_converted_as_word``; a list's item by its display
        text; else the value.
        """
        for qname, child in _properties(sdt_pr):
            name = qname.rpartition("}")[2] if isinstance(qname, str) else ""
            if name == "checkbox":
                from docx4j_py.model.customxml.kinds import CHECKED_SYMBOL, UNCHECKED_SYMBOL, _symbol_of, checked_by

                checked = checked_by(value)
                if checked is None:
                    return None
                if checked:
                    return _symbol_of(getattr(child, "checked_state", None), CHECKED_SYMBOL)
                return _symbol_of(getattr(child, "unchecked_state", None), UNCHECKED_SYMBOL)
            if name == "date":
                from docx4j_py.model.customxml.bindings import date_text
                from docx4j_py.model.dates import bound_date_zone

                return date_text(child, value, bound_date_zone(self.package), self._default_language) if value.strip() else ""
            if name in ("dropDownList", "comboBox"):
                from docx4j_py.model.customxml.bindings import list_text

                return list_text(getattr(child, "list_item", None), value)
        return value

    def _default_language(self) -> str | None:
        if not self._language:
            from docx4j_py.model.customxml.bindings import document_language

            self._language.append(document_language(self.package))
        return self._language[0]

    # -- the store --------------------------------------------------------------------

    def root(self, binding: Any) -> Any:
        """The root of the store a binding names, or of the one its XPath fits; None where there is none."""
        xpath = getattr(binding, "xpath", None) if binding is not None else None
        store = getattr(binding, "store_item_id", None) if binding is not None else None
        if self.package is None or not xpath or not store:
            return None
        root = self._root(store)
        return root if root is not None else self._repaired_root(store, xpath, getattr(binding, "prefix_mappings", None))

    def part_of(self, binding: Any) -> Any:
        """The custom XML part a binding is read from, or None."""
        from docx4j_py.model.customxml.parts import custom_xml_parts_of

        root = self.root(binding)
        return next((p.part for p in custom_xml_parts_of(self.package).items if p.tree is root), None) if root is not None else None

    def _root(self, store: str) -> Any:
        key = store.upper()
        if key in self._roots:
            return self._roots[key]
        root = None
        try:
            if key == CORE_PROPERTIES_STORE_ITEM_ID:
                root = _parse(getattr(self.package, "doc_props_core_part", None))
            elif key == EXTENDED_PROPERTIES_STORE_ITEM_ID:
                root = _parse(getattr(self.package, "doc_props_extended_part", None))
            else:
                from docx4j_py.model.customxml.parts import custom_xml_parts_of

                part = custom_xml_parts_of(self.package).get_item(store)
                root = part.tree if part is not None else None
        except Exception:  # noqa: BLE001 - a store that will not read resolves nothing
            root = None
        self._roots[key] = root
        return root

    def _repaired_root(self, store: str, xpath: str, mappings: str | None) -> Any:
        """The tree of the part a stale ID's XPath fits, each XPath's own: one ID fits two parts (docx4j's two-parts probe)."""
        key = (store.upper(), xpath)
        if key in self._roots:
            return self._roots[key]
        root = None
        try:
            from docx4j_py.model.customxml.parts import custom_xml_parts_of
            from docx4j_py.model.customxml.store_items import resolve

            part = resolve(custom_xml_parts_of(self.package), store, xpath, mappings)
            root = part.tree if part is not None else None
        except Exception:  # noqa: BLE001 - a store that will not read resolves nothing
            root = None
        self._roots[key] = root
        return root


def _select(context: Any, xpath: str, mappings: str | None) -> list[Any] | None:
    from docx4j_py.model.customxml.xpath import parse_prefix_mappings, select

    try:
        return select(context, xpath, parse_prefix_mappings(mappings))
    except Exception:  # noqa: BLE001 - a binding that will not evaluate does not resolve
        return None


def _parse(part: Any) -> Any:
    """A properties part's tree, from its bytes as they would be saved: nothing is unmarshalled.

    Through ``read_xml()``, which refuses a document type declaration as the typed read does (CR-031 section 14).
    """
    if part is None:
        return None
    from lxml import etree

    parser = etree.XMLParser(resolve_entities=False, huge_tree=True)
    return etree.fromstring(part.read_xml(), parser)
