"""``XmlMapping``: the ``w:dataBinding`` of a content control.

CR-003 section 3.7. Office JS's ``Word.XmlMapping``, hung off every
:class:`~docx4j_py.model.content.ContentControl`, over the ``w:dataBinding``
Word writes when a control is bound to a node of a custom XML part.

Two things the TypeScript engine learned and CR-003 section 4 makes rules:

* the binding is read from ``w:dataBinding`` **and** ``w15:dataBinding`` ---
  Word writes the second on a repeating section and on a rich-text control bound
  to a container, and 3 of the 20 bindings in ``samples/invoice2013.docx`` are
  that spelling;
* :meth:`XmlMapping.set_mapping` **resolves before it writes**: an XPath that
  selects nothing in any candidate part leaves the control's binding exactly as
  it was and answers False, which is what Word does.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from docx4j_py.model.customxml.parts import normalise_id
from docx4j_py.model.customxml.xpath import canonical_xpath_of, format_prefix_mappings
from docx4j_py.wml import el
from docx4j_py.wml.sdt import W15_NS, W_NS, sdt_kind_of, sdt_property

if TYPE_CHECKING:  # pragma: no cover
    from docx4j_py.model.content.controls import ContentControl
    from docx4j_py.model.customxml.nodes import CustomXmlNode
    from docx4j_py.model.customxml.parts import CustomXmlPart

__all__ = ["XmlMapping"]


class XmlMapping:
    """A content control's binding to a custom XML node. Office JS ``Word.XmlMapping``."""

    __slots__ = ("control",)

    def __init__(self, control: ContentControl) -> None:
        """Build the view over a control's ``w:dataBinding``."""
        #: The control this is the mapping of.
        self.control = control

    # -- identity ----------------------------------------------------------

    def __eq__(self, other: object) -> bool:
        """Two mappings of the same control are equal."""
        return isinstance(other, XmlMapping) and other.control == self.control

    def __hash__(self) -> int:
        """Hashes by the control."""
        return hash(self.control)

    def __repr__(self) -> str:
        """``<XmlMapping '/invoice[1]/total[1]' in {5D7B…}>``."""
        if not self.is_mapped:
            return "<XmlMapping unmapped>"
        return f"<XmlMapping {self.xpath!r} in {self.store_item_id}>"

    # -- the binding -------------------------------------------------------

    @property
    def data_binding(self) -> Any:
        """The ``w:dataBinding`` or ``w15:dataBinding`` element, or None. Extension."""
        return sdt_property(self.control.sdt_pr, "dataBinding", (W_NS, W15_NS))

    @property
    def is_mapped(self) -> bool:
        """Whether the control carries a binding at all. Office JS ``isMapped``."""
        return self.data_binding is not None

    @property
    def xpath(self) -> str:
        """The bound XPath, or ``""``. Office JS ``xpath``."""
        return getattr(self.data_binding, "xpath", None) or ""

    @property
    def prefix_mappings(self) -> str:
        """The ``xmlns:ns0='…'`` string the XPath needs, or ``""``. Office JS ``prefixMappings``."""
        return getattr(self.data_binding, "prefix_mappings", None) or ""

    @property
    def store_item_id(self) -> str:
        """The ``w:storeItemID`` of the part the binding names, or ``""``."""
        return getattr(self.data_binding, "store_item_id", None) or ""

    @property
    def custom_xml_part(self) -> CustomXmlPart | None:
        """The part the binding names, or None when the package has no such part.

        The three well-known docProps store item ids are **not** special-cased
        (CR-003 section 4): a binding to one resolves only when the document
        really carries that custom XML part. **Only the part the ID names**: it is
        Office JS's read, and what Office JS gives for a stale ID is unmeasured
        (CR-014 Q11); :attr:`resolved_part` is the part Word would read.
        """
        collection = self._collection()
        item_id = self.store_item_id
        if collection is None or not item_id:
            return None
        return collection.get_item(item_id)

    @property
    def custom_xml_node(self) -> CustomXmlNode | None:
        """The node the binding resolves to, or None. Office JS ``customXmlNode``.

        Evaluated on every read, as Word does: an edit to the data is visible
        through the same mapping straight away.
        """
        part = self.custom_xml_part
        if part is None or not self.xpath:
            return None
        return part.select_single_node(self.xpath, self.prefix_mappings)

    @property
    def resolved_part(self) -> CustomXmlPart | None:
        """The part the binding is evaluated against, as Word resolves it, or None. Extension.

        :attr:`custom_xml_part` where the ID names one, else the part the XPath
        fits (CR-014 phase 1c; :func:`~.store_items.resolve`): what the binding
        passes and a control's write read, as Word repairs a stale ID.
        """
        from docx4j_py.model.customxml.store_items import resolve

        return resolve(self._collection(), self.store_item_id, self.xpath, self.prefix_mappings)

    @property
    def resolved_node(self) -> CustomXmlNode | None:
        """The node the binding resolves to in :attr:`resolved_part`, or None. Extension."""
        part = self.resolved_part
        if part is None or not self.xpath:
            return None
        return part.select_single_node(self.xpath, self.prefix_mappings)

    # -- writing it --------------------------------------------------------

    def set_mapping(
        self,
        xpath: str,
        prefix_mappings: str | None = None,
        part: CustomXmlPart | None = None,
    ) -> bool:
        """Bind the control to an XPath. Office JS ``setMapping``.

        The candidates are `part` alone when one is given, and otherwise the
        control's current part first, then the customer's own parts, then Word's
        property stores last. The first that **resolves** the XPath is written;
        if none does, nothing is written and this answers False, which is what
        Word's XML Mapping pane does with a path that matches no node.

        Returns:
            Whether a binding was written.

        Raises:
            BindingError: ``binding.one_paragraph``, a block or cell control of
                a value kind holding more than one paragraph (CR-014 section
                3.3); ``binding.bound_row`` or ``binding.bound_cells``, a
                control round a table row or several cells, which Word repairs
                once bound (CR-049 section 7.1). A repeating section and the
                other containers are bound there as before.
        """
        with self._recording("xml_mapping.set_mapping") as change:
            for candidate in [part] if part is not None else self._candidates():
                if candidate is None:
                    continue
                node = candidate.select_single_node(xpath, prefix_mappings)
                if node is None:
                    continue
                self._write(xpath, prefix_mappings or "", candidate.id, node.text)
                change.touched(self.control.address)
                change.text(after=xpath)
                return True
            change.warn(f"{xpath!r} selects nothing in any custom XML part; nothing was written")
            return False

    def set_mapping_by_node(self, node: CustomXmlNode) -> bool:
        """Bind the control to a node, by its canonical XPath. Office JS ``setMappingByNode``.

        Succeeds but for :meth:`set_mapping`'s refusal: the node is there, so
        its own path resolves.

        Raises:
            BindingError: as :meth:`set_mapping`.
        """
        with self._recording("xml_mapping.set_mapping_by_node") as change:
            if node.attribute is not None:
                canonical = canonical_xpath_of((node.element, node.attribute))
            else:
                canonical = canonical_xpath_of(node.element)
            self._write(canonical.xpath, canonical.prefix_mappings, node.owner_part.id, node.text)
            change.touched(self.control.address)
            change.text(after=canonical.xpath)
            return True

    def delete(self) -> None:
        """Remove the binding, keeping the content the control shows. Office JS ``delete``.

        A plain-text control round a table row or several cells, a table's
        included, loses its ``w:text`` too: Word repairs one whether or not it
        is bound (CR-049 sections 7.2 and 7.3), and opens a rich-text one.
        """
        from docx4j_py.model.content.controls import holds_rows_or_cells

        with self._recording("xml_mapping.delete") as change:
            change.text(before=self.xpath)
            self.control.remove_property("dataBinding", (W_NS, W15_NS))
            if holds_rows_or_cells(self.control) and self.control.remove_property("text", W_NS):
                change.warn("the control is round a table row or several cells, so its plain-text type went too: Word repairs one")
            change.touched(self.control.address)

    def _recording(self, operation: str) -> Any:
        """The report every write here opens (CR-003 section 17.9)."""
        from docx4j_py.model.content.reports import recording

        return recording(self.control.parent_body, operation)

    def to_dict(self) -> dict[str, Any]:
        """A JSON-ready summary: what a tool result says about a mapping."""
        return {
            "is_mapped": self.is_mapped,
            "xpath": self.xpath,
            "prefix_mappings": self.prefix_mappings,
            "store_item_id": self.store_item_id,
            "resolves": self.custom_xml_node is not None,
        }

    # -- helpers -----------------------------------------------------------

    def _collection(self) -> Any:
        from docx4j_py.model.customxml.parts import custom_xml_parts_of

        package = getattr(self.control.parent_body, "package", None)
        return custom_xml_parts_of(package) if package is not None else None

    def _candidates(self) -> list[CustomXmlPart]:
        collection = self._collection()
        if collection is None:
            return []
        current = self.custom_xml_part
        rest = [part for part in collection.items if part is not current]
        out: list[CustomXmlPart] = [current] if current is not None else []
        out.extend(part for part in rest if not part.built_in)
        out.extend(part for part in rest if part.built_in)
        return out

    def _write(self, xpath: str, prefix_mappings: str, store_item_id: str, value: str) -> None:
        """Write the binding, in the namespace the control already uses; `value` is what its node holds.

        A control Word bound with ``w15:dataBinding`` --- a repeating section, a
        rich-text control bound to a container --- keeps that spelling, because
        replacing it with ``w:dataBinding`` would leave Word with two bindings
        or a container it no longer repeats. Everything else gets
        ``w:dataBinding``, which is what Word writes for a text control.

        **``w:dataBinding`` makes a block control plain text to Word**, which
        holds it to one paragraph, so a control of a value kind (no type,
        ``w:text``, ``w:richText``, a list, a date or a check box) holding anything else is refused, before
        anything changes (CR-014 section 3.3, Q4; core-ts section 61.6): Word
        could not open the file. So is a control round a table row or several
        cells, whatever it holds (CR-049 Q2).

        Raises:
            BindingError: ``binding.one_paragraph``, ``binding.bound_row``,
                ``binding.bound_cells``, or ``binding.nested_control`` for one
                that holds another control.
        """
        existing = self.data_binding
        namespace = W_NS
        if existing is not None:
            from docx4j_py.traversal import element_name

            name = element_name(existing) or ""
            if name.startswith(f"{{{W15_NS}}}"):
                namespace = W15_NS
        if namespace == W_NS:
            self._refuse_rows_and_cells()
            self._refuse_second_block()
        self._refuse_inner_controls(namespace, value)
        self.control.remove_property("dataBinding", (W_NS, W15_NS))
        if namespace == W15_NS:
            from docx4j_py.model.content.compatibility import warn_below
            from docx4j_py.model.content.reports import current_recorder
            from docx4j_py.w15 import el as w15_el

            # CR-003 section 17.11: w15 is Word 2013's, and this control is one
            # of the two kinds Word binds that way
            package = getattr(self.control.parent_body, "package", None)
            warn_below(
                package,
                current_recorder(package),
                "a w15:dataBinding (the binding of a repeating section or a container)",
            )
            binding = w15_el.dataBinding(xpath=xpath, store_item_id=store_item_id)
        else:
            binding = el.dataBinding(xpath=xpath, store_item_id=store_item_id)
        if prefix_mappings:
            binding.prefix_mappings = prefix_mappings
        self.control.put_property(binding)

    def _refuse_rows_and_cells(self) -> None:
        """A control round a table row or several cells takes no ``w:dataBinding``: Word repairs the file (CR-049 Q2)."""
        from docx4j_py.model.content.controls import holds_rows_or_cells
        from docx4j_py.model.content.errors import BindingError
        from docx4j_py.model.customxml.bindings import CONTAINER_KINDS

        control = self.control
        if control.form == "block" or sdt_kind_of(control.sdt_pr) in CONTAINER_KINDS or not holds_rows_or_cells(control):
            return  # a block control round a table is refused as holding more than one paragraph
        row = control.form == "row"
        raise BindingError(
            f"xml_mapping.set_mapping refused: the control is round {'a table row' if row else 'several table cells'}, "
            "and Word finds a file with such a control bound damaged",
            code="binding.bound_row" if row else "binding.bound_cells",
            hint="put a content control in each cell, or round one cell, and bind that",
        )

    def _refuse_second_block(self) -> None:
        """A block or cell control of a value kind holding more than one paragraph takes no ``w:dataBinding``.

        CR-014 section 3.3; CR-049. A list, a date and a check box too, since its section 15.
        """
        from docx4j_py.model.content.controls import (
            cells_of_control,
            holds_one_paragraph,
            one_paragraph_error,
        )
        from docx4j_py.model.customxml.places import VALUE_KINDS

        control = self.control
        if sdt_kind_of(control.sdt_pr) not in VALUE_KINDS:
            return
        one_cell = control.form == "cell" and len(cells_of_control(control)) == 1
        if control.form != "block" and not one_cell:
            return  # a run's holds no block; a row, or several cells, was refused already
        if not holds_one_paragraph(control):
            raise one_paragraph_error(
                "xml_mapping.set_mapping",
                hint="reduce the control to one paragraph first, or leave it unbound",
            )

    def _refuse_inner_controls(self, namespace: str, value: str) -> None:
        """A control of a value kind that holds another takes no binding: Word repairs the file, and deletes the inner one.

        The policy's rule 8 (CR-049 section 15; round ``cr014-nc``). Word
        2013's rich-text binding, a ``w15:dataBinding`` with no type, takes one
        where its node holds a whole document. Where that holds plain text, Word
        opens the file silently and the inner control is gone (``w15-para``).
        """
        from docx4j_py.model.content.controls import is_flat_opc
        from docx4j_py.model.content.errors import BindingError
        from docx4j_py.model.customxml.places import VALUE_KINDS, holds_a_control

        control = self.control
        kind = sdt_kind_of(control.sdt_pr)
        if kind not in VALUE_KINDS or not holds_a_control(control.element):
            return
        if namespace == W15_NS and kind == "RichText" and is_flat_opc(value):
            return
        raise BindingError(
            "xml_mapping.set_mapping refused: the control holds another content control. Word reads a bound control as "
            "plain text, so the inner one is gone when it opens the file",
            code="binding.nested_control",
            hint="bind the controls inside it instead",
        )


def mappings_string(mappings: dict[str, str]) -> str:
    """Word's spelling of a prefix mapping; re-exported for the template module."""
    return format_prefix_mappings(mappings)


def same_part(store_item_id: str, part: CustomXmlPart) -> bool:
    """Whether a ``w:storeItemID`` names a part, braces and case aside."""
    return normalise_id(store_item_id) == normalise_id(part.id)
