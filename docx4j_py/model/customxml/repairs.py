"""A bound content control round more than one value, repaired as ``LoadOptions(repair=...)`` says. CR-049 section 13, WD REQ-207, REQ-509.

Word reads a control with a ``w:dataBinding`` as plain text, which can't hold a
table row or more than one cell. It finds a file with such a control damaged,
and its repair keeps one cell, the value in it: the text of the others goes
(rounds ``cr049-w0`` and ``cr049-w2``; CR-049 sections 7.1 and 7.3). The user
decided on 2026-12-30 what is read instead, for a control round a row, several
cells or a table of several, and for one round a table and a paragraph beside
it, of which Word keeps the last (round ``cr049-d``; section 14):

* ``"refuse"``, the default: nothing is repaired. Every cell's stored text, and
  the binding passes leave the control alone.
* ``"word"``: Word's repair. One cell, holding the value.
* ``"all"``: this package's own. The binding goes and every cell stays, since
  Word's repair deletes content; the control is made rich text, which Word
  opens silently round a table (``unbound-tbl-rich``), where it repairs a
  plain-text one bound or not (``unbound-tbl``, ``unbound-cells``).

:func:`repair_bound_controls` does it once, at the load, so that every reader,
the content API, the binding passes and a save have one document. It reads no
part that holds no such control. What it did is a :class:`BoundControlRepaired`
on ``package.warnings``.

Under ``"word"`` a control whose node the package lacks is left as it is, until
``apply_bindings()`` finds the node there; so is one whose cells' text together
is the value already (Word keeps every cell: ``same-tbl``, ``same-tr-pair``,
``tr-empty-plc``), which is recorded all the same.

Under ``"word"`` a ``w:text`` control bound by ``w15:dataBinding`` is repaired the
same, as Word does it; under ``"all"`` it is left as it is.

OpenDoPE's ``od:RptPosCon`` is never touched: its ``w:dataBinding`` is a
condition on a repeated item's position (``position()=last()``), not a value,
and it stands round rows and cells by design (docx4j CR-106's correction).
"""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Any, ClassVar

from docx4j_py.model.content.controls import (
    cut_bound_rows,
    cut_bound_table,
    holds_more_than_a_value,
    is_bound_table,
    keep_one_paragraph,
    node_holds_flat_opc,
    shows_one_value,
)
from docx4j_py.model.content.errors import BindingError
from docx4j_py.openpackaging.exceptions import Docx4JException
from docx4j_py.wml.sdt import W14_NS, W15_NS, W_NS, is_position_condition, sdt_property

if TYPE_CHECKING:
    from docx4j_py.model.content.controls import ContentControl
    from docx4j_py.model.customxml.bindings import BindingNote

logger = logging.getLogger(__name__)

__all__ = [
    "BoundControlRepaired",
    "cut_as_word",
    "repair_bound_controls",
    "word_repairs",
]

#: The types a control loses with its binding: each is one value, which rows and cells are not.
_VALUE_KINDS = (("text", W_NS), ("date", W_NS), ("dropDownList", W_NS), ("comboBox", W_NS), ("checkbox", W14_NS))


@dataclass(frozen=True, slots=True)
class BoundControlRepaired:
    """A bound content control round a row, several cells or a table of several, repaired at the load: ``binding.repaired``.

    Under ``LoadOptions(repair="word")`` or ``"all"`` only. The text model
    reads it as ``repaired``, ``word`` or ``own``, and where :attr:`differs`
    as ``sdt.binding_differs`` at the control.

    Attributes:
        part_name: the part it is in, ``/word/document.xml``.
        address: the control's address after the load, or None in a text box or a branch.
        xpath: its binding's.
        repair: ``"word"``, cut to one cell holding the value; ``"own"``, the binding gone and every cell kept.
        differs: whether what the control stored was other than its value.
        cells_removed: how many cells and other blocks went.
        text_removed: whether text went with them.
    """

    code: ClassVar[str] = "binding.repaired"

    part_name: str
    address: str | None
    xpath: str
    repair: str
    differs: bool
    cells_removed: int = 0
    text_removed: bool = False
    #: The control's ``w:sdt``, which the text model knows it by.
    element: Any = field(default=None, repr=False, compare=False)

    @property
    def message(self) -> str:
        """What was done, and to which control."""
        where = f"the control at {self.address}" if self.address else "a control in a text box or a branch"
        what = "round a table row, several cells or a table and a paragraph is bound to one value"
        if self.repair == "own":
            return f"{where} in {self.part_name} {what} ({self.xpath}): the binding dropped and every cell kept, this package's own repair"
        if not self.differs:
            return f"{where} in {self.part_name} {what} ({self.xpath}): every cell kept, their text being that value, as Word's repair does"
        lost = ", the text of the others gone" if self.text_removed else ""
        kept = "cut to one cell or paragraph holding it" if self.cells_removed else "the value put in its one cell"
        return f"{where} in {self.part_name} {what} ({self.xpath}): {kept}{lost}, as Word's repair does"

    def to_dict(self) -> dict[str, Any]:
        """The JSON-ready view, for the MCP server: ``code``, the fields and ``message``."""
        return {
            "code": self.code,
            "part_name": self.part_name,
            "address": self.address,
            "xpath": self.xpath,
            "repair": self.repair,
            "differs": self.differs,
            "cells_removed": self.cells_removed,
            "text_removed": self.text_removed,
            "message": self.message,
        }

    def __str__(self) -> str:
        """:attr:`message`."""
        return self.message


def word_repairs(control: ContentControl) -> str | None:
    """What Word's repair does with a control: ``"cut"`` to one cell, ``"keep"`` every cell, or None where this doesn't say.

    None for one it opens silently, one whose value isn't there, and the
    kinds nobody has measured: a date, a list or a check box round rows or
    cells, and one that holds other controls.
    """
    from docx4j_py.model.customxml.bindings import is_container

    if not holds_more_than_a_value(control) or not shows_one_value(control) or is_position_condition(control.sdt_pr):
        return None
    if node_holds_flat_opc(control):
        return None
    if not is_bound_table(control) and is_container(control):
        return None
    value = _value_of(control)
    if value is None:
        return None
    return "keep" if _stored_text(control) == _one_line(value) else "cut"


def _value_of(control: ContentControl) -> str | None:
    """What a control's binding selects, a node of the custom XML or a document property; None for nothing.

    None too for an XPath that can't be evaluated, which is no reason to fail a load.
    """
    from docx4j_py.model.text.bound_values import (
        CORE_PROPERTIES_STORE_ITEM_ID,
        EXTENDED_PROPERTIES_STORE_ITEM_ID,
        BoundValues,
        text_binding,
    )

    mapping = control.xml_mapping
    try:
        node = mapping.resolved_node
    except BindingError:
        return None
    if node is not None:
        return node.text
    if (mapping.store_item_id or "").upper() not in (CORE_PROPERTIES_STORE_ITEM_ID, EXTENDED_PROPERTIES_STORE_ITEM_ID):
        return None
    return BoundValues(getattr(control.parent_body, "package", None)).value(text_binding(control.sdt_pr))


def _one_line(text: str) -> str:
    return "".join(text.split("\n")).strip()


def _stored_text(control: ContentControl) -> str:
    """The text of all a control's cells together, none where it shows its placeholder: what Word compares the value with."""
    return "" if control.is_showing_placeholder else _one_line(control.docx4j_text)


def cut_as_word(control: ContentControl) -> tuple[ContentControl, BindingNote | None, int]:
    """A control :func:`word_repairs` says is ``"cut"``, cut to one cell, its value still to be written.

    Returns:
        The control, a new view where it stood round a row; the note saying
        what went, None where nothing could be cut; and how many cells and
        other blocks that is.
    """
    from docx4j_py.model.customxml.bindings import CELL_TEXT_REMOVED, BindingNote

    if control.form == "block":
        cut = cut_bound_table(control)
        found = None if cut is None else (control, *cut)
    else:
        found = cut_bound_rows(control)
    if found is None:
        return control, None, 0
    control, count, text = found
    keep_one_paragraph(control)
    s = "" if count == 1 else "s"
    if count:
        code = CELL_TEXT_REMOVED if text else "binding.cells_removed"
        gone = f"{count} other cell{s} or block{s} removed{', with the text in them' if text else ''}"
        return control, BindingNote(code, f"the control was round more than one cell: {gone}, as Word's repair does"), count
    return control, BindingNote("binding.moved_to_cell", "the control was round a table row, and is now round its one cell"), 0


def repair_bound_controls(package: Any) -> list[BoundControlRepaired]:
    """Repairs every such control of the main part, the headers and the footers, as the package's load options say.

    The parts :func:`~docx4j_py.model.customxml.bindings.apply_bindings` binds.
    One that can't be read is left, to be refused where it is read.
    """
    from docx4j_py.model.customxml.bindings import (
        bound_bodies,
        every_control_of,
        story_parts_of,
    )

    repair = {"word": _repair_as_word, "all": _repair_our_way}.get(package.load_options.repair)
    w15 = package.load_options.repair == "word"
    parts = [part for part in story_parts_of(package) if _may_hold_one(part, w15)] if repair is not None else []
    if repair is None or not parts:
        return []
    out: list[BoundControlRepaired] = []
    bodies: list[Any] = []
    for part in parts:
        try:
            bodies += bound_bodies(package, [part])
        except Docx4JException:  # a strict load's part holding what the model lacks: refused where it is read, not here
            continue
    for body in bodies:
        name = str(body.part.part_name)
        for control, place in every_control_of(package, [body]):
            record = repair(control, name, place is None) if holds_more_than_a_value(control) else None
            if record is not None:
                out.append(record)
                logger.warning("%s", record.message)
    package.changes.clear()  # the load's, not an edit of the caller's
    return out


def _repair_as_word(control: ContentControl, part_name: str, listed: bool) -> BoundControlRepaired | None:
    """Word's repair: one cell holding the value, or every cell where their text is the value."""
    from docx4j_py.model.customxml.bindings import (
        CELL_TEXT_REMOVED,
        apply_binding_to,
        runs_for_value,
    )

    does = word_repairs(control)
    if does is None:
        return None
    xpath = control.xml_mapping.xpath
    note, count = None, 0
    if does == "cut":
        value = (_value_of(control) or "").strip()
        control, note, count = cut_as_word(control)
        if note is None:
            return None
        if control.xml_mapping.resolved_node is None:  # a document property's, which the binding pass doesn't write
            control.set_bound_content(runs_for_value(value, control.run_properties, control.is_multi_line) if value else [], False)
        elif value or sdt_property(control.sdt_pr, "placeholder", W_NS) is not None:
            apply_binding_to(control)
        else:
            control.set_bound_content([], False)  # Word shows spaces, and no prompt where the control names none (``tr-empty``)
    text = note is not None and note.code == CELL_TEXT_REMOVED
    return BoundControlRepaired(
        part_name, control.address if listed else None, xpath, "word", does == "cut", count, text, control.element
    )


def _repair_our_way(control: ContentControl, part_name: str, listed: bool) -> BoundControlRepaired | None:
    """This package's repair: the binding gone, and a type that is one value with it, every cell kept."""
    from docx4j_py.model.text.bound_values import BoundValues, text_binding

    pr = control.sdt_pr
    if pr is None or sdt_property(pr, "dataBinding", W_NS) is None or is_position_condition(pr):
        return None
    if node_holds_flat_opc(control):
        return None
    binding = text_binding(pr)
    if binding is None:
        return None
    values = BoundValues(getattr(control.parent_body, "package", None))
    value = values.value(binding)
    shown = values.shown(pr, value) if value is not None else None
    differs = shown is not None and _one_line(shown) != _stored_text(control)
    xpath = control.xml_mapping.xpath
    for name, namespace in (("dataBinding", W_NS), *_VALUE_KINDS):
        control.remove_property(name, namespace)
    return BoundControlRepaired(
        part_name, control.address if listed else None, xpath, "own", differs, element=control.element
    )


def _may_hold_one(part: Any, w15: bool) -> bool:
    """Whether a part's XML holds a bound control round more than one value, asked without the model.

    One bound by ``w15:dataBinding`` counts where `w15` says so, and it is a ``w:text``.
    """
    from lxml import etree

    try:
        data = part.read_xml()
        if b"dataBinding" not in data and b"&#" not in data and not data.startswith((b"\xff\xfe", b"\xfe\xff")):
            return False
        root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, huge_tree=True))
    except Exception:  # noqa: BLE001 - refused when it is read
        return False
    w = f"{{{W_NS}}}"
    for sdt in root.iter(f"{w}sdt"):
        content = sdt.find(f"{w}sdtContent")
        pr = sdt.find(f"{w}sdtPr")
        if content is None or pr is None:
            continue
        as_text = w15 and pr.find(f"{w}text") is not None and pr.find(f"{{{W15_NS}}}dataBinding") is not None
        if pr.find(f"{w}dataBinding") is None and not as_text:
            continue
        tag = pr.find(f"{w}tag")
        if tag is not None and "od:RptPosCon" in (tag.get(f"{w}val") or ""):
            continue
        if content.find(f"{w}tr") is not None:
            return True
        if content.find(f"{w}tbl") is not None and len(content.findall(f"{w}tbl")) + len(content.findall(f"{w}p")) > 1:
            return True
        outside = next(sdt.iterancestors(f"{w}tc"), None)
        own = (cell for cell in content.iter(f"{w}tc") if next(cell.iterancestors(f"{w}tc"), None) is outside)
        if next(own, None) is not None and next(own, None) is not None:
            return True
    return False
