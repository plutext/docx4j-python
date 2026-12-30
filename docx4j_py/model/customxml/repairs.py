"""A content control bound round more than one value's place, repaired as ``LoadOptions(repair=...)`` says. WD REQ-207, REQ-509.

CR-049 sections 13 to 15, and the policy they follow
(:mod:`~docx4j_py.model.customxml.places`). Word reads a control with a
``w:dataBinding`` as plain text, which can't hold a table row, more than one
cell, a table inside a cell, a second paragraph or another control. It finds a
file with such a control damaged, and its repair keeps one cell or paragraph,
the value in it: the rest goes. The user decided on 2026-12-30 what is read
instead:

* ``"refuse"``, the default: nothing is repaired. What the control holds is read
  as it is stored, and the binding passes leave it alone.
* ``"word"``: Word's repair. One place, holding the value. A control that holds
  nothing but another is taken from round it, as Word does.
* ``"all"``: this package's own. The binding goes and everything stays, since
  Word's repair deletes content, and the control is made rich text, which Word
  opens silently round a table (``unbound-tbl-rich``), where it repairs a
  plain-text one bound or not.

**By a** ``w15:dataBinding`` **with no type,** Word 2013's rich-text binding, Word
opens such a file silently, and deletes all but the value just the same where
the node holds plain text (round ``cr049-e``, the ``w15r-`` files). So both modes
act on one too, unless its node holds a whole document, or isn't there to say.
Word also joins to the value what follows the control, the next row's first cell
or the next paragraph, which is damage and isn't followed.

**Several paragraphs** are one value's lines, and both modes leave one paragraph
holding it. By ``w15:dataBinding`` Word opens them silently, joining the next
paragraph to the one it keeps (``block-two-w15``); one whose OpenDoPE tag says it
holds XHTML or a Word document isn't cut.

**Where Word keeps everything** --- what is stored is the value already, an empty
value while the placeholder shows, or a binding to the element holding the
values of the controls inside --- ``"word"`` cuts to one place only where
nothing but empty paragraphs would go; else the control is left, binding and
all, since Word's repair would delete a label or a picture Word itself keeps.

**When.** :func:`repair_bound_controls` runs at the load, again before each
``apply_bindings()``, and before each save, since data put in after the load can
make a control one that needs it: so every reader, the content API, the binding
passes and a save have one document, by the data it holds then. A part never
read is read only if it may hold such a control. The file is never touched; a
save writes the repair. What was done is a :class:`BoundControlRepaired` on
``package.warnings``.

Left alone in every mode: a control whose node holds a whole document; under
``"word"`` one whose value the package lacks, a check box whose value Word leaves
alone, and one whose only inner controls state OpenDoPE structure, a condition
this package doesn't decide.
OpenDoPE's ``od:RptPosCon`` is never one: its binding is a condition.
"""

from __future__ import annotations

import logging
from dataclasses import dataclass, field, replace
from typing import TYPE_CHECKING, Any, ClassVar

from docx4j_py.model.content.controls import (
    cut_bound_rows,
    cut_bound_table,
    empty_places_beside,
    empty_the_place,
    is_value_control,
    node_holds_flat_opc,
    other_blocks_of,
)
from docx4j_py.model.content.errors import BindingError
from docx4j_py.model.customxml.places import (
    CELLS,
    CONTROLS,
    NESTED_TABLE,
    ROW,
    TABLE,
    holds_a_control,
    holds_only_controls,
    is_document_link,
    shape_of,
    value_link,
)
from docx4j_py.openpackaging.exceptions import Docx4JException
from docx4j_py.wml.sdt import W14_NS, W15_NS, W_NS, sdt_kind_of, sdt_property

if TYPE_CHECKING:
    from docx4j_py.model.content.controls import ContentControl
    from docx4j_py.model.customxml.bindings import BindingNote

logger = logging.getLogger(__name__)

__all__ = [
    "PARAGRAPHS",
    "BoundControlRepaired",
    "repair_bound_controls",
]

#: The shape of a control round several paragraphs, beside :func:`~.places.shape_of`'s.
PARAGRAPHS = "paragraphs"

#: What each shape is called in a message.
_ROUND = {
    ROW: "a table row",
    CELLS: "several cells",
    TABLE: "a table of several cells, or a table and a paragraph",
    NESTED_TABLE: "a cell that holds a table",
    CONTROLS: "other content controls",
    PARAGRAPHS: "several paragraphs",
}

#: The types a control loses with its binding: each is one value, which rows and cells are not.
_VALUE_TYPES = (("text", W_NS), ("date", W_NS), ("dropDownList", W_NS), ("comboBox", W_NS), ("checkbox", W14_NS))

_ALTERNATE = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"

#: How often a body is looked at: each look but the last repaired something, and a repair leaves less to repair.
_MAX_LOOKS = 20

#: The relationship a signed package has.
_SIGNATURE = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin"


@dataclass(frozen=True, slots=True)
class BoundControlRepaired:
    """A content control bound round more than one value's place, repaired: ``binding.repaired``.

    Under ``LoadOptions(repair="word")`` or ``"all"`` only. The text model
    reads it as ``repaired``, ``word`` or ``own``, and where :attr:`differs`
    as ``sdt.binding_differs`` at the control.

    Attributes:
        part_name: the part it is in, ``/word/document.xml``.
        address: the control's address after the repair, or None in a text box or a branch.
        xpath: its binding's.
        repair: ``"word"``, one place holding the value; ``"own"``, the binding gone and everything kept.
        differs: whether what the control stored was other than its value.
        cells_removed: how many cells and other blocks went.
        text_removed: whether text went with them.
        shape: what it was round: ``row``, ``cells``, ``table``, ``nested_table``, ``controls`` or ``paragraphs``.
        breaks_signature: whether the package is signed, so that a save with the repair breaks the signature.
    """

    code: ClassVar[str] = "binding.repaired"

    part_name: str
    address: str | None
    xpath: str
    repair: str
    differs: bool
    cells_removed: int = 0
    text_removed: bool = False
    shape: str = ""
    breaks_signature: bool = False
    #: The control's ``w:sdt``, which the text model knows it by; the one that was inside it where it was taken away.
    element: Any = field(default=None, repr=False, compare=False)
    _was_moved: bool = field(default=False, repr=False, compare=False)
    _was_taken_away: bool = field(default=False, repr=False, compare=False)
    #: The value one left as it is was judged by.
    _value: str | None = field(default=None, repr=False, compare=False)

    @property
    def is_left(self) -> bool:
        """Whether the control is as it was, Word's repair keeping everything in it too."""
        return self.repair == "word" and not self.differs and not self.cells_removed and not self._was_moved

    @property
    def message(self) -> str:
        """What was done, and to which control."""
        where = f"the control at {self.address}" if self.address else "a control in a text box or a branch"
        what = f"{where} in {self.part_name}, round {_ROUND.get(self.shape, 'more than one place')}, is bound to one value ({self.xpath})"
        return f"{what}: {self._done()}{self._signature()}"

    def _done(self) -> str:
        if self.repair == "own":
            return "the binding dropped and everything in it kept, this package's own repair"
        if self._was_taken_away:
            return "it was taken from round the controls it held, as Word does"
        if self.is_left:
            return "what it holds kept, being that value, as Word does"
        if not self.cells_removed:
            return "the value put in its one cell, as Word does"
        s = "" if self.cells_removed == 1 else "s"
        lost = ", with the text in them" if self.text_removed else ""
        return (
            f"cut to one cell or paragraph holding it, {self.cells_removed} other cell{s} or block{s} removed{lost}, "
            "as Word does"
        )

    def _signature(self) -> str:
        return ". The package is signed: a save with this repair breaks its signature" if self.breaks_signature else ""

    def notes(self) -> list[BindingNote]:
        """What the repair did, for the entry of the pass that made it."""
        from docx4j_py.model.customxml.bindings import CELL_TEXT_REMOVED, BindingNote

        if self.shape == PARAGRAPHS:
            code = "binding.blocks_removed"
        elif self.text_removed:
            code = CELL_TEXT_REMOVED
        else:
            code = "binding.cells_removed" if self.cells_removed else "binding.repaired"
        if self._was_moved and code == "binding.repaired":
            code = "binding.moved_to_cell"
        return [BindingNote(code, f"the control was round {_ROUND[self.shape]}: {self._done()}")]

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
            "shape": self.shape,
            "breaks_signature": self.breaks_signature,
            "message": self.message,
        }

    def __str__(self) -> str:
        """:attr:`message`."""
        return self.message


# -- which, and what its value is ------------------------------------------------------


def _needs_repair(control: ContentControl) -> str | None:
    """What a control linked to one value is round that Word cuts to the value, by a repair or silently; or None."""
    from docx4j_py.model.text.bound_values import holds_rich_content

    link = value_link(control.sdt_pr)
    if link is None or node_holds_flat_opc(control):
        return None
    shape = shape_of(control.element)
    if shape is not None:
        return shape
    if holds_a_control(control.element):
        return None  # OpenDoPE's structure alone: the condition is not this package's to decide
    if link == "w15" and holds_rich_content(getattr(sdt_property(control.sdt_pr, "tag", W_NS), "val", None)):
        return None  # XHTML's paragraphs, or a Word document's, are no one value's lines
    return PARAGRAPHS if other_blocks_of(control) else None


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


def _shown(control: ContentControl, value: str) -> str | None:
    """What a control shows for its value (:meth:`~docx4j_py.model.text.bound_values.BoundValues.shown`); None for a box left alone."""
    from docx4j_py.model.text.bound_values import BoundValues

    return BoundValues(getattr(control.parent_body, "package", None)).shown(control.sdt_pr, value)


def _one_line(text: str) -> str:
    return "".join(text.split("\n")).strip()


def _stored_text(control: ContentControl) -> str:
    """The text of all a control holds, none where it shows its placeholder: what Word compares the value with."""
    return "" if control.is_showing_placeholder else _one_line(control.docx4j_text)


def _is_bound_to_a_parent(control: ContentControl) -> bool:
    """Whether a control's node holds elements, as one bound to the element round its inner controls' values does (``parent-para``)."""
    try:
        node = control.xml_mapping.resolved_node
    except BindingError:  # pragma: no cover - its value was read
        return False
    if node is None or node.attribute is not None or node.text_kind is not None:
        return False
    return any(isinstance(child.tag, str) for child in node.element)


# -- the pass --------------------------------------------------------------------------


def repair_bound_controls(package: Any) -> list[BoundControlRepaired]:
    """Repairs every such control of the main part, the headers and the footers, as the package's load options say.

    The parts :func:`~docx4j_py.model.customxml.bindings.apply_bindings` binds.
    One that can't be read is left, to be refused where it is read. Each record
    goes on ``package.warnings``.
    """
    from docx4j_py.model.customxml.bindings import bound_bodies, story_parts_of

    options = getattr(package, "load_options", None)
    repair = {"word": _repair_as_word, "all": _repair_our_way}.get(getattr(options, "repair", None) or "")
    if repair is None or not hasattr(package, "main_document_part"):
        return []
    parts = [part for part in story_parts_of(package) if part.is_unmarshalled or _may_hold_one(part)]
    if not parts:
        return []
    out: list[BoundControlRepaired] = []
    bodies: list[Any] = []
    for part in parts:
        try:
            bodies += bound_bodies(package, [part])
        except Docx4JException:  # a strict load's part holding what the model lacks: refused where it is read, not here
            continue
    mark = len(package.changes)
    signed = package.relationships_part.get_relationship_by_type(_SIGNATURE) is not None
    left = {id(r.element): r for r in package._load_warnings if isinstance(r, BoundControlRepaired) and r.is_left}
    for body in bodies:
        for _ in range(_MAX_LOOKS):
            made = _repair_body(body, repair, signed, left)
            out += made
            left |= {id(record.element): record for record in made if record.is_left}
            if all(record.is_left for record in made):
                break  # else an inner one's repair may have changed what an outer one is round
    del package.changes[mark:]  # not an edit of the caller's
    package._load_warnings.extend(out)
    for record in out:
        logger.warning("%s", record.message)
    return out


def _repair_body(body: Any, repair: Any, signed: bool, left: dict[int, BoundControlRepaired]) -> list[BoundControlRepaired]:
    """Repairs one body's; `left` is what an earlier look left as it was, by the element's id.

    Such a one stays left while its value is the same: Word goes by the text
    in the file, and filling the controls inside it changes that.
    """
    from docx4j_py.model.content.controls import control_view_of
    from docx4j_py.model.customxml.bindings import _top_of, every_control_of

    name = str(body.part.part_name)
    out: list[BoundControlRepaired] = []
    found = [(control, place is None, _top_of(control.element)) for control, place in every_control_of(None, [body])]
    for control, listed, top in found:
        if value_link(control.sdt_pr) is None or _top_of(control.element) is not top:
            continue  # it went with what a repair took out
        # the live list it is in now: a control round it may have been taken away
        control = control_view_of(control.element, control.parent_body) or control
        before = left.get(id(control.element))
        if before is not None and before._value == _value_of(control):
            continue
        shape = _needs_repair(control)
        record = repair(control, shape) if shape is not None else None
        if record is not None:
            address = _address_of(record.element, control) if listed else None
            out.append(replace(record, part_name=name, address=address, shape=shape, breaks_signature=signed))
    return out


def _address_of(element: Any, control: ContentControl) -> str | None:
    from docx4j_py.model.content.controls import control_view_of

    view = control_view_of(element, control.parent_body)
    return view.address if view is not None else None


def _repair_as_word(control: ContentControl, shape: str) -> BoundControlRepaired | None:
    """Word's repair: one place holding the value, or everything where Word keeps it; None where this doesn't say."""
    value = _value_of(control)
    if value is None:
        return None
    if shape == PARAGRAPHS:
        return _one_paragraph(control, value)
    shown = value if sdt_kind_of(control.sdt_pr) in ("RichText", "PlainText") else _shown(control, value)
    if shown is None:
        return None  # a check box Word leaves alone
    if holds_a_control(control.element) and not holds_a_control(control.element, structure_counts=False):
        return None  # a row or a table holding a condition nobody has decided
    xpath = control.xml_mapping.xpath
    if holds_only_controls(control.element) and not is_document_link(control.sdt_pr):  # that one Word keeps (``w15r-block``)
        inner = _take_away(control)
        return BoundControlRepaired("", None, xpath, "word", True, element=inner, _was_taken_away=True)
    if _stored_text(control) == _one_line(shown) or _is_bound_to_a_parent(control):
        return _keep_as_word(control, shape, xpath)
    count, text, moved = 0, False, False
    if shape in (ROW, CELLS, TABLE):
        cut = _cut(control)
        if cut is None:
            return None
        moved = cut[0] is not control
        control, count, text = cut
    more, more_text = empty_the_place(control)
    _write(control, value)
    return BoundControlRepaired(
        "", None, xpath, "word", True, count + more, text or more_text, element=control.element, _was_moved=moved
    )


def _cut(control: ContentControl) -> tuple[ContentControl, int, bool] | None:
    """A control round a row, cells or a table cut to one place, its value still to be written."""
    if control.form != "block":
        return cut_bound_rows(control)
    done = cut_bound_table(control)
    return None if done is None else (control, *done)


def _keep_as_word(control: ContentControl, shape: str | None, xpath: str) -> BoundControlRepaired | None:
    """One Word keeps everything of: cut to one place where only empty paragraphs go, else left, binding and all."""
    count, moved = 0, False
    while shape not in (None, PARAGRAPHS):
        beside = empty_places_beside(control)
        if beside is None or (not beside and shape != ROW):
            break
        if shape in (ROW, CELLS, TABLE):
            cut = _cut(control)
            if cut is None:
                break
            moved = moved or cut[0] is not control
            control, count = cut[0], count + cut[1]
        else:
            for block in beside:
                holder = control.content if any(item is block for item in control.content) else block.parent.content
                del holder[next(i for i, item in enumerate(holder) if item is block)]
            count += len(beside)
        shape = _needs_repair(control)  # the one cell left may hold a table, or a second paragraph
    if shape == PARAGRAPHS and (count or moved):
        count += len(other_blocks_of(control))
        _write(control, _value_of(control) or "")
    return BoundControlRepaired(
        "", None, xpath, "word", False, count, False, element=control.element, _was_moved=moved, _value=_value_of(control)
    )


def _one_paragraph(control: ContentControl, value: str) -> BoundControlRepaired | None:
    """A control round several paragraphs, with one holding its value: both modes'."""
    from docx4j_py.traversal import text_of

    shown = _shown(control, value)
    if shown is None:
        return None  # a check box Word leaves alone
    if is_value_control(control) and control.form == "cell" and _stored_text(control) == _one_line(shown):
        return None  # Word opens it silently (``same-tc-two``); at block level, and a list's, it doesn't (``block-same-list``)
    gone = other_blocks_of(control)
    count, text = len(gone), any(text_of(block).strip() for block in gone)
    differs = _stored_text(control) != _one_line(shown)
    _write(control, value)
    return BoundControlRepaired("", None, control.xml_mapping.xpath, "word", differs, count, text and differs, element=control.element)


def _write(control: ContentControl, value: str) -> None:
    """The value put in a control's one place, as the binding pass puts it, and by this where that pass doesn't.

    It doesn't write a document property's, nor a run-level ``w:richText``'s,
    which Word's repair does (``run-rich``).
    """
    from docx4j_py.model.customxml.bindings import apply_binding_to, runs_for_value

    value = value.strip()
    if not value and sdt_property(control.sdt_pr, "placeholder", W_NS) is None:
        control.set_bound_content([], False)  # Word shows spaces, and no prompt where the control names none (``tr-empty``)
    elif control.xml_mapping.resolved_node is None or not apply_binding_to(control)[0]:
        runs = runs_for_value(_shown(control, value) or "", control.run_properties, control.is_multi_line) if value else []
        control.set_bound_content(runs, False)


def _take_away(control: ContentControl) -> Any:
    """The control taken from round the controls it holds, which stand in its place; the first of them."""
    from docx4j_py.child import link_parents
    from docx4j_py.wml import SdtBlock

    held = list(control.content)
    index = next(i for i, item in enumerate(control.container) if item is control.element)
    parent = control.element.parent
    del control.content[:]
    control.container[index : index + 1] = held
    if parent is not None:
        link_parents(parent)
    return next(item for item in held if isinstance(item, SdtBlock))


def _repair_our_way(control: ContentControl, shape: str) -> BoundControlRepaired | None:
    """This package's repair: the binding gone, and a type that is one value with it, and everything kept.

    Several paragraphs are one value's lines, and keep one. A
    ``w15:dataBinding`` with no type goes too, since its node holds plain text
    here (:func:`_needs_repair`) and Word deletes the rest without a prompt
    (``w15r-row``); where there is no node to say so, it is left.
    """
    pr = control.sdt_pr
    value = _value_of(control)
    if shape == PARAGRAPHS:
        return None if value is None else _one_paragraph(control, value)
    if value is None and is_document_link(pr):
        return None
    shown = _shown(control, value) if value is not None else None
    differs = shown is not None and _one_line(shown) != _stored_text(control)
    xpath = control.xml_mapping.xpath
    for name, namespace in (("dataBinding", (W_NS, W15_NS)), *_VALUE_TYPES):
        control.remove_property(name, namespace)
    return BoundControlRepaired("", None, xpath, "own", differs, element=control.element)


def _links_a_document(part: Any, binding: Any) -> bool:
    """Whether a ``w15:dataBinding``, an element of the part's XML, selects a node holding a whole document."""
    from docx4j_py.model.content.controls import is_flat_opc
    from docx4j_py.model.customxml.parts import custom_xml_parts_of
    from docx4j_py.model.customxml.store_items import resolve

    given = {name.rpartition("}")[2]: value for name, value in binding.attrib.items()}
    xpath, prefixes = given.get("xpath") or "", given.get("prefixMappings") or ""
    try:
        store = resolve(custom_xml_parts_of(part.package), given.get("storeItemID") or "", xpath, prefixes)
        node = store.select_single_node(xpath, prefixes) if store is not None and xpath else None
    except (BindingError, Docx4JException):
        return False
    return node is not None and is_flat_opc(node.text)


def _may_hold_one(part: Any) -> bool:
    """Whether a part's XML may hold a control this would repair, asked without the model: never no for one that does."""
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
        content, pr = sdt.find(f"{w}sdtContent"), sdt.find(f"{w}sdtPr")
        if content is None or pr is None:
            continue
        binding = pr.find(f"{w}dataBinding")
        if binding is None:
            binding = pr.find(f"{{{W15_NS}}}dataBinding")
            if binding is None or _links_a_document(part, binding):
                continue  # what a document holds is its own; a control in it is looked at by itself
        tag = pr.find(f"{w}tag")
        if tag is not None and "od:RptPosCon" in (tag.get(f"{w}val") or ""):
            continue
        # round a row, or another control or a wrapper, which this doesn't look into
        if any(next(content.iter(name), None) is not None for name in (f"{w}sdt", f"{w}customXml", _ALTERNATE)):
            return True
        outside = next(sdt.iterancestors(f"{w}tc"), None)
        cells = [cell for cell in content.iter(f"{w}tc") if next(cell.iterancestors(f"{w}tc"), None) is outside]
        beside = sum(1 for child in content if child.tag in (f"{w}p", f"{w}tbl"))
        if content.find(f"{w}tr") is not None or len(cells) > 1 or (cells and beside > 1):
            return True
        # a second block in its one place, or a table in a cell
        held = [child.tag for child in (cells[0] if cells else content) if child.tag in (f"{w}p", f"{w}tbl")]
        if len(held) > 1 or (cells and f"{w}tbl" in held):
            return True
    return False
