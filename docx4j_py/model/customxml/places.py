"""What a content control linked to one value stands round: one value's place, or more. CR-049 section 15.

docx4j's ``LinkedPlace`` (its CR-106), and the policy the user settled on
2026-12-30 for docx4j, docx4j-core-ts and this package
(``../docx4j-portfolio/docs/bound_controls_round_more_than_one_value.md``).

A control linked to a node, by ``w:dataBinding`` or ``w15:dataBinding``, shows
that node's value. Round one paragraph, several (the lines of an old value), one
cell or a table of one cell, there is one place for it. Round more than that,
Word repairs the file and keeps the value alone. So such a control is:

* **never filled**, and its text never written to the data
  (:func:`~docx4j_py.model.customxml.bindings.apply_bindings`,
  :func:`~docx4j_py.model.customxml.bindings.update_from_content_controls`);
* **read as it is stored**, flagged (:mod:`docx4j_py.model.text.extractor`);
* **repaired** only where the caller asked, by ``LoadOptions(repair=...)``
  (:mod:`~docx4j_py.model.customxml.repairs`);
* **never made** by a call of this package
  (:func:`~docx4j_py.model.content.controls.refuse_control_in_linked_one`,
  :meth:`~docx4j_py.model.customxml.mapping.XmlMapping.set_mapping`).

The controls inside it are filled and read by their own values.

**A control whose tag states OpenDoPE structure only** (``od:condition`` and the
rest) doesn't count as one held, as docx4j has it, whose OpenDoPE processing
leaves its own controls behind. **But this package processes no conditions**, so
filling such a control's parent would delete one nobody has decided: the binding
passes count it (``structure_counts``), and so leave the parent alone, and the
repairs leave it too. The user's decision, 2026-12-30; core-ts's exception
too (its ``00020fc``).
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from docx4j_py.wml.sdt import (
    W15_NS,
    W_NS,
    is_position_condition,
    sdt_kind_of,
    sdt_property,
)

__all__ = [
    "CELLS",
    "CONTROLS",
    "NESTED_TABLE",
    "ROW",
    "TABLE",
    "VALUE_KINDS",
    "holds_a_control",
    "holds_only_controls",
    "is_document_link",
    "is_structure",
    "shape_of",
    "value_link",
]

#: The shapes :func:`shape_of` names, the first that fits.
ROW = "row"
CELLS = "cells"
TABLE = "table"
NESTED_TABLE = "nested_table"
CONTROLS = "controls"

#: The kinds of control that show one value; the others hold what they hold.
VALUE_KINDS: frozenset[str] = frozenset(
    {"RichText", "PlainText", "CheckBox", "ComboBox", "DropDownList", "DatePicker"}
)

#: The parameters of an OpenDoPE tag that state structure (docx4j ``LinkedPlace.STRUCTURE``; WD REQ-509).
_STRUCTURE = frozenset(
    {
        "od:condition",
        "od:repeat",
        "od:rptd",
        "od:RptPosCon",
        "od:component",
        "od:resultConditionFalse",
        "od:resultRepeatZero",
    }
)


def value_link(sdt_pr: Any) -> str | None:
    """How a control is linked to a value: ``"w"``, ``"w15"``, or None for one that isn't, or shows no value.

    None for a repeating section, a picture and the like, and for OpenDoPE's
    ``od:RptPosCon``, whose binding is a condition.
    """
    if sdt_kind_of(sdt_pr) not in VALUE_KINDS or is_position_condition(sdt_pr):
        return None
    if sdt_property(sdt_pr, "dataBinding", W_NS) is not None:
        return "w"
    return "w15" if sdt_property(sdt_pr, "dataBinding", W15_NS) is not None else None


def is_document_link(sdt_pr: Any) -> bool:
    """Whether a control's node may hold a whole document: ``w15:dataBinding`` with no type but ``w:richText`` (Word 2013's)."""
    return value_link(sdt_pr) == "w15" and sdt_kind_of(sdt_pr) == "RichText"


def is_structure(sdt_pr: Any) -> bool:
    """Whether a control only states OpenDoPE structure: it has such a tag, and no link to a value."""
    tag = getattr(sdt_property(sdt_pr, "tag", W_NS), "val", None) or ""
    keys = {pair.partition("=")[0] for pair in tag.split("&")}
    return bool(keys & _STRUCTURE) and "od:xpath" not in keys and value_link(sdt_pr) is None


@dataclass(slots=True)
class _Tally:
    """What a control holds, through the controls inside it, not looking into a cell."""

    rows: int = 0
    cells: int = 0
    tables: int = 0
    others: int = 0
    nested: bool = False


def shape_of(sdt: Any, *, structure_counts: bool = False) -> str | None:
    """What a ``w:sdt`` stands round that is more than one value's place, or None. docx4j ``holdsMoreThanOneValue``.

    :data:`ROW`; :data:`CELLS`, several; :data:`TABLE`, one of several cells, or
    one of any size with something beside it; :data:`NESTED_TABLE`, a cell that
    holds a table; :data:`CONTROLS`, other content controls, wherever in it.
    Whether it is linked is :func:`value_link`'s to say.

    Args:
        sdt: the element.
        structure_counts: whether a control that only states OpenDoPE structure counts as one held.
    """
    from docx4j_py.model.content.text_model import block_children_of
    from docx4j_py.wml import CTSdtRow, SdtRun

    if not isinstance(sdt, SdtRun):
        found = _Tally()
        _count(block_children_of(sdt), found, in_table=False)
        if isinstance(sdt, CTSdtRow) or found.rows:
            return ROW
        if not found.tables and found.cells > 1:
            return CELLS
        if found.tables and (found.cells != 1 or found.others or found.tables > 1):
            return TABLE
        if found.nested:
            return NESTED_TABLE
    return CONTROLS if holds_a_control(sdt, structure_counts=structure_counts) else None


def _count(items: list | None, found: _Tally, *, in_table: bool) -> None:
    from docx4j_py.model.content.text_model import block_children_of
    from docx4j_py.wml import CTAltChunk, P, Tbl, Tc, Tr

    for item in items or ():
        if isinstance(item, Tr):
            found.rows += not in_table
            _count(item.content, found, in_table=True)
        elif isinstance(item, Tc):
            found.cells += 1
            found.nested = found.nested or _holds_a_table(item.content)
        elif isinstance(item, Tbl):
            found.tables += 1
            _count(item.content, found, in_table=True)
        elif isinstance(item, (P, CTAltChunk)):
            found.others += 1
        elif not isinstance(item, str):
            _count(block_children_of(item), found, in_table=in_table)


def _holds_a_table(items: list | None) -> bool:
    from docx4j_py.model.content.text_model import block_children_of
    from docx4j_py.wml import P, Tbl

    return any(
        isinstance(item, Tbl) or (not isinstance(item, (P, str)) and _holds_a_table(block_children_of(item)))
        for item in items or ()
    )


def holds_a_control(sdt: Any, *, structure_counts: bool = True) -> bool:
    """Whether a control holds another, at any depth, in a text box or either branch of an ``mc:AlternateContent`` too."""
    from docx4j_py.traversal import iter_nodes
    from docx4j_py.wml import CTSdtCell, CTSdtRow, SdtBlock, SdtRun

    content = getattr(sdt, "sdt_content", None)
    if content is None:
        return False
    return any(
        isinstance(node, (SdtBlock, SdtRun, CTSdtRow, CTSdtCell)) and (structure_counts or not is_structure(node.sdt_pr))
        for node in iter_nodes(content, mce="all")
    )


def holds_only_controls(sdt: Any) -> bool:
    """Whether a block control holds nothing but other controls: Word's repair then takes the outer one away (``block-none``)."""
    from docx4j_py.model.content.controls import is_block_item
    from docx4j_py.model.content.text_model import block_children_of
    from docx4j_py.wml import SdtBlock

    if not isinstance(sdt, SdtBlock):
        return False
    blocks = [item for item in block_children_of(sdt) or () if is_block_item(item)]
    return bool(blocks) and all(isinstance(item, SdtBlock) for item in blocks) and shape_of(sdt) == CONTROLS
