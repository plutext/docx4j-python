"""A table's property records, cells inserted and deleted, a section's record. docx4j ``Tables``.

CR-010 section 5 (Phase B), docx4j CR-043 phase 2 (its section 13): a table's
``w:tblPrChange``, ``w:tblGridChange``, ``w:tblPrExChange``, ``w:trPrChange``
and ``w:tcPrChange``, which Word writes as one set for one change and Office JS
lists as one change per table; ``w:cellIns`` / ``w:cellDel`` (check 27) and
``w:cellMerge`` (U8); and a section's ``w:sectPrChange`` (C07, check 18). A port
of docx4j's ``Tables`` (itself core-ts's ``tableRevisions.mts`` with what Word's
saves of C23 add):

* **listed** only when the records change something, compared as canonical XML
  with the markers and the records left out (checks 24 and 26's rule, U20);
  records that change nothing are swept;
* **accepted**, every record goes, and a ``w:trPr`` left empty with it;
* **rejected**, the table, its grid, and each row and cell in the change are
  restored wholesale --- a row in the change with no ``w:trPrChange`` cleared
  (check 28) --- and a merged grid collapsed (C23: the columns no row keeps
  apart merged, those past every row's last cell dropped with the rows'
  ``w:gridAfter`` and ``w:wAfter``);
* either way, a row's ``w:tblPrEx`` that only repeats the table's ``w:tblPr``
  goes (C23).

The recorded properties are not the live classes (CR-043 section 3.4): they go
back through their XML (:func:`~docx4j_py.model.revisions.props.convert`).

The records are read through every branch of a row- or cell-level
``mc:AlternateContent`` kept whole (:func:`all_rows_of`, :func:`all_cells_of`;
docx4j ``Tables.rows`` and ``cells`` since ``901a922a3``, CR-012 section 10.11):
they are the table's one change whichever branch holds them, and resolving it
reaches every branch. A merged grid is collapsed along each branch's reading of
a row (:func:`cell_layouts_of`), every layout's spans counted from the old ones
before any is written (docx4j since ``84b202c5a``, CR-012 section 10.12). The
change's text is what Word shows, the rows of the branch it reads
(:func:`rows_of`; docx4j ``changeText`` since ``84b202c5a``).
"""

from __future__ import annotations

import enum
from typing import Any

from docx4j_py.child import (
    MC_CHOICE,
    MC_FALLBACK,
    is_alternate_content,
    is_any_element,
    mce_branch,
    mce_branch_content,
    mce_choices,
    mce_fallback,
)
from docx4j_py.model.revisions import props, trees
from docx4j_py.model.revisions.trees import View
from docx4j_py.model.values import integer, table_width, width_type
from docx4j_py.traversal import element_name

__all__ = [
    "accept",
    "all_cells_of",
    "all_rows_of",
    "branch_of",
    "cell_layouts_of",
    "cells_in",
    "cells_of",
    "change_text",
    "collapse_grid",
    "has_records",
    "has_rows",
    "in_change",
    "prune_row",
    "record_of",
    "reject",
    "reject_section",
    "remove_cell",
    "resolve_cell_merge",
    "rows_of",
]

_TABLE_SKIP = frozenset({"tblPrChange"})
_GRID_SKIP = frozenset({"tblGridChange"})
_EX_SKIP = frozenset({"tblPrExChange"})
_ROW_SKIP = frozenset({"ins", "del", "trPrChange"})
_CELL_SKIP = frozenset({"cellIns", "cellDel", "cellMerge", "tcPrChange"})
#: The qualified names of an ``mc:AlternateContent``'s branches.
_MC_BRANCHES = frozenset({MC_CHOICE, MC_FALLBACK})


# ---------------------------------------------------------------------------
# rows and cells
# ---------------------------------------------------------------------------


def rows_of(tbl: Any) -> list[tuple[Any, list]]:
    """A table's rows and the live list holding each, through row-level controls and custom XML.

    And through a row-level ``mc:AlternateContent`` kept whole, by the branch
    Word reads (:func:`~.trees.block_items`; docx4j ``Lister.rowsOf`` since its
    CR-051 phase 2, CR-012 Phase A2): a row in it is held by that branch's list.
    """
    out: list[tuple[Any, list]] = []
    _rows(tbl.content, out)
    return out


def _rows(items: list, out: list[tuple[Any, list]]) -> None:
    tr_class, tc_class = trees.cls("Tr"), trees.cls("Tc")
    for item in items:
        if isinstance(item, tr_class):
            out.append((item, items))
        elif not isinstance(item, tc_class):
            nested = trees.block_items(item)
            if nested is not None:
                _rows(nested, out)


def has_rows(tbl: Any) -> bool:
    """Whether any branch of a table's content holds a row: the test for a table left with no rows.

    docx4j ``Lister.hasRows`` (its CR-051 phase 2). :func:`rows_of` cannot be
    the test, since it reads one branch of a row-level ``mc:AlternateContent``,
    and a row in another branch still makes the table one.
    """
    return _has_rows(tbl.content)


def _has_rows(items: list) -> bool:
    tr_class, tc_class = trees.cls("Tr"), trees.cls("Tc")
    for item in items:
        if isinstance(item, tr_class):
            return True
        if is_alternate_content(item):
            if any(_has_rows(mce_branch_content(branch)) for branch in _every_branch(item)):
                return True
        elif not isinstance(item, tc_class):
            nested = trees.block_items(item)
            if nested is not None and _has_rows(nested):
                return True
    return False


def all_rows_of(tbl: Any) -> list[tuple[Any, list]]:
    """A table's rows through every branch of a row-level ``mc:AlternateContent``, each with the live list holding it.

    docx4j ``Lister.allRowsOf`` (since ``901a922a3``, its CR-051 section 12.5;
    CR-012 section 10.11), for the table's property records: a
    ``w:trPrChange`` or ``w:tcPrChange`` in a branch Word does not read is part
    of the table's one record, and resolving it reaches every branch. As
    :func:`rows_of`, through row-level controls and custom XML, but every branch
    of an element (docx4j ``McMode.ALL``: its Choices, then its Fallback), where
    :func:`rows_of` reads Word's.
    """
    out: list[tuple[Any, list]] = []
    _all_rows(tbl.content, out)
    return out


def _all_rows(items: list, out: list[tuple[Any, list]]) -> None:
    tr_class, tc_class = trees.cls("Tr"), trees.cls("Tc")
    for item in items:
        if isinstance(item, tr_class):
            out.append((item, items))
        elif is_alternate_content(item):
            for branch in _every_branch(item):
                children = _content_of(branch)
                if children is not None:
                    _all_rows(children, out)
        elif not isinstance(item, tc_class):
            nested = trees.block_items(item)
            if nested is not None:
                _all_rows(nested, out)


def all_cells_of(tr: Any) -> list[tuple[Any, list]]:
    """A row's cells through every branch of a cell-level element, as :func:`all_rows_of`.

    docx4j ``Lister.allCellsOf`` (since ``901a922a3``): the order across
    branches means nothing; :func:`cell_layouts_of` where it does.
    """
    out: list[tuple[Any, list]] = []
    _all_cells(tr.content, out)
    return out


def _all_cells(items: list, out: list[tuple[Any, list]]) -> None:
    tc_class = trees.cls("Tc")
    for item in items:
        if isinstance(item, tc_class):
            out.append((item, items))
        elif is_alternate_content(item):
            for branch in _every_branch(item):
                children = _content_of(branch)
                if children is not None:
                    _all_cells(children, out)
        else:
            nested = trees.block_items(item)
            if nested is not None:
                _all_cells(nested, out)


def cell_layouts_of(tr: Any) -> list[list[tuple[Any, list]]]:
    """A row's cells as laid along the grid, one list per reading of the row.

    docx4j ``Lister.cellLayoutsOf`` (since ``901a922a3``), for
    :func:`collapse_grid`: the branch Word reads first (:func:`cells_of`), then,
    for each cell-level ``mc:AlternateContent`` among the cells and each of its
    other branches, the row read with that branch in the element's place (every
    other element still read by Word's branch). Every cell is in some list at
    its grid position, since every branch spans the same columns.
    """
    out = [cells_of(tr)]
    elements: list[Any] = []
    _cell_elements(tr.content, elements)
    for ac in elements:
        read = mce_branch(ac)  # docx4j McMode.READ: one branch, or none
        for branch in _every_branch(ac):
            if branch is read:
                continue
            layout: list[tuple[Any, list]] = []
            _cells_reading(tr.content, ac, branch, layout)
            out.append(layout)
    return out


def _cell_elements(items: list, out: list[Any]) -> None:
    """The cell-level ``mc:AlternateContent`` elements of a row, through every branch, controls and custom XML."""
    tc_class = trees.cls("Tc")
    for item in items:
        if is_alternate_content(item):
            out.append(item)
            for branch in _every_branch(item):
                children = _content_of(branch)
                if children is not None:
                    _cell_elements(children, out)
        elif not isinstance(item, tc_class):
            nested = trees.block_items(item)
            if nested is not None:
                _cell_elements(nested, out)


def _cells_reading(items: list, ac: Any, branch: Any, out: list[tuple[Any, list]]) -> None:
    """:func:`_cells` with one element, `ac`, read by `branch` instead of the branch Word reads (docx4j ``Lister.cellsReading``)."""
    tc_class = trees.cls("Tc")
    for item in items:
        if isinstance(item, tc_class):
            out.append((item, items))
        elif item is ac:
            children = _content_of(branch)
            if children is not None:
                _cells_reading(children, ac, branch, out)
        else:
            nested = trees.block_items(item)
            if nested is not None:
                _cells_reading(nested, ac, branch, out)


def _every_branch(ac: Any) -> list[Any]:
    """Every branch of an ``mc:AlternateContent``, typed or wildcard: its Choices, then its Fallback.

    docx4j ``McSelection.branches(ac, McMode.ALL)``, as :func:`has_rows` read
    them before; the lister's ``_branch_objects`` gives the same branches, and
    is not imported, the lister importing this module.
    """
    out = list(mce_choices(ac))
    fallback = mce_fallback(ac)
    if fallback is not None:
        out.append(fallback)
    return out


def _content_of(branch: Any) -> list | None:
    """A branch's live list: a typed one's ``any_element``, a wildcard one's ``children`` (docx4j ``McSplice.contentOf``)."""
    return branch.children if is_any_element(branch) else branch.any_element


def cells_of(tr: Any) -> list[tuple[Any, list]]:
    """A row's cells and the live list holding each, through cell-level controls and custom XML.

    And through a cell-level ``mc:AlternateContent`` kept whole, by the branch
    Word reads, as :func:`rows_of` (docx4j ``Lister.cellsOf``).
    """
    out: list[tuple[Any, list]] = []
    _cells(tr.content, out)
    return out


def _cells(items: list, out: list[tuple[Any, list]]) -> None:
    tc_class = trees.cls("Tc")
    for item in items:
        if isinstance(item, tc_class):
            out.append((item, items))
        else:
            nested = trees.block_items(item)
            if nested is not None:
                _cells(nested, out)


def cells_in(branch: Any) -> list[tuple[Any, list]]:
    """The cells of one branch of a cell-level ``mc:AlternateContent``, and the live list holding each.

    docx4j ``Lister.cellsIn`` (since ``60bd4b9ad``, its CR-051 section 12.5):
    the branch's own cells, in order, through cell-level controls and custom
    XML, for a cell in a branch Word does not read, whose neighbours are its
    branch's. The list is the branch's live one (docx4j ``McSplice.contentOf``):
    a typed branch's ``any_element``, a wildcard one's ``children``. docx4j's
    takes the row as well, for its ``Row`` records; the pairs here need none.
    """
    out: list[tuple[Any, list]] = []
    items = _content_of(branch)
    if items is not None:
        _cells(items, out)
    return out


def branch_of(tc: Any, tr: Any) -> Any:
    """The ``mc:Choice`` or ``mc:Fallback`` a cell stands in, below its row, or None.

    docx4j ``Lister.branchOf`` (since ``60bd4b9ad``): the parents climbed from
    the cell to the row, through cell-level controls and custom XML; None for a
    cell standing in the row itself. Typed and wildcard branches both answer.
    """
    node = getattr(tc, "parent", None)
    while node is not None and node is not tr:
        if (node.qname if is_any_element(node) else element_name(node)) in _MC_BRANCHES:
            return node
        node = getattr(node, "parent", None)
    return None


# ---------------------------------------------------------------------------
# what a table's records are
# ---------------------------------------------------------------------------


def in_change(tr: Any) -> bool:
    """A row in the change: one with a ``w:trPrChange`` or a ``w:tblPrExChange``, or a cell with a ``w:tcPrChange``.

    Its cells read through every branch of a cell-level element (:func:`all_cells_of`).
    """
    tr_pr = tr.tr_pr
    if tr_pr is not None and tr_pr.tr_pr_change is not None:
        return True
    ex = tr.tbl_pr_ex
    if ex is not None and ex.tbl_pr_ex_change is not None:
        return True
    return any(tc.tc_pr is not None and tc.tc_pr.tc_pr_change is not None for tc, _owner in all_cells_of(tr))


def has_records(tbl: Any) -> bool:
    """True when a table has any property record, whether it changes anything or not.

    Its rows read through every branch of a row-level element (:func:`all_rows_of`).
    """
    if tbl.tbl_pr is not None and tbl.tbl_pr.tbl_pr_change is not None:
        return True
    if tbl.tbl_grid is not None and tbl.tbl_grid.tbl_grid_change is not None:
        return True
    return any(in_change(tr) for tr, _owner in all_rows_of(tbl))


def _table_differs(tbl: Any) -> bool:
    """True when the table's own properties or its grid are not as recorded."""
    tbl_pr = tbl.tbl_pr
    if (
        tbl_pr is not None
        and tbl_pr.tbl_pr_change is not None
        and props.canonical(tbl_pr, "tblPr", _TABLE_SKIP) != props.canonical(tbl_pr.tbl_pr_change.tbl_pr, "tblPr")
    ):
        return True
    grid = tbl.tbl_grid
    return (
        grid is not None
        and grid.tbl_grid_change is not None
        and props.canonical(grid, "tblGrid", _GRID_SKIP) != props.canonical(grid.tbl_grid_change.tbl_grid, "tblGrid")
    )


def _row_differs(tr: Any) -> bool:
    """True when a row in the change is not as its records have it.

    A row without a ``w:trPrChange`` had no properties (check 28).
    """
    tr_pr = tr.tr_pr
    recorded = tr_pr.tr_pr_change.tr_pr if tr_pr is not None and tr_pr.tr_pr_change is not None else None
    if props.canonical(tr_pr, "trPr", _ROW_SKIP) != props.canonical(recorded, "trPr"):
        return True
    ex = tr.tbl_pr_ex
    if (
        ex is not None
        and ex.tbl_pr_ex_change is not None
        and props.canonical(ex, "tblPrEx", _EX_SKIP) != props.canonical(ex.tbl_pr_ex_change.tbl_pr_ex, "tblPrEx")
    ):
        return True
    for tc, _owner in all_cells_of(tr):
        tc_pr = tc.tc_pr
        if (
            tc_pr is not None
            and tc_pr.tc_pr_change is not None
            and props.canonical(tc_pr, "tcPr", _CELL_SKIP) != props.canonical(tc_pr.tc_pr_change.tc_pr, "tcPr")
        ):
            return True
    return False


def record_of(tbl: Any) -> Any:
    """The record a table's change reports --- the table's, else the first changed row's or cell's.

    None when its records change nothing (checks 24 and 26's rule, U20) or are
    a grid's alone, which has no author: those the sweep drops.
    """
    if not has_records(tbl):
        return None
    changed = [tr for tr, _owner in all_rows_of(tbl) if in_change(tr)]
    if not _table_differs(tbl) and not any(_row_differs(tr) for tr in changed):
        return None
    if tbl.tbl_pr is not None and tbl.tbl_pr.tbl_pr_change is not None:
        return tbl.tbl_pr.tbl_pr_change
    for tr in changed:
        if tr.tr_pr is not None and tr.tr_pr.tr_pr_change is not None:
            return tr.tr_pr.tr_pr_change
        if tr.tbl_pr_ex is not None and tr.tbl_pr_ex.tbl_pr_ex_change is not None:
            return tr.tbl_pr_ex.tbl_pr_ex_change
        for tc, _owner in all_cells_of(tr):
            if tc.tc_pr is not None and tc.tc_pr.tc_pr_change is not None:
                return tc.tc_pr.tc_pr_change
    return None


def change_text(tbl: Any) -> str:
    """A table's change's text: every row's where its own properties or grid changed, else the changed rows' (checks 27, 28).

    The text is what Word shows: the rows of the branch Word reads of a
    row-level element (:func:`rows_of`, docx4j ``Lister.rowsOf``), not every
    branch's, for either half. docx4j's ``changeText`` read every branch's rows
    from ``901a922a3``, unintended, and reads Word's again since ``84b202c5a``
    (CR-012 section 10.12). The record paths stay on :func:`all_rows_of`, so a
    record only a branch Word does not read holds is listed, and resolved,
    with no text of its own; a row's cells are still read through every branch
    (:func:`in_change`, :func:`_row_differs`).
    """
    from docx4j_py.model.revisions.texts import row_text

    whole = _table_differs(tbl)
    return "".join(
        row_text(tr, View.ACCEPTED) for tr, _owner in rows_of(tbl) if whole or (in_change(tr) and _row_differs(tr))
    )


# ---------------------------------------------------------------------------
# accepting and rejecting them
# ---------------------------------------------------------------------------


def accept(tbl: Any) -> None:
    """Accepting keeps the properties as they are and drops every record; a row's ``w:trPr`` left empty goes.

    Every branch's, of a row- or cell-level element (:func:`all_rows_of`, :func:`all_cells_of`).
    """
    changed = [tr for tr, _owner in all_rows_of(tbl) if in_change(tr)]
    if tbl.tbl_pr is not None:
        tbl.tbl_pr.tbl_pr_change = None
    if tbl.tbl_grid is not None:
        tbl.tbl_grid.tbl_grid_change = None
    for tr, _owner in all_rows_of(tbl):
        if tr.tr_pr is not None:
            tr.tr_pr.tr_pr_change = None
        if tr.tbl_pr_ex is not None:
            tr.tbl_pr_ex.tbl_pr_ex_change = None
        prune_row(tr)
        for tc, _cell_owner in all_cells_of(tr):
            if tc.tc_pr is not None:
                tc.tc_pr.tc_pr_change = None
    for tr in changed:
        _drop_redundant_exception(tr, tbl)


def reject(tbl: Any) -> None:
    """Rejecting puts the recorded table back, wholesale.

    Its properties, its grid, and each row and cell in the change as recorded
    --- a row in the change without a ``w:trPrChange`` cleared, having had no
    properties (check 28) --- then a merged grid collapsed (check 27, C23).
    Rows outside the change are left. Every branch's rows and cells, of a row-
    or cell-level element (:func:`all_rows_of`, :func:`all_cells_of`).
    """
    from docx4j_py.wml import CTTblPrEx, TblGrid, TblPr, TcPr, TrPr

    changed = [tr for tr, _owner in all_rows_of(tbl) if in_change(tr)]
    tbl_pr = tbl.tbl_pr
    if tbl_pr is not None and tbl_pr.tbl_pr_change is not None:
        restored = props.convert(tbl_pr.tbl_pr_change.tbl_pr, "tblPr", TblPr) or TblPr()
        _set(tbl, "tbl_pr", restored)
    grid = tbl.tbl_grid
    grid_changed = grid is not None and grid.tbl_grid_change is not None
    if grid_changed:
        restored = props.convert(grid.tbl_grid_change.tbl_grid, "tblGrid", TblGrid) or TblGrid()
        _set(tbl, "tbl_grid", restored)
    for tr in changed:
        ex = tr.tbl_pr_ex
        if ex is not None and ex.tbl_pr_ex_change is not None:
            _set(tr, "tbl_pr_ex", props.convert(ex.tbl_pr_ex_change.tbl_pr_ex, "tblPrEx", CTTblPrEx))
        tr_pr = tr.tr_pr
        if tr_pr is not None:
            recorded = tr_pr.tr_pr_change.tr_pr if tr_pr.tr_pr_change is not None else None
            restored = (props.convert(recorded, "trPr", TrPr) if recorded is not None else None) or TrPr()
            restored.ins = tr_pr.ins
            restored.del_value = tr_pr.del_value
            restored.tr_pr_change = None
            _relink(restored, "ins", "del_value")
            _set(tr, "tr_pr", restored)
        for tc, _owner in all_cells_of(tr):
            tc_pr = tc.tc_pr
            if tc_pr is None or tc_pr.tc_pr_change is None:
                continue
            restored = props.convert(tc_pr.tc_pr_change.tc_pr, "tcPr", TcPr) or TcPr()
            restored.cell_ins_or_cell_del_or_cell_merge = tc_pr.cell_ins_or_cell_del_or_cell_merge
            restored.tc_pr_change = None
            _relink(restored, "cell_ins_or_cell_del_or_cell_merge")
            _set(tc, "tc_pr", None if trees.is_empty(restored) else restored)
    if grid_changed:
        collapse_grid(tbl)
    for tr, _owner in all_rows_of(tbl):
        prune_row(tr)
    for tr in changed:
        _drop_redundant_exception(tr, tbl)


def prune_row(tr: Any) -> None:
    """A row's ``w:trPr`` with nothing left in it goes, as Word writes none (check 18)."""
    if tr.tr_pr is not None and trees.is_empty(tr.tr_pr):
        tr.tr_pr = None


def _drop_redundant_exception(tr: Any, tbl: Any) -> None:
    """A row's ``w:tblPrEx`` that says only what the table's ``w:tblPr`` says goes.

    Word wrote none for C23's indented row once the change was accepted or
    rejected.
    """
    ex = tr.tbl_pr_ex
    if ex is None or ex.tbl_pr_ex_change is not None:
        return
    if trees.is_empty(ex):
        tr.tbl_pr_ex = None
        return
    ex_xml = props.element_of(ex, "tblPrEx")
    tbl_xml = props.element_of(tbl.tbl_pr, "tblPr")
    for child in ex_xml:
        if not isinstance(child.tag, str):
            continue
        local = child.tag.rpartition("}")[2]
        same = None
        for theirs in tbl_xml if tbl_xml is not None else ():
            if isinstance(theirs.tag, str) and theirs.tag.rpartition("}")[2] == local:
                same = theirs
        if same is None:
            return
        a: list[str] = []
        b: list[str] = []
        props.inner(child, None, a)
        props.inner(same, None, b)
        if a != b:
            return
    tr.tbl_pr_ex = None


def _set(owner: Any, field: str, value: Any) -> None:
    """A single-valued field set, and the value's parent pointer with it (assignment sets none, CLAUDE.md)."""
    setattr(owner, field, value)
    if value is not None:
        value.parent = owner


def _relink(owner: Any, *fields: str) -> None:
    """The parents of members moved over from the properties a restored one replaces."""
    for field in fields:
        value = getattr(owner, field, None)
        if value is not None:
            value.parent = owner


# ---------------------------------------------------------------------------
# a merged grid collapsed
# ---------------------------------------------------------------------------


def _row_member(tr: Any, local: str) -> Any:
    tr_pr = tr.tr_pr
    if tr_pr is None:
        return None
    for member in tr_pr.content:
        if trees.name(member) == local:
            return member
    return None


def _grid_before(tr: Any) -> int:
    member = _row_member(tr, "gridBefore")
    value = integer(getattr(member, "val", None)) if member is not None else None  # as Word reads it (CR-021)
    return value if value is not None else 0


def _set_row_member(tr: Any, count: str, width: str, value: int) -> None:
    member = _row_member(tr, count)
    if value <= 0:
        if tr.tr_pr is not None:
            for gone in (member, _row_member(tr, width)):
                if gone is not None:
                    index = trees.index_of(tr.tr_pr.content, gone)
                    if index >= 0:
                        del tr.tr_pr.content[index]
        return
    if member is None:
        return  # a row that skipped nothing skips nothing still
    member.val = value


def _span(tc: Any) -> int:
    tc_pr = tc.tc_pr
    grid_span = tc_pr.grid_span if tc_pr is not None else None
    value = integer(grid_span.val) if grid_span is not None else None  # as Word reads it (CR-021)
    if value is None:
        return 1
    return max(value, 1)


def _layouts(tr: Any) -> list[list[Any]]:
    """A row's cells along the grid, one list per branch reading of the row (docx4j ``Tables.layouts``, :func:`cell_layouts_of`)."""
    return [[tc for tc, _owner in layout] for layout in cell_layouts_of(tr)]


def collapse_grid(tbl: Any) -> None:
    """Grid columns that no row keeps apart become one.

    The edges a row's cells (or its ``w:gridBefore``) fall on are kept, the
    others merged, and the columns past every row's last cell dropped (Word's
    reject of C23 left two columns where the merged grid had five, the first
    row's ``w:gridAfter`` gone); each cell's ``w:gridSpan`` and each row's
    skipped columns are counted again over the columns kept.

    Every branch's rows of a row-level element are counted
    (:func:`all_rows_of`), and a row's cells along each branch reading of it
    (:func:`cell_layouts_of`): every branch spans the same columns, so the
    edges are gathered along each, and the new spans counted along each, the
    last first. The row's ``w:gridBefore`` is the row's own, read once; its
    ``w:gridAfter`` is counted from the branch Word reads, the first layout
    (docx4j ``Tables.collapseGrid`` since ``901a922a3``, CR-012 section 10.11).

    The new spans are counted along every layout from the spans as they were,
    then written, and the row's ``w:gridBefore`` and ``w:gridAfter`` after
    them (docx4j since ``84b202c5a``, CR-012 section 10.12). A cell outside the
    element is in every layout, so a span written while counting was read by
    the next layout, Word's, in the new grid's units where the count was still
    in the old grid's, and every cell after it placed from the wrong edge
    (core-ts's finding, its CR-013 phase 3). A cell in more than one layout is
    counted in each, and the count along Word's, the last counted, is the one
    written (docx4j's ``IdentityHashMap``, its last ``put``).
    """
    from docx4j_py.wml import el

    grid = tbl.tbl_grid
    if grid is None:
        return
    cols = grid.grid_col
    if len(cols) < 2:
        return
    rows = [tr for tr, _owner in all_rows_of(tbl)]
    edges = {0}
    for tr in rows:
        for layout in _layouts(tr):
            at = _grid_before(tr)
            edges.add(at)
            for tc in layout:
                at += _span(tc)
                edges.add(at)
    last = min(max(edges), len(cols))
    kept = sorted(edge for edge in edges if edge <= last)
    if len(kept) - 1 == len(cols):
        return

    def index(edge: int) -> int:
        return kept.index(edge) if edge in kept else -1

    merged = []
    for i in range(1, len(kept)):
        width = 0
        for c in range(kept[i - 1], min(kept[i], len(cols))):
            column = integer(cols[c].w)  # as Word reads it (CR-021): "4500.5" is 4500
            if column is not None:
                width += column
        merged.append(el.gridCol(w=width))
    cols.clear()
    cols.extend(merged)
    for tr in rows:
        layouts = _layouts(tr)
        before = _grid_before(tr)
        end = before
        # a layout per branch reading of the row: every branch spans the same
        # columns, so the new spans are counted along each, from the spans as
        # they were (a cell outside the element is in every layout: core-ts
        # CR-013 phase 3), then written; the row's members from the branch Word
        # reads (the first, so the last counted). Keyed by identity, as
        # docx4j's IdentityHashMap: a slotted dataclass is unhashable, and its
        # == compares fields.
        counts: dict[int, tuple[Any, int]] = {}
        for layout in reversed(layouts):
            at = before
            for tc in layout:
                following = at + _span(tc)
                counts[id(tc)] = (tc, index(min(following, last)) - index(min(at, last)))
                at = following
            end = at
        for tc, count in counts.values():
            tc_pr = tc.tc_pr
            if tc_pr is None:
                continue
            if count > 1:
                grid_span = tc_pr.grid_span if tc_pr.grid_span is not None else el.gridSpan()
                grid_span.val = count
                _set(tc_pr, "grid_span", grid_span)
            else:
                tc_pr.grid_span = None
        _set_row_member(tr, "gridBefore", "wBefore", index(before))
        _set_row_member(tr, "gridAfter", "wAfter", len(kept) - 1 - index(min(end, last)))


# ---------------------------------------------------------------------------
# cells inserted and deleted, cells merged
# ---------------------------------------------------------------------------


def remove_cell(tc: Any, tr: Any, removals: Any, story: Any) -> None:
    """A cell taken out of its row, the cell before it (else after it) widened over its grid columns.

    As Word did rejecting an inserted cell and accepting a deleted one (check
    27: ``w:gridSpan`` added, and the widths added when both are ``dxa``).

    A cell that is not among the row's cells (:func:`cells_of`, Word's branch)
    stands in a branch of a cell-level ``mc:AlternateContent`` that Word does
    not read: a twin. It is looked up in its own branch (:func:`branch_of`,
    :func:`cells_in`), taken out of that branch's list, and that branch's
    neighbour is widened; a twin alone in its branch is taken out with none
    widened (docx4j ``Tables.removeCell`` since ``60bd4b9ad``, its CR-051
    section 12.5; CR-012 section 10.10).
    """
    from docx4j_py.wml import el

    cells = cells_of(tr)
    at = _index_in(cells, tc)
    if at < 0:
        # docx4j CR-051 phase 2: a cell in a branch of a cell-level
        # mc:AlternateContent that Word does not read (a twin): its neighbours
        # are its own branch's cells
        branch = branch_of(tc, tr)
        if branch is None:
            return
        cells = cells_in(branch)
        at = _index_in(cells, tc)
        if at < 0:
            return
    owner = cells[at][1]
    if at > 0:
        neighbour = cells[at - 1][0]
    elif at + 1 < len(cells):
        neighbour = cells[at + 1][0]
    else:
        neighbour = None
    i = trees.index_of(owner, tc)
    if i < 0:
        return
    removals.discard(story, tc)
    del owner[i]
    # a twin alone in its branch has no neighbour, so it is taken out with none
    # widened: the row's neighbour was widened once already, when the read
    # branch's cell went, and every branch spans the same grid columns. docx4j
    # also tested `inOtherBranch && cells.size() == 1` here, which only a cell
    # with no neighbour meets (CR-012 section 10.10), until it dropped the
    # clause in `901a922a3` (section 10.11). Not so when the read
    # branch's cell had a neighbour in its own branch: the twin's branch is left
    # its span short (docx4j CR-051 section 12.5, pinned in
    # tests/revisions/test_alternate_content.py)
    if neighbour is None:
        return
    kept = neighbour.tc_pr
    if kept is None:
        kept = el.tcPr()
        _set(neighbour, "tc_pr", kept)
    _set(kept, "grid_span", el.gridSpan(val=_span(neighbour) + _span(tc)))
    mine = tc.tc_pr.tc_w if tc.tc_pr is not None else None
    theirs = kept.tc_w
    # each width and its type as Word reads them (CR-021: "4500.5" is 4500, a refused form unset; CR-043 Q9: a
    # universal measure is dxa whatever w:type says, so "3cm" under pct is 1701 dxa)
    mine_w, mine_type = table_width(mine)
    theirs_w, theirs_type = table_width(theirs)
    if (
        mine is not None
        and theirs is not None
        and mine_type == "dxa"
        and theirs_type == "dxa"
        and mine_w is not None
        and theirs_w is not None
    ):
        theirs.w = theirs_w + mine_w
        if width_type(theirs.type_value) != "dxa":
            # the sum is written as an integer, which reads in the stated type: a universal measure's width was dxa
            from docx4j_py.wml import CtTblWidthType

            theirs.type_value = CtTblWidthType.DXA


def _index_in(cells: list[tuple[Any, list]], tc: Any) -> int:
    """Where a cell stands among `cells`, by identity; -1 when it does not (docx4j ``Tables.indexOf``)."""
    return next((i for i, (cell, _owner) in enumerate(cells) if cell is tc), -1)


def cell_marker(tc_pr: Any, local: str) -> Any:
    """A cell's ``w:cellIns``, ``w:cellDel`` or ``w:cellMerge`` (one choice in the schema), or None."""
    if tc_pr is None:
        return None
    marker = tc_pr.cell_ins_or_cell_del_or_cell_merge
    return marker if marker is not None and trees.name(marker) == local else None


def resolve_cell_merge(tc_pr: Any, accept: bool) -> None:
    """A ``w:cellMerge`` resolved (never listed: Office JS cannot list one).

    Rejected, the merge it recorded comes back (docx4j's reading, U8): its
    ``w:vMergeOrig`` ``rest`` a ``w:vMerge w:val="restart"``, ``cont`` a plain
    ``w:vMerge``, anything else none.
    """
    from docx4j_py.wml import el

    change = cell_marker(tc_pr, "cellMerge")
    if change is None:
        return
    tc_pr.cell_ins_or_cell_del_or_cell_merge = None
    if accept:
        return
    orig = _value(change.v_merge_orig)
    if orig == "rest":
        _set(tc_pr, "v_merge", el.vMerge(val="restart"))
    elif orig == "cont":
        _set(tc_pr, "v_merge", el.vMerge())
    else:
        tc_pr.v_merge = None


# ---------------------------------------------------------------------------
# sections
# ---------------------------------------------------------------------------

#: What a section's record never holds: the header and footer references (U13),
#: the record itself, the rsids.
_SECTION_KEEP = frozenset({"header_reference_or_footer_reference", "sect_pr_change"})


def reject_section(sect_pr: Any) -> None:
    """A section's properties put back as its ``w:sectPrChange`` recorded them.

    Word records only what changed, and rejecting laid those over the section,
    the rest left as it stood (check 18; a paragraph's section, C07); a
    recorded ``w:docGrid`` of pitch 0 stands for none, and Word wrote none; the
    header and footer references are not in the record and stay (U13).
    """
    import dataclasses

    from docx4j_py.wml import SectPr

    change = sect_pr.sect_pr_change
    recorded = change.sect_pr if change is not None else None
    sect_pr.sect_pr_change = None
    if recorded is None:
        return
    restored = props.convert(recorded, "sectPr", SectPr)
    if restored is None:
        return
    for field in dataclasses.fields(SectPr):
        name = field.name
        if name in _SECTION_KEEP or name.startswith("rsid"):
            continue
        value = getattr(restored, name, None)
        if value is None or isinstance(value, list):
            continue
        setattr(restored, name, None)
        _set(sect_pr, name, value)
    grid = sect_pr.doc_grid
    if (
        grid is not None
        and integer(grid.line_pitch) in (None, 0)  # as Word reads it (CR-021); a refused form is unset
        and grid.type_value is None
        and grid.char_space is None
    ):
        sect_pr.doc_grid = None


def _value(found: Any) -> Any:
    """An attribute's value as it reads: an enum's value, else the value itself."""
    return found.value if isinstance(found, enum.Enum) else found
