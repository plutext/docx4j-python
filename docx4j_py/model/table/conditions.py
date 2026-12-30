"""Which of a table style's conditional formats a cell is under. docx4j ``org.docx4j.model.table.TableStyleConditions``.

CR-008 section 3.1. A table style's ``w:tblStylePr`` entries format the first
row, the last column, a band and so on. Which of them a cell is under follows
from the table's ``w:tblLook`` (which conditions it asks for), its band sizes,
and the cell's row and grid column; Word also writes the answer beside the cell,
as a ``w:cnfStyle`` cache on the row, the cell and the paragraph.

**A condition is its schema name** (``"firstRow"``, ``"band1Horz"``,
``"nwCell"``: ECMA-376-1 17.18.90), where docx4j has an enumeration, and a set
of conditions a ``frozenset`` of them.

**A cache is believed where there is one**, as docx4j and docx4j-core-ts believe
it (CR-008 decision 3). Word goes by the position when it draws, and writes the
caches anew on save (docx4j's round ``cr088-w1``), so a stale one is read here as
Word doesn't.

They are applied in the order 17.7.6 fixes, later over earlier
(:data:`PRECEDENCE`), beneath the paragraph's own style.
"""

from __future__ import annotations

import logging
from collections.abc import Iterable
from dataclasses import dataclass
from functools import lru_cache
from typing import Any

from docx4j_py.model.style_util import (
    apply_ppr,
    apply_rpr,
    apply_tc_pr,
    apply_tr_pr,
    is_empty_ppr,
    is_empty_rpr,
    is_empty_tc_pr,
    is_empty_tr_pr,
)
from docx4j_py.model.values import integer, is_on, on_off

__all__ = [
    "DEFAULT_LOOK",
    "PRECEDENCE",
    "Look",
    "applicable",
    "at_position",
    "col_band_size",
    "condition_of",
    "conditional_p_pr",
    "conditional_r_pr",
    "conditional_tc_pr",
    "conditional_tr_pr",
    "formats_text",
    "from_cnf",
    "gate",
    "h_band_rows",
    "has_tbl_header",
    "key",
    "lookup",
    "resolve",
    "row_band_size",
    "row_cnf",
    "row_conditions",
    "v_band_cols",
]

logger = logging.getLogger(__name__)

WHOLE_TABLE = "wholeTable"

#: The order a table style's conditional formats are applied to a cell, later over earlier (ECMA-376-1 17.7.6).
PRECEDENCE: tuple[str, ...] = (
    WHOLE_TABLE,
    "band1Vert",
    "band2Vert",
    "band1Horz",
    "band2Horz",
    "firstCol",
    "lastCol",
    "firstRow",
    "lastRow",
    "nwCell",
    "neCell",
    "swCell",
    "seCell",
)

#: The conditions ``w:cnfStyle`` carries on a row, and those it carries on a cell.
_ROW_AXIS = frozenset({"firstRow", "lastRow", "band1Horz", "band2Horz"})
_COLUMN_AXIS = frozenset({"firstCol", "lastCol", "band1Vert", "band2Vert"})

#: ``w:cnfStyle/@w:val``'s twelve characters. The corners are NE, NW, SE, SW (ECMA-376-4 2nd edition 9.3.9).
_CNF_BITS: tuple[str, ...] = (
    "firstRow",
    "lastRow",
    "firstCol",
    "lastCol",
    "band1Vert",
    "band2Vert",
    "band1Horz",
    "band2Horz",
    "neCell",
    "nwCell",
    "seCell",
    "swCell",
)

#: ISO's twelve attributes of ``w:cnfStyle``, in :data:`_CNF_BITS`' order.
_CNF_ATTRIBUTES: tuple[str, ...] = (
    "first_row",
    "last_row",
    "first_column",
    "last_column",
    "odd_vband",
    "even_vband",
    "odd_hband",
    "even_hband",
    "first_row_last_column",
    "first_row_first_column",
    "last_row_last_column",
    "last_row_first_column",
)

_LOOK_ATTRIBUTES = ("first_row", "last_row", "first_column", "last_column", "no_hband", "no_vband")


@dataclass(frozen=True, slots=True)
class Look:
    """Which conditional formats a table asks for: ``w:tblPr/w:tblLook``, resolved. docx4j ``TableStyleConditions.Look``.

    ``h_band`` and ``v_band`` say that banding is on, where the attributes
    (``w:noHBand``, ``w:noVBand``) say that it is off.
    """

    first_row: bool
    last_row: bool
    first_column: bool
    last_column: bool
    h_band: bool
    v_band: bool

    @staticmethod
    def of(tbl_look: Any) -> Look:
        """The look a ``w:tblLook`` states.

        Its six attributes where any is present, one absent being off; else the
        ``w:val`` bit mask (0x0020 firstRow, 0x0040 lastRow, 0x0080 firstColumn,
        0x0100 lastColumn, 0x0200 noHBand, 0x0400 noVBand); an element with
        neither, or none at all, is Word's default (:data:`DEFAULT_LOOK`).
        """
        if tbl_look is None:
            return DEFAULT_LOOK
        stated = [getattr(tbl_look, name, None) for name in _LOOK_ATTRIBUTES]
        if any(value is not None for value in stated):
            on = [on_off(value, default=False) for value in stated]
            return Look(on[0], on[1], on[2], on[3], not on[4], not on[5])
        text = str(getattr(tbl_look, "val", None) or "").strip()
        if not text:
            return DEFAULT_LOOK
        if len(text) > 8 or any(c not in "0123456789abcdefABCDEF" for c in text):
            logger.warning("Unreadable w:tblLook/@w:val %r; using Word's default", text)
            return DEFAULT_LOOK
        bits = int(text, 16)
        return Look(
            bool(bits & 0x0020),
            bool(bits & 0x0040),
            bool(bits & 0x0080),
            bool(bits & 0x0100),
            not bits & 0x0200,
            not bits & 0x0400,
        )

    def allows(self, condition: str) -> bool:
        """Whether this look lets a condition through at all."""
        return condition in _allowed(self)


@lru_cache(maxsize=64)
def _allowed(look: Look) -> frozenset[str]:
    """Every condition a look lets through."""
    gates = (
        (True, (WHOLE_TABLE,)),
        (look.first_row, ("firstRow",)),
        (look.last_row, ("lastRow",)),
        (look.first_column, ("firstCol",)),
        (look.last_column, ("lastCol",)),
        (look.h_band, ("band1Horz", "band2Horz")),
        (look.v_band, ("band1Vert", "band2Vert")),
        (look.first_row and look.first_column, ("nwCell",)),
        (look.first_row and look.last_column, ("neCell",)),
        (look.last_row and look.first_column, ("swCell",)),
        (look.last_row and look.last_column, ("seCell",)),
    )
    return frozenset(name for on, names in gates if on for name in names)


#: What Word assumes where a table states no ``w:tblLook``: ``04A0``, the first row, the first column and row banding.
DEFAULT_LOOK = Look(True, False, True, False, True, False)


# ---------------------------------------------------------------- the band sizes


def row_band_size(tbl_pr: Any) -> int:
    """``w:tblStyleRowBandSize``, at least 1 where it is stated, and **0 where it is not**, which bands nothing.

    Word bands no row of a table whose style chain and own ``w:tblPr`` state no
    band size, whatever its ``w:tblLook`` and the style's band formats say; a
    size the table alone states is enough (docx4j CR-030's probes T9 and T10).
    """
    return _band_size(tbl_pr, "tbl_style_row_band_size")


def col_band_size(tbl_pr: Any) -> int:
    """``w:tblStyleColBandSize``, by :func:`row_band_size`'s rule (probe T11)."""
    return _band_size(tbl_pr, "tbl_style_col_band_size")


def _band_size(tbl_pr: Any, name: str) -> int:
    stated = getattr(tbl_pr, name, None)
    if stated is None:
        return 0
    value = integer(stated.val)
    return 1 if value is None or value < 1 else value


# ---------------------------------------------------------------- the w:cnfStyle caches


def from_cnf(cnf: Any) -> frozenset[str]:
    """The conditions a ``w:cnfStyle`` names, or a mask of its twelve characters; empty where there is none.

    ISO's twelve attributes where any is present, one absent being off; else
    ``w:val`` (docx4j CR-088 part 2). A short mask is read as far as it goes.
    """
    if cnf is None:
        return frozenset()
    if isinstance(cnf, str):
        mask = cnf.strip()
        return frozenset(name for name, bit in zip(_CNF_BITS, mask, strict=False) if bit == "1")
    stated = [getattr(cnf, name, None) for name in _CNF_ATTRIBUTES]
    if all(value is None for value in stated):
        return from_cnf(cnf.val)
    return frozenset(
        name for name, value in zip(_CNF_BITS, stated, strict=True) if on_off(value, default=False)
    )


def _states(cnf: Any) -> bool:
    """Whether there is a cache here: an element with neither form says nothing, and the position decides."""
    return cnf is not None and (
        cnf.val is not None or any(getattr(cnf, name, None) is not None for name in _CNF_ATTRIBUTES)
    )


def row_cnf(tr_pr: Any) -> Any:
    """A row's ``w:cnfStyle``, or None."""
    from docx4j_py.wml import CTCnf

    for item in getattr(tr_pr, "content", None) or ():
        if isinstance(item, CTCnf):
            return item
    return None


# ---------------------------------------------------------------- the conditions


def at_position(
    look: Look,
    row_band: int,
    col_band: int,
    row: int,
    row_count: int,
    col: int,
    col_span: int,
    col_count: int,
) -> frozenset[str]:
    """The conditions a cell is under by its position alone.

    Banding counts from the first row (column) under no condition of its own,
    so where the look has the first row on, row 1 is the first banded one, and a
    last row the look formats is left out of the bands. A cell across several
    columns is placed by its first, and is in the last column where its span
    reaches it.

    Args:
        look: which conditions the table asks for.
        row_band: rows to a band, 0 for no banding (:func:`row_band_size`).
        col_band: columns to a band, 0 for no banding.
        row: the row, from 0.
        row_count: rows in the table.
        col: the grid column the cell starts in, from 0.
        col_span: the grid columns it covers, at least 1.
        col_count: grid columns in the table.
    """
    out: set[str] = set()
    first = look.first_row and row == 0
    last = look.last_row and row_count > 0 and row == row_count - 1
    if first:
        out.add("firstRow")
    if last:
        out.add("lastRow")
    if look.h_band and row_band > 0 and not first and not last:
        band = (row - (1 if look.first_row else 0)) // row_band
        out.add("band1Horz" if band % 2 == 0 else "band2Horz")
    first_col = look.first_column and col == 0
    last_col = look.last_column and col_count > 0 and col + max(1, col_span) - 1 >= col_count - 1
    if first_col:
        out.add("firstCol")
    if last_col:
        out.add("lastCol")
    if look.v_band and col_band > 0 and not first_col and not last_col:
        band = (col - (1 if look.first_column else 0)) // col_band
        out.add("band1Vert" if band % 2 == 0 else "band2Vert")
    return _with_corners(out)


def resolve(
    look: Look,
    row_band: int,
    col_band: int,
    row: int,
    row_count: int,
    col: int,
    col_span: int,
    col_count: int,
    row_cache: Any = None,
    cell_cache: Any = None,
    paragraph_cache: Any = None,
) -> frozenset[str]:
    """The conditions a cell, or a paragraph in it, is under: the caches where written, else the position.

    Word writes the row conditions on the ``w:tr``, the column conditions on the
    ``w:tc`` and the row's again on each ``w:p``, and never the corners. So the
    row's cache decides the rows' axis and the cell's the columns', a
    paragraph's is added to whichever axis it names, an axis with no cache falls
    back to :func:`at_position`, and the corners follow. Every condition is then
    gated by the look, so that a stale cache can't bring in a format the table
    has turned off.
    """
    computed = at_position(look, row_band, col_band, row, row_count, col, col_span, col_count)
    paragraph = from_cnf(paragraph_cache)
    out: set[str] = set()
    for cache, axis in ((row_cache, _ROW_AXIS), (cell_cache, _COLUMN_AXIS)):
        cached = (from_cnf(cache) | paragraph) & axis
        out |= cached if _states(cache) or cached else computed & axis
    return _with_corners(gate(out, look))


def row_conditions(look: Look, row_band: int, row: int, row_count: int, cache: Any = None) -> frozenset[str]:
    """The conditions a row is under for its own properties (``w:trPr``): first row, last row or a band."""
    found = from_cnf(cache) if _states(cache) else at_position(look, row_band, 1, row, row_count, 1, 1, 3)
    return gate(found & _ROW_AXIS, look)


def h_band_rows(look: Look, row_band: int, row: int, row_count: int) -> tuple[int, int] | None:
    """The first and last row of the band `row` is in, or None where it is in none."""
    return _band_extent(row_band, row, row_count, look.first_row, look.last_row)


def v_band_cols(look: Look, col_band: int, col: int, col_count: int) -> tuple[int, int] | None:
    """The first and last column of the band `col` is in, or None where it is in none."""
    return _band_extent(col_band, col, col_count, look.first_column, look.last_column)


def _band_extent(size: int, index: int, count: int, skip_first: bool, skip_last: bool) -> tuple[int, int] | None:
    if size <= 0:
        return None
    first = 1 if skip_first else 0
    last = count - 1 - (1 if skip_last else 0)
    if index < first or index > last:
        return None
    start = first + (index - first) // size * size
    return start, min(last, start + size - 1)


def gate(conditions: Iterable[str], look: Look) -> frozenset[str]:
    """`conditions` without those the look doesn't allow."""
    return frozenset(conditions) & _allowed(look)


def _with_corners(conditions: Iterable[str]) -> frozenset[str]:
    """`conditions` and the corner cells they imply."""
    out = set(conditions)
    for row, column, corner in (
        ("firstRow", "firstCol", "nwCell"),
        ("firstRow", "lastCol", "neCell"),
        ("lastRow", "firstCol", "swCell"),
        ("lastRow", "lastCol", "seCell"),
    ):
        if row in out and column in out:
            out.add(corner)
    return frozenset(out)


# ---------------------------------------------------------------- a style's entries


def condition_of(tbl_style_pr: Any) -> str | None:
    """The condition a ``w:tblStylePr`` is for, its ``w:type``, or None."""
    value = getattr(tbl_style_pr, "type_value", None)
    return None if value is None else str(getattr(value, "value", value))


def lookup(table_style: Any, condition: str) -> Any:
    """The style's ``w:tblStylePr`` for a condition, or None. Pass a style whose chain is merged."""
    for entry in getattr(table_style, "tbl_style_pr", None) or ():
        if entry is not None and condition_of(entry) == condition:
            return entry
    return None


def applicable(table_style: Any, conditions: Iterable[str]) -> list[Any]:
    """The style's entries that apply under these conditions, in the order they are applied (:data:`PRECEDENCE`).

    A ``wholeTable`` entry always applies, and comes first.
    """
    if not getattr(table_style, "tbl_style_pr", None):
        return []
    held = set(conditions)
    found = (lookup(table_style, name) for name in PRECEDENCE if name == WHOLE_TABLE or name in held)
    return [entry for entry in found if entry is not None]


def formats_text(entry: Any) -> bool:
    """Whether a ``w:tblStylePr``, or a table style itself, has paragraph or run properties of its own to give."""
    return entry is not None and not (is_empty_ppr(entry.p_pr) and is_empty_rpr(entry.r_pr))


def conditional_p_pr(entries: Iterable[Any]) -> Any:
    """The paragraph properties these entries give, merged in order into a new object; None where none has any."""
    out = None
    for entry in entries:
        if not is_empty_ppr(entry.p_pr):
            out = apply_ppr(entry.p_pr, out)
    return out


def conditional_r_pr(entries: Iterable[Any]) -> Any:
    """:func:`conditional_p_pr` for the run properties."""
    from docx4j_py.wml import RPr

    out = None
    for entry in entries:
        if not is_empty_rpr(entry.r_pr):
            out = apply_rpr(entry.r_pr, out, RPr)
    return out


def conditional_tr_pr(entries: Iterable[Any]) -> Any:
    """:func:`conditional_p_pr` for the row properties."""
    out = None
    for entry in entries:
        if not is_empty_tr_pr(entry.tr_pr):
            out = apply_tr_pr(entry.tr_pr, out)
    return out


def conditional_tc_pr(entries: Iterable[Any]) -> Any:
    """:func:`conditional_p_pr` for the cell properties."""
    out = None
    for entry in entries:
        if not is_empty_tc_pr(entry.tc_pr):
            out = apply_tc_pr(entry.tc_pr, out)
    return out


def key(conditions: Iterable[str]) -> str:
    """A short name for a set of conditions, in precedence order (``firstCol-firstRow-nwCell``); ``""`` for none."""
    held = set(conditions)
    return "-".join(name for name in PRECEDENCE if name != WHOLE_TABLE and name in held)


def has_tbl_header(tr_pr: Any) -> bool:
    """Whether a row's own ``w:trPr`` says ``w:tblHeader``."""
    from docx4j_py.wml import TblHeader

    return any(isinstance(item, TblHeader) and is_on(item) for item in getattr(tr_pr, "content", None) or ())
