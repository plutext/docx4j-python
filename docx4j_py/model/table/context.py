"""Where a paragraph sits in a table. docx4j ``org.docx4j.model.table.TableContext`` and ``CellContext``.

CR-008 section 3.2. A :class:`TableContext` is a reading of one table: the table
style it resolves to, the conditional formats its ``w:tblLook`` asks for, its
band sizes, and where each row and cell stands. It gives a paragraph in one of
its cells its :class:`CellContext`, which the property resolver puts between the
document defaults and the paragraph's style (ECMA-376-1 17.7.2).

**Rows and cells are the stored ones**, a nested table's left out, and a row or
cell tracked as deleted or inserted counts like any other, whichever view is
read: that is how Word counts them, also where it doesn't show the row (Word's
round ``cr008-w1``, CR-008 section 6.3). Of a kept ``mc:AlternateContent`` they
are the branch's Word reads.

**Built for a table and held while in it.** It is a reading of the content, so
the resolver keeps none: one kept would be wrong once a row was added. It reads
the rows once, and a row's cells when that row is first asked about.
"""

from __future__ import annotations

from collections.abc import Iterable, Iterator
from dataclasses import dataclass
from typing import Any

from docx4j_py.model.table.conditions import (
    DEFAULT_LOOK,
    Look,
    applicable,
    col_band_size,
    condition_of,
    formats_text,
    resolve,
    row_band_size,
    row_cnf,
    row_conditions,
)
from docx4j_py.model.values import integer

__all__ = ["CellContext", "ContextKey", "TableContext", "enclosing_cell_of"]

_NO_CONDITIONS: frozenset[str] = frozenset()


@dataclass(frozen=True, slots=True)
class ContextKey:
    """What a table gives a paragraph's formatting, as a value: two equal keys get the same. docx4j ``CellContext.Key``.

    The table style's id and the conditional formats that give text formatting,
    ``wholeTable`` included: never the conditions that format borders alone, and
    never a joined string, since a style id may hold any separator.
    """

    table_style_id: str | None
    conditions: frozenset[str]


class CellContext:
    """The table's part in a paragraph's formatting: its table style and the conditions it is under. Immutable.

    From :meth:`TableContext.for_paragraph`, a
    :class:`~docx4j_py.model.table.tracker.TableContextTracker`, or the
    resolver's ``cell_context_of``. None stands for "not in a table".
    """

    __slots__ = (
        "conditions",
        "formats_text",
        "key",
        "style_formats_text",
        "table_style",
        "table_style_id",
        "text_conditions",
    )

    def __init__(self, table_style_id: str | None, table_style: Any, conditions: Iterable[str] = ()) -> None:
        """Under `conditions`, of a table resolving to `table_style_id`, whose merged chain is `table_style`."""
        #: The id of the table style the table resolves to, or None.
        self.table_style_id = table_style_id
        #: That style's ``w:basedOn`` chain, merged: shared, so read it and don't change it.
        self.table_style = table_style
        #: The conditions the paragraph is under, gated by the table's ``w:tblLook``.
        self.conditions = frozenset(conditions)
        #: The style's entries that apply here and give text formatting, in the order they are applied.
        self.text_conditions = tuple(e for e in applicable(table_style, self.conditions) if formats_text(e))
        own = formats_text(table_style)
        #: Whether the table style gives **this** paragraph any formatting.
        self.formats_text = own or bool(self.text_conditions)
        #: Whether it formats text **anywhere**, under a condition this paragraph isn't under too: below
        #: compatibility mode 15 that brings in [MS-DOCX]'s size exception (docx4j ``900b6a212``).
        self.style_formats_text = self.formats_text or any(
            formats_text(e) for e in getattr(table_style, "tbl_style_pr", None) or ()
        )
        #: The cache key of what this gives.
        self.key = ContextKey(table_style_id, frozenset(condition_of(e) or "" for e in self.text_conditions))

    def __repr__(self) -> str:
        """The table style and the conditions."""
        return f"<CellContext {self.table_style_id} {sorted(self.conditions)}>"


class TableContext:
    """What a table's paragraphs need to know about it. Made by the resolver's ``table_context(tbl)``."""

    __slots__ = (
        "_asked",
        "_cells",
        "_col_count",
        "_contexts",
        "_index",
        "_rows",
        "col_band_size",
        "look",
        "names_style",
        "row_band_size",
        "table_style",
        "table_style_id",
    )

    def __init__(self, tables: Any, resolver: Any) -> None:
        """The context of a ``w:tbl``, or of several Word joins into one, whose rows are counted together.

        Of several the first's ``w:tblPr`` decides: joining touching tables is
        CR-048's, and nothing here passes more than one yet.
        """
        tables = list(tables) if isinstance(tables, (list, tuple)) else [tables]
        tbl_pr = tables[0].tbl_pr if tables else None
        #: The id of the table style the table resolves to, or None.
        self.table_style_id: str | None = resolver.get_table_style_id_of(tbl_pr)
        #: Whether the table names its own, rather than taking the default table style.
        self.names_style: bool = resolver.names_table_style(
            getattr(getattr(tbl_pr, "tbl_style", None), "val", None)
        )
        #: The table style's chain, merged: shared, read it only.
        self.table_style: Any = resolver.get_table_style_chain(self.table_style_id)

        # the table's own w:tblPr decides the look and the band sizes; the style's is the fallback
        style_pr = self.table_style.tbl_pr

        def stating(name: str) -> Any:
            return tbl_pr if getattr(tbl_pr, name, None) is not None else style_pr

        #: Which conditional formats the table asks for.
        look = getattr(stating("tbl_look"), "tbl_look", None)
        self.look: Look = DEFAULT_LOOK if look is None else Look.of(look)
        #: Rows to a band; 0 where neither the table nor its style states one, which bands nothing.
        self.row_band_size: int = row_band_size(stating("tbl_style_row_band_size"))
        #: Columns to a band, as :attr:`row_band_size`.
        self.col_band_size: int = col_band_size(stating("tbl_style_col_band_size"))

        self._rows: list[Any] = [row for tbl in tables for row in _rows_of(tbl)]
        #: Each row's index by its identity, made at the second row asked about: one paragraph's context asks about one.
        self._index: dict[int, int] | None = None
        self._asked: tuple[Any, int] | None = None
        #: Each row's cells once read, by the row's identity: the cell's first grid column and its span.
        self._cells: dict[int, dict[int, tuple[int, int]]] = {}
        self._col_count: int | None = None
        self._contexts: dict[frozenset[str], CellContext] = {}

    # -- the shape ---------------------------------------------------------

    @property
    def row_count(self) -> int:
        """Rows in the table, a nested table's left out."""
        return len(self._rows)

    @property
    def col_count(self) -> int:
        """Grid columns in the table: the widest row's, its ``w:gridBefore`` and ``w:gridAfter`` counted."""
        if self._col_count is None:
            widest = 0
            for row in self._rows:
                cells = self._columns_of(row)
                end = max((start + span for start, span in cells.values()), default=_grid(row, "before"))
                widest = max(widest, end + _grid(row, "after"))
            self._col_count = widest
        return self._col_count

    def row_index_of(self, tr: Any) -> int:
        """A row's index in the table, or -1 for one it doesn't hold."""
        if self._index is not None:
            return self._index.get(id(tr), -1)
        if self._asked is None:
            try:
                self._asked = tr, list(map(id, self._rows)).index(id(tr))
            except ValueError:
                self._asked = tr, -1
        if self._asked[0] is tr:
            return self._asked[1]
        self._index = dict(zip(map(id, self._rows), range(len(self._rows)), strict=True))
        return self._index.get(id(tr), -1)

    def _columns_of(self, tr: Any) -> dict[int, tuple[int, int]]:
        """Each cell of a row by its identity: its first grid column, and its span."""
        found = self._cells.get(id(tr))
        if found is None:
            found = {}
            column = _grid(tr, "before")
            for tc in _cells_of(tr):
                span = integer(getattr(getattr(tc.tc_pr, "grid_span", None), "val", None))
                span = max(1, span) if span is not None else 1
                found[id(tc)] = (column, span)
                column += span
            self._cells[id(tr)] = found
        return found

    # -- the conditions ----------------------------------------------------

    def for_paragraph(self, tr: Any, tc: Any, p_pr: Any = None) -> CellContext:
        """The context of a paragraph of this table: its row, its cell and its own ``w:pPr``, for its ``w:cnfStyle``.

        A row or cell this table doesn't hold (a nested table's, or one added
        since this was built) is under no condition.
        """
        conditions = self._conditions(tr, tc, p_pr)
        found = self._contexts.get(conditions)
        if found is None:
            found = CellContext(self.table_style_id, self.table_style, conditions)
            self._contexts[conditions] = found
        return found

    def for_cell(self, tr: Any, tc: Any) -> CellContext:
        """The context of a cell, for its row and cell properties."""
        return self.for_paragraph(tr, tc)

    def _conditions(self, tr: Any, tc: Any, p_pr: Any) -> frozenset[str]:
        row = self.row_index_of(tr)
        if row < 0:
            return _NO_CONDITIONS
        place = self._columns_of(tr).get(id(tc))
        if place is None:
            return _NO_CONDITIONS
        return resolve(
            self.look,
            self.row_band_size,
            self.col_band_size,
            row,
            self.row_count,
            place[0],
            place[1],
            # the last column is asked of the look alone, and every row's cells are read only where it asks
            self.col_count if self.look.last_column else 0,
            row_cnf(tr.tr_pr),
            getattr(tc.tc_pr, "cnf_style", None),
            getattr(p_pr, "cnf_style", None),
        )

    def row_conditions(self, tr: Any) -> frozenset[str]:
        """The conditions a row is under for its own properties: the first row, the last row or a band."""
        row = self.row_index_of(tr)
        if row < 0:
            return _NO_CONDITIONS
        return row_conditions(self.look, self.row_band_size, row, self.row_count, row_cnf(tr.tr_pr))

    def applicable(self, conditions: Iterable[str]) -> list[Any]:
        """The table style's entries that apply under these conditions, those that don't format text too."""
        return applicable(self.table_style, conditions)


# ---------------------------------------------------------------- the content


def _typed(items: Any, wanted: type, others: tuple[type, ...]) -> Iterator[Any]:
    """The `wanted` elements of a list, through content controls, custom XML and the branch Word reads."""
    from docx4j_py.model.revisions.trees import block_items

    for item in items or ():
        if isinstance(item, wanted):
            yield item
        elif not isinstance(item, others):
            yield from _typed(block_items(item), wanted, others)


def _rows_of(tbl: Any) -> Iterable[Any]:
    from docx4j_py.wml import P, Tbl, Tc, Tr

    items = tbl.content or ()
    # every row its own, as in most tables: no need to look into each (one paragraph's context reads them all)
    return items if set(map(type, items)) == {Tr} else _typed(items, Tr, (Tbl, Tc, P))


def _cells_of(tr: Any) -> Iterator[Any]:
    from docx4j_py.wml import P, Tbl, Tc, Tr

    return _typed(tr.content, Tc, (Tbl, Tr, P))


def _grid(tr: Any, side: str) -> int:
    """A row's ``w:gridBefore`` or ``w:gridAfter``, or 0."""
    from docx4j_py.wml import CtTrPrBaseGridAfter, CtTrPrBaseGridBefore

    wanted = CtTrPrBaseGridBefore if side == "before" else CtTrPrBaseGridAfter
    for item in getattr(tr.tr_pr, "content", None) or ():
        if isinstance(item, wanted):
            return max(0, integer(item.val) or 0)
    return 0


def is_text_box(node: Any) -> bool:
    """Whether this is a ``w:txbxContent``, typed or a wildcard's: a story of its own, outside the table it is in."""
    from docx4j_py.child import is_any_element
    from docx4j_py.wml import CTTxbxContent

    return isinstance(node, CTTxbxContent) or (
        is_any_element(node) and str(node.qname or "").endswith("}txbxContent")
    )


def enclosing_cell_of(p: Any) -> tuple[Any, Any, Any] | None:
    """The table, row and cell a paragraph is in, by its parent pointers, or None.

    The nearest cell, its row and its table, through whatever lies between (a
    content control, custom XML, a kept ``mc:AlternateContent``). None where a
    story begins before a cell is reached, a text box, a note, a comment, a
    header, a footer or the body: a text box anchored in a cell takes none of
    the table's formatting, and neither does a note referenced from one (docx4j
    CR-030's probes T3 and T8). None too where a parent pointer is missing: a
    single-valued field assigned in code has none until the next
    ``link_parents``.
    """
    from docx4j_py.wml import Body1, CommentsComment, CTFtnEdn, Ftr, Hdr, Tbl, Tc, Tr

    stories = (CTFtnEdn, CommentsComment, Hdr, Ftr, Body1)
    tc = tr = None
    current = getattr(p, "parent", None)
    for _ in range(4096):
        if current is None or isinstance(current, stories) or is_text_box(current):
            return None
        if isinstance(current, Tc):
            tc = current if tc is None else tc
        elif isinstance(current, Tr):
            tr = current if tc is not None and tr is None else tr
        elif isinstance(current, Tbl):
            return None if tr is None else (current, tr, tc)
        current = getattr(current, "parent", None)
    return None
