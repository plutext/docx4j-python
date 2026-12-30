"""Every paragraph of a story with its table context, in one walk. docx4j ``org.docx4j.model.table.TableContextTracker``.

CR-008 section 3.3. The resolver's ``cell_context_of`` finds one paragraph's
context through its parent pointers and reads its table's rows each time, so
over every paragraph of a large table it is quadratic. This reads each table
once, and needs no parent pointers. docx4j's is a callback to extend; here it is
an iterator.
"""

from __future__ import annotations

from collections.abc import Iterator
from typing import Any

__all__ = ["TableContextTracker"]


class TableContextTracker:
    """A walk that knows the table context of each paragraph it reaches.

    ::

        for paragraph, cell_context in TableContextTracker(resolver).paragraphs(body):
            resolver.get_effective_ppr(paragraph.p_pr, cell_context)

    A nested table's paragraphs have its context and nothing of the outer
    table's. A text box is a story of its own, whose paragraphs have none.
    """

    __slots__ = ("resolver",)

    def __init__(self, resolver: Any) -> None:
        """Over a package's property resolver; None gives every paragraph no context."""
        self.resolver = resolver

    def paragraphs(self, root: Any) -> Iterator[tuple[Any, Any]]:
        """``(w:p, CellContext | None)`` for every paragraph under `root`, in document order.

        Through content controls, hyperlinks and tracked changes, into text
        boxes, and into the branch Word reads of an ``mc:AlternateContent``.
        """
        yield from self._walk(root, None, None, None)

    def _walk(self, node: Any, table: Any, tr: Any, tc: Any) -> Iterator[tuple[Any, Any]]:
        from docx4j_py.child import iter_children
        from docx4j_py.model.table.context import is_text_box
        from docx4j_py.wml import P, Tbl, Tc, Tr

        for _name, child in iter_children(node, wildcards=True):
            if isinstance(child, P):
                inside = table is not None and tr is not None and tc is not None
                yield child, table.for_paragraph(tr, tc, child.p_pr) if inside else None
                yield from self._walk(child, table, tr, tc)
            elif isinstance(child, Tbl):
                context = None if self.resolver is None else self.resolver.table_context(child)
                yield from self._walk(child, context, None, None)
            elif isinstance(child, Tr):
                yield from self._walk(child, table, child, None)
            elif isinstance(child, Tc):
                yield from self._walk(child, table, tr, child)
            elif is_text_box(child):
                yield from self._walk(child, None, None, None)
            else:
                yield from self._walk(child, table, tr, tc)
