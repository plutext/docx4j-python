"""A paragraph's place in a table, as far as its formatting goes. docx4j ``org.docx4j.model.table``, its reading half.

CR-008, docx4j CR-030. :mod:`~docx4j_py.model.table.conditions` is the condition
arithmetic (docx4j ``TableStyleConditions``), :mod:`~docx4j_py.model.table.context`
a table's and a paragraph's context, and :mod:`~docx4j_py.model.table.tracker` a
walk that knows each paragraph's. The property resolver takes the context
(:meth:`~docx4j_py.model.property_resolver.PropertyResolver.cell_context_of`).
"""

from __future__ import annotations

from docx4j_py.model.table.conditions import PRECEDENCE, Look
from docx4j_py.model.table.context import (
    CellContext,
    ContextKey,
    TableContext,
    enclosing_cell_of,
)
from docx4j_py.model.table.tracker import TableContextTracker

__all__ = [
    "PRECEDENCE",
    "CellContext",
    "ContextKey",
    "Look",
    "TableContext",
    "TableContextTracker",
    "enclosing_cell_of",
]
