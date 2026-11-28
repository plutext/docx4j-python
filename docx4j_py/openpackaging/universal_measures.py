"""A universal measure (``10mm``, ``0.5in``, ``36pt``) read as Word reads it, after the parse. CR-043 D3, Q1.

The fork's exact parse keeps such a value as its text, since it is no ``int``
(CR-021 phase 0), and lists it in the parse's kept values (``KeptValue``,
``reason="invalid"``). This pass gives each one in a field of the universal
measures table (:func:`docx4j_py.model.values.universal_measures`,
``resources/universal-measures.json``) Word's reading: the field's ``str`` is
replaced by a :class:`~docx4j_py.model.values.MeasureText`, the same text holding
:func:`~docx4j_py.model.values.universal_measure`'s integer, which
:func:`~docx4j_py.model.values.integer` reads. So every reader that goes through
``values.integer`` reads Word's value, the serialiser writes the text as read
(``save(normalise=False)`` keeps ``10mm``), and the save's integer row writes
Word's integer (:mod:`~docx4j_py.openpackaging.normalise`).

**Where it runs.** On every parse of the package's parser
(:class:`docx4j_py.runtime.UncheckedXmlParser`, :func:`docx4j_py.runtime.parser`):
a part's (:meth:`~docx4j_py.openpackaging.parts.xml_part.XmlPart._parse`, the
repair pass's reparse included, whose tree is the part's), a fragment's
(``wml(...)``, ``insert_ooxml``), a recorded property set read back as the live
class on a Reject (:func:`docx4j_py.model.revisions.props.convert`) and a text
box made typed (``islands.Island``). Each parse's tree is the one its kept list
describes.

**What it costs.** A parse whose kept list is empty, the norm, pays the test of
an empty list. Otherwise the list is looked at, and the tree is walked once only
where a kept value's (``parent_class``, ``field_name``) is in the table and its
text ends in a letter (docx4j's test, ``LenientInteger.parseMeasure``). The walk
reaches every ``mc`` branch (``mce="all"``), as the save's typed rows do.
"""

from __future__ import annotations

import threading
from collections.abc import Iterable
from typing import Any

__all__ = ["measured_fields", "read", "triggers"]

_FIELDS: dict[type, tuple[tuple[str, str], ...]] | None = None
_LOCK = threading.Lock()


def measured_fields() -> dict[type, tuple[tuple[str, str], ...]]:
    """Each class of the table, to its measure fields and their units: ``CtSectPrPgMar`` to ``(("top", "twips"), ...)``."""
    global _FIELDS
    if _FIELDS is not None:
        return _FIELDS
    from importlib import import_module

    from docx4j_py.model.values import universal_measures

    found: dict[type, list[tuple[str, str]]] = {}
    for (module, name, field), unit in universal_measures().fields.items():
        cls = getattr(import_module(module), name)
        found.setdefault(cls, []).append((field, unit))
    built = {cls: tuple(fields) for cls, fields in found.items()}
    with _LOCK:
        _FIELDS = built
    return built


def triggers(kept: Iterable[Any]) -> bool:
    """Whether a parse's kept values name a field of the table whose text ends in a letter."""
    from docx4j_py.model.values import universal_measures

    keys = universal_measures().kept
    for item in kept:
        text = getattr(item, "text", None)
        if isinstance(text, str) and text[-1:].isalpha() and (item.parent_class, item.field_name) in keys:
            return True
    return False


def read(root: Any, kept: Iterable[Any] | None) -> int:
    """Give each universal measure in `root` Word's reading, where `kept` (its parse's) names one; how many.

    A field of the table holding a plain ``str`` that is a universal measure in
    its unit becomes a :class:`~docx4j_py.model.values.MeasureText`. Anything
    else is left: an ``int``, a ``MeasureText`` already, and a text that is no
    universal measure (``10px``, ``10 mm``, ``10MM``), which CR-021 reads as
    unset and the save drops.
    """
    if not kept or root is None or not triggers(kept):
        return 0
    return _walk(root)


def _walk(root: Any) -> int:
    from docx4j_py.child import is_any_element
    from docx4j_py.model.values import MeasureText, universal_measure
    from docx4j_py.runtime import context
    from docx4j_py.traversal import iter_nodes

    fields = measured_fields()
    read_count = 0
    for node in iter_nodes(root, context=context(), mce="all"):
        if is_any_element(node):
            continue
        measured = fields.get(type(node))
        if measured is None:
            continue
        for name, unit in measured:
            value = getattr(node, name, None)
            if type(value) is not str:  # absent, an int, or a MeasureText already
                continue
            reading = universal_measure(value, unit)
            if reading is not None:
                setattr(node, name, MeasureText(value, reading, unit))
                read_count += 1
    return read_count
