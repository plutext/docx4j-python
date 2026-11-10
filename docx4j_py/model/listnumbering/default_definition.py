"""Word's default list: what a numbered paragraph is counted by where the numbering part is absent or can't be read.

CR-034 Phase B, WD 0.76's REQ-510 (ruled 4 November 2026): "Where the package has no numbering part, or it cannot be
read (REQ-801), a numbered paragraph is counted as this model counts Word's default definition: one abstract
definition of nine decimal levels, each level ``w:start`` 1 and ``w:lvlText`` ``%{level+1}.``, one instance per
``w:numId`` other than 0 on that definition, the instance a style's ``w:numPr`` names plain and the instance direct
``w:numPr``\\ s name carrying a ``w:startOverride`` of 1 at every level, each paragraph at its own ``w:ilvl``." So the
direct paragraphs restart at their first and then share the style's count: heading, item, item, heading, item reads
1, 1, 2, 3, 4, as Word 365's text saves of docx4j's broken-part family read.

The definition's shape is Word's repaired save's (the WD's 0.72 item, point 2): one ``w:abstractNum`` 0, multilevel;
at level n ``w:start`` 1, ``w:numFmt`` decimal, ``w:lvlText`` ``%{n+1}.``, ``w:lvlJc`` left, and a ``w:pPr`` with a
``num`` tab and a left indent at 720·(n+1) twips, hanging 720 (CR-034 Q5). Word's save puts ``w:pStyle`` Heading1 on
level 0; this doesn't (CR-034 section 4.1): REQ-510's owner rule already gives the level to the first paragraph style
whose own ``w:numPr`` names it, and a ``w:pStyle`` would hand it to a style the document may not have.

:class:`DefaultNumberingEmulator` is an :class:`~docx4j_py.model.listnumbering.Emulator` over that definition, built
in memory and read by :func:`~docx4j_py.model.listnumbering.read_definitions` as a numbering part's is: a plain
``w:num`` for each ``w:numId`` a paragraph style names, and a restarting one for any other ``w:numId`` the first time
it is asked for. Its :attr:`~DefaultNumberingEmulator.resolver` is a :class:`DefaultNumberingResolver`, whose paragraph
merge takes a numbered level's indent from the same definition. Nothing here is attached to the package or saved. The
text model reads it (:class:`~docx4j_py.model.text.trees.PackageTrees`); the content API never does, its list readers
refusing an unreadable numbering part and reading an absent one as no list (CR-034 Q7).
"""

from __future__ import annotations

from collections.abc import Callable, Iterable
from typing import Any

from docx4j_py.model.listnumbering.definitions import (
    LEVELS,
    ListNumberingDefinition,
    decimal,
    read_definitions,
)
from docx4j_py.model.listnumbering.emulator import Emulator
from docx4j_py.model.property_resolver import PropertyResolver

__all__ = [
    "ABSTRACT_NUM_ID",
    "NUMBERING_PART_NAME",
    "DefaultNumberingEmulator",
    "DefaultNumberingResolver",
    "default_numbering",
    "restarting_num",
]

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W = "{" + _W_NS + "}"

#: The one abstract definition's ``w:abstractNumId``, as Word's repaired save numbers it.
ABSTRACT_NUM_ID = "0"
#: Where a package keeps its numbering part: the selector of ``part.absent`` where it has none (WD REQ-801, 0.76).
NUMBERING_PART_NAME = "/word/numbering.xml"
#: Each level's indent step and hanging indent, in twips (Word's repaired save; CR-034 Q5).
_INDENT = 720


def _w(local: str) -> str:
    return _W + local


def _child(parent: Any, local: str, **attributes: str) -> Any:
    from lxml import etree

    return etree.SubElement(parent, _w(local), {_w(name): value for name, value in attributes.items()})


def _num(num_id: str, restart: bool) -> Any:
    """A ``w:num`` on the default definition; with a ``w:startOverride`` of 1 at every level where it `restart`\\ s."""
    from lxml import etree

    num = etree.Element(_w("num"), {_w("numId"): num_id}, nsmap={"w": _W_NS})
    _child(num, "abstractNumId", val=ABSTRACT_NUM_ID)
    if restart:
        for ilvl in range(LEVELS):
            override = _child(num, "lvlOverride", ilvl=str(ilvl))
            _child(override, "startOverride", val="1")
    return num


def restarting_num(num_id: str) -> Any:
    """The ``w:num`` a direct ``w:numPr`` names, as Word's repaired save writes it: a ``w:startOverride`` of 1 at every level."""
    return _num(num_id, True)


def default_numbering(style_num_ids: Iterable[str] = ()) -> Any:
    """Word's default definition as a ``w:numbering`` lxml tree, with a plain ``w:num`` for each of `style_num_ids`.

    One ``w:abstractNum`` 0, ``multiLevelType`` multilevel, of nine levels; at level n ``w:start`` 1, ``w:numFmt``
    decimal, ``w:lvlText`` ``%{n+1}.``, ``w:lvlJc`` left, and a ``w:pPr`` with a ``num`` tab and ``w:ind`` at
    720·(n+1), hanging 720. No level names a ``w:pStyle``. A ``w:numId`` given twice has one ``w:num``.
    """
    from lxml import etree

    root = etree.Element(_w("numbering"), nsmap={"w": _W_NS})
    abstract = _child(root, "abstractNum", abstractNumId=ABSTRACT_NUM_ID)
    _child(abstract, "multiLevelType", val="multilevel")
    for ilvl in range(LEVELS):
        lvl = _child(abstract, "lvl", ilvl=str(ilvl))
        _child(lvl, "start", val="1")
        _child(lvl, "numFmt", val="decimal")
        _child(lvl, "lvlText", val=f"%{ilvl + 1}.")
        _child(lvl, "lvlJc", val="left")
        p_pr = _child(lvl, "pPr")
        tabs = _child(p_pr, "tabs")
        _child(tabs, "tab", val="num", pos=str(_INDENT * (ilvl + 1)))
        _child(p_pr, "ind", left=str(_INDENT * (ilvl + 1)), hanging=str(_INDENT))
    seen: set[str] = set()
    for num_id in style_num_ids:
        if num_id in seen:
            continue
        seen.add(num_id)
        root.append(_num(num_id, False))
    return root


class _Instances(dict):
    """The instances by ``w:numId``: one no style names is made, restarting, the first time it is asked for.

    So every ``w:numId`` other than 0 names a list (REQ-510's "one instance per ``w:numId`` other than 0"), and the
    instances held are the plain ones and those the reading has asked for. A key that is not a ``w:numId`` in the
    emulator's decimal form (:func:`~docx4j_py.model.listnumbering.definitions.decimal`), or is 0, names none.
    """

    __slots__ = ("_make",)

    def __init__(self, instances: dict[str, ListNumberingDefinition], make: Callable[[str], Any]) -> None:
        super().__init__(instances)
        self._make = make

    def __missing__(self, num_id: Any) -> ListNumberingDefinition:
        if not isinstance(num_id, str) or num_id == "0" or decimal(num_id) != num_id:
            raise KeyError(num_id)
        made = self._make(num_id)
        self[num_id] = made
        return made

    def get(self, num_id: Any, default: Any = None) -> Any:  # type: ignore[override]
        try:
            return self[num_id]
        except KeyError:
            return default

    def __contains__(self, num_id: object) -> bool:
        return self.get(num_id) is not None


class DefaultNumberingEmulator(Emulator):
    """An :class:`~docx4j_py.model.listnumbering.Emulator` over Word's default definition (:func:`default_numbering`).

    CR-034 section 4.1. Everything else is the emulator's own: the counters per abstract definition and level, so that
    every instance continues one count, and a ``w:startOverride`` spent at an instance's first use at a level. That is
    the WD's model as written, so no counting changes.

    - **Its definitions** are read on first use, from a tree with a plain ``w:num`` for each ``w:numId`` a paragraph
      style's own ``w:numPr`` names, as the emulator's style map reads them. A ``w:numId`` no style names gets
      :func:`restarting_num`'s instance the first time it is asked for, read as a numbering part's ``w:num`` is, on
      the one abstract definition; one both a style and a paragraph name is the style's, and plain.
    - **Its** :attr:`part` is that tree, never None, so that :meth:`number_of` counts.
    - **`read_styles`** is honoured: False reads no styles (CR-031's fix (a)), so that no ``w:numId`` is a style's and
      each restarts at its first paragraph.
    - **Its** :attr:`resolver` is a :class:`DefaultNumberingResolver` over the package, its merge's level indents this
      definition's; None where the styles are not read or the package has none.
    """

    __slots__ = ("_default_resolver", "_tree")

    def __init__(self, package: Any, *, read_styles: bool = True) -> None:
        """An emulator over the default definition for `package`; nothing is read until a definition is asked for."""
        super().__init__(package, read_styles=read_styles)
        self._tree: Any = None
        self._default_resolver: DefaultNumberingResolver | None = None

    @property
    def part(self) -> Any:
        """The definition's ``w:numbering``, built in memory on first use: no part of the package, and never saved."""
        self._ensure()
        return self._tree

    def _ensure(self) -> None:
        if self._read:
            return
        self._read = True
        try:
            styles = self.styles
            named = [
                style.num_id
                for style in styles.values()
                if style.kind == "paragraph" and style.num_id is not None and style.num_id != "0"
            ]
            self._tree = default_numbering(named)
            self._abstract, instances = read_definitions(self._tree, styles)
            self._instances = _Instances(instances, self._restarting)
        except BaseException:
            self._read = False
            raise

    def _restarting(self, num_id: str) -> ListNumberingDefinition:
        """The instance of a ``w:numId`` no style names: :func:`restarting_num`, on the one abstract definition."""
        num = restarting_num(num_id)
        self._tree.append(num)
        return ListNumberingDefinition(num, self._abstract, False)

    @property
    def resolver(self) -> Any:
        """The reading's property resolver: the package's styles, the merge's level indents this definition's.

        None for an emulator that reads no styles (``read_styles=False``), for a package with no styles part, and
        where a resolver over the styles can't be built (the base emulator's fallback).
        """
        if not self._read_styles:
            return None
        if self._default_resolver is None:
            if getattr(self._package, "style_definitions_part", None) is None:
                return None
            try:
                self._default_resolver = DefaultNumberingResolver(self._package, self)
            except Exception:  # noqa: BLE001 - no resolver is a fallback, not a failure
                return None
        return self._default_resolver

    def __repr__(self) -> str:
        """``<DefaultNumberingEmulator 2 lists>``."""
        return f"<DefaultNumberingEmulator {len(self.instance_list_definitions)} lists>"


class DefaultNumberingResolver(PropertyResolver):
    """A property resolver whose paragraph merge asks Word's default definition for a numbered level's indent.

    CR-034 section 4.4, in place of CR-031's resolver that read no numbering: a numbered paragraph's ``indent_left``
    and ``indent_hanging`` are then Word's, 720·(n+1) and 720. Everything else is the package's
    :class:`~docx4j_py.model.property_resolver.PropertyResolver`'s.
    """

    __slots__ = ("_default_numbering",)

    def __init__(self, package: Any, numbering: DefaultNumberingEmulator) -> None:
        """A resolver over `package`'s styles whose level indents are `numbering`'s."""
        self._default_numbering = numbering
        super().__init__(package)

    @property
    def numbering_indents(self) -> Any:
        """The default definition's emulator, whatever numbering part the package has."""
        return self._default_numbering
