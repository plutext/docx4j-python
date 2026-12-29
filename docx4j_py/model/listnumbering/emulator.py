"""The numbering emulator: the label Word would paint. docx4j ``Emulator``.

CR-002 section 6.2, delivered early through CR-003 Phase H because the list
views and the markdown exporter both need labels (CR-003 section 18). Given a
paragraph's ``w:pPr`` and a :class:`~docx4j_py.model.listnumbering.NumberingState`
it answers with a :class:`NumberingResult`: the label (``"1."``, ``"a)"``,
``"2.1.4."``, a bullet glyph), the font the level names, whether it is a bullet
and the indent the level contributes.

docx4j's ``Emulator`` resolves a paragraph's numbering through
``PropertyResolver``, which is CR-002 Phase B and not yet here. This resolves it
directly instead, over the rules CR-014 measured against Word:

* the paragraph's own ``w:numPr`` first, and a ``w:numId`` of **0** turns
  numbering off (Word's convention);
* otherwise the paragraph style's, following ``w:basedOn`` attribute by
  attribute, so a style stating only ``w:ilvl`` takes its ``w:numId`` from the
  style it is based on (probe ``styles-numpr-ilvl-only``, measured);
* a paragraph naming **no** style is resolved against the ``w:default="1"``
  paragraph style, which may itself be numbered (probe
  ``numbering-default-style-numbered``, measured);
* a ``w:ilvl`` the paragraph states directly is kept even when the ``w:numId``
  comes from its style;
* a level whose ``w:pStyle`` names a *different* paragraph style than the one
  that brought the numbering paints no label and is not counted (probe
  ``numbering-label-ilvl0``), unless the ``w:numPr`` is the paragraph's own,
  because direct formatting always applies.

When ``PropertyResolver`` lands this resolution moves onto it: the style walk
here is the one thing in the module that is not docx4j's own code.

Nothing here unmarshals a part. The numbering definitions and the paragraph
styles are read with lxml from the bytes the parts would be saved as, so a
document whose list labels are only *read* is still written back byte for byte
(CR-003 section 13 made that promise for the markdown exporter, which now reads
its markers from here).

A numbering or styles part whose XML is not well formed is **refused**, not read
as absent (CR-031 section 4.6, Phase A2): the reading raises the part's own
``Docx4JException`` ("Problem with part /word/numbering.xml: <lxml's message>"),
kept on the part as its ``unreadable``. The styles part raises at the first read
of the styles; the numbering part only where a definition is needed, so a
paragraph that names no list (:meth:`Emulator.names_a_list`) raises nothing for
it. The text model reads such a part as absent, with ``part.not_read``: it
hands the emulator neither part (``Emulator(package, read_styles=False)``).
"""

from __future__ import annotations

import dataclasses
import logging
from typing import Any

from docx4j_py.model.listnumbering.definitions import (
    AbstractListNumberingDefinition,
    Indent,
    ListLevel,
    ListNumberingDefinition,
    NumberingState,
    NumberingStates,
    StyleNumbering,
    decimal,
    read_definitions,
)
from docx4j_py.model.values import integer, on_off

__all__ = [
    "Emulator",
    "ItemLabel",
    "NumRef",
    "NumberingResult",
    "ResultTriple",
    "emulator_of",
    "invalidate",
    "invalidate_labels",
    "invalidate_styles",
    "is_mark_deleted",
    "labels_for",
]

logger = logging.getLogger(__name__)

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _w(local: str) -> str:
    return f"{_W}{local}"


def _root_of(part: Any) -> Any:
    """A part's root element as lxml, from the bytes it would be saved as.

    The trick :mod:`docx4j_py.model.content.describe` and the markdown exporter
    both use: ``get_xml()`` is the part's own marshalling, so an untouched part
    is its source bytes and a part the caller has edited is what it now holds,
    and neither is unmarshalled by being read here.

    A part whose XML is not well formed raises its own refusal (CR-031 section
    4.6): the ``Docx4JException`` its read raises, which the part keeps as its
    ``unreadable``, so that a later read raises it again without a parse. The
    part's read is asked only where lxml could not read the bytes, or where the
    part already holds that record, so a well-formed part costs nothing more.
    A part that will not parse here for another reason defines nothing, as
    before.

    Raises:
        Docx4JException: the part's XML is not well formed.
    """
    if part is None:
        return None
    from lxml import etree

    from docx4j_py.openpackaging.parts.xml_part import syntax_error_of

    if syntax_error_of(getattr(part, "unreadable", None)) is None:
        try:
            return etree.fromstring(part.read_xml())
        except Exception:  # noqa: BLE001, S110 - not well formed, or not read here: the part's own read says which
            pass
    if not hasattr(part, "read_contents"):
        return None
    try:
        # a private read, whose tree nothing here uses: it raises where the XML is not well formed
        part.read_contents()
    except Exception as error:
        if syntax_error_of(error) is not None:
            raise  # the part's refusal, kept as its unreadable (CR-031 D8)
    return None  # a part that will not parse here for another reason defines nothing


# ---------------------------------------------------------------------------
# what a paragraph is numbered with
# ---------------------------------------------------------------------------


@dataclasses.dataclass(frozen=True, slots=True)
class NumberingResult:
    """The label a paragraph gets. docx4j ``Emulator.NumberingResult``.

    docx4j's four (``numString``, ``numFont``, ``bullet``, ``ind``) with three
    extensions this package needs: which list and level the label came from, and
    the item's index among its siblings, which Office JS's ``ListItem`` reports
    and docx4j has no member for.
    """

    num_string: str
    """The label: ``"1."``, ``"a)"``, ``"2.1.4."``, or the bullet's glyph."""
    num_font: str | None = None
    """The ``w:hAnsi`` font the level's ``w:rPr`` names, or None."""
    is_bullet: bool = False
    """Whether the level's ``w:numFmt`` is ``bullet``."""
    ind: Any = None
    """The level's own ``w:ind`` as a typed object: the instance override
    level's where it states one, else the abstract level's. docx4j
    ``getIndent()``. Since CR-002 Phase B this is the model's ``w:ind`` and not
    the :class:`~docx4j_py.model.listnumbering.Indent` summary, which is
    :attr:`indent`."""
    ind_resolved: Any = None
    """The ``w:ind`` that actually applies, the level's linked ``w:pStyle``
    followed. docx4j ``NumberingDefinitionsPart.getInd``."""
    lvl: Any = None
    """The **abstract** ``w:lvl`` this number came from, typed. docx4j ``getLvl``."""
    r_pr: Any = None
    """The abstract level's ``w:rPr``, never the override's. docx4j ``getRPr``."""
    label_r_pr: Any = None
    """The ``w:rPr`` the label is drawn with: the override level's where it has
    one, else the abstract level's. docx4j ``getLabelRPr`` (CR-014 probe P3)."""
    num_id: str = ""
    """The ``w:numId`` the label was counted in. Extension."""
    ilvl: int = 0
    """The ``w:ilvl``. Extension."""
    count: int = 0
    """The counter's value at this level, before formatting. Extension."""
    sibling_index: int = 0
    """0-based index among the items at this level under the same parent item,
    which is the counter less the level's start value. Extension (Office JS
    ``ListItem.siblingIndex``)."""
    level: ListLevel | None = None
    """The level definition the label came from (docx4j ``getLvl``). Extension."""

    @property
    def bullet(self) -> str | None:
        """docx4j's ``getBullet``: the ``w:lvlText`` of a bullet level, else None."""
        return self.num_string if self.is_bullet else None

    @property
    def indent(self) -> Indent | None:
        """:attr:`ind` as the :class:`Indent` summary, in twips.

        ``w:start`` reads as ``left`` and ``w:end`` as ``right``, which is what
        a caller laying a label out wants; the typed :attr:`ind` keeps the
        spelling the document used.
        """
        return Indent.of_ind(self.ind)

    def to_dict(self) -> dict[str, Any]:
        """The JSON-ready view."""
        return {
            "num_string": self.num_string,
            "num_font": self.num_font,
            "is_bullet": self.is_bullet,
            "ind": None if self.indent is None else self.indent.to_dict(),
            "num_id": self.num_id,
            "ilvl": self.ilvl,
            "sibling_index": self.sibling_index,
        }


#: docx4j's older name for :class:`NumberingResult`, kept as CR-002 section 6.2
#: names it.
ResultTriple = NumberingResult


@dataclasses.dataclass(frozen=True, slots=True)
class NumRef:
    """Where a paragraph's numbering comes from. docx4j ``Emulator.NumRef``."""

    num_id: str | None = None
    """The list, or None when not numbered."""
    ilvl: str | None = None
    """The level; ``"0"`` where nothing states one."""
    direct: bool = False
    """Whether the ``w:numId`` is the paragraph's own, not its style's."""
    not_numbered: bool = False
    """Word paints no label and does not count the paragraph."""
    reason: str | None = None
    """Why not; None otherwise."""

    def __str__(self) -> str:
        """``numId 3 ilvl 0 (direct)``, or ``not numbered: ...``."""
        if self.not_numbered:
            return f"not numbered: {self.reason}"
        where = "direct" if self.direct else "from style"
        return f"numId {self.num_id} ilvl {self.ilvl} ({where})"


@dataclasses.dataclass(frozen=True, slots=True)
class ItemLabel:
    """One list paragraph of a story, as :func:`labels_for` counted it."""

    element: Any
    """The ``w:p``; held so that the cache keeps its key alive."""
    result: NumberingResult

    @property
    def num_id(self) -> str:
        """The ``w:numId`` the item counts in."""
        return self.result.num_id

    @property
    def ilvl(self) -> int:
        """The level."""
        return self.result.ilvl


# ---------------------------------------------------------------------------
# the emulator
# ---------------------------------------------------------------------------


class Emulator:
    """The numbering of one package: the definitions, and the counting.

    docx4j's ``Emulator`` is static over maps the numbering part holds; here one
    object holds both, because the style resolution it does without
    ``PropertyResolver`` needs the package too. The four entry points are
    docx4j's, as static methods over a package:
    :meth:`get_number`, :meth:`get_number_of`, :meth:`peek` and
    :meth:`Emulator.of`.
    """

    __slots__ = (
        "_abstract",
        "_default_style_id",
        "_instances",
        "_labels",
        "_numbering_state",
        "_package",
        "_read",
        "_read_styles",
        "_styles",
    )

    def __init__(self, package: Any, *, read_styles: bool = True) -> None:
        """Build the emulator over a package; the definitions are read on demand.

        `read_styles` False reads the numbering as for a package without a
        styles part: no property resolver and no style map. The text model's
        emulator where the styles part could not be read (CR-031 section 4.6),
        docx4j's ``resolverOf`` fix (a); every other reader reads the styles,
        and raises the part's refusal where they cannot be read.
        """
        self._package = package
        self._read_styles = read_styles
        self._abstract: dict[str, AbstractListNumberingDefinition] = {}
        self._instances: dict[str, ListNumberingDefinition] = {}
        self._styles: dict[str, StyleNumbering] | None = None
        self._default_style_id: str | None = None
        self._read = False
        self._numbering_state = NumberingState()
        #: The story label caches, by ``id`` of the story's container.
        self._labels: dict[int, dict[int, ItemLabel]] = {}

    # -- the definitions ---------------------------------------------------

    @property
    def package(self) -> Any:
        """The package this emulator is over."""
        return self._package

    @property
    def part(self) -> Any:
        """``/word/numbering.xml``, or None when the document has no lists."""
        return getattr(self._package, "numbering_definitions_part", None)

    def refresh(self, *, styles: bool = False) -> Emulator:
        """Read the definitions again: what a change to the numbering part needs.

        The **style** map is kept unless `styles` is given, because re-reading it
        means re-marshalling ``/word/styles.xml`` --- 20 ms on a document of any
        size --- and a change to the numbering part cannot change what a style
        contributes. :func:`invalidate_styles` is what a change to the styles
        part calls, and ``ensure_style`` calls it when it adds a definition.
        """
        self._read = False
        self._abstract = {}
        self._instances = {}
        if styles:
            self._styles = None
            self._default_style_id = None
        self._labels.clear()
        return self

    def _ensure(self) -> None:
        if self._read:
            return
        self._read = True
        try:
            root = _root_of(self.part)
            self._abstract, self._instances = read_definitions(root, self.styles)
        except BaseException:
            # a part that could not be read (CR-031 section 4.6): the next read raises again, from the part's record
            self._read = False
            raise

    @property
    def abstract_list_definitions(self) -> dict[str, AbstractListNumberingDefinition]:
        """``w:abstractNumId`` -> the definition. docx4j ``getAbstractListDefinitions``."""
        self._ensure()
        return self._abstract

    @property
    def instance_list_definitions(self) -> dict[str, ListNumberingDefinition]:
        """``w:numId`` -> the definition. docx4j ``getInstanceListDefinitions``."""
        self._ensure()
        return self._instances

    @property
    def numbering_state(self) -> NumberingState:
        """The counters the state-less calls use. docx4j ``getNumberingState``."""
        return self._numbering_state

    # -- the styles, read without unmarshalling ----------------------------

    @property
    def styles(self) -> dict[str, StyleNumbering]:
        """Every paragraph style's ``w:numPr`` and ``w:basedOn``, by style id.

        Raises:
            Docx4JException: the styles part's XML is not well formed (CR-031
                section 4.6); none for an emulator that reads no styles.
        """
        if self._styles is None:
            if not self._read_styles:
                self._styles, self._default_style_id = {}, None
            else:
                self._styles, self._default_style_id = _read_styles(self._package)
        return self._styles

    @property
    def default_paragraph_style_id(self) -> str | None:
        """The ``w:default="1"`` paragraph style's id, which may be numbered.

        docx4j ``PropertyResolver.getDefaultParagraphStyleId``; the lxml reading
        stands in where there is no resolver.
        """
        resolver = self.resolver
        if resolver is not None:
            return resolver.default_paragraph_style_id
        self.styles  # noqa: B018 - read for its effect: the default's id with it
        return self._default_style_id

    @property
    def resolver(self) -> Any:
        """The package's property resolver, or None. docx4j's ``propertyResolver``.

        None for an emulator that reads no styles (``read_styles=False``).
        """
        return _resolver_of(self._package) if self._read_styles else None

    def effective_numbering(self, style_id: str) -> StyleNumbering:
        """A style's effective ``w:numPr``. docx4j ``getEffectivePPr(styleId).getNumPr()``.

        The resolver merges the ``w:basedOn`` chain member by member, and
        ``w:numId`` and ``w:ilvl`` each inherit on their own, so a style stating
        only ``w:ilvl`` takes the ``w:numId`` of the style it is based on (probe
        ``styles-numpr-ilvl-only``, case (d)).

        CR-002 section 12.11 listed this as the one method here that was not
        docx4j's own logic --- it walked ``w:basedOn`` itself over an lxml
        reading of the styles part --- and section 15.2 is where it went: the
        resolver is the walk now. The old reading is kept as the fallback for a
        package with no resolver to ask, which is a detached body.
        """
        resolver = self.resolver
        if resolver is not None:
            # a w:pStyle naming a character, table or numbering style is read as
            # the default paragraph style (CR-047 section 5.5 (C))
            p_pr = resolver.get_effective_ppr(style_id)
            num_pr = None if p_pr is None else p_pr.num_pr
            num_id = _value(getattr(num_pr, "num_id", None)) if num_pr is not None else None
            ilvl = _value(getattr(num_pr, "ilvl", None)) if num_pr is not None else None
            return StyleNumbering(
                style_id,
                None,
                decimal(num_id),  # each as Word reads it (CR-021): "1.0" is list 1
                decimal(ilvl),
                has_num_pr=num_pr is not None,
            )
        styles = self.styles
        seen: set[str] = set()
        num_id_text: str | None = None
        ilvl_text: str | None = None
        current: str | None = style_id
        while current is not None and current not in seen:
            seen.add(current)
            style = styles.get(current)
            if style is None:
                break
            if num_id_text is None:
                num_id_text = style.num_id
            if ilvl_text is None:
                ilvl_text = style.ilvl
            current = style.based_on
        return StyleNumbering(
            style_id, None, num_id_text, ilvl_text, has_num_pr=num_id_text is not None
        )

    def linked_style_id(self, num_id: str, ilvl: str | None) -> str | None:
        """The ``w:pStyle`` a level names (ECMA-376 17.9.24), or None.

        docx4j ``NumberingDefinitionsPart.getLinkedStyleId``: the instance's
        ``w:lvlOverride/w:lvl`` where it has one, the abstract level otherwise.
        """
        definition = self.instance_list_definitions.get(num_id)
        if definition is None:
            return None
        level = definition.level(ilvl if ilvl else "0")
        return None if level is None else level.p_style

    def level_style_id(self, num_id: str, ilvl: str | None) -> str | None:
        """The paragraph style a numbering level belongs to (WD REQ-510), or None. docx4j ``Emulator.levelStyleId``.

        The one its ``w:lvl/w:pStyle`` names (the ``w:num``'s override level's
        first, :meth:`linked_style_id`); else the first paragraph style in
        styles.xml whose own ``w:numPr`` names a ``w:num`` on the same
        ``w:abstractNum`` at that level (its ``w:ilvl``, 0 where it states
        none). None where neither: no style carries the level, so a paragraph
        reaches it only through its own ``w:numPr``. docx4j ``d9acdf5e2``,
        held to Word by ``LevelOwnerTest``'s three documents.
        """
        linked = self.linked_style_id(num_id, ilvl)
        if linked:
            return linked
        definition = self.instance_list_definitions.get(num_id)
        if definition is None or definition.abstract_definition is None:
            return None
        level = ilvl if ilvl else "0"
        for style in self.styles.values():
            if style.kind != "paragraph" or style.num_id is None:
                continue
            other = self.instance_list_definitions.get(style.num_id)
            if other is None or other.abstract_definition is not definition.abstract_definition:
                continue
            if (style.ilvl or "0") == level:
                return style.style_id
        return None

    def style_linked_elsewhere(self, num_id: str, ilvl: str, style_id: str | None) -> bool:
        """Whether the level belongs to a different style than brought the numbering.

        docx4j ``Emulator.styleLinkedElsewhere``, measured on probe
        ``numbering-label-ilvl0``: Word paints no label and does not count such
        a paragraph. The level's owner is :meth:`level_style_id` (docx4j
        ``d9acdf5e2``, REQ-510); a paragraph naming no style is in the default
        paragraph style, which can own a level. The style itself or any style
        it is based on counts as the level's own, and so does another of the
        same built-in name (:meth:`is_same_style`).
        """
        linked = self.level_style_id(num_id, ilvl)
        if not linked:
            return False
        if style_id is None:
            style_id = self.default_paragraph_style_id
        if style_id is None:
            return True
        resolver = self.resolver
        styles = self.styles if resolver is None else None
        seen: set[str] = set()
        current: str | None = style_id
        while current is not None and current not in seen:
            seen.add(current)
            if self.is_same_style(linked, current):
                return False
            if resolver is not None:
                style = resolver.get_style(current)
                current = (
                    None
                    if style is None
                    else getattr(getattr(style, "based_on", None), "val", None)
                )
            else:
                entry = styles.get(current) if styles is not None else None
                current = None if entry is None else entry.based_on
        return True

    def is_same_style(self, id1: str, id2: str) -> bool:
        """Whether two style ids are one style to Word. docx4j ``PropertyResolver.isSameStyle`` (``a7cf54ad5``).

        The same id, or two styles of one type and ``w:name``, neither custom,
        which Word merges (round ``styleids-w1``): it draws the bullet of both,
        where the list's level names only one (round ``styleids-w3``, g2).
        """
        if id1 == id2:
            return True
        a, b = self.styles.get(id1), self.styles.get(id2)
        if a is None or b is None or not a.name or not b.name:
            return False
        return a.kind == b.kind and a.name.lower() == b.name.lower()

    # -- resolution --------------------------------------------------------

    def resolve(
        self,
        p_style_val: str | None,
        num_id: str | None,
        ilvl: str | None,
        direct_num_pr: bool,
    ) -> NumRef:
        """Which list and level to count a paragraph in. docx4j ``Emulator.resolve``."""
        named = self._named(p_style_val, num_id, ilvl, direct_num_pr)
        if isinstance(named, NumRef):
            return named
        num_id, ilvl, direct_num_pr, style_id = named

        # the reason strings from here on are docx4j's at VERSION_17_1_1
        # 7fba7a150, the shared contract of the three implementations
        # (CR-003 section 18.10); the two cases never appear in a golden
        origin = "the paragraph's own" if direct_num_pr else f"from style {style_id!r}"
        definition = self.instance_list_definitions.get(num_id)
        if definition is None:
            return NumRef(not_numbered=True, reason=f"no w:num for numId {num_id} ({origin})")

        if not ilvl:
            ilvl = "0"

        if not definition.level_exists(ilvl):
            return NumRef(
                not_numbered=True, reason=f"no w:lvl {ilvl} in w:num {num_id} ({origin})"
            )

        if not direct_num_pr and self.style_linked_elsewhere(num_id, ilvl, style_id):
            return NumRef(
                not_numbered=True,
                reason=(
                    f"level {ilvl} of numId {num_id} is linked to a paragraph style "
                    f"other than {style_id!r}"
                ),
            )
        return NumRef(num_id=num_id, ilvl=ilvl, direct=direct_num_pr)

    def names_a_list(self, p_pr: Any) -> bool:
        """Whether a paragraph names a list: a ``w:numId`` other than 0, its own or its style's.

        :meth:`resolve`'s first half, which reads the styles and **no**
        numbering definition: where this is False, :meth:`number` is None for
        the paragraph. What a list reader over one paragraph asks before it
        counts the paragraph's story, so that over a paragraph that names no
        list it needs no definition, and a numbering part that cannot be read
        raises nothing there (CR-031 section 4.6).
        """
        return not isinstance(self._named(*self._arguments(p_pr)), NumRef)

    @staticmethod
    def _arguments(p_pr: Any) -> tuple[str | None, str | None, str | None, bool]:
        """A ``w:pPr``'s style, ``w:numId`` and ``w:ilvl``, and whether the ``w:numId`` is its own: :meth:`number`'s reading."""
        p_style_val = _value(getattr(p_pr, "p_style", None))
        num_pr = getattr(p_pr, "num_pr", None)
        num_id = None
        ilvl = None
        if num_pr is not None:
            num_id = _value(getattr(num_pr, "num_id", None))
            ilvl = _value(getattr(num_pr, "ilvl", None))
        # each as Word reads it (CR-021): "1.0" is list 1; a refused form is unset
        num_id = decimal(num_id)
        ilvl = decimal(ilvl)
        return p_style_val, num_id, ilvl, bool(num_id)

    def _named(
        self,
        p_style_val: str | None,
        num_id: str | None,
        ilvl: str | None,
        direct_num_pr: bool,
    ) -> NumRef | tuple[str, str | None, bool, str | None]:
        """The list a paragraph names, before any definition is read: ``(num_id, ilvl, direct, style_id)``.

        A not-numbered :class:`NumRef` where it names none: no ``w:numId``, its
        own or its style's, or a ``w:numId`` of 0.
        """
        style_id = p_style_val or None

        if not num_id:
            direct_num_pr = False
            if style_id is None:
                style_id = self.default_paragraph_style_id
                if style_id is None:
                    return NumRef(
                        not_numbered=True,
                        reason="no numId, no paragraph style and no default paragraph style",
                    )
            from docx4j_py.openpackaging.exceptions import CyclicStylesException

            try:
                effective = self.effective_numbering(style_id)
            except CyclicStylesException:
                # docx4j logs and answers with the reason; a cycle raises only
                # where style_util.throw_on_cyclic_styles has been turned on
                logger.exception("cyclic styles at %s", style_id)
                return NumRef(not_numbered=True, reason=f"cyclic styles at {style_id}")
            if not effective.has_num_pr:
                # no numbering set on the style either; that is fine
                return NumRef(
                    not_numbered=True,
                    reason=f"no numId, and style {style_id!r} is not numbered",
                )
            if effective.num_id is None:
                logger.error("style %r has a w:numPr without a w:numId val", style_id)
                return NumRef(
                    not_numbered=True,
                    reason=f"style {style_id!r} has a w:numPr without a w:numId val",
                )
            num_id = effective.num_id
            if not ilvl:
                # w:ilvl (and its w:val) is optional; its absence means level 0
                ilvl = effective.ilvl or "0"

        if num_id == "0":
            # Word's convention: w:numId 0 turns numbering off for the paragraph.
            # docx4j adopted the same rule, and these reason strings, on
            # 2026-09-19 (VERSION_17_1_1 01d661547; CR-003 section 18.10)
            reason = (
                "the paragraph's w:numId 0 turns numbering off"
                if direct_num_pr
                else f"style {style_id!r}'s w:numId 0 turns numbering off"
            )
            return NumRef(not_numbered=True, reason=reason)
        return num_id, ilvl, direct_num_pr, style_id

    # -- counting ----------------------------------------------------------

    def number(self, p_pr: Any, state: NumberingState | None = None) -> NumberingResult | None:
        """The next number for a paragraph, from its ``w:pPr``. Increments `state`.

        A paragraph with no ``w:pPr`` is resolved as an empty one, against the
        default paragraph style, which may be numbered (docx4j ``c283dffdb``).
        """
        p_style_val, num_id, ilvl, direct = self._arguments(p_pr)
        return self.number_of(p_style_val, num_id, ilvl, direct, state)

    def number_of(
        self,
        p_style_val: str | None,
        num_id: str | None,
        ilvl: str | None,
        direct_num_pr: bool = False,
        state: NumberingState | None = None,
    ) -> NumberingResult | None:
        """The next number, given the style and the ``w:numPr``'s two values."""
        if self.part is None:
            return None
        if state is None:
            state = self._numbering_state
        reference = self.resolve(p_style_val, num_id, ilvl, direct_num_pr)
        if reference.not_numbered:
            return None
        definition = self.instance_list_definitions.get(reference.num_id or "")
        if definition is None or not definition.level_exists(reference.ilvl or "0"):
            # Word writes a w:num whose abstract definition is missing, or lacks
            # the level; docx4j logs and returns an empty result, this says None
            return None

        level_id = reference.ilvl or "0"
        definition.increment_counter(level_id, state)
        label = definition.current_number_string(level_id, state)
        level = definition.level(level_id)
        if level is None:  # pragma: no cover - level_exists said otherwise
            return None
        counter = level.counter(state)
        return NumberingResult(
            num_string=label,
            num_font=level.font or None,
            is_bullet=level.is_bullet,
            ind=level.own_ind,
            ind_resolved=self.ind_of(definition.num_id, level_id),
            lvl=level.lvl,
            r_pr=level.r_pr,
            label_r_pr=level.label_r_pr,
            num_id=definition.num_id,
            ilvl=level.ilvl,
            count=counter.value,
            sibling_index=max(0, counter.value - level.start_value - 1),
            level=level,
        )

    def shown_number(self, p_pr: Any, state: NumberingState) -> NumberingResult | None:
        """The number a paragraph shows where tracked changes are shown, as Word prints them. docx4j ``getShownNumber``.

        Two counts run side by side (docx4j's round ``delcount-w1``; WD REQ-510
        since 0.113). A paragraph whose mark is tracked as deleted, or is a
        move's source, has the number it has in the original; any other, the
        number it has once the changes are accepted. With no tracked change to a
        numbered paragraph this is :meth:`number`.

        Word departs from it for deleted items standing together in a list with
        a ``w:startOverride``, which it prints 1, 1, 1; not followed, as in
        docx4j.
        """
        mark = getattr(p_pr, "r_pr", None)
        deleted = is_mark_deleted(p_pr)
        inserted = mark is not None and (mark.ins is not None or mark.move_to is not None)
        change = getattr(p_pr, "p_pr_change", None)
        recorded = None if change is None else change.p_pr
        if state.original is None:
            if not deleted and not inserted and recorded is None:
                return self.number(p_pr, state)  # the two counts are one so far
            state.original = state.copy()
        if deleted and inserted:
            return self.number(p_pr, state.original.copy())  # in neither; not measured
        original = None
        if not inserted:
            original = self.number(p_pr if recorded is None else recorded, state.original)
        if not deleted:
            return self.number(p_pr, state)
        if original is None:
            # not numbered in the original: Word prints no number, but a bullet it was given since, it does
            now = self.number(p_pr, state.original.copy())
            if now is not None and now.is_bullet:
                return now
        return original

    def uncounted_number(self, p_pr: Any) -> NumberingResult | None:
        """What Word's ``listString`` is for a paragraph that isn't counted (:func:`is_mark_deleted`). Extension.

        The first number of its level, wherever its list stands: ``1.`` after
        ``3.``, ``1.1`` for a sub-heading (Office JS, 114 paragraphs; CR-052
        section 11.2). Nothing is counted.
        """
        return self.number(p_pr, NumberingState())

    def peek_number(
        self, p_pr: Any, state: NumberingState | None = None
    ) -> NumberingResult | None:
        """What :meth:`number` would return, leaving the state as it was."""
        if state is None:
            state = self._numbering_state
        return self.number(p_pr, state.copy())

    def indent_for(self, num_id: str, ilvl: str | int | None) -> Indent | None:
        """The indent a level contributes. docx4j ``NumberingDefinitionsPart.getInd``.

        The level's own ``w:pPr/w:ind`` first --- ECMA-376 17.9.24, and measured
        (docx4j CR-014 claim 7) --- and the ``w:pStyle`` it is linked to
        afterwards, following ``w:basedOn`` as every other style property does.
        """
        definition = self.instance_list_definitions.get(num_id)
        if definition is None:
            return None
        level = definition.level("0" if ilvl is None else str(ilvl))
        if level is None:
            return None
        if level.ind is not None:
            return level.ind
        if not level.p_style:
            return None
        styles = self.styles
        seen: set[str] = set()
        current: str | None = level.p_style
        while current is not None and current not in seen:
            seen.add(current)
            style = styles.get(current)
            if style is None:
                return None
            if style.ind is not None:
                return style.ind
            current = style.based_on
        return None

    # -- getInd: the indent a level contributes (docx4j NumberingDefinitionsPart)

    def get_ind(self, num_pr: Any) -> Any:
        """The ``w:ind`` a ``w:numPr``'s level contributes. docx4j ``getInd(NumPr)``.

        A **model** ``w:ind`` with no parent, or None. This is the
        :class:`~docx4j_py.model.style_util.NumberingIndents` seam the paragraph
        merge asks per layer, so that a style stating a ``w:numPr`` brings the
        level's indent with it (docx4j ``StyleUtil.apply(PPrBase, PPrBase,
        NumberingDefinitionsPart)``).
        """
        if num_pr is None:
            return None
        # each as Word reads it (CR-021): "1.0" is list 1; a refused form is unset
        ilvl = decimal(_value(getattr(num_pr, "ilvl", None)))
        num_id = decimal(_value(getattr(num_pr, "num_id", None)))
        if num_id is None:
            # w:numPr without a w:numId: docx4j logs and answers null
            return None
        # w:ilvl (and its w:val) is optional; its absence means level 0
        return self.ind_of(num_id, "0" if ilvl is None else ilvl)

    def ind_of(self, num_id: str, ilvl: str | int | None = "0") -> Any:
        """The ``w:ind`` of a level of a list. docx4j ``getInd(String, String)``.

        The instance's ``w:lvlOverride/w:lvl`` is asked first and the abstract
        ``w:lvl`` only where it answers nothing --- docx4j asks each through
        ``getIndFromLvl``, which is :meth:`_ind_from_lvl`, rather than merging
        the two levels' indents.
        """
        definition = self.instance_list_definitions.get(num_id)
        if definition is None:
            return None
        level = definition.level("0" if ilvl is None else str(ilvl))
        if level is None:
            return None
        if level.override_element is not None:
            ind = self._ind_from_lvl(level.override_element)
            if ind is not None:
                return ind
        return self._ind_from_lvl(level.abstract_element)

    def _ind_from_lvl(self, lvl: Any) -> Any:
        """docx4j ``NumberingDefinitionsPart.getIndFromLvl``.

        A ``w:ind`` the level states itself is the level's indent (ECMA-376
        17.9.24, and measured: docx4j CR-014 claim 7, probe P5). Otherwise, the
        ``w:pStyle`` named as a sibling of the level's ``w:pPr`` contributes its
        own ``w:ind``, or the first one found walking its ``w:basedOn`` chain
        (docx4j 17.1.1). A style reference *inside* the level's ``w:pPr``, and
        not also beside it, contributes nothing.
        """
        if lvl is None:
            return None
        p_pr = lvl.find(_w("pPr"))
        if p_pr is not None:
            ind = p_pr.find(_w("ind"))
            if ind is not None:
                return _ind_model(ind)
        p_style = lvl.find(_w("pStyle"))
        style_id = None if p_style is None else p_style.get(_w("val"))
        if not style_id:
            return None
        return self._ind_from_style_chain(style_id)

    def _ind_from_style_chain(self, style_id: str) -> Any:
        """The first ``w:pPr/w:ind`` found walking a style's ``w:basedOn`` chain.

        docx4j reads the style through ``PropertyResolver.getStyle`` --- the
        style as the part states it, not a resolved one --- so this does too;
        without a resolver the emulator's own lxml reading of the styles part
        stands in, which is the fallback docx4j's ``getIndFromLvl`` keeps for
        the same reason (it may be called while the resolver is initialising).
        """
        from docx4j_py.child import deep_copy

        resolver = self.resolver
        seen: set[str] = set()
        current: str | None = style_id
        while current is not None and current not in seen:
            seen.add(current)
            if resolver is not None:
                style = resolver.get_style(current)
                if style is None:
                    logger.warning("Couldn't find style %s", current)
                    return None
                p_pr = style.p_pr
                if p_pr is not None and p_pr.ind is not None:
                    return deep_copy(p_pr.ind)
                current = getattr(getattr(style, "based_on", None), "val", None)
                continue
            entry = self.styles.get(current)
            if entry is None:
                logger.warning("Couldn't find style %s", current)
                return None
            if entry.ind is not None:
                return _ind_model_of(entry.ind)
            current = entry.based_on
        return None

    # -- docx4j's entry points ---------------------------------------------

    @staticmethod
    def of(package: Any) -> Emulator | None:
        """The package's emulator. docx4j ``NumberingDefinitionsPart.getEmulator``."""
        return emulator_of(package)

    @staticmethod
    def get_number(
        package: Any, p_pr: Any, state: NumberingState | None = None
    ) -> NumberingResult | None:
        """docx4j ``Emulator.getNumber(wmlPackage, pPr, state)``."""
        emulator = emulator_of(package)
        return None if emulator is None else emulator.number(p_pr, state)

    @staticmethod
    def get_number_of(
        package: Any,
        p_style_val: str | None,
        num_id: str | None,
        ilvl: str | None,
        direct_num_pr: bool | None = None,
        state: NumberingState | None = None,
    ) -> NumberingResult | None:
        """docx4j's ``getNumber(pkg, pStyleVal, numId, levelId, directNumPr, state)``.

        Python has no overloads, so docx4j's second ``getNumber`` is a second
        name (CR-003 section 18). `direct_num_pr` defaults to "the numId given
        here is the paragraph's own", which is what docx4j's four-argument
        overload assumes.
        """
        emulator = emulator_of(package)
        if emulator is None:
            return None
        if direct_num_pr is None:
            direct_num_pr = bool(num_id)
        return emulator.number_of(p_style_val, num_id, ilvl, direct_num_pr, state)

    @staticmethod
    def peek(
        package: Any, p_pr: Any, state: NumberingState | None = None
    ) -> NumberingResult | None:
        """docx4j ``Emulator.peek``: the number, without taking it."""
        emulator = emulator_of(package)
        return None if emulator is None else emulator.peek_number(p_pr, state)

    def __repr__(self) -> str:
        """``<Emulator 3 lists, 2 definitions>``."""
        return (
            f"<Emulator {len(self.instance_list_definitions)} lists, "
            f"{len(self.abstract_list_definitions)} definitions>"
        )


def _value(obj: Any) -> Any:
    """``w:val`` as a plain value, whether the model made it an enum or not."""
    val = getattr(obj, "val", None)
    return getattr(val, "value", val)


#: ``w:ind``'s twelve attributes, schema name to model attribute name.
_IND_ATTRIBUTES: tuple[tuple[str, str], ...] = (
    ("left", "left"),
    ("leftChars", "left_chars"),
    ("right", "right"),
    ("rightChars", "right_chars"),
    ("start", "start"),
    ("startChars", "start_chars"),
    ("end", "end"),
    ("endChars", "end_chars"),
    ("hanging", "hanging"),
    ("hangingChars", "hanging_chars"),
    ("firstLine", "first_line"),
    ("firstLineChars", "first_line_chars"),
)


#: ``w:ind``'s twips measures, which read a universal measure (CR-043); the ``*Chars`` six are ``ST_DecimalNumber``.
_IND_TWIPS: frozenset[str] = frozenset({"left", "right", "start", "end", "hanging", "firstLine"})


def _ind_model(element: Any) -> Any:
    """An lxml ``w:ind`` as the model's ``w:ind``, attribute for attribute."""
    from docx4j_py.wml import CtPprBaseInd

    ind = CtPprBaseInd()
    for schema_name, attribute in _IND_ATTRIBUTES:
        text = element.get(_w(schema_name))
        value = _twips(text) if schema_name in _IND_TWIPS else _as_int(text)
        if value is not None:
            setattr(ind, attribute, value)
    return ind


def _ind_model_of(indent: Indent) -> Any:
    """An :class:`~docx4j_py.model.listnumbering.Indent` as the model's ``w:ind``."""
    from docx4j_py.wml import CtPprBaseInd

    return CtPprBaseInd(
        left=indent.left,
        right=indent.right,
        hanging=indent.hanging,
        first_line=indent.first_line,
    )


def _resolver_of(package: Any) -> Any:
    """The package's property resolver, or None where it has no styles to resolve."""
    if package is None:
        return None
    get = getattr(package, "get_property_resolver", None)
    if get is None:
        return None
    try:
        return get()
    except Exception:  # noqa: BLE001 - no resolver is a fallback, not a failure
        return None


def _read_styles(package: Any) -> tuple[dict[str, StyleNumbering], str | None]:
    """Every paragraph style's numbering, and the default style's id.

    Read from ``/word/styles.xml`` with lxml, as
    :func:`docx4j_py.model.content.styles.style_ids_of` reads it, so that
    reading a document's list labels leaves the styles part untouched. The
    default is the resolver's rule (the marked one, else the one named Normal:
    :func:`~docx4j_py.model.property_resolver.default_paragraph_style_id_among`,
    CR-047 section 5.5 (A)) over the same facts.
    """
    from docx4j_py.model.property_resolver import default_paragraph_style_id_among

    part = getattr(package, "style_definitions_part", None)
    root = _root_of(part)
    styles: dict[str, StyleNumbering] = {}
    default_id: str | None = None
    if root is None:
        return styles, default_id
    facts: list[tuple[str | None, str | None, bool, bool, str | None]] = []
    for style in root.findall(_w("style")):
        kind = style.get(_w("type")) or "paragraph"
        # a numbering style is here too: ``w:numStyleLink`` names one, and its
        # own ``w:pPr/w:numPr`` is how the linked list is reached (docx4j
        # ``resolveLinkedAbstractNum``). A paragraph never names one, so one map
        # serves both.
        if kind not in ("paragraph", "numbering"):
            continue
        style_id = style.get(_w("styleId"))
        if not style_id:
            continue
        based_on = None
        num_id = None
        ilvl = None
        ind = None
        p_pr = style.find(_w("pPr"))
        if p_pr is not None:
            num_pr = p_pr.find(_w("numPr"))
            if num_pr is not None:
                # each as Word reads it (CR-021): "1.0" is list 1; a refused form is unset
                num_id_element = num_pr.find(_w("numId"))
                if num_id_element is not None:
                    num_id = decimal(num_id_element.get(_w("val")))
                ilvl_element = num_pr.find(_w("ilvl"))
                if ilvl_element is not None:
                    ilvl = decimal(ilvl_element.get(_w("val")))
            ind_element = p_pr.find(_w("ind"))
            if ind_element is not None:
                ind = Indent(
                    left=_twips(_stated(ind_element, "left", "start")),
                    right=_twips(_stated(ind_element, "right", "end")),
                    hanging=_twips(ind_element.get(_w("hanging"))),
                    first_line=_twips(ind_element.get(_w("firstLine"))),
                )
        based_on_element = style.find(_w("basedOn"))
        if based_on_element is not None:
            based_on = based_on_element.get(_w("val"))
        default = on_off(style.get(_w("default")), default=False)
        name_element = style.find(_w("name"))
        name = None if name_element is None else name_element.get(_w("val"))
        custom = on_off(style.get(_w("customStyle")), default=False)
        styles[style_id] = StyleNumbering(
            style_id, based_on, num_id, ilvl, default, ind, kind=kind, name=None if custom else name
        )
        facts.append(
            (
                style_id,
                style.get(_w("type")),
                default,
                custom,
                name,
            )
        )
    return styles, default_paragraph_style_id_among(facts)


def _as_int(text: str | None) -> int | None:
    """An integer attribute as Word reads it (CR-021): ``"720.5"`` is 720, ``""`` 0; absent or refused, None."""
    return integer(text)


def _twips(text: str | None) -> int | None:
    """A twips measure (``w:ind``'s) as Word reads it: :func:`_as_int`'s, and a universal measure too (CR-043)."""
    return integer(text, measure="twips")


def _stated(element: Any, first: str, second: str) -> str | None:
    """``@first``, else ``@second``: the first the element states, ``""`` included (Word reads ``""`` as 0)."""
    value = element.get(_w(first))
    return element.get(_w(second)) if value is None else value


# ---------------------------------------------------------------------------
# one emulator per package, and the story label caches
# ---------------------------------------------------------------------------


def emulator_of(package: Any) -> Emulator | None:
    """The package's :class:`Emulator`, made on first use and kept.

    None for a package with no numbering part *and* no way to hold one --- a
    detached body --- so that a caller can ask any body about its lists.
    """
    if package is None:
        return None
    try:
        emulator = package._numbering_emulator
    except AttributeError:
        return Emulator(package)
    if emulator is None:
        emulator = Emulator(package)
        package._numbering_emulator = emulator
    return emulator


def invalidate(package: Any) -> None:
    """Forget the definitions and the labels: a change to the numbering part.

    What every writer of ``/word/numbering.xml`` calls --- the ``List`` level
    setters, ``start_new_list``, the markdown importer's ``_Numbering`` --- so
    that the next label read builds the definitions again.
    """
    if package is None:
        return
    emulator = getattr(package, "_numbering_emulator", None)
    if emulator is not None:
        emulator.refresh()


def invalidate_styles(package: Any) -> None:
    """Forget the paragraph styles' numbering as well: the styles part changed.

    What :func:`docx4j_py.model.content.styles.ensure_style` calls when it adds
    a definition. Rare, and the only reason the style map is not thrown away
    with the definitions on every numbering change.
    """
    if package is None:
        return
    emulator = getattr(package, "_numbering_emulator", None)
    if emulator is not None:
        emulator.refresh(styles=True)
    # the property resolver read the same part: its style chains and its
    # effective properties are stale too (CR-002 section 6.1)
    refresh = getattr(package, "refresh_property_resolver", None)
    if refresh is not None:
        refresh()


def invalidate_labels(package: Any) -> None:
    """Forget the counted labels, keeping the definitions.

    What :class:`docx4j_py.model.content.reports.recording` calls after every
    mutation: a paragraph inserted, deleted or renumbered changes what every
    item after it is numbered, and nothing else can know that centrally.
    """
    if package is None:
        return
    emulator = getattr(package, "_numbering_emulator", None)
    if emulator is not None:
        emulator._labels.clear()


def is_mark_deleted(p_pr: Any) -> bool:
    """Whether a paragraph's mark is tracked as deleted, or is a move's source. docx4j ``Emulator.isMarkDeleted``.

    Office JS's ``listItem.listString`` doesn't count such a paragraph: it has
    its level's first number (:meth:`Emulator.uncounted_number`), and the
    paragraphs after it the numbers they will have once the change is accepted.
    What Word prints beside a deleted paragraph is another number, which the text
    model's ``markup`` view gives (:meth:`Emulator.shown_number`).
    """
    r_pr = getattr(p_pr, "r_pr", None)
    return r_pr is not None and (r_pr.del_value is not None or r_pr.move_from is not None)


def labels_for(body: Any) -> dict[int, ItemLabel]:
    """Every list paragraph of a story, by ``id`` of its ``w:p``.

    The story is walked **from its start** in document order with a fresh
    :class:`NumberingState`, which is the only way to know what Word would paint
    in front of a paragraph in the middle of it; the answer is memoised per
    story and thrown away by :func:`invalidate_labels` on the next mutation.

    A *story* is docx4j's ``NumberingStates`` (CR-014 probe P7, measured): the
    body is one, every header and footer of the document share one (headers
    first, then footers, which is the order Word's own counts run in), and the
    footnotes, endnotes and comments parts each have their own. A body inside
    the story --- a table cell's, a content control's --- is counted with the
    part's own body, so ``cell.body.lists`` sees the numbers the page shows.

    A paragraph whose mark is tracked as deleted isn't counted
    (:func:`is_mark_deleted`): it has its level's first number, as Word's.
    """
    package = getattr(body, "package", None)
    emulator = emulator_of(package)
    if emulator is None or emulator.part is None:
        return {}
    root = _story_root(body)
    key = id(root.container)
    found = emulator._labels.get(key)
    if found is not None:
        return found

    state = NumberingState()
    for story_body in _story_bodies(root):
        labels: dict[int, ItemLabel] = {}
        for paragraph in story_body.iter_paragraphs():
            element = paragraph.element
            p_pr = getattr(element, "p_pr", None)
            if is_mark_deleted(p_pr):
                result = emulator.uncounted_number(p_pr)
            else:
                result = emulator.number(p_pr, state)
            if result is not None:
                labels[id(element)] = ItemLabel(element, result)
        emulator._labels[id(story_body.container)] = labels
    return emulator._labels.get(key, {})


def _story_root(body: Any) -> Any:
    """The body of the part `body` belongs to: a cell's story is its part's."""
    part = getattr(body, "part", None)
    if part is None:
        return body
    from docx4j_py.model.content.body import body_of

    try:
        return body_of(part)
    except Exception:  # noqa: BLE001 - a part with no block content is its own story
        return body


def _story_bodies(root: Any) -> list[Any]:
    """The bodies counted together with `root`, in the order Word counts them."""
    part = getattr(root, "part", None)
    name = type(getattr(part, "_wrapped", part)).__name__
    if name not in ("HeaderPart", "FooterPart"):
        return [root]
    from docx4j_py.model.content.body import body_of

    package = getattr(root, "package", None)
    main = getattr(package, "main_document_part", None)
    if main is None:
        return [root]
    out: list[Any] = []
    seen: set[int] = set()
    for other in list(main.header_parts()) + list(main.footer_parts()):
        wrapped = getattr(package, "trial_part", None)
        other = wrapped(other) if wrapped is not None else other
        try:
            story = body_of(other)
        except Exception:  # noqa: BLE001, S112 - a header with no content counts nothing
            continue
        if id(story.container) in seen:
            continue
        seen.add(id(story.container))
        out.append(story)
    if id(root.container) not in seen:
        out.append(root)
    return out


def states_for(package: Any) -> NumberingStates:
    """A fresh set of per-story counters. docx4j ``NumberingStates``."""
    return NumberingStates()
