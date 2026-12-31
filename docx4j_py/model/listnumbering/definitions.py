"""The list definitions and the counters. docx4j ``model.listnumbering``.

Three classes and two of state, each one docx4j's:

:class:`ListLevel`
    one ``w:lvl``: its ``w:start``, ``w:numFmt``, ``w:lvlText``,
    ``w:lvlRestart``, ``w:isLgl``, the ``w:pStyle`` it is linked to, the font its
    ``w:rPr`` names and the ``w:ind`` its ``w:pPr`` states. An instance's level
    is a copy of the abstract one with the ``w:lvlOverride/w:lvl`` applied over
    it (:meth:`ListLevel.set_overrides`).
:class:`AbstractListNumberingDefinition`
    one ``w:abstractNum``, and the ``w:numStyleLink`` it may take its levels from.
:class:`ListNumberingDefinition`
    one ``w:num``: the abstract definition it names, with its ``w:lvlOverride``\\ s
    applied, and the counting --- :meth:`increment_counter` and
    :meth:`current_number_string`.
:class:`NumberingState`
    the counters of **one story of one traversal**, keyed by the *referencing*
    ``w:abstractNum`` and the level, which is the sharing rule Word applies
    (docx4j CR-014 probes P1 and P2, measured): every ``w:num`` over one abstract
    definition continues one sequence, and a ``w:numStyleLink`` definition is a
    list of its own.
:class:`NumberingStates`
    one state per story --- the body, the headers and footers together, the
    footnotes, the endnotes, the comments (CR-014 probe P7).

The definitions are read from **lxml**, not from the typed model: CR-003 Phase K
promised that reading a document never unmarshals the numbering part, and a
document whose labels are only read is still written back byte for byte. What a
level's ``w:ind`` contributes therefore comes out as :class:`Indent`, twips in a
frozen dataclass, rather than as a typed ``w:ind`` (CR-003 section 18).
"""

from __future__ import annotations

import dataclasses
from typing import Any

from docx4j_py.model.listnumbering.formats import format_value
from docx4j_py.model.values import integer, on_off

__all__ = [
    "LEVELS",
    "AbstractListNumberingDefinition",
    "Counter",
    "Indent",
    "ListLevel",
    "ListNumberingDefinition",
    "NumberingState",
    "NumberingStates",
    "StyleNumbering",
    "decimal",
    "num_fmt_of",
    "read_definitions",
]

#: What Word draws for a count of 0 where the format's own formatter doesn't say it (Word rounds ``cr033-l`` and
#: ``wd116``, CR-033 section 17.3): nothing in letters and the like, so that a label is the level's other text only, and
#: a character of their own in three counting formats. Every other format with a formatter here draws it as
#: :func:`~docx4j_py.model.listnumbering.formats.format_value` does.
_ZERO: dict[str, str] = {
    **dict.fromkeys(("upperLetter", "lowerLetter", "upperRoman", "lowerRoman"), ""),
    **dict.fromkeys(("russianUpper", "russianLower", "hebrew1", "arabicAlpha", "thaiLetters", "chicago"), ""),
    "japaneseCounting": "\u3007",
    "chineseCounting": "\u25cb",
    "chineseCountingThousand": "\u3007",
}

#: The same for a custom format, by its ``w:format``. The Turkish capitals go by the small letters, and the last by
#: ``japaneseCounting``, which it is. The Greek numerals' 0 isn't measured: decimal, as docx4j's.
_CUSTOM_ZERO: dict[str, str] = {
    "\u0430, \u0439, \u043a, ...": "",
    "a, \u00e7, \u011d, ...": "",
    "A, \u00c7, \u011c, ...": "",
    "\u4e00, \u4e8c, \u4e09, ...": "\u3007",
}

#: The formats a level's own number keeps under ``w:isLgl`` ("Section 1.01"); ``none`` and ``bullet`` aren't measured.
_KEPT_IN_LEGAL = frozenset({"decimalZero", "none", "bullet"})
#: The one a number taken from a level above keeps: ``01.1.`` (docx4j's round ``cr043-tw1``).
_INHERITED_KEPT_IN_LEGAL = frozenset({"decimalZero"})

#: How many levels a list definition may have (ECMA-376: ``w:ilvl`` 0 to 8).
LEVELS = 9

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_ALTERNATE_CONTENT = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"


def _w(local: str) -> str:
    return f"{_W}{local}"


def _val(element: Any, local: str) -> str | None:
    """``w:<local>/@w:val`` of a child element, or None."""
    if element is None:
        return None
    child = element.find(_w(local))
    return None if child is None else child.get(_w("val"))


def _num_fmt_element(lvl: Any) -> Any:
    """The ``w:numFmt`` Word reads from a ``w:lvl`` (lxml). docx4j ``ListLevel.numFmt``.

    Its own, else the one in the branch Word takes of its
    ``mc:AlternateContent``, which Word writes round a custom format
    (docx4j CR-088 part 3; CR-033 section 17).
    """
    own = lvl.find(_w("numFmt"))
    if own is not None:
        return own
    alternate = lvl.find(_ALTERNATE_CONTENT)
    if alternate is None:
        return None
    from docx4j_py.openpackaging.mc_load_mode import branch_taken

    branch = branch_taken(alternate)
    return None if branch is None else branch.find(_w("numFmt"))


def num_fmt_of(lvl: Any) -> Any:
    """The typed ``w:numFmt`` Word reads from a typed ``w:lvl``, or None where it states none. docx4j ``ListLevel.numFmt``.

    ``Lvl.num_fmt`` is None for a level holding a custom format as Word writes
    it: the level holds an ``mc:AlternateContent`` instead
    (``Lvl.alternate_content``), whose ``mc:Choice`` holds the custom format and
    whose ``mc:Fallback`` holds ``decimal``. This gives the one in the branch
    Word takes. To set another format on such a level, clear the other:
    ``lvl.alternate_content = None``.
    """
    if lvl.num_fmt is not None:
        return lvl.num_fmt
    if lvl.alternate_content is None:
        return None
    from docx4j_py.child import mce_branch, mce_branch_content
    from docx4j_py.wml import NumFmt

    return next((item for item in mce_branch_content(mce_branch(lvl.alternate_content)) if isinstance(item, NumFmt)), None)


def _int(text: str | None) -> int | None:
    """An integer attribute as Word reads it (CR-021): ``"720.5"`` is 720, ``""`` 0; absent or refused, None."""
    return integer(text)


def _twips(text: str | None) -> int | None:
    """A twips measure (``w:ind``'s) as Word reads it: :func:`_int`'s, and a universal measure too (CR-043, ``"1cm"`` 567)."""
    return integer(text, measure="twips")


def decimal(value: Any) -> str | None:
    """A ``w:numId``, ``w:abstractNumId`` or ``w:ilvl`` as the decimal Word reads it as, the emulator's key (CR-021).

    The emulator keys its definitions and levels by these values as text, as
    docx4j's does; read through :func:`~docx4j_py.model.values.integer` first,
    ``"1.0"`` and ``"1"`` are one list, as Word reads them. None when absent,
    or a form Word refuses.
    """
    read = integer(value)
    return None if read is None else str(read)


def _stated(element: Any, first: str, second: str) -> str | None:
    """``@first``, else ``@second``: the first the element states, ``""`` included (Word reads ``""`` as 0)."""
    value = element.get(_w(first))
    return element.get(_w(second)) if value is None else value


def _on(element: Any, local: str) -> bool:
    """Whether a boolean child element is present and not turned off."""
    if element is None:
        return False
    child = element.find(_w(local))
    if child is None:
        return False
    return on_off(child.get(_w("val")))


# ---------------------------------------------------------------------------
# the indent a level contributes
# ---------------------------------------------------------------------------


def _model_of(element: Any) -> Any:
    """One lxml element as the object model's own class, or None.

    The numbering definitions are read with lxml so that a document whose list
    labels are only *read* is still written back byte for byte (CR-003 section
    13); what a caller asking for the level's own ``w:lvl``, ``w:rPr`` or
    ``w:ind`` wants is nevertheless the typed object docx4j hands out, so the
    element is serialised and unmarshalled once, and the result kept on the
    level. Lenient, because a level is being *read*: a ``w:lvl`` the bindings do
    not fully know should give up what they do know rather than raise.
    """
    if element is None:
        return None
    from lxml import etree

    from docx4j_py.fragments import wml

    return wml(etree.tostring(element, encoding="unicode"), lenient=True)


@dataclasses.dataclass(frozen=True, slots=True)
class Indent:
    """A level's ``w:pPr/w:ind``, in twips. What docx4j returns as a typed ``Ind``."""

    left: int | None = None
    right: int | None = None
    hanging: int | None = None
    first_line: int | None = None

    @classmethod
    def of(cls, lvl: Any) -> Indent | None:
        """The ``w:ind`` of a ``w:lvl``'s ``w:pPr``, or None where it states none."""
        if lvl is None:
            return None
        p_pr = lvl.find(_w("pPr"))
        ind = None if p_pr is None else p_pr.find(_w("ind"))
        if ind is None:
            return None
        return cls(
            left=_twips(_stated(ind, "left", "start")),
            right=_twips(_stated(ind, "right", "end")),
            hanging=_twips(ind.get(_w("hanging"))),
            first_line=_twips(ind.get(_w("firstLine"))),
        )

    @classmethod
    def of_ind(cls, ind: Any) -> Indent | None:
        """A typed ``w:ind`` as this summary, or None.

        ``w:start`` reads as ``left`` and ``w:end`` as ``right``, the
        transitional spellings, which is what a caller laying a label out wants.
        """
        if ind is None:
            return None
        return cls(
            left=ind.left if ind.left is not None else ind.start,
            right=ind.right if ind.right is not None else ind.end,
            hanging=ind.hanging,
            first_line=ind.first_line,
        )

    def to_dict(self) -> dict[str, int]:
        """The JSON-ready view: the attributes that are stated, in twips."""
        return {
            name: value
            for name, value in dataclasses.asdict(self).items()
            if value is not None
        }


# ---------------------------------------------------------------------------
# the counters
# ---------------------------------------------------------------------------


class Counter:
    """One level's count in one :class:`NumberingState`. docx4j ``ListLevel.Counter``."""

    __slots__ = ("encountered_already", "reset_pending", "value")

    def __init__(self, value: int = 0) -> None:
        """A counter at `value`, not yet used."""
        self.value = value
        #: The level has been counted in this state; its start value is spent.
        self.encountered_already = False
        #: A shallower level reset it: it holds its start value and the next use
        #: takes that value rather than incrementing (docx4j CR-014 probe P8).
        self.reset_pending = False

    def increment(self) -> None:
        """One more item at this level."""
        self.value += 1

    def copy(self) -> Counter:
        """An independent copy; what :meth:`NumberingState.copy` is made of."""
        other = Counter(self.value)
        other.encountered_already = self.encountered_already
        other.reset_pending = self.reset_pending
        return other

    def __repr__(self) -> str:
        """``<Counter 3>``, with the two flags when they are set."""
        flags = "" if self.encountered_already else " (unused)"
        return f"<Counter {self.value}{flags}{' (reset)' if self.reset_pending else ''}>"


class NumberingState:
    """The counters of one story of one traversal. docx4j ``NumberingState``.

    Not thread-safe and not shared: one state belongs to one walk of one story,
    so that two exports at once do not interleave and a footer's list does not
    continue the body's.
    """

    __slots__ = ("_counters", "_start_overrides", "original")

    def __init__(self) -> None:
        """An empty state: every list starts again."""
        self._counters: dict[str, Counter] = {}
        self._start_overrides: set[str] = set()
        #: The count of the original's paragraphs, once a tracked change makes it another
        #: (:meth:`~.emulator.Emulator.shown_number`); else None.
        self.original: NumberingState | None = None

    def counter(self, abstract_num_id: str, ilvl: str, initial: int | None) -> Counter:
        """The counter of a level of an abstract list, created at `initial`."""
        key = f"{abstract_num_id}/{ilvl}"
        found = self._counters.get(key)
        if found is None:
            found = Counter(0 if initial is None else initial)
            self._counters[key] = found
        return found

    @property
    def counters(self) -> dict[str, Counter]:
        """Every counter this story stands at, keyed ``"<abstractNumId>/<ilvl>"``.

        docx4j ``NumberingState.counters()``, one of the parity accessors it
        made public in 17.1.1 so that a port can be held to the *counters* and
        not only to the labels (CR-003 section 18.10). The map itself, as
        docx4j's is: a caller that writes to it is counting by hand.
        """
        return self._counters

    @property
    def start_overrides_applied(self) -> set[str]:
        """The ``w:num`` start overrides spent, keyed ``"<numId>/<ilvl>"``.

        docx4j ``NumberingState.startOverridesApplied()``. A ``w:num``'s first
        use is recorded here whether or not it carries a ``w:startOverride``,
        which is docx4j's own behaviour, measured against its goldens.
        """
        return self._start_overrides

    def start_override_applied(self, num_id: str, ilvl: str) -> bool:
        """Whether this ``w:num``'s ``w:startOverride`` has been spent at a level."""
        return f"{num_id}/{ilvl}" in self._start_overrides

    def mark_start_override_applied(self, num_id: str, ilvl: str) -> None:
        """Remember that it has."""
        self._start_overrides.add(f"{num_id}/{ilvl}")

    def reset(self) -> None:
        """Every list starts again, as at the head of a story."""
        self._counters.clear()
        self._start_overrides.clear()
        self.original = None

    @property
    def is_empty(self) -> bool:
        """Nothing has been numbered in this state yet."""
        return not self._counters and not self._start_overrides

    def copy(self) -> NumberingState:
        """An independent copy: what :meth:`Emulator.peek` numbers against."""
        other = NumberingState()
        other._counters = {key: counter.copy() for key, counter in self._counters.items()}
        other._start_overrides = set(self._start_overrides)
        other.original = None if self.original is None else self.original.copy()
        return other

    def __repr__(self) -> str:
        """``<NumberingState 2 counters>``."""
        return f"<NumberingState {len(self._counters)} counters>"


class NumberingStates:
    """One :class:`NumberingState` per story. docx4j ``NumberingStates``.

    Word numbers each story from its own counters (docx4j CR-014 probe P7,
    measured): the body is one story; a section's header and footer share one;
    the footnotes part is one, the endnotes part another, the comments part a
    third; and the body's count runs past all of them untouched.
    """

    __slots__ = ("_by_part", "_headers_footers", "_main")

    def __init__(self) -> None:
        """A state for the main story, and the rest made on demand."""
        self._main = NumberingState()
        self._headers_footers: NumberingState | None = None
        self._by_part: dict[int, NumberingState] = {}

    @property
    def main(self) -> NumberingState:
        """The main document's story."""
        return self._main

    def for_part(self, part: Any) -> NumberingState:
        """The story a part's paragraphs number in."""
        kind = _story_kind(part)
        if kind == "main":
            return self._main
        if kind == "headers_footers":
            if self._headers_footers is None:
                self._headers_footers = NumberingState()
            return self._headers_footers
        key = id(part)
        found = self._by_part.get(key)
        if found is None:
            found = NumberingState()
            self._by_part[key] = found
        return found

    @staticmethod
    def new_story() -> NumberingState:
        """A fresh story: a text box's, or one comment's."""
        return NumberingState()


def _story_kind(part: Any) -> str:
    """``"main"``, ``"headers_footers"`` or the part's own story."""
    name = type(getattr(part, "_wrapped", part)).__name__
    if name in ("HeaderPart", "FooterPart"):
        return "headers_footers"
    if name in ("FootnotesPart", "EndnotesPart", "CommentsPart"):
        return name
    return "main"


# ---------------------------------------------------------------------------
# the definitions
# ---------------------------------------------------------------------------


@dataclasses.dataclass(frozen=True, slots=True)
class StyleNumbering:
    """What a paragraph style contributes to numbering: its ``w:numPr``, its base.

    Read from ``/word/styles.xml`` without unmarshalling it. `num_id` and `ilvl`
    are what the style itself states; :meth:`Emulator.effective` follows
    `based_on` for whichever of them it does not.
    """

    style_id: str
    based_on: str | None = None
    num_id: str | None = None
    ilvl: str | None = None
    default: bool = False
    ind: Indent | None = None
    has_num_pr: bool = False
    """Whether the style states a ``w:numPr`` at all. docx4j tells "not numbered"
    from "a ``w:numPr`` without a ``w:numId`` val" and gives each its own
    reason; :attr:`num_id` alone cannot."""
    kind: str = "paragraph"
    """``w:type``: ``paragraph``, or ``numbering`` for a numbering style, which
    the map holds too; only a paragraph style can own a level
    (:meth:`Emulator.level_style_id`)."""
    name: str | None = None
    """``w:name``, and None for a custom style's, which Word never merges
    with another (:meth:`Emulator.is_same_style`)."""


class ListLevel:
    """One ``w:lvl``. docx4j ``ListLevel``; the count lives in a state."""

    __slots__ = (
        "_models",
        "abstract_element",
        "abstract_num_id",
        "custom_format",
        "font",
        "has_start_override",
        "id",
        "ind",
        "is_bullet",
        "is_lgl",
        "level_text",
        "lvl_restart",
        "num_fmt",
        "override_element",
        "owner_num_id",
        "p_style",
        "start_value",
    )

    def __init__(self, element: Any = None, ilvl: str | None = None) -> None:
        """Read a level of an abstract definition from its ``w:lvl``."""
        #: The ``w:abstractNum/w:lvl`` this level was read from.
        self.abstract_element = element
        #: The instance's ``w:lvlOverride/w:lvl`` for this level, or None.
        self.override_element: Any = None
        #: ``w:ilvl``, as a string ("0" to "8").
        self.id = ilvl if ilvl is not None else (decimal(element.get(_w("ilvl"))) if element is not None else "0")
        #: The referencing ``w:abstractNum``: the counter's key.
        self.abstract_num_id = ""
        #: The ``w:num`` an instance level belongs to; None for an abstract one.
        self.owner_num_id: str | None = None
        #: ``w:start`` **less one**, since the first item increments it: -1 for a level
        #: starting at 0, or stating none, which Word counts from 0 (ECMA-376 17.9.25;
        #: round ``cr033-l``, CR-033 section 17.2). One with no value Word can read has its
        #: file repaired by Word; it counts from 1 here.
        self.start_value = -1 if element is None or element.find(_w("start")) is None else 0
        self.lvl_restart: int | None = None
        self.level_text: str | None = None
        self.font: str | None = None
        self.num_fmt: str | None = None
        #: The ``w:numFmt``'s ``w:format`` where :attr:`num_fmt` is ``custom``,
        #: ``"001, 002, 003, ..."``; None where it states none.
        self.custom_format: str | None = None
        self.is_bullet = False
        self.is_lgl = False
        self.p_style: str | None = None
        self.ind: Indent | None = None
        self.has_start_override = False
        #: The typed views of this level's ``w:lvl`` elements, unmarshalled on
        #: first use and kept (CR-002 section 15.2).
        self._models: dict[str, Any] = {}
        if element is not None:
            self._read(element)

    def _read(self, element: Any) -> None:
        """Take from a ``w:lvl`` whatever it states; leave the rest alone."""
        start = _int(_val(element, "start"))
        if start is not None:
            # one less than the user set it to, since every fetch increments
            self.start_value = start - 1
        restart = _int(_val(element, "lvlRestart"))
        if restart is not None:
            self.lvl_restart = restart
        level_text = _val(element, "lvlText")
        if level_text is not None:
            self.level_text = level_text
        r_pr = element.find(_w("rPr"))
        fonts = None if r_pr is None else r_pr.find(_w("rFonts"))
        if fonts is not None and fonts.get(_w("hAnsi")):
            self.font = fonts.get(_w("hAnsi"))
        stated = _num_fmt_element(element)
        num_fmt = None if stated is None else stated.get(_w("val"))
        if num_fmt is not None:
            self.num_fmt = num_fmt
            self.custom_format = stated.get(_w("format"))
            self.is_bullet = num_fmt == "bullet"
        p_style = _val(element, "pStyle")
        if p_style is not None:
            self.p_style = p_style
        if _on(element, "isLgl"):
            self.is_lgl = True
        ind = Indent.of(element)
        if ind is not None:
            self.ind = ind
        if start is not None and start < 0:
            # Word can't read the level, and none of its items has a label: its save writes w:numFmt "none" and an
            # empty w:lvlText (Word round wd116, a start of -1; CR-033 section 17.3)
            self.num_fmt, self.custom_format, self.level_text = "none", None, ""
            self.is_bullet = False
            self.start_value = -1

    def copy(self) -> ListLevel:
        """A copy for an instance definition. docx4j's copy constructor."""
        other = ListLevel.__new__(ListLevel)
        for name in ListLevel.__slots__:
            setattr(other, name, getattr(self, name))
        other._models = {}  # the overrides this copy is about to take change them
        return other

    def set_overrides(self, element: Any) -> None:
        """Apply this instance's ``w:lvlOverride/w:lvl``. docx4j ``setOverrides``.

        docx4j merges ``w:start``, ``w:lvlRestart``, ``w:lvlText``, ``w:numFmt``
        and the level font attribute by attribute, but reads ``w:isLgl`` and
        ``w:pStyle`` (with ``w:suff``, ``w:lvlJc`` and ``w:lvlPicBulletId``,
        which nothing here models) off **one** level, the override when the
        instance has one: an override level that states no ``w:isLgl`` turns
        legal numbering off. Aligned 2026-09-19 with docx4j and its TypeScript
        port (CR-003 section 18.10); no fixture has such a document.
        """
        self.override_element = element
        self._read(element)
        self.is_lgl = _on(element, "isLgl")
        self.p_style = _val(element, "pStyle")
        self._models.clear()

    def set_start_value(self, value: int) -> None:
        """A ``w:startOverride``: applied on the first use of this ``w:num``."""
        self.start_value = value
        self.has_start_override = True

    # -- the typed views (docx4j's JAXB plane) -----------------------------

    def _model(self, key: str, element: Any) -> Any:
        """`element` as the object model's own class, unmarshalled once and kept."""
        if key not in self._models:
            self._models[key] = _model_of(element)
        return self._models[key]

    @property
    def lvl(self) -> Any:
        """The **abstract** ``w:lvl`` as a typed object. docx4j ``getJaxbAbstractLvl``."""
        return self._model("abstract", self.abstract_element)

    @property
    def override_lvl(self) -> Any:
        """The instance's ``w:lvlOverride/w:lvl`` as a typed object, or None."""
        return self._model("override", self.override_element)

    @property
    def r_pr(self) -> Any:
        """The **abstract** level's ``w:rPr``, never the override's. docx4j ``getRPr``."""
        lvl = self.lvl
        return None if lvl is None else lvl.r_pr

    @property
    def label_r_pr(self) -> Any:
        """The ``w:rPr`` the label is drawn with. docx4j ``getLabelRPr``.

        The ``w:lvlOverride/w:lvl``'s where the instance overrides this level
        with one carrying a ``w:rPr``, else the abstract level's --- one or the
        other, as Word applies them (docx4j CR-014 probe P3, measured: an
        abstract ``w:i`` under an override ``w:b`` and ``w:sz`` 36 gives Word a
        bold 18 pt label with no italic anywhere). A replacement, not a merge.
        """
        override = self.override_lvl
        if override is not None and override.r_pr is not None:
            return override.r_pr
        return self.r_pr

    @property
    def own_ind(self) -> Any:
        """The level's own ``w:ind`` as a typed object. docx4j ``ResultTriple.getIndent``.

        The instance's override level's where it states one, else the abstract
        level's; the linked style's is :meth:`Emulator.ind_of`, not this.
        """
        override = self.override_lvl
        if override is not None and override.p_pr is not None and override.p_pr.ind is not None:
            return override.p_pr.ind
        lvl = self.lvl
        if lvl is not None and lvl.p_pr is not None:
            return lvl.p_pr.ind
        return None

    @property
    def ilvl(self) -> int:
        """:attr:`id` as an ``int``; 0 where the ``w:lvl`` states none."""
        read = integer(self.id)
        return 0 if read is None else read

    def counter(self, state: NumberingState) -> Counter:
        """This level's counter in the given state."""
        return state.counter(self.abstract_num_id, self.id, self.start_value)

    def increment_counter(self, state: NumberingState) -> None:
        """One more item at this level. docx4j ``incrementCounter(state)``.

        The shared counter takes this level's start value the first time it is
        met in the state, and again the first time this instance level's
        ``w:num`` is met there when that ``w:num`` overrides the start ---
        deferred until then, since otherwise earlier numbering over the same
        abstract list would use it.
        """
        counter = self.counter(state)
        override_pending = (
            self.has_start_override
            and self.owner_num_id is not None
            and not state.start_override_applied(self.owner_num_id, self.id)
        )
        if override_pending or not counter.encountered_already:
            counter.value = self.start_value
            counter.encountered_already = True
            counter.reset_pending = False
            if self.owner_num_id is not None:
                state.mark_start_override_applied(self.owner_num_id, self.id)
        if counter.reset_pending:
            # the reset already placed the counter at its start value
            counter.reset_pending = False
            return
        counter.increment()

    def reset_counter(self, state: NumberingState) -> None:
        """A shallower level was used: show the start value until next used.

        docx4j CR-014 probe P8: before this the counter went to start - 1 and a
        deeper label printed it, so a level-2 item straight after a level-0 one
        read "2.0.1" where Word reads "2.1.1".
        """
        counter = self.counter(state)
        counter.value = self.start_value + 1
        counter.reset_pending = True

    def restarts_after(self, shallower_ilvl: int) -> bool:
        """Whether using `shallower_ilvl` restarts this level (ECMA-376 17.9.11).

        Without ``w:lvlRestart`` any shallower level restarts it; ``w:val="0"``
        means none does; ``w:val="n"`` means levels 1..n (so ilvl 0..n-1) do and
        deeper ones do not. Measured, docx4j CR-014 probe P8.
        """
        if self.lvl_restart is None:
            return True
        if self.lvl_restart <= 0:
            return False
        return shallower_ilvl <= self.lvl_restart - 1

    def current_value_formatted(self, state: NumberingState, where: str | None = None) -> str:
        """The count at this level, in this level's ``w:numFmt``; a 0 as Word draws it, which in letters is nothing."""
        value = self.counter(state).value
        if value == 0:
            zero = _CUSTOM_ZERO.get(self.custom_format or "") if self.num_fmt == "custom" else _ZERO.get(str(self.num_fmt))
            if zero is not None:
                return zero
        return format_value(self.num_fmt, value, where, self.custom_format)

    def current_value_unformatted(self, state: NumberingState) -> str:
        """The count at this level, as a decimal (what ``w:isLgl`` shows)."""
        return str(self.counter(state).value)

    def __repr__(self) -> str:
        """``<ListLevel 0 decimal '%1.'>``."""
        return f"<ListLevel {self.id} {self.num_fmt} {self.level_text!r}>"


class AbstractListNumberingDefinition:
    """One ``w:abstractNum``. docx4j ``AbstractListNumberingDefinition``."""

    __slots__ = ("element", "id", "levels", "linked_style_id", "style_link")

    def __init__(self, element: Any) -> None:
        """Read the definition and its levels from a ``w:abstractNum``."""
        #: The ``w:abstractNum``.
        self.element = element
        #: ``w:abstractNumId``.
        self.id = decimal(element.get(_w("abstractNumId"))) or ""
        #: The levels, keyed by ``w:ilvl`` ("0" to "8").
        self.levels: dict[str, ListLevel] = {}
        #: ``w:numStyleLink``: the numbering style this takes its levels from.
        self.linked_style_id = _val(element, "numStyleLink")
        #: ``w:styleLink``: the inverse pointer, read and not acted on, as docx4j.
        self.style_link = _val(element, "styleLink")
        self._read_levels(element)

    def _read_levels(self, element: Any) -> None:
        for lvl in element.findall(_w("lvl")):
            level = ListLevel(lvl)
            # the REFERENCING abstract list: a w:numStyleLink definition counts
            # on its own (docx4j CR-014 probe P2)
            level.abstract_num_id = self.id
            self.levels[level.id] = level

    def update_from_linked_style(self, linked: AbstractListNumberingDefinition) -> None:
        """The second pass for a ``w:numStyleLink`` definition: take its levels."""
        if not self.has_linked_style:
            return
        self._read_levels(linked.element)

    @property
    def has_linked_style(self) -> bool:
        """Whether this definition carries ``w:numStyleLink``."""
        return bool(self.linked_style_id)

    @property
    def level_count(self) -> int:
        """How many levels are defined; 0 for an unresolved linked definition."""
        return len(self.levels)

    def __repr__(self) -> str:
        """``<AbstractListNumberingDefinition 2, 9 levels>``."""
        return f"<AbstractListNumberingDefinition {self.id}, {self.level_count} levels>"


class ListNumberingDefinition:
    """One ``w:num``. docx4j ``ListNumberingDefinition``."""

    __slots__ = ("abstract_definition", "element", "levels", "num_id")

    def __init__(
        self,
        element: Any,
        abstract_definitions: dict[str, AbstractListNumberingDefinition],
        resolve_linked_style: bool = False,
    ) -> None:
        """Build the instance from its ``w:num`` and the abstract definitions."""
        #: The ``w:num``.
        self.element = element
        #: ``w:numId``.
        self.num_id = decimal(element.get(_w("numId"))) or ""
        #: The abstract definition this names, or None.
        self.abstract_definition: AbstractListNumberingDefinition | None = None
        #: The levels, with this instance's overrides applied.
        self.levels: dict[str, ListLevel] = {}

        abstract_id = decimal(_val(element, "abstractNumId"))
        if abstract_id is None:
            return
        abstract = abstract_definitions.get(abstract_id)
        self.abstract_definition = abstract
        if abstract is None:
            return
        if abstract.level_count == 0 and abstract.has_linked_style and not resolve_linked_style:
            # resolved on the second pass, once the numbering style is known
            return

        for ilvl, level in abstract.levels.items():
            instance = level.copy()
            instance.owner_num_id = self.num_id
            self.levels[ilvl] = instance

        for override in element.findall(_w("lvlOverride")):
            ilvl = decimal(override.get(_w("ilvl")))
            if ilvl is None:
                continue
            level = self.levels.get(ilvl)
            start_override = override.find(_w("startOverride"))
            start = None if start_override is None else _int(start_override.get(_w("val")))
            if start is not None and level is not None:
                level.set_start_value(start - 1)
            lvl = override.find(_w("lvl"))
            if lvl is not None and level is not None:
                level.set_overrides(lvl)

    # -- reading -----------------------------------------------------------

    def level(self, ilvl: str | int) -> ListLevel | None:
        """The level with this ``w:ilvl``, or None."""
        return self.levels.get(str(ilvl))

    def level_exists(self, ilvl: str | int) -> bool:
        """Whether the level exists: Word writes ``w:num``\\ s whose levels do not."""
        return str(ilvl) in self.levels

    def is_bullet(self, ilvl: str | int) -> bool:
        """Whether the level's ``w:numFmt`` is ``bullet``."""
        level = self.level(ilvl)
        return bool(level is not None and level.is_bullet)

    def font(self, ilvl: str | int) -> str | None:
        """The ``w:hAnsi`` font the level's ``w:rPr`` names, or None."""
        level = self.level(ilvl)
        return None if level is None else level.font

    # -- counting ----------------------------------------------------------

    def increment_counter(self, ilvl: str | int, state: NumberingState) -> None:
        """One more item at a level, and the deeper levels that restart reset."""
        level_int = int(ilvl)
        this_level = self.level(level_int)
        if this_level is None:  # pragma: no cover - guarded by level_exists
            return

        if not this_level.counter(state).encountered_already:
            # make sure the shallower levels have been initialised
            for shallower in range(level_int - 1, -1, -1):
                level = self.level(shallower)
                if level is None or level.counter(state).encountered_already:
                    break
                level.increment_counter(state)

        this_level.increment_counter(state)

        for deeper_ilvl in range(level_int + 1, LEVELS):
            deeper = self.level(deeper_ilvl)
            if deeper is None:
                break
            if deeper.restarts_after(level_int):
                deeper.reset_counter(state)

    def current_number_string(self, ilvl: str | int, state: NumberingState) -> str:
        """The label of a level: its ``w:lvlText`` with the counters filled in.

        ``w:isLgl`` at any level shows the levels this number *inherits* in
        decimal whatever their own ``w:numFmt``, and the level carrying it too
        (Word round ``wd116``), but for a ``decimalZero`` one, which keeps its
        own: Word's Article / Section numbering prints "Section 1.01".
        """
        controlling = self.level(ilvl)
        if controlling is None:  # pragma: no cover - guarded by level_exists
            return ""
        is_legal = controlling.is_lgl
        try:
            this_level = int(ilvl)
        except (TypeError, ValueError):  # pragma: no cover - a malformed w:ilvl
            this_level = -1

        # a malformed ``w:lvlText`` never raises and reads as docx4j's
        # TypeScript port reads it (aligned 2026-09-19, CR-003 section 18.10):
        # a trailing ``%`` contributes nothing, a ``%`` before a non-digit
        # writes that character alone, and a ``%n`` naming a level the
        # definition lacks contributes nothing
        format_string = controlling.level_text or ""
        out: list[str] = []
        index = 0
        while index < len(format_string):
            char = format_string[index]
            if char == "%":
                if index == len(format_string) - 1:
                    break
                following = format_string[index + 1]
                if following.isdigit():
                    level_id = int(following) - 1  # the format string is 1-based
                    level = self.level(level_id)
                    if level is not None:
                        kept = _KEPT_IN_LEGAL if level_id == this_level else _INHERITED_KEPT_IN_LEGAL
                        if is_legal and level_id <= this_level and level.num_fmt not in kept:
                            out.append(level.current_value_unformatted(state))
                        else:
                            out.append(
                                level.current_value_formatted(state, f"numId {self.num_id}")
                            )
                else:
                    out.append(following)
                index += 2
                continue
            out.append(char)
            index += 1
        return "".join(out)

    def __repr__(self) -> str:
        """``<ListNumberingDefinition 3 over abstract 2>``."""
        abstract = None if self.abstract_definition is None else self.abstract_definition.id
        return f"<ListNumberingDefinition {self.num_id} over abstract {abstract}>"


# ---------------------------------------------------------------------------
# reading a whole numbering part
# ---------------------------------------------------------------------------


def read_definitions(
    root: Any, styles: dict[str, StyleNumbering] | None = None
) -> tuple[dict[str, AbstractListNumberingDefinition], dict[str, ListNumberingDefinition]]:
    """The two maps of a ``w:numbering``. docx4j ``initialiseMaps``.

    Two passes, as docx4j's: the first reads every ``w:abstractNum`` and every
    ``w:num``; when an abstract definition carries ``w:numStyleLink`` the second
    resolves it (``resolveLinkedAbstractNum``) --- through the numbering style,
    to the ``w:num`` its ``w:numPr`` names, to *that* ``w:num``'s abstract
    definition, whose levels it takes while counting under its own id.

    Args:
        root: the ``w:numbering`` element, as lxml.
        styles: the paragraph styles' numbering, for ``w:numStyleLink``.

    Returns:
        ``(abstract definitions by w:abstractNumId, instances by w:numId)``.
    """
    abstracts: dict[str, AbstractListNumberingDefinition] = {}
    instances: dict[str, ListNumberingDefinition] = {}
    if root is None:
        return abstracts, instances

    needs_second_pass = False
    for element in root.findall(_w("abstractNum")):
        definition = AbstractListNumberingDefinition(element)
        abstracts[definition.id] = definition
        if definition.has_linked_style:
            needs_second_pass = True

    for element in root.findall(_w("num")):
        definition = ListNumberingDefinition(element, abstracts, False)
        instances[definition.num_id] = definition

    if not needs_second_pass:
        return abstracts, instances

    for definition in abstracts.values():
        _resolve_linked(definition, abstracts, instances, styles or {})
    for element in root.findall(_w("num")):
        definition = ListNumberingDefinition(element, abstracts, True)
        instances[definition.num_id] = definition
    return abstracts, instances


def _resolve_linked(
    definition: AbstractListNumberingDefinition,
    abstracts: dict[str, AbstractListNumberingDefinition],
    instances: dict[str, ListNumberingDefinition],
    styles: dict[str, StyleNumbering],
) -> None:
    """docx4j ``resolveLinkedAbstractNum``: the style, its ``w:num``, its abstract."""
    if not definition.has_linked_style:
        return
    style = styles.get(definition.linked_style_id or "")
    if style is None or style.num_id is None:
        return
    instance = instances.get(style.num_id)
    linked = None if instance is None else instance.abstract_definition
    if linked is None or linked is definition:
        return
    definition.update_from_linked_style(linked)
