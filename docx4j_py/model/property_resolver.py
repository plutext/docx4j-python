"""``PropertyResolver``: the properties that actually apply. docx4j ``org.docx4j.model.PropertyResolver``.

CR-002 section 6.1, as docx4j's CR-015 revised it. The order is ECMA-376 17.7.2's,
and Word's::

    effective_ppr(direct)      = docDefaults.pPr (+) chain_ppr(style_of(direct)) (+) direct
    effective_rpr(direct, pPr) = docDefaults.rPr (+) chain_rpr(style_of(pPr))
                                 (+) chain_rpr(direct.rStyle) (+) direct
    paragraph_mark_rpr(pPr)    = docDefaults.rPr (+) chain_rpr(style_of(pPr)) (+) pPr.rPr
    table_style(tblPr)         = Word's built-in Normal Table (where the table's style chain
                                 reaches it, or the table resolves to no style)
                                 (+) the chain above it (+) tblPr

and, for a paragraph in a table cell, whose ``cell_context`` the caller hands in
(CR-008; :meth:`PropertyResolver.cell_context_of`)::

    effective_ppr(direct, ctx) = docDefaults.pPr (+) table(ctx).pPr (+) chain_ppr(style) (+) direct
    effective_rpr(direct, pPr, ctx) = docDefaults.rPr (+) table(ctx).rPr
                                 (+ a level) chain_rpr(style) (+ a level) chain_rpr(rStyle) (+) direct
    table(ctx)                 = the table style's own pPr / rPr, then the conditional
                                 formats the cell is under, in ECMA-376-1 17.7.6's order

"a level" being where the twelve toggle properties combine rather than override
(17.7.3): a table style's bold and a paragraph style's bold make regular text.
Below compatibility mode 15 [MS-DOCX]'s size and justification exception comes on
top (:meth:`PropertyResolver.applies_table_style_size_jc_exception`). Without a
context the answer is the one outside a table.

where ``docDefaults`` is what ``w:docDefaults`` states, and Word's own defaults
where it states no ``w:rPrDefault`` or no ``w:pPrDefault``
(:class:`~docx4j_py.model.document_defaults.DocumentDefaults`, CR-047);
``style_of(pPr)`` is the paragraph's ``w:pStyle`` if it names a paragraph style
that exists, else the default paragraph style (Word writes no ``w:pStyle`` for it,
and reads a missing style, a character style and a table style as it), which is
the ``w:default="1"`` paragraph style, else the one named Normal
(:func:`default_paragraph_style_id_of`); and ``chain_ppr`` / ``chain_rpr`` are a
style's ``w:basedOn`` chain merged root-first *without* the document defaults,
cached per style id. The merging itself is
:mod:`docx4j_py.model.style_util`, driven by the property catalogue. Numbering
level indents are folded in per layer.

**Colours** (CR-009 Phase B, docx4j CR-034). A resolved colour's ``w:themeColor``
(or a shading's ``w:themeFill``) is what Word draws, the value beside it a cache
which can be stale: :meth:`PropertyResolver.resolve_color`,
:meth:`~PropertyResolver.resolve_fill` and
:meth:`~PropertyResolver.resolve_pattern_color` give the colour drawn, in the
document's :attr:`~PropertyResolver.theme_colors` (its theme part, or the bundled
theme ``pkg.default_theme`` names where it has none, and the settings'
``w:clrSchemeMapping``). The effective properties themselves keep the attributes
as written, as docx4j's do. A colour inherits as one (CR-009 Phase A).

**Live objects.** What the style forms and ``get_effective_ppr(p_pr)`` return is
cached and shared: copy it before changing it. The cached objects share no leaf
with the styles part, and resolution writes nothing into the part.

**Nothing is unmarshalled.** The styles, numbering, theme and settings parts are read with
:meth:`~docx4j_py.openpackaging.parts.xml_part.XmlPart.read_contents`, which
does not mark a part for re-marshalling, so a document whose styles nobody
edited still saves byte for byte. Once something else unmarshals the part ---
the comment styles, a caller's ``contents`` --- :meth:`PropertyResolver.refresh`
picks up that live tree instead of the private copy.
"""

from __future__ import annotations

import logging
import re
from collections.abc import Callable, Iterable
from typing import Any

from docx4j_py.model.color import ThemeColors, WordColors
from docx4j_py.model.compatibility_options import CompatibilityOptions
from docx4j_py.model.style_util import (
    apply_ppr,
    apply_ppr_base,
    apply_rpr,
    apply_style,
    apply_style_level,
    apply_tbl_pr,
    apply_toggles,
    has_direct_formatting_ppr,
    has_direct_formatting_rpr,
    is_cyclic,
)
from docx4j_py.model.values import effective, integer, is_on, on_off

__all__ = [
    "WORD_CELL_MARGIN_WITHOUT_TABLE_STYLES_TWIPS",
    "WORD_DEFAULT_CELL_MARGIN_TWIPS",
    "PropertyResolver",
    "default_paragraph_style_id_among",
    "default_paragraph_style_id_of",
    "heading_level_by_name",
    "is_built_in_normal_table",
    "resolver_of",
]

logger = logging.getLogger(__name__)

#: The cache key for "no style": a styles part with no default paragraph style.
_NO_STYLE = ""

#: 108 twips (0.08 in): the left and right cell margin of Word's built-in Normal Table.
WORD_DEFAULT_CELL_MARGIN_TWIPS = 108

#: 10 twips (0.5 pt): the left and right cell margin Word gives a table which resolves to no
#: style in a package with no built-in Normal Table, or no styles part (CR-047, docx4j CR-085).
WORD_CELL_MARGIN_WITHOUT_TABLE_STYLES_TWIPS = 10

#: "Not given", where None means something: a paragraph with no ``w:pPr`` in the view read, or one in no table.
_UNSET: Any = object()

_HEADING_NAME = re.compile(r"^heading ([1-9])$", re.IGNORECASE)
_HEADING_STYLE = "Heading"

#: ``StyleTree``'s virtual style for the document defaults, which this resolver
#: applies itself: a ``w:basedOn`` naming it is not a missing style.
_DOC_DEFAULTS = "DocDefaults"


def heading_level_by_name(style: Any) -> int:
    """The outline level (1 to 9) of a built-in heading style, or -1.

    From its ``w:name`` (``heading 1`` ... ``heading 9``). Word identifies
    built-in styles by name, so this holds in every locale;
    :meth:`PropertyResolver.get_lvl_from_heading_style` keys on the English
    style id instead, which is what docx4j's callers pass.
    """
    name = getattr(getattr(style, "name", None), "val", None)
    if name is None:
        return -1
    match = _HEADING_NAME.match(name.strip())
    return int(match.group(1)) if match else -1


def _style_kind(style: Any) -> str | None:
    value = getattr(style, "type_value", None)
    return None if value is None else str(getattr(value, "value", value))


def _name_of(style: Any) -> str | None:
    return getattr(getattr(style, "name", None), "val", None)


def default_paragraph_style_id_among(
    entries: Iterable[tuple[str | None, str | None, bool, bool, str | None]],
) -> str | None:
    """Word's default paragraph style's id among styles given as facts, or None.

    Each entry is ``(style id, w:type, marked w:default, w:customStyle, w:name)``,
    in the styles part's order; :func:`default_paragraph_style_id_of` is the rule
    itself, and this is it over facts, for a reader of the styles part that has
    no typed styles (the numbering emulator's lxml reading). A style with no
    ``w:styleId`` is passed over, as a style no paragraph can name.
    """
    named = fallback_default = fallback_style0 = None
    for style_id, kind, marked, custom, name in entries:
        if style_id is None or kind != "paragraph":
            continue
        if marked:
            return style_id
        if named is None and not custom and (name or "").lower() == "normal":
            named = style_id
        if fallback_default is None and name == "Default":
            fallback_default = style_id
        if fallback_style0 is None and style_id == "style0":
            fallback_style0 = style_id
    return named or fallback_default or fallback_style0


def default_paragraph_style_id_of(styles: Iterable[Any]) -> str | None:
    """The id of Word's default paragraph style among these ``w:style`` elements, or None.

    docx4j ``StyleDefinitionsPart.defaultParagraphStyleOf`` and the fallbacks of
    its ``getDefaultParagraphStyle`` (CR-047 section 5.5 (A), docx4j CR-085
    phase 1b). The paragraph style marked ``w:default`` (on/off: ``"0"`` is not
    marked); else, as Word decides it, the first paragraph style whose
    ``w:name`` is ``Normal``, in any case and whatever its id, unless it is
    ``w:customStyle`` on (measured, docx4j's round ``normal-default``, wnd01 to
    wnd10: a style whose id is Normal under another name is not it); else, as
    docx4j has it and unmeasured, one named ``Default``, else one of id
    ``style0``, as OpenOffice's conversions wrote. A style with no ``w:type`` is
    never the default. A read: nothing is marked in the styles part.
    """
    return default_paragraph_style_id_among(
        (
            getattr(style, "style_id", None),
            _style_kind(style),
            on_off(effective(style, "default")),
            on_off(effective(style, "custom_style")),
            _name_of(style),
        )
        for style in styles
        if style is not None
    )


def is_built_in_normal_table(style: Any) -> bool:
    """Whether Word reads this style as its built-in Normal Table. docx4j ``PropertyResolver.isBuiltInNormalTable``.

    Named ``Normal Table``, in any case (Word reads ``normal table`` so, round
    ``styleids-w1``, p2), and not ``w:customStyle`` on (absent or
    ``"0"``); a style with no ``w:name`` (Google Docs writes table styles
    without one) is not it. The built-in stands in for whatever such a style
    states: cell margins of 108 twips left and right, 0 top and bottom,
    ``w:tblInd`` 0. A custom style of that name, and one named "Table Normal",
    is a style like any other and applies as written, the default or named by
    the table (measured, docx4j's round ``style-fallbacks``, wcs01 to wcs07;
    CR-047 section 5.5 (B)).
    """
    return (
        style is not None
        and (_name_of(style) or "").lower() == "normal table"
        and not on_off(effective(style, "custom_style"))
    )


class PropertyResolver:
    """The effective paragraph, run and table properties of a package.

    Built over a :class:`~docx4j_py.openpackaging.packages.wordprocessingml_package.WordprocessingMLPackage`
    (``PropertyResolver.of(package)``, which
    :meth:`~docx4j_py.openpackaging.packages.wordprocessingml_package.WordprocessingMLPackage.get_property_resolver`
    caches one of per package), or directly over a ``w:styles`` tree for a test.
    """

    __slots__ = (
        "_any_table_vanish",
        "_any_table_vanish_count",
        "_any_vanish",
        "_any_vanish_count",
        "_built_in_normal_table_seen",
        "_chain_ppr",
        "_chain_rpr",
        "_character_level_rpr",
        "_composed_ppr",
        "_composed_rpr",
        "_default_character_style_id",
        "_default_table_style_id",
        "_document_default_ppr",
        "_document_default_rpr",
        "_effective_ppr_by_style",
        "_effective_rpr_by_style",
        "_live_styles",
        "_missing_logged",
        "_not_paragraph_style_logged",
        "_not_table_style_logged",
        "_numbering_indents",
        "_package",
        "_scanned_style_count",
        "_states_size",
        "_styles",
        "_styles_are_private",
        "_table_style_chains",
        "_table_style_size_jc_exception",
        "_table_style_vanish",
        "_theme_colors",
        "_vanish",
        "default_paragraph_style_id",
    )

    def __init__(self, package: Any = None, styles: Any = None) -> None:
        """Build a resolver over `package`, or over a ``w:styles`` tree directly."""
        self._package = package
        self._styles = styles
        self._styles_are_private = False
        self._chain_ppr: dict[str, Any] = {}
        self._chain_rpr: dict[str, Any] = {}
        #: A character style's chain as a level over a run or a mark, where it differs from
        #: ``_chain_rpr``: without its highlight (:meth:`_character_level`).
        self._character_level_rpr: dict[str, Any] = {}
        self._effective_ppr_by_style: dict[str, Any] = {}
        self._effective_rpr_by_style: dict[str, Any] = {}
        #: Each table style's chain merged, by id (:meth:`get_table_style_chain`), and whether it states ``w:vanish``.
        self._table_style_chains: dict[str, Any] = {}
        self._table_style_vanish: dict[str, bool] = {}
        #: A paragraph style over a table's formatting, document defaults included, by style and ``CellContext.key``.
        self._composed_ppr: dict[tuple[str | None, Any], Any] = {}
        self._composed_rpr: dict[tuple[str | None, Any], Any] = {}
        self._table_style_size_jc_exception = False
        self._live_styles: dict[str, Any] = {}
        self._missing_logged: set[str] = set()
        #: The ids a ``w:pStyle`` named that are no paragraph style, so as to log each once.
        self._not_paragraph_style_logged: set[str] = set()
        #: The ids a ``w:tblStyle`` named that are no table style, so as to log each once.
        self._not_table_style_logged: set[str] = set()
        self._numbering_indents: Any = None
        self._scanned_style_count = -1
        #: Whether a style Word reads as its built-in Normal Table was in the part at the last scan.
        self._built_in_normal_table_seen = False
        self._states_size = False
        #: ``is_vanished_by_styles``'s answers, by paragraph style then character style.
        self._vanish: dict[tuple[str | None, str | None], bool] = {}
        #: Whether any style or the document defaults state ``w:vanish``; None: not known yet.
        self._any_vanish: bool | None = None
        self._any_vanish_count = -1
        #: The same of the table styles, their conditional formats among them (:meth:`vanished_in_cell`).
        self._any_table_vanish: bool | None = None
        self._any_table_vanish_count = -1
        self.default_paragraph_style_id: str | None = None
        self._default_character_style_id: str | None = None
        self._default_table_style_id: str | None = None
        #: :attr:`theme_colors`, made on first use and dropped by :meth:`refresh`.
        self._theme_colors: Any = None
        self._read_source()
        self._init()

    @staticmethod
    def of(package: Any) -> PropertyResolver:
        """The resolver for a package. docx4j's constructor."""
        return PropertyResolver(package)

    @property
    def package(self) -> Any:
        """The package this resolver is over, or None where it is over a tree."""
        return self._package

    # -- the source --------------------------------------------------------

    def _read_source(self) -> None:
        """Read the styles part, without marking it unmarshalled."""
        if self._package is None:
            return
        part = getattr(self._package, "style_definitions_part", None)
        if part is None:
            self._styles = None
            self._styles_are_private = False
            return
        if part.is_unmarshalled:
            self._styles = part.contents
            self._styles_are_private = False
        else:
            self._styles = part.read_contents()
            self._styles_are_private = True

    def _init(self) -> None:
        from docx4j_py.model.document_defaults import DocumentDefaults
        from docx4j_py.wml import HpsMeasure

        styles = self._styles
        self._live_styles.clear()
        self._scanned_style_count = -1
        self._built_in_normal_table_seen = False
        self.default_paragraph_style_id = None
        self._default_character_style_id = None
        self._default_table_style_id = None
        if styles is not None:
            self._scan_styles()
            # Word's default paragraph style: the marked one, else the one named Normal (CR-047 section 5.5 (A))
            self.default_paragraph_style_id = default_paragraph_style_id_of(styles.style or ())
            for style in styles.style or ():
                if not on_off(effective(style, "default")) or style.style_id is None:
                    continue
                kind = _style_kind(style)
                if kind == "character" and self._default_character_style_id is None:
                    self._default_character_style_id = style.style_id
                elif kind == "table" and self._default_table_style_id is None:
                    self._default_table_style_id = style.style_id
        if self.default_paragraph_style_id is None:
            logger.warning("No default paragraph style!!")

        # The document defaults: what w:docDefaults states, and Word's own where
        # an element is absent (CR-047; the rule is DocumentDefaults'). Private
        # copies: the resolver's defaults are its own, so nothing below writes
        # into the styles part. Until docx4j's CR-015 phase 3 the w:sz 20 default
        # went into the part, and a docx saved after an export carried it.
        defaults = DocumentDefaults.of_styles(styles)
        self._document_default_ppr = defaults.p_pr()
        self._document_default_rpr = defaults.r_pr()
        self._states_size = self._document_default_rpr.sz is not None
        if self._document_default_rpr.sz is None:
            # Word's default made explicit: 10 pt where a stated w:rPrDefault
            # states no size (measured, docx4j CR-015's probe
            # styles-no-size-anywhere: identical to an explicit 10 pt run)
            self._document_default_rpr.sz = HpsMeasure(val=20)

        self._numbering_indents = None

        # [MS-DOCX] overrideTableStyleFontSizeAndJustification. Word applies the exception below mode 15 where the
        # setting isn't on, a document stating no mode being mode 12, and never in mode 15 (docx4j CR-030's T5, T6)
        compatibility = CompatibilityOptions.of(self._package)
        self._table_style_size_jc_exception = compatibility.mode < 15 and not compatibility.setting(
            "overrideTableStyleFontSizeAndJustification", False
        )

    def _scan_styles(self) -> None:
        """(Re)read the styles part into the live map. A style with no id is skipped.

        And whether it holds a table style Word reads as its built-in Normal
        Table (:func:`is_built_in_normal_table`), which decides a style-less
        table's cell margins (:meth:`get_effective_table_style`).
        """
        entries = [] if self._styles is None else list(self._styles.style or ())
        self._built_in_normal_table_seen = _holds_built_in_normal_table(entries)
        for style in entries:
            if style.style_id is None:
                continue
            self._live_styles[style.style_id] = style
        self._scanned_style_count = len(entries)

    def refresh(self) -> PropertyResolver:
        """Discard the cached state and re-read the styles part.

        A style merely *added* is picked up on its own; call this when a style
        has been modified or removed, or the styles part's contents replaced.
        The content API's ``ensure_style`` calls it where it adds a style. The
        theme colours are read again too (a changed theme part or
        ``w:clrSchemeMapping``), as docx4j's ``refresh`` re-reads them.
        """
        self._theme_colors = None
        self._chain_ppr.clear()
        self._chain_rpr.clear()
        self._character_level_rpr.clear()
        self._effective_ppr_by_style.clear()
        self._effective_rpr_by_style.clear()
        self._table_style_chains.clear()
        self._table_style_vanish.clear()
        self._composed_ppr.clear()
        self._composed_rpr.clear()
        self._missing_logged.clear()
        self._not_paragraph_style_logged.clear()
        self._not_table_style_logged.clear()
        self._vanish.clear()
        self._any_vanish = None
        self._any_table_vanish = None
        self._read_source()
        self._init()
        return self

    # -- styles ------------------------------------------------------------

    def _live_style(self, style_id: str | None) -> Any:
        """The style with this id, rescanning on a miss when the part has grown.

        A style *added* to the part after this resolver was built is still
        found; one *modified* or *removed* needs :meth:`refresh`.
        """
        if style_id is None:
            return None
        style = self._live_styles.get(style_id)
        if style is None:
            count = 0 if self._styles is None else len(self._styles.style or ())
            if count != self._scanned_style_count:
                self._scan_styles()
                style = self._live_styles.get(style_id)
        return style

    def get_style(self, style_id: str | None) -> Any:
        """The style with this id, or None. docx4j ``getStyle``."""
        return self._live_style(style_id)

    def _log_missing(self, style_id: str) -> None:
        if style_id in self._missing_logged:
            return
        self._missing_logged.add(style_id)
        logger.warning("Style definition not found: %s (logged once)", style_id)

    def ancestry(self, style_id: str | None) -> list[Any]:
        """The style and the styles it is based on, **root first**.

        The base of the chain at index 0 and the style itself last; empty for an
        unknown id. A cycle, or a chain deeper than 32, ends the walk where it
        is detected (and raises ``CyclicStylesException`` when
        :func:`~docx4j_py.model.style_util.throw_on_cyclic_styles` is on).
        """
        leaf_first: list[Any] = []
        seen: list[str] = []
        current = style_id
        while current is not None:
            if is_cyclic(current, seen):
                break
            seen.append(current)
            style = self._live_style(current)
            if style is None:
                if current != _DOC_DEFAULTS:
                    self._log_missing(current)
                break
            leaf_first.append(style)
            current = getattr(style.based_on, "val", None)
        leaf_first.reverse()
        return leaf_first

    # -- the numbering seam ------------------------------------------------

    @property
    def numbering_indents(self) -> Any:
        """What the paragraph merge asks for a numbering level's ``w:ind``.

        The package's numbering emulator (docx4j's
        ``NumberingDefinitionsPart.getInd``), or None where there is no package
        or no numbering part. Looked up lazily and not cached beyond the
        package's own cache, so that a numbering part added or replaced after
        this resolver was built is still seen.
        """
        if self._package is None:
            return None
        from docx4j_py.model.listnumbering import emulator_of

        emulator = emulator_of(self._package)
        return None if emulator is None or emulator.part is None else emulator

    # -- colours (CR-009 Phase B) -----------------------------------------

    @property
    def theme_colors(self) -> Any:
        """The document's :class:`~docx4j_py.model.color.ThemeColors`. docx4j ``getThemeColors``.

        Its theme part (or the bundled theme ``pkg.default_theme`` names where
        it has none) and the settings' ``w:clrSchemeMapping``, both read without
        being unmarshalled. Made once, and again after :meth:`refresh`. A
        resolver over a ``w:styles`` tree alone has the process-wide default
        theme and the default colour map.
        """
        colours = self._theme_colors
        if colours is None:
            colours = ThemeColors.of_theme(None) if self._package is None else ThemeColors.of(self._package)
            self._theme_colors = colours
        return colours

    def get_theme_colors(self) -> Any:
        """:attr:`theme_colors`, by docx4j's name."""
        return self.theme_colors

    def resolve_color(self, obj: Any) -> Any:
        """The colour Word draws for a ``w:color``, a border or a ``w:u``; None for automatic.

        docx4j ``resolveColor(Color)``, ``resolveColor(CTBorder)`` and
        ``resolveColor(U)``: the theme reference where there is one (the value
        beside it is a cache), else the value, as a
        :class:`~docx4j_py.model.color.ResolvedColor`. None is the caller's
        default: black text, as a rule; an underline's is the text's colour.
        """
        return WordColors.of(obj, self.theme_colors)

    def resolve_fill(self, shd: Any) -> Any:
        """A shading's fill (``w:fill``, ``w:themeFill``); None for automatic. docx4j ``resolveFill``."""
        return WordColors.fill(shd, self.theme_colors)

    def resolve_pattern_color(self, shd: Any) -> Any:
        """A shading's pattern colour (``w:color``, ``w:themeColor``); None for automatic. docx4j ``resolvePatternColor``."""
        return WordColors.pattern(shd, self.theme_colors)

    # -- defaults ----------------------------------------------------------

    def get_document_default_ppr(self) -> Any:
        """The default paragraph properties, a private copy: ``w:docDefaults/w:pPrDefault/w:pPr``, else Word's.

        :meth:`DocumentDefaults.p_pr <docx4j_py.model.document_defaults.DocumentDefaults.p_pr>`:
        the stated ``w:pPr``, empty where the element has none, and Word's
        (8 pt after, line 278 auto) where the package states no
        ``w:pPrDefault``, has no ``w:docDefaults`` or no styles part (CR-047).
        Live: copy it before changing it.
        """
        return self._document_default_ppr

    def get_document_default_rpr(self) -> Any:
        """The default run properties, a private copy: ``w:docDefaults/w:rPrDefault/w:rPr``, else Word's.

        :meth:`DocumentDefaults.r_pr <docx4j_py.model.document_defaults.DocumentDefaults.r_pr>`:
        the stated ``w:rPr``, empty where the element has none, and Word's (the
        minor theme fonts, ``w:kern`` 2, 12 pt) where the package states no
        ``w:rPrDefault``, has no ``w:docDefaults`` or no styles part (CR-047).
        Where a stated ``w:rPr`` has no ``w:sz``, Word's 10 pt is made explicit
        here. Live: copy it before changing it.
        """
        return self._document_default_rpr

    @property
    def states_size(self) -> bool:
        """Whether the document defaults state a size, rather than the 10 pt made explicit. docx4j ``docDefaultsStateSize``.

        A stated ``w:rPrDefault`` with a ``w:sz``, or Word's 12 pt where the
        package states no ``w:rPrDefault`` (Word's save writes them as the
        ``w:docDefaults``; docx4j counts them as stated, unmeasured). What
        [MS-DOCX]'s table-style size exception goes by (CR-008 section 3.4,
        CR-047 Q5): it gives a cell the document defaults' size only where they
        state one.
        """
        return self._states_size

    def get_default_paragraph_style_id(self) -> str | None:
        """Word's default paragraph style's id, or None: :func:`default_paragraph_style_id_of`.

        The ``w:default="1"`` paragraph style, else the one named Normal that
        isn't custom (CR-047 section 5.5 (A)).
        """
        return self.default_paragraph_style_id

    @property
    def default_character_style_id(self) -> str | None:
        """The ``w:default="1"`` character style's id, or None."""
        return self._default_character_style_id

    @property
    def default_table_style_id(self) -> str | None:
        """The ``w:default="1"`` table style's id, or None."""
        return self._default_table_style_id

    @property
    def styles_tree(self) -> Any:
        """The ``w:styles`` this resolver read, or None where the package has no part.

        Read without unmarshalling the part unless something else already had
        (:meth:`~docx4j_py.openpackaging.parts.xml_part.XmlPart.read_contents`);
        the font walk and the numbering definitions read it through here rather
        than opening the part again.
        """
        return self._styles

    def get_resolved_default_paragraph_style(self) -> Any:
        """The default paragraph style's effective ``w:pPr``."""
        return self.get_effective_ppr(self.default_paragraph_style_id)

    # -- the chains --------------------------------------------------------

    def get_chain_ppr(self, style_id: str | None) -> Any:
        """A paragraph style's ``w:basedOn`` chain merged root-first, without the defaults.

        What the style contributes on its own. A live, cached object: copy it
        before changing it.
        """
        from docx4j_py.wml import PPr

        if style_id is None:
            return PPr()
        cached = self._chain_ppr.get(style_id)
        if cached is not None:
            return cached
        chain = PPr()
        for style in self.ancestry(style_id):
            self._apply_ppr_layer(self._heading_layer(style), chain)
        self._chain_ppr[style_id] = chain
        return chain

    def get_chain_rpr(self, style_id: str | None) -> Any:
        """A style's ``w:basedOn`` chain merged root-first, without the defaults.

        For a character style, what it contributes over the paragraph's run
        properties. A live, cached object: copy it before changing it.
        """
        from docx4j_py.wml import RPr

        if style_id is None:
            return RPr()
        cached = self._chain_rpr.get(style_id)
        if cached is not None:
            return cached
        chain = RPr()
        for style in self.ancestry(style_id):
            apply_rpr(style.r_pr, chain, RPr)
        self._chain_rpr[style_id] = chain
        return chain

    def _character_level(self, style_id: str) -> Any:
        """A character style's chain as a level over a run or a paragraph mark: :meth:`get_chain_rpr` without its highlight.

        Word draws no highlight from a character style (CR-018 section 3.1c item
        3, round six): alone, with bold, or through ``w:basedOn``, with no repair
        involved, and its save writes ``w:highlight w:val="none"`` on such a run.
        A paragraph style's highlight and a run's own are drawn, and so is a
        character style's ``w:shd``. docx4j's ``PropertyResolver.characterLevel``
        (CR-060 phase 4, ``1d1b824a9``). A character style's own resolution
        (``get_effective_rpr(style_id)``) keeps it, as docx4j's does. Cached;
        live: copy it before changing it.
        """
        from docx4j_py.child import deep_copy

        chain = self.get_chain_rpr(style_id)
        if getattr(chain, "highlight", None) is None:
            return chain
        level = self._character_level_rpr.get(style_id)
        if level is None:
            level = deep_copy(chain)
            level.highlight = None
            self._character_level_rpr[style_id] = level
        return level

    def _heading_layer(self, style: Any) -> Any:
        """A style's own ``w:pPr`` as a layer of its chain.

        The built-in heading styles have a fixed outline level, which Word takes
        from the style's built-in **name** (``heading 1`` ... ``heading 9``, the
        same in every locale; the style id is localised: ``Überschrift1``,
        ``Titre1``), whatever ``w:outlineLvl`` the style declares. Where the two
        differ the layer is a copy with the level from the name, and the styles
        part is not touched.
        """
        from docx4j_py.child import deep_copy

        layer = style.p_pr
        level = heading_level_by_name(style)
        if (
            level > 0
            and layer is not None
            and layer.outline_lvl is not None
            and layer.outline_lvl.val is not None
            and layer.outline_lvl.val != level - 1
        ):
            copy = deep_copy(layer)
            copy.outline_lvl.val = level - 1
            return copy
        return layer

    def _apply_ppr_layer(self, source: Any, destination: Any) -> None:
        from docx4j_py.wml import ParaRPr

        if source is None:
            return
        apply_ppr_base(source, destination, self.numbering_indents)
        destination.r_pr = apply_rpr(
            getattr(source, "r_pr", None), destination.r_pr, ParaRPr
        )

    def paragraph_style_id_for(self, p_style_val: str | None) -> str | None:
        """The id of the paragraph style a ``w:pStyle`` of this value gives a paragraph. docx4j ``paragraphStyleIdFor``.

        The id itself where it names a paragraph style; the default paragraph
        style's where it is None or empty, names no style, or names a style
        that is not a paragraph style: a character style (one linked to a
        paragraph style too), a table or a numbering style. That is Word's
        reading (measured, docx4j's round ``style-fallbacks``, wps01 to wps05:
        each drawn as Normal; CR-047 section 5.5 (C)). A style with no
        ``w:type`` is a paragraph style. None where the default applies and the
        package has no default paragraph style. A read: the ``w:pStyle`` stays
        as it stands, and a save keeps it (CR-047 Q7).
        """
        if not p_style_val:
            return self.default_paragraph_style_id
        style = self._live_style(p_style_val)
        if style is None:
            self._log_missing(p_style_val)
            return self.default_paragraph_style_id
        kind = _style_kind(style)
        if kind is not None and kind != "paragraph":
            if p_style_val not in self._not_paragraph_style_logged:
                self._not_paragraph_style_logged.add(p_style_val)
                logger.warning(
                    "w:pStyle %s names a %s style; read as the default paragraph style, "
                    "as Word reads it (logged once)",
                    p_style_val,
                    kind,
                )
            return self.default_paragraph_style_id
        return p_style_val

    def _paragraph_style_of(self, p_pr: Any) -> str | None:
        """The paragraph's style: its ``w:pStyle`` where that names a paragraph style, else the default.

        :meth:`paragraph_style_id_for` of the ``w:pStyle``'s value; the default
        paragraph style where the paragraph has none.
        """
        if p_pr is None or p_pr.p_style is None:
            return self.default_paragraph_style_id
        return self.paragraph_style_id_for(p_pr.p_style.val)

    # -- paragraphs --------------------------------------------------------

    def get_effective_ppr(self, p_pr_or_style_id: Any, cell_context: Any = None) -> Any:
        """The paragraph properties which actually apply.

        Given a paragraph's own ``w:pPr``: the document defaults, the paragraph
        style's chain, then the direct formatting. Given a **style id** (a
        ``str``, or None): what a paragraph in that style resolves to, document
        defaults included. Either way an id naming no style, or a character,
        table or numbering style, is read as the default paragraph style, as
        Word reads such a ``w:pStyle`` (:meth:`paragraph_style_id_for`,
        CR-047). A table style's own paragraph properties are
        :meth:`get_chain_ppr`'s.

        Run properties are not resolved here; the paragraph mark's ``w:rPr`` is
        carried as ``w:pPr/w:rPr`` but is not a run's formatting
        (:meth:`get_effective_paragraph_mark_rpr`).

        `cell_context` says where in a table the paragraph is
        (:meth:`cell_context_of`; CR-008): the table style's paragraph
        properties, and its conditional formats', then stand between the
        document defaults and the paragraph's style. None, for a paragraph in no
        table, is the answer without one.

        What is returned is a live, cached object when the paragraph states no
        direct formatting: copy it before changing it.
        """
        from docx4j_py.child import deep_copy

        composes = self.composes(cell_context)
        if p_pr_or_style_id is None or isinstance(p_pr_or_style_id, str):
            if composes:
                return self._composed_ppr_of(self.paragraph_style_id_for(p_pr_or_style_id), cell_context)
            return self._effective_ppr_of_style(p_pr_or_style_id)
        style_id = self._paragraph_style_of(p_pr_or_style_id)
        resolved = (
            self._composed_ppr_of(style_id, cell_context) if composes else self._effective_ppr_of_style(style_id)
        )
        if not has_direct_formatting_ppr(p_pr_or_style_id):
            return resolved
        effective = deep_copy(resolved)
        self._apply_ppr_layer(p_pr_or_style_id, effective)
        return effective

    def _effective_ppr_of_style(self, style_id: str | None) -> Any:
        from docx4j_py.child import deep_copy

        existing = self.paragraph_style_id_for(style_id)
        key = _NO_STYLE if existing is None else existing
        cached = self._effective_ppr_by_style.get(key)
        if cached is not None:
            return cached
        resolved = deep_copy(self._document_default_ppr)
        self._apply_ppr_layer(self.get_chain_ppr(existing), resolved)
        self._effective_ppr_by_style[key] = resolved
        return resolved

    # -- runs --------------------------------------------------------------

    def get_effective_rpr(self, r_pr_or_style_id: Any, p_pr: Any = None, cell_context: Any = None) -> Any:
        """The run properties which apply.

        Given a run's own ``w:rPr`` and the ``w:pPr`` of the paragraph it is in:
        document defaults, the paragraph style's run properties, the run's
        character style, then its direct formatting. A new object each call.

        Given a **style id** (a ``str``): what that style resolves to on its own
        --- document defaults, then its ``w:basedOn`` chain. For a paragraph
        style, the run properties of its paragraphs; for a character style, what
        it contributes with nothing under it. None where no such style exists.

        `cell_context` says where in a table the paragraph is
        (:meth:`cell_context_of`; CR-008): the table style's run properties, and
        its conditional formats', are then a level beneath the paragraph
        style's. It says nothing about a style on its own, and isn't read there.

        The paragraph mark's ``w:rPr`` is never applied to a run; for the mark
        itself see :meth:`get_effective_paragraph_mark_rpr`.
        """

        if isinstance(r_pr_or_style_id, str):
            return self._effective_rpr_of_style(r_pr_or_style_id)
        effective = self._paragraph_rpr(p_pr, cell_context)
        self._apply_character_style_and_direct(r_pr_or_style_id, effective)
        return effective

    def _paragraph_rpr(self, p_pr: Any, cell_context: Any) -> Any:
        """What a paragraph gives its runs and its mark: the defaults, its table's formatting and its style's. A copy."""
        from docx4j_py.child import deep_copy
        from docx4j_py.wml import RPr

        style_id = self._paragraph_style_of(p_pr)
        if self.composes(cell_context):
            return deep_copy(self._composed_rpr_of(style_id, cell_context))
        effective = deep_copy(self._document_default_rpr)
        apply_rpr(self.get_chain_rpr(style_id), effective, RPr)
        return effective

    def is_vanished_by_styles(self, paragraph_style_id: str | None, run_style_id: str | None) -> bool:
        """Whether a run with no ``w:vanish`` of its own is hidden by its styles, outside a table.

        The effective ``w:vanish`` of its paragraph style (None: the default
        paragraph style) and its character style, as
        the text model's hidden rule has it (WD REQ-507;
        ``model/text/extractor.py``'s ``_run``). In a cell whose table style
        states ``w:vanish``, :meth:`vanished_in_cell` answers instead. What ``Paragraph.text`` leaves
        out, as Office JS does (CR-013 Phase A; docx4j-core-ts
        ``PropertyResolver.isVanishedByStyles`` at ``9307bdb``, check 48b case
        20). Cached per pair; a pair naming a style the part lacks is not
        cached, so that adding the style is seen. A document none of whose
        styles states ``w:vanish``, nor its defaults, answers False at once.
        """
        if self._any_vanish is None or self._any_vanish_count != self._style_count():
            self._any_vanish = self._states_vanish()
            self._any_vanish_count = self._style_count()
        if not self._any_vanish:
            return False
        key = (paragraph_style_id, run_style_id)
        found = self._vanish.get(key)
        if found is not None:
            return found
        from docx4j_py.wml import PPr, RPr, RStyle

        r_pr = RPr(r_style=RStyle(val=run_style_id)) if run_style_id is not None else None
        p_pr = None
        if paragraph_style_id is not None:
            from docx4j_py.wml import CtPprBasePStyle

            p_pr = PPr(p_style=CtPprBasePStyle(val=paragraph_style_id))
        try:
            vanish = getattr(self.get_effective_rpr(r_pr, p_pr), "vanish", None)
        except Exception:  # noqa: BLE001 - not resolved: not hidden
            return False
        hidden = is_on(vanish)
        if (paragraph_style_id is None or self._live_style(paragraph_style_id) is not None) and (
            run_style_id is None or self._live_style(run_style_id) is not None
        ):
            self._vanish[key] = hidden
        return hidden

    def _style_count(self) -> int:
        return 0 if self._styles is None else len(self._styles.style or ())

    def _states_vanish(self) -> bool:
        """Whether the document defaults or any style's run properties state ``w:vanish``."""
        if getattr(self._document_default_rpr, "vanish", None) is not None:
            return True
        for style in () if self._styles is None else (self._styles.style or ()):
            if getattr(getattr(style, "r_pr", None), "vanish", None) is not None:
                return True
        return False

    def _effective_rpr_of_style(self, style_id: str) -> Any:
        from docx4j_py.child import deep_copy
        from docx4j_py.wml import RPr

        cached = self._effective_rpr_by_style.get(style_id)
        if cached is not None:
            return cached
        if self._live_style(style_id) is None:
            self._log_missing(style_id)
            return None
        resolved = deep_copy(self._document_default_rpr)
        apply_rpr(self.get_chain_rpr(style_id), resolved, RPr)
        self._effective_rpr_by_style[style_id] = resolved
        return resolved

    def _apply_character_style_and_direct(self, r_pr: Any, effective: Any) -> None:
        """The character style's chain, then the direct formatting.

        The character style is a **level** of the style hierarchy over the
        paragraph's, so its toggle properties are XORed with what is beneath
        rather than overriding it (ECMA-376-1 17.7.3). The direct formatting
        after it is not a level: an explicit value there is used as it stands.
        """
        from docx4j_py.wml import RPr

        run_style_id = getattr(getattr(r_pr, "r_style", None), "val", None)
        if run_style_id is not None:
            if self._live_style(run_style_id) is None:
                self._log_missing(run_style_id)
            else:
                apply_style_level(
                    self._character_level(run_style_id), effective, self._document_default_rpr
                )
        if has_direct_formatting_rpr(r_pr):
            apply_rpr(r_pr, effective, RPr)

    def get_effective_paragraph_mark_rpr(self, p_pr: Any, cell_context: Any = None) -> Any:
        """The run properties of the paragraph mark.

        Document defaults, the paragraph style's run properties, the mark's
        character style, then the ``w:pPr``'s own ``w:rPr``. What sizes an empty
        paragraph, and what a list label starts from. `cell_context` as in
        :meth:`get_effective_rpr`.
        """
        effective = self._paragraph_rpr(p_pr, cell_context)
        mark = getattr(p_pr, "r_pr", None)
        if mark is not None:
            self._apply_mark_rpr(mark, effective)
        return effective

    def _apply_mark_rpr(self, mark: Any, effective: Any) -> None:
        """The mark's character style (``w:pPr/w:rPr/w:rStyle``) as a level, then its direct formatting.

        The order :meth:`_apply_character_style_and_direct` gives a run. docx4j
        ``applyMarkRPr``, since 17.3.2 (``fb2a764f7``): until then the mark's
        ``w:rStyle`` was copied as an attribute and never resolved, so an empty
        paragraph whose mark names a 9pt character style was sized at its
        paragraph style's 12pt.
        """
        from docx4j_py.wml import RPr

        run_style_id = getattr(getattr(mark, "r_style", None), "val", None)
        if run_style_id is not None:
            if self._live_style(run_style_id) is None:
                self._log_missing(run_style_id)
            else:
                apply_style_level(
                    self._character_level(run_style_id), effective, self._document_default_rpr
                )
        apply_rpr(mark, effective, RPr)

    def has_direct_rpr_formatting(self, r_pr: Any) -> bool:
        """Whether the run states any formatting of its own. docx4j ``hasDirectRPrFormatting``."""
        return has_direct_formatting_rpr(r_pr)

    # -- a paragraph's table (CR-008, docx4j CR-030) -------------------------

    def table_context(self, tbl: Any) -> Any:
        """A table's :class:`~docx4j_py.model.table.context.TableContext`. docx4j ``tableContext``.

        For the paragraphs in it: build one a table and hold it while walking
        the table. The resolver keeps none, since it reads the table's content.
        `tbl` may be a list of ``w:tbl`` read as one table.
        """
        from docx4j_py.model.table.context import TableContext

        return TableContext(tbl, self)

    def cell_context_of(self, p: Any, p_pr: Any = _UNSET) -> Any:
        """The :class:`~docx4j_py.model.table.context.CellContext` of one paragraph, or None. docx4j ``cellContextOf``.

        By its parent pointers (:func:`~docx4j_py.model.table.context.enclosing_cell_of`):
        None for a paragraph in no table, and for one in a text box or a note,
        which take nothing of the table they are anchored in. `p_pr` stands for
        the paragraph's own ``w:pPr``, for a caller reading another view of it.

        Each call reads the table's rows. That is right for "what formatting
        does this paragraph have"; to resolve every paragraph of a story, use a
        :class:`~docx4j_py.model.table.tracker.TableContextTracker`.
        """
        from docx4j_py.model.table.context import enclosing_cell_of

        found = enclosing_cell_of(p)
        if found is None:
            return None
        tbl, tr, tc = found
        return self.table_context(tbl).for_paragraph(tr, tc, p.p_pr if p_pr is _UNSET else p_pr)

    def text_context_of(self, p: Any, p_pr: Any = _UNSET) -> Any:
        """:meth:`cell_context_of` for resolving with, at the least cost: None where the table can change nothing. Extension.

        A table whose style formats no text, or formats it under no condition,
        costs a climb of the parent pointers and no reading of its rows. What is
        resolved with it is what :meth:`cell_context_of`'s gives; don't read its
        ``conditions``, which are empty where the rows weren't read.
        """
        from docx4j_py.model.table.conditions import formats_text
        from docx4j_py.model.table.context import CellContext, enclosing_cell_of

        found = enclosing_cell_of(p)
        if found is None:
            return None
        tbl, tr, tc = found
        style_id = self.get_table_style_id_of(tbl.tbl_pr)
        chain = self.get_table_style_chain(style_id)
        if not any(formats_text(entry) for entry in chain.tbl_style_pr or ()):
            return CellContext(style_id, chain) if formats_text(chain) else None
        return self.table_context(tbl).for_paragraph(tr, tc, p.p_pr if p_pr is _UNSET else p_pr)

    def get_table_style_chain(self, style_id: str | None) -> Any:
        """A table style's ``w:basedOn`` chain merged root first, its conditional formats merged per condition.

        docx4j ``getTableStyleChain``: what the style gives its tables'
        paragraphs. The walk ends below a style Word reads as its built-in
        Normal Table, which gives text nothing whatever it states; every other
        style applies as written. An empty table style for None, for a missing
        style, and for a chain that is the built-in alone. A live, cached
        object: read it, and copy it before changing it.
        """
        if style_id is None:
            return _empty_table_style()
        cached = self._table_style_chains.get(style_id)
        if cached is not None:
            return cached
        merged = _empty_table_style()
        for layer in self._table_chain_above_built_in(style_id):
            apply_style(layer, merged)
        if self._live_style(style_id) is not None:
            self._table_style_chains[style_id] = merged
        return merged

    def applies_table_style_size_jc_exception(self) -> bool:
        """Whether [MS-DOCX]'s ``overrideTableStyleFontSizeAndJustification`` exception applies to this document.

        docx4j ``appliesTableStyleSizeJcException``. Below compatibility mode 15
        with the setting not on (a document stating no mode, one with no
        settings part and a resolver over a styles tree alone are mode 12), a
        paragraph in a table takes the table level's size, or justification,
        where its style is the default paragraph style or states none of its
        own, and resolves to 12 pt, or left. Never in mode 15. Read once a
        :meth:`refresh`; setting ``pkg.compatibility_mode`` refreshes.
        """
        return self._table_style_size_jc_exception

    def composes(self, cell_context: Any) -> bool:
        """Whether a context changes anything: resolving with one that doesn't is resolving without it.

        Where the table style gives this paragraph text formatting, or, under
        the size exception, formats text anywhere.
        """
        return cell_context is not None and (
            cell_context.formats_text
            or (self._table_style_size_jc_exception and cell_context.style_formats_text)
        )

    def _composed_ppr_of(self, style_id: str | None, context: Any) -> Any:
        """A paragraph style over a table's formatting: docx4j ``composedPPr``. Cached; live."""
        from docx4j_py.child import deep_copy

        key = (style_id, context.key)
        composed = self._composed_ppr.get(key)
        if composed is not None:
            return composed
        table_level = apply_ppr(context.table_style.p_pr, None)
        for entry in context.text_conditions:
            table_level = apply_ppr(entry.p_pr, table_level)
        composed = deep_copy(self._document_default_ppr)
        apply_ppr(table_level, composed)
        self._apply_ppr_layer(self.get_chain_ppr(style_id), composed)
        if (
            self._table_style_size_jc_exception
            and table_level is not None
            and table_level.jc is not None
            and self._gives_way(style_id, size=False)
        ):
            composed.jc = deep_copy(table_level.jc)
        self._composed_ppr[key] = composed
        return composed

    def _composed_rpr_of(self, style_id: str | None, context: Any) -> Any:
        """:meth:`_composed_ppr_of` for the run properties, the toggles combined: docx4j ``composedRPr``. Cached; live."""
        from docx4j_py.child import deep_copy
        from docx4j_py.wml import RPr

        key = (style_id, context.key)
        composed = self._composed_rpr.get(key)
        if composed is not None:
            return composed
        own = apply_rpr(context.table_style.r_pr, None, RPr)
        for entry in context.text_conditions:
            own = apply_rpr(entry.r_pr, own, RPr)
        table_level = deep_copy(self._document_default_rpr)
        apply_rpr(own, table_level, RPr)
        paragraph_level = self.get_chain_rpr(style_id)
        composed = deep_copy(table_level)
        apply_rpr(paragraph_level, composed, RPr)
        # the table style and the paragraph style are two levels: the toggles combine across them (17.7.3)
        apply_toggles(paragraph_level, table_level, self._document_default_rpr, composed)
        # The exception's size is the table style's own, else the document defaults' where they state one, and it
        # applies wherever the style formats text at all (docx4j 900b6a212, probes table-style-size-trigger-a and -b)
        if (
            self._table_style_size_jc_exception
            and context.style_formats_text
            and table_level.sz is not None
            and (self._states_size or (own is not None and own.sz is not None))
            and self._gives_way(style_id, size=True)
        ):
            composed.sz = deep_copy(table_level.sz)
        self._composed_rpr[key] = composed
        return composed

    def _gives_way(self, style_id: str | None, *, size: bool) -> bool:
        """Whether a paragraph style's size, or justification, gives way to the table's under the exception.

        docx4j ``paragraphStyleGivesWay``: the default paragraph style's, or
        that of one stating none of its own, where it resolves to 12 pt, or
        left. With no style at all the document defaults are what it resolves to.
        """
        style = self._live_style(style_id)
        if style is not None and style_id != self.default_paragraph_style_id:
            if getattr(style.r_pr if size else style.p_pr, "sz" if size else "jc", None) is not None:
                return False
        if size:
            effective = self._document_default_rpr if style_id is None else self._effective_rpr_of_style(style_id)
            return integer(getattr(getattr(effective, "sz", None), "val", None)) == 24
        value = getattr(getattr(self._effective_ppr_of_style(style_id), "jc", None), "val", None)
        return getattr(value, "value", value) == "left"

    def vanished_in_cell(
        self, p: Any, p_pr: Any = _UNSET, cell_context: Any = _UNSET
    ) -> Callable[[str | None], bool] | None:
        """In a cell whose table style states ``w:vanish``: whether a run with none of its own is hidden, by its style id.

        docx4j-core-ts ``vanishedInCell`` (CR-008 section 3.3, WD REQ-507): the
        table style is a level beneath the paragraph style and the toggles
        combine, so two that both hide show the text. Word's Office JS leaves
        out what it hides (core-ts's check 82). None for a paragraph in no cell,
        and in one whose table style, its conditional formats among them, states
        no ``w:vanish``: :meth:`is_vanished_by_styles` answers there. `p_pr`
        stands for the paragraph's own ``w:pPr``, for a caller reading another
        view of it, and `cell_context` for its context, for a walk that knows it.
        """
        from docx4j_py.model.table.context import enclosing_cell_of

        if not self._any_table_style_states_vanish():
            return None
        if cell_context is not _UNSET:
            own = p.p_pr if p_pr is _UNSET else p_pr
            return self._vanished_under(own, cell_context) if self.composes(cell_context) else None
        found = enclosing_cell_of(p)
        if found is None:
            return None
        tbl, tr, tc = found
        if not self._table_style_states_vanish(self.get_table_style_id_of(tbl.tbl_pr)):
            return None
        own = p.p_pr if p_pr is _UNSET else p_pr
        return self._vanished_under(own, self.table_context(tbl).for_paragraph(tr, tc, own))

    def _vanished_under(self, p_pr: Any, context: Any) -> Callable[[str | None], bool]:
        from docx4j_py.wml import CtPprBasePStyle, PPr, RPr, RStyle

        p_style = getattr(p_pr, "p_style", None)
        styled = None if p_style is None else PPr(p_style=CtPprBasePStyle(val=p_style.val))
        answers: dict[str | None, bool] = {}

        def hidden(run_style_id: str | None) -> bool:
            found = answers.get(run_style_id)
            if found is None:
                r_pr = None if run_style_id is None else RPr(r_style=RStyle(val=run_style_id))
                found = answers[run_style_id] = is_on(self.get_effective_rpr(r_pr, styled, context).vanish)
            return found

        return hidden

    def _any_table_style_states_vanish(self) -> bool:
        """Whether any table style hides text under any condition: the common answer, no, once for the document."""
        count = self._style_count()
        if self._any_table_vanish is None or self._any_table_vanish_count != count:
            styles = () if self._styles is None else self._styles.style or ()
            self._any_table_vanish = any(
                _style_kind(style) == "table" and _states_table_vanish(style) for style in styles if style is not None
            )
            self._any_table_vanish_count = count
        return self._any_table_vanish

    def _table_style_states_vanish(self, style_id: str | None) -> bool:
        """Whether a table style's merged chain states ``w:vanish``, of its own or in a conditional format; cached."""
        if style_id is None:
            return False
        states = self._table_style_vanish.get(style_id)
        if states is None:
            states = _states_table_vanish(self.get_table_style_chain(style_id))
            self._table_style_vanish[style_id] = states
        return states

    # -- tables ------------------------------------------------------------

    def get_effective_table_style(self, tbl_pr: Any) -> Any:
        """The table style which applies, merged root-first, then the table's own ``w:tblPr``.

        docx4j ``getEffectiveTableStyle`` at ``34b1c918b`` (CR-047 sections 5.3
        and 5.5 (B)). The table's style is its ``w:tblStyle`` where that names a
        table style, else the document's default table style, whatever its name
        (:meth:`get_table_style_id_of`). Word goes by the style's **name**: a
        style Word reads as its built-in *Normal Table*
        (:func:`is_built_in_normal_table`: named so, and not custom) stands in
        for whatever it states --- ``w:tblInd`` 0, cell margins 108 twips left
        and right, 0 top and bottom --- and the chain's walk ends there, so the
        styles it is based on are not reached (measured, docx4j CR-015's probe
        ``styles-table-default``, CR-030's T1, T2 and T7, and CR-085's round
        ``style-fallbacks``). Every other style applies as written, with nothing
        beneath it: a chain which reaches no built-in starts from nothing, and a
        custom style named Normal Table, the default or named by the table,
        applies as written (wcs02, wcs03, wcs05).

        The built-in also underlies a table which resolves to no style (it names
        no table style, and there is no default one) ---
        unless the package has **no built-in Normal Table** (none of its table
        styles is one, or it has no styles part), where the cell margins are
        10 twips left and right instead
        (:data:`WORD_CELL_MARGIN_WITHOUT_TABLE_STYLES_TWIPS`): Word's save of
        such a package writes ``w:tblCellMar`` left and right 10 (docx4j's rounds
        ``word-defaults``, ``word-defaults-2`` and ``style-fallbacks``' wps04,
        and CR-089's). A table style added since the last scan is seen.

        A new ``w:style`` each call, with a non-None ``w:tblPr``.
        """
        from docx4j_py.wml import CTTblPrBase

        style_id = self.get_table_style_id_of(tbl_pr)
        if not self._built_in_table_normal_underlies(style_id):
            result = _empty_table_style()
        elif self._package_has_no_built_in_normal_table():
            result = self._without_table_styles()
        else:
            result = self._built_in_table_normal()
        for layer in self._table_chain_above_built_in(style_id):
            apply_style(layer, result)
        if tbl_pr is not None:
            result.tbl_pr = apply_tbl_pr(tbl_pr, result.tbl_pr)
        if result.tbl_pr is None:
            result.tbl_pr = CTTblPrBase()
        return result

    def reaches_default_table_style(self, tbl_pr: Any) -> bool:
        """Whether Word's built-in Normal Table underlies a table. docx4j ``reachesDefaultTableStyle``.

        The flag :meth:`get_effective_table_style` decides by: the table's style
        chain (:meth:`get_table_style_id_of`) reaches a
        style Word reads as its built-in (:func:`is_built_in_normal_table`), or
        there is none. The name is docx4j's, from when
        the flag was decided by the default style's id; since CR-047 it is
        decided by name, as docx4j's has been since 17.3.1.
        """
        return self._built_in_table_normal_underlies(self.get_table_style_id_of(tbl_pr))

    def get_table_style_id_of(self, tbl_pr: Any) -> str | None:
        """The id of the table style a table resolves to: its ``w:tblStyle`` where that names one, else the default's.

        docx4j ``getTableStyleIdOf`` as at 17.3.8 (CR-008 section 2.2): the
        default's whatever its name; None where the table names no table style
        and the document has no default. A ``w:tblStyle`` naming no table style
        --- a missing style, or a paragraph, character or numbering style --- is
        read as naming none, as Word reads it: Word's save names the default
        table style in its place (measured, docx4j's round ``cr089-ag1``). A
        read: the ``w:tblStyle`` stays as it stands, and a save keeps it.
        """
        style_id = getattr(getattr(tbl_pr, "tbl_style", None), "val", None)
        if style_id is None:
            return self._default_table_style_id
        if self.names_table_style(style_id):
            return style_id
        if style_id not in self._not_table_style_logged:
            self._not_table_style_logged.add(style_id)
            logger.warning(
                "w:tblStyle %s names no table style; read as the default table style, as Word reads it (logged once)",
                style_id,
            )
        return self._default_table_style_id

    def names_table_style(self, style_id: str | None) -> bool:
        """Whether a ``w:tblStyle`` of this id names a table style. docx4j ``namesTableStyle``.

        One the styles part holds, of ``w:type="table"``; a style with no
        ``w:type`` is a paragraph style.
        """
        return _style_kind(self._live_style(style_id)) == "table"

    def _built_in_table_normal_underlies(self, style_id: str | None) -> bool:
        if style_id is None:
            return True
        chain = self.ancestry(style_id)
        return not chain or any(is_built_in_normal_table(style) for style in chain)

    def _table_chain_above_built_in(self, style_id: str | None) -> list[Any]:
        """The table's style chain, root first, from above the last style Word reads as its built-in.

        docx4j ``getTableStyleChain``'s walk: the built-in stands in for that
        style and for everything it is based on.
        """
        if style_id is None:
            return []
        chain = self.ancestry(style_id)
        for index in range(len(chain) - 1, -1, -1):
            if is_built_in_normal_table(chain[index]):
                return chain[index + 1 :]
        return chain

    def _package_has_no_built_in_normal_table(self) -> bool:
        """Whether the package has no built-in Normal Table: no styles part, or no table style Word reads as one.

        docx4j ``packageHasNoBuiltInNormalTable``. A style added since the last
        scan is seen: the part is scanned again where its count has changed.
        """
        if self._styles is None:
            return True
        if self._style_count() != self._scanned_style_count:
            self._scan_styles()
        return not self._built_in_normal_table_seen

    def _without_table_styles(self) -> Any:
        """What underlies a table which resolves to no style in a package with no built-in Normal Table.

        docx4j ``withoutTableStyles``: as the built-in, but with left and right
        cell margins of 10 twips.
        """
        style = self._built_in_table_normal()
        margins = style.tbl_pr.tbl_cell_mar
        margins.left = _twips(WORD_CELL_MARGIN_WITHOUT_TABLE_STYLES_TWIPS)
        margins.right = _twips(WORD_CELL_MARGIN_WITHOUT_TABLE_STYLES_TWIPS)
        return style

    def _built_in_table_normal(self) -> Any:
        """Word's built-in Normal Table, whatever the document's own definition says."""
        from docx4j_py.wml import CTTblCellMar, StyleName

        style = _empty_table_style()
        style.style_id = self._default_table_style_id or "TableNormal"
        style.name = StyleName(val="Normal Table")
        style.tbl_pr.tbl_ind = _twips(0)
        style.tbl_pr.tbl_cell_mar = CTTblCellMar(
            top=_twips(0),
            left=_twips(WORD_DEFAULT_CELL_MARGIN_TWIPS),
            bottom=_twips(0),
            right=_twips(WORD_DEFAULT_CELL_MARGIN_TWIPS),
        )
        return style

    # -- headings and known styles ----------------------------------------

    def get_lvl_from_heading_style(self, style_id: str) -> int:
        """The level of a heading style from its **id** (``Heading2`` -> 2), or -1.

        docx4j keeps this because callers pass a style id;
        :func:`heading_level_by_name` is the rule Word applies, and is what
        resolution uses.
        """
        if not style_id.startswith(_HEADING_STYLE):
            return -1
        rest = style_id[len(_HEADING_STYLE) :].strip()
        return int(rest) if rest.isdigit() else -1

    def activate_style(self, style: Any) -> bool:
        """Make a style available for use, adding it to the styles part.

        And, recursively, whatever it is ``w:basedOn`` and whatever it is linked
        to. Given a **style id**, the style must be one docx4j's
        ``KnownStyles.xml`` has (the content API's
        :func:`~docx4j_py.model.content.styles.ensure_style` is what puts it
        there), or one already live.

        Raises:
            Docx4JException: the styles part is not unmarshalled, so activating
                would write into the resolver's private copy and nothing would
                be saved.
        """
        from docx4j_py.openpackaging.exceptions import Docx4JException

        if isinstance(style, str):
            if self._live_style(style) is not None:
                return True
            logger.warning("Unknown style: %s", style)
            return False
        if self._styles_are_private:
            raise Docx4JException(
                "activate_style writes into the styles part: read "
                "style_definitions_part.contents and refresh() the resolver first"
            )
        return self._activate(style, replace=True)

    def _activate(self, style: Any, replace: bool) -> bool:
        if style.style_id is None or self._styles is None:
            return False
        entries = self._styles.style
        existing = self._live_style(style.style_id)
        if existing is not None:
            if not replace:
                return False
            entries.remove(existing)
        entries.append(style)
        self._live_styles[style.style_id] = style
        self._scanned_style_count = len(entries)
        self._built_in_normal_table_seen = _holds_built_in_normal_table(entries)
        # resolution of this style, and of anything based on it, has to be redone
        self._chain_ppr.clear()
        self._chain_rpr.clear()
        self._character_level_rpr.clear()
        self._effective_ppr_by_style.clear()
        self._effective_rpr_by_style.clear()
        self._vanish.clear()
        self._any_vanish = None

        ok = True
        based_on = getattr(style.based_on, "val", None)
        if based_on is not None:
            ok = self.activate_style(based_on)
        link = getattr(style.link, "val", None)
        if link is not None:
            ok = self.activate_style(link) and ok
        return ok

    def __repr__(self) -> str:
        """The style count and the default paragraph style."""
        return (
            f"PropertyResolver({len(self._live_styles)} styles, "
            f"default={self.default_paragraph_style_id!r})"
        )


def _holds_built_in_normal_table(entries: Iterable[Any]) -> bool:
    """Whether these styles hold a table style Word reads as its built-in Normal Table."""
    return any(_style_kind(style) == "table" and is_built_in_normal_table(style) for style in entries)


def _states_table_vanish(style: Any) -> bool:
    """Whether a table style states ``w:vanish``, in its own ``w:rPr`` or a conditional format's."""
    return any(
        getattr(getattr(holder, "r_pr", None), "vanish", None) is not None
        for holder in (style, *(style.tbl_style_pr or ()))
    )


def _twips(value: int) -> Any:
    from docx4j_py.wml import CtTblWidthType, TblWidth

    return TblWidth(w=value, type_value=CtTblWidthType.DXA)


def _empty_table_style() -> Any:
    from docx4j_py.wml import CTTblPrBase, Style, StyleType

    return Style(type_value=StyleType.TABLE, tbl_pr=CTTblPrBase())


def resolver_of(package: Any) -> PropertyResolver | None:
    """The package's resolver, made on first use and kept. None without a package."""
    if package is None:
        return None
    get = getattr(package, "get_property_resolver", None)
    return None if get is None else get()
