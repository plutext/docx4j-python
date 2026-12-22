"""``DocumentDefaults``: the document defaults in effect. docx4j ``org.docx4j.model.styles.DocumentDefaults``.

What ``w:docDefaults`` states, and Word's own defaults where the package states none (CR-047, the port of docx4j
CR-085 at ``34b1c918b``). This is the one place that rule lives:
:class:`~docx4j_py.model.property_resolver.PropertyResolver` reads its two defaults through it, and the fonts in use
read the resolver's.

The rule, measured on Word 365 for Windows and for Mac (docx4j's rounds ``word-defaults``, ``word-defaults-modes`` and
``word-defaults-2``; the probes are ``tests/fixtures/word-defaults/``), works **per element**:

* an **absent** ``w:rPrDefault`` takes Word's run defaults: ``w:rFonts`` ``asciiTheme`` and ``hAnsiTheme``
  ``minorHAnsi``, ``eastAsiaTheme`` ``minorEastAsia``, ``cstheme`` ``minorBidi``; ``w:kern`` 2; ``w:sz`` and
  ``w:szCs`` 24; no ``w:lang`` (Word applies the installation's, which docx4j's D4 (a) leaves unstated);
* an **absent** ``w:pPrDefault`` takes Word's paragraph defaults: ``w:spacing`` after 160, line 278, ``lineRule``
  auto;
* no styles part, an empty ``w:styles``, a styles part with no ``w:docDefaults`` and an empty ``<w:docDefaults/>``
  all leave both elements absent;
* an element that is **present** is taken as it stands, whatever it holds: ``<w:rPrDefault/>``,
  ``<w:pPrDefault/>``, an empty ``w:rPr`` or ``w:pPr``, and a ``w:rPrDefault`` stating only ``w:lang`` give an empty
  (or that) ``w:rPr`` / ``w:pPr``, for which the readers keep the standard's defaults: 10 pt (the resolver makes it
  explicit), Times New Roman where no font is named, single spacing with nothing after. Word itself writes a
  childless ``<w:pPrDefault/>``.

With no theme part the minor theme font is the 2023 Office theme's, Aptos: that is
:meth:`~docx4j_py.model.fonts.run_font_selector.RunFontSelector.theme_font`'s answer for a theme reference in a
themeless package (``pkg.default_theme``), and it holds for Word's defaults as for stated ones.

An instance is a snapshot, and what it hands out are copies: nothing a caller does to them reaches the styles part.
Nothing is made explicit here: a stated ``w:rPr`` with no size has none. The generated classes are imported inside
the functions, as everywhere under ``model/``.
"""

from __future__ import annotations

from typing import Any

__all__ = [
    "WORD_KERN",
    "WORD_SPACING_AFTER",
    "WORD_SPACING_LINE",
    "WORD_SZ",
    "DocumentDefaults",
]

#: Word's default ``w:sz`` and ``w:szCs``, in half-points (12 pt).
WORD_SZ = 24
#: Word's default ``w:kern``.
WORD_KERN = 2
#: Word's default ``w:spacing/@w:after``, in twips (8 pt).
WORD_SPACING_AFTER = 160
#: Word's default ``w:spacing/@w:line``, with ``lineRule`` auto (278/240 of single, about 1.16).
WORD_SPACING_LINE = 278


class DocumentDefaults:
    """The document defaults in effect: the stated ``w:rPrDefault`` and ``w:pPrDefault``, else Word's.

    Made by :meth:`of` (a ``w:docDefaults``), :meth:`of_styles` (a ``w:styles``) or :meth:`of_package`; each takes
    None for none.
    """

    __slots__ = ("_stated_p_pr", "_stated_r_pr", "states_paragraph_defaults", "states_run_defaults")

    WORD_SZ = WORD_SZ
    WORD_KERN = WORD_KERN
    WORD_SPACING_AFTER = WORD_SPACING_AFTER
    WORD_SPACING_LINE = WORD_SPACING_LINE

    def __init__(self, doc_defaults: Any = None) -> None:
        """The defaults `doc_defaults` (a ``w:docDefaults``, or None) states. :meth:`of` is the same."""
        from docx4j_py.child import deep_copy
        from docx4j_py.wml import PPr, RPr

        r_pr_default = None if doc_defaults is None else doc_defaults.r_pr_default
        p_pr_default = None if doc_defaults is None else doc_defaults.p_pr_default
        #: Whether the package has a ``w:rPrDefault``, whatever it holds. Where it has none, :meth:`r_pr` gives
        #: Word's run defaults.
        self.states_run_defaults: bool = r_pr_default is not None
        #: Whether the package has a ``w:pPrDefault``, whatever it holds. Where it has none, :meth:`p_pr` gives
        #: Word's paragraph defaults.
        self.states_paragraph_defaults: bool = p_pr_default is not None
        r_pr = None if r_pr_default is None else r_pr_default.r_pr
        p_pr = None if p_pr_default is None else p_pr_default.p_pr
        # present but childless is an empty w:rPr / w:pPr; private copies, so that the styles part is never reached
        self._stated_r_pr: Any = None if r_pr_default is None else RPr() if r_pr is None else deep_copy(r_pr)
        self._stated_p_pr: Any = None if p_pr_default is None else PPr() if p_pr is None else deep_copy(p_pr)

    @classmethod
    def of(cls, doc_defaults: Any) -> DocumentDefaults:
        """The defaults of a styles part's ``w:docDefaults``; None where it has none."""
        return cls(doc_defaults)

    @classmethod
    def of_styles(cls, styles: Any) -> DocumentDefaults:
        """The defaults of a styles part's ``w:styles``; None where the package has no styles part."""
        return cls(None if styles is None else styles.doc_defaults)

    @classmethod
    def of_package(cls, package: Any) -> DocumentDefaults:
        """The defaults of a package's styles part, Word's where it has none.

        Read as the resolver reads it: the part's live tree where something has unmarshalled it, else
        :meth:`~docx4j_py.openpackaging.parts.xml_part.XmlPart.read_contents`, so nothing is unmarshalled and a part
        read here still saves byte for byte. A styles part that is not well formed raises its refusal (CR-031), as
        the resolver does.
        """
        part = None if package is None else getattr(package, "style_definitions_part", None)
        if part is None:
            return cls(None)
        styles = part.contents if part.is_unmarshalled else part.read_contents()
        return cls.of_styles(styles)

    def r_pr(self) -> Any:
        """The default run properties: the stated ``w:rPr`` (empty where the element has none), else Word's.

        A new object each call, never None. Nothing is made explicit: a stated ``w:rPr`` with no size has none.
        """
        from docx4j_py.child import deep_copy

        if self._stated_r_pr is None:
            return self.word_run_defaults()
        return deep_copy(self._stated_r_pr)

    def p_pr(self) -> Any:
        """The default paragraph properties: the stated ``w:pPr`` (empty where the element has none), else Word's.

        A new object each call, never None.
        """
        from docx4j_py.child import deep_copy

        if self._stated_p_pr is None:
            return self.word_paragraph_defaults()
        return deep_copy(self._stated_p_pr)

    @staticmethod
    def word_run_defaults() -> Any:
        """Word 365's run defaults, as its save writes them for a package that states none, a new ``w:rPr``.

        Less the installation's ``w:lang`` (docx4j CR-085 D4 (a): the language stays unstated) and
        ``w14:ligatures`` (docx4j's control stating these without it is drawn the same).
        """
        from docx4j_py.wml import HpsMeasure, RFonts, RPr, STTheme

        return RPr(
            r_fonts=RFonts(
                ascii_theme=STTheme.MINOR_HANSI,
                h_ansi_theme=STTheme.MINOR_HANSI,
                east_asia_theme=STTheme.MINOR_EAST_ASIA,
                cstheme=STTheme.MINOR_BIDI,
            ),
            kern=HpsMeasure(val=WORD_KERN),
            sz=HpsMeasure(val=WORD_SZ),
            sz_cs=HpsMeasure(val=WORD_SZ),
        )

    @staticmethod
    def word_paragraph_defaults() -> Any:
        """Word 365's paragraph defaults, a new ``w:pPr``: 8 pt after, lines at 278/240 of single."""
        from docx4j_py.wml import CtPprBaseSpacing, PPr, STLineSpacingRule

        return PPr(
            spacing=CtPprBaseSpacing(
                after=WORD_SPACING_AFTER,
                line=WORD_SPACING_LINE,
                line_rule=STLineSpacingRule.AUTO,
            )
        )

    def __repr__(self) -> str:
        """Which elements are stated, and which are Word's."""
        run = "stated" if self.states_run_defaults else "absent (Word's)"
        paragraph = "stated" if self.states_paragraph_defaults else "absent (Word's)"
        return f"DocumentDefaults(rPrDefault {run}, pPrDefault {paragraph})"
