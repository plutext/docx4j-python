"""CR-047 Phase A: Word's defaults where a package states none, and three of Word's style rules.

The port of docx4j CR-085 phases 1 and 1b (``605cf60dd``, ``34b1c918b``). The oracle is Word: docx4j's probes, in
``tests/fixtures/word-defaults/`` (its ``README.md``), and Word's numbers for them, which are the constants of docx4j's
``DocumentDefaultsTest`` and ``StyleFallbacksTest`` (``docx4j-core-tests``, ``org.docx4j.model.styles``) as below.

* :class:`~docx4j_py.model.document_defaults.DocumentDefaults`: an absent ``w:rPrDefault`` takes Word's run defaults
  (the minor theme fonts, ``w:kern`` 2, 12 pt, no language), an absent ``w:pPrDefault`` Word's paragraph defaults
  (8 pt after, line 278 auto), per element; a present one, whatever it holds, is taken as it stands.
* The resolver and the readers over it: the 36 forms' size, spacing and face; the fonts in use; the content API.
* A table's cell margins: 10 twips where it resolves to no style in a package with no built-in Normal Table.
* Phase 1b's three rules: the default paragraph style by its name, the built-in Normal Table not a custom style, and
  a ``w:pStyle`` naming no paragraph style read as the default.
* Nothing is added to a package, and the two writes that follow the effective read (section 4.3) on wdd07.
"""

from __future__ import annotations

import hashlib
import io
import logging
import zipfile
from pathlib import Path
from typing import Any

import pytest
from lxml import etree

ROOT = Path(__file__).resolve().parents[2]
FIXTURES = ROOT / "tests" / "fixtures" / "word-defaults"
CELL_MARGINS_ROUND = ROOT / "tests" / "fixtures" / "cell-margins" / "cr089-w2"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"
NS = {"w": W_NS}
TNR = "Times New Roman"


# ---------------------------------------------------------------------------
# Word's numbers: DocumentDefaultsTest's FORMS and StyleFallbacksTest's three tables, as docx4j has them at 34b1c918b
# ---------------------------------------------------------------------------

#: (probe, the face Word drew the default text in, ``w:sz``, ``w:spacing/@w:after`` and ``@w:line`` (None where
#: nothing states them), whether the run defaults are Word's, whether the paragraph defaults are)
FORMS: list[tuple[str, str, int, int | None, int | None, bool, bool]] = []


def _absent(probe: str, face: str) -> None:
    FORMS.append((probe, face, 24, 160, 278, True, True))


# no styles part: the 2023 theme, the 2013 theme, no theme; mode 12; no settings part; the document alone
_absent("wdd01-nostyles", "Aptos")
_absent("wdd02-nostyles-2013", "Calibri")
_absent("wdd03-nostyles-notheme", "Aptos")
_absent("wdd04-nostyles-mode12", "Aptos")
_absent("wdd05-nostyles-nosettings", "Aptos")
_absent("wdd06-document-only", "Aptos")
# a styles part without w:docDefaults
_absent("wdd07-nodefaults", "Aptos")
_absent("wdd08-nodefaults-2013", "Calibri")
_absent("wdd09-nodefaults-notheme", "Aptos")
_absent("wdd10-nodefaults-mode12", "Aptos")
_absent("wdd11-empty-styles", "Aptos")
_absent("wdd12-empty-docdefaults", "Aptos")
# present but empty: the standard's
FORMS.append(("wdd13-empty-rpr-ppr", TNR, 20, None, None, False, False))
_absent("wdd14-bare-normal", "Aptos")
# the controls: Word 365's defaults stated, the standard's stated
FORMS.append(("wdd15-word365", "Aptos", 24, 160, 278, False, False))
FORMS.append(("wdd16-standard", TNR, 20, 0, 240, False, False))
# no theme part at compatibility modes 11, 12, 14 and 15; the 2013 theme at mode 12
_absent("wdd17-nostyles-notheme-mode11", "Aptos")
_absent("wdd18-nostyles-notheme-mode12", "Aptos")
_absent("wdd19-nostyles-notheme-mode14", "Aptos")
_absent("wdd20-nostyles-2013-mode12", "Calibri")
_absent("wdd21-nostyles-notheme-mode15", "Aptos")
FORMS += [
    # per element: one present, the other absent
    ("wdd22-rpr-only", TNR, 20, 160, 278, False, True),
    ("wdd23-ppr-only", "Aptos", 24, None, None, True, False),
    # present means the element is there, whatever it holds
    ("wdd24-childless-both", TNR, 20, None, None, False, False),
    ("wdd25-childless-rpr", TNR, 20, None, None, False, False),
    ("wdd26-childless-ppr", TNR, 20, None, None, False, False),
    ("wdd27-lang-only", TNR, 20, 160, 278, False, True),
    # a Normal style over Word's defaults
    ("wdd28-normal-size", "Aptos", 28, 160, 278, True, True),
    ("wdd29-normal-spacing", "Aptos", 24, 0, 240, True, True),
    # theme references stated, with no theme part
    ("wdd30-theme-refs-notheme", "Aptos", 24, 160, 278, False, False),
    ("wdd31-theme-refs-nosize-notheme", "Aptos", 20, 160, 278, False, True),
]
# with a header and a footer; a default table style named Normal Table
_absent("wdd32-nostyles-hf", "Aptos")
_absent("wdd33-nodefaults-hf", "Aptos")
FORMS += [
    ("wdd34-word365-hf", "Aptos", 24, 160, 278, False, False),
    ("wdd35-tablenormal-bare", "Aptos", 24, 160, 278, False, False),
    ("wdd36-tablenormal-108", "Aptos", 24, 160, 278, False, False),
]
BY_PROBE = {form[0]: form for form in FORMS}

#: StyleFallbacksTest's (A): (probe, the default paragraph style's id (None: none), the face and ``w:sz`` Word drew
#: the unstyled text in)
DEFAULT_PARAGRAPH_STYLE = [
    ("wnd01-normal-unmarked", "Normal", "Arial", 28),  # not marked: by its name
    ("wnd02-normal-unmarked-custom", None, TNR, 20),  # .. but not a custom style
    ("wnd03-normal-unmarked-nodefaults", "Normal", "Arial", 28),  # .. with no w:docDefaults
    ("wnd04-id-normal-name-other", None, TNR, 20),  # the id Normal, another name: not it
    ("wnd05-name-normal-id-other", "BodyCopy", "Arial", 28),  # the name Normal, another id: it
    ("wnd06-other-marked", "BodyCopy", "Georgia", 24),  # a marked default wins
    ("wnd07-other-first", "Normal", "Arial", 28),  # the styles' order doesn't matter
    ("wnd08-normal-marked", "Normal", "Arial", 28),  # the control
    ("wnd09-normal-marked-zero", "Normal", "Arial", 28),  # w:default="0" is not marked
    ("wnd10-normal-unmarked-mode12", "Normal", "Arial", 28),  # nor does the mode matter
]

#: StyleFallbacksTest's (B): (probe, the left and right cell margin in twips that Word's text position shows)
CELL_MARGINS = [
    ("wcs01-normaltable-builtin-0", 108),  # the default, named Normal Table, stating 0: the built-in
    ("wcs02-normaltable-custom-0", 0),  # .. custom: as written
    ("wcs03-normaltable-custom-300", 300),
    ("wcs04-normaltable-custom0-0", 108),  # w:customStyle="0" is not custom
    ("wcs05-named-custom-0", 0),  # the table names a custom style named Normal Table: as written
    ("wcs06-named-builtin-0", 108),  # the table names the built-in, another style being the default
    ("wcs07-alias-custom-0", 0),  # "Table Normal", custom: as written
    ("wcs08-no-table-style", 10),  # no table style at all
    ("wps01-pstyle-char", 10),
    ("wps02-pstyle-char-linked", 10),
    ("wps03-pstyle-missing", 10),
    ("wps04-pstyle-table", 10),  # a table style neither the default nor Normal Table; the table names none
    ("wps05-pstyle-linked", 10),
    ("wnd01-normal-unmarked", 10),
    ("wnd06-other-marked", 10),
]

#: StyleFallbacksTest's (C): (probe, the paragraph style its paragraphs resolve to, the face, ``w:sz``, bold, italic)
PSTYLE = [
    ("wps01-pstyle-char", "Normal", "Arial", 28, False, False),  # a character style
    ("wps02-pstyle-char-linked", "Normal", "Arial", 28, False, False),  # .. linked to a paragraph style
    ("wps03-pstyle-missing", "Normal", "Arial", 28, False, False),  # no such style
    ("wps04-pstyle-table", "Normal", "Arial", 28, False, False),  # a table style
    ("wps05-pstyle-linked", "Big", "Courier New", 32, False, True),  # the paragraph style itself
]

#: Every probe the four tables name: the 59 files.
ALL_PROBES = sorted(
    {
        *(form[0] for form in FORMS),
        *(row[0] for row in DEFAULT_PARAGRAPH_STYLE),
        *(row[0] for row in CELL_MARGINS),
        *(row[0] for row in PSTYLE),
    }
)


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------


def _load(source: str | Path | bytes) -> Any:
    from docx4j_py.openpackaging.api import load

    if isinstance(source, bytes):
        return load(io.BytesIO(source))
    path = source if isinstance(source, Path) else FIXTURES / f"{source}.docx"
    return load(path)


def _parts(package: Any) -> list[str]:
    return sorted(part.part_name.name for part in package.parts.values())


def _body(package: Any) -> list[Any]:
    return list(package.main_document_part.contents.body.content)


def _table(package: Any) -> Any:
    from docx4j_py.wml import Tbl

    return next((item for item in _body(package) if isinstance(item, Tbl)), None)


def _margins(package: Any, tbl_pr: Any = "first") -> tuple[Any, ...]:
    """The effective table style's cell margins: (left, right, top, bottom) in twips."""
    resolver = package.get_property_resolver()
    if tbl_pr == "first":
        tbl_pr = _table(package).tbl_pr
    mar = resolver.get_effective_table_style(tbl_pr).tbl_pr.tbl_cell_mar
    return tuple(getattr(getattr(mar, side, None), "w", None) for side in ("left", "right", "top", "bottom"))


def _face(package: Any) -> str:
    resolver = package.get_property_resolver()
    return package.get_run_font_selector().default_font_of(resolver.get_document_default_rpr().r_fonts)


def _document_xml(data: bytes) -> etree._Element:
    return etree.fromstring(zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml"))


# ---------------------------------------------------------------------------
# the fixtures
# ---------------------------------------------------------------------------


def test_the_fixtures_are_as_copied() -> None:
    """Every file ``SHA1SUMS`` lists, byte for byte, and nothing else: docx4j's 59 probes at ``34b1c918b``."""
    listed = {}
    for line in (FIXTURES / "SHA1SUMS").read_text(encoding="utf-8").splitlines():
        digest, name = line.split("  ", 1)
        listed[name] = digest
    for name, digest in listed.items():
        assert hashlib.sha1((FIXTURES / name).read_bytes()).hexdigest() == digest, name
    on_disk = sorted(p.name for p in FIXTURES.glob("*.docx"))
    assert on_disk == sorted(listed) == sorted(f"{probe}.docx" for probe in ALL_PROBES)
    assert len(on_disk) == 59
    counts = {prefix: sum(name.startswith(prefix) for name in on_disk) for prefix in ("wdd", "wnd", "wcs", "wps")}
    assert counts == {"wdd": 36, "wnd": 10, "wcs": 8, "wps": 5}


def test_no_probe_has_a_document_properties_part() -> None:
    for path in sorted(FIXTURES.glob("*.docx")):
        names = zipfile.ZipFile(path).namelist()
        assert not [name for name in names if name.startswith("docProps/")], path.name


# ---------------------------------------------------------------------------
# DocumentDefaults: the rule itself
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("form", FORMS, ids=[form[0] for form in FORMS])
def test_the_rule_itself(form: tuple[Any, ...]) -> None:
    """DocumentDefaultsTest.theRuleItself: which elements a form states, and Word's where one is absent."""
    from docx4j_py.model.document_defaults import DocumentDefaults
    from docx4j_py.wml import STLineSpacingRule, STTheme

    probe, run_absent, paragraph_absent = form[0], form[5], form[6]
    package = _load(probe)
    defaults = DocumentDefaults.of_package(package)
    assert defaults.states_run_defaults is not run_absent
    assert defaults.states_paragraph_defaults is not paragraph_absent
    r_pr, p_pr = defaults.r_pr(), defaults.p_pr()
    if run_absent:
        assert r_pr.r_fonts.ascii_theme is STTheme.MINOR_HANSI
        assert r_pr.r_fonts.h_ansi_theme is STTheme.MINOR_HANSI
        assert r_pr.r_fonts.east_asia_theme is STTheme.MINOR_EAST_ASIA
        assert r_pr.r_fonts.cstheme is STTheme.MINOR_BIDI
        assert (r_pr.r_fonts.ascii, r_pr.r_fonts.h_ansi, r_pr.r_fonts.east_asia, r_pr.r_fonts.cs) == (None,) * 4
        assert r_pr.kern.val == 2
        assert (r_pr.sz.val, r_pr.sz_cs.val) == (24, 24)
        assert r_pr.lang is None, "the language stays unstated (docx4j D4 (a))"
    if paragraph_absent:
        assert (p_pr.spacing.after, p_pr.spacing.line) == (160, 278)
        assert p_pr.spacing.line_rule is STLineSpacingRule.AUTO
        assert p_pr.spacing.before is None
    # copies: nothing a caller does reaches the next answer
    from docx4j_py.wml import el

    r_pr.b = el.b()
    assert defaults.r_pr().b is None
    p_pr.jc = el.jc(val="center")
    assert defaults.p_pr().jc is None


@pytest.mark.parametrize("probe", ["wdd13-empty-rpr-ppr", "wdd24-childless-both", "wdd25-childless-rpr", "wdd26-childless-ppr"])
def test_present_but_empty_states_nothing(probe: str) -> None:
    """DocumentDefaultsTest.presentButEmptyStatesNothing: a childless element is an empty ``w:rPr`` or ``w:pPr``."""
    from docx4j_py.model.document_defaults import DocumentDefaults

    defaults = DocumentDefaults.of_package(_load(probe))
    assert defaults.states_run_defaults and defaults.states_paragraph_defaults
    r_pr = defaults.r_pr()
    assert r_pr.sz is None and r_pr.r_fonts is None
    assert defaults.p_pr().spacing is None


def test_the_constructors_and_word_s_elements() -> None:
    from docx4j_py.model.document_defaults import (
        WORD_KERN,
        WORD_SPACING_AFTER,
        WORD_SPACING_LINE,
        WORD_SZ,
        DocumentDefaults,
    )
    from docx4j_py.wml import wml

    assert (WORD_SZ, WORD_KERN, WORD_SPACING_AFTER, WORD_SPACING_LINE) == (24, 2, 160, 278)
    assert (DocumentDefaults.WORD_SZ, DocumentDefaults.WORD_SPACING_LINE) == (24, 278)
    for none in (DocumentDefaults.of(None), DocumentDefaults.of_styles(None), DocumentDefaults.of_package(None)):
        assert not none.states_run_defaults and not none.states_paragraph_defaults
        assert none.r_pr().sz.val == 24 and none.p_pr().spacing.after == 160
    styles = wml(
        f'<w:styles xmlns:w="{W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault>'
        "</w:docDefaults></w:styles>"
    )
    defaults = DocumentDefaults.of_styles(styles)
    assert defaults.states_run_defaults and not defaults.states_paragraph_defaults
    assert defaults.r_pr().sz.val == 22 and defaults.r_pr().r_fonts is None
    assert defaults.p_pr().spacing.line == 278
    # copies: the styles part's own objects are never handed out
    assert defaults.r_pr() is not defaults.r_pr()
    assert defaults.r_pr() is not styles.doc_defaults.r_pr_default.r_pr
    assert DocumentDefaults.word_run_defaults() is not DocumentDefaults.word_run_defaults()
    assert "rPrDefault stated" in repr(defaults) and "pPrDefault absent" in repr(defaults)


def test_of_package_unmarshals_nothing() -> None:
    from docx4j_py.model.document_defaults import DocumentDefaults

    package = _load("wdd22-rpr-only")
    part = package.style_definitions_part
    defaults = DocumentDefaults.of_package(package)
    assert defaults.states_run_defaults and not defaults.states_paragraph_defaults
    assert not part.is_unmarshalled


# ---------------------------------------------------------------------------
# the resolver, the fonts in use and the content API
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("form", FORMS, ids=[form[0] for form in FORMS])
def test_through_the_property_resolver(form: tuple[Any, ...]) -> None:
    """DocumentDefaultsTest.throughThePropertyResolver: a paragraph with no properties of its own, as every probe's is."""
    probe, face, sz, after, line, _run_absent, _paragraph_absent = form
    package = _load(probe)
    before = _parts(package)
    resolver = package.get_property_resolver()
    r_pr = resolver.get_effective_rpr(None, None)
    p_pr = resolver.get_effective_ppr(None)
    spacing = None if p_pr is None else p_pr.spacing
    assert r_pr.sz.val == sz
    assert (None if spacing is None else spacing.after) == after
    assert (None if spacing is None else spacing.line) == line
    # the face: the resolver's default w:rFonts, resolved as the selector resolves them
    assert _face(package) == face
    assert _parts(package) == before, "resolving adds nothing to the package"


@pytest.mark.parametrize("form", FORMS, ids=[form[0] for form in FORMS])
def test_the_face_is_among_the_fonts_in_use(form: tuple[Any, ...]) -> None:
    """DocumentDefaultsTest.theFaceIsAmongTheFontsInUse: Aptos (Calibri under the 2013 theme) where the run defaults are Word's."""
    probe, face, *_ = form
    package = _load(probe)
    before = _parts(package)
    assert face in package.main_document_part.fonts_in_use()
    assert _parts(package) == before


def test_states_size_counts_word_s_12_pt() -> None:
    """docx4j's ``docDefaultsStateSize``, recorded for CR-008's size exception (CR-047 Q5)."""
    assert _load("wdd07-nodefaults").get_property_resolver().states_size is True  # Word's 12 pt
    assert _load("wdd16-standard").get_property_resolver().states_size is True  # stated
    assert _load("wdd13-empty-rpr-ppr").get_property_resolver().states_size is False  # 10 pt made explicit
    assert _load("wdd31-theme-refs-nosize-notheme").get_property_resolver().states_size is False


@pytest.mark.parametrize(
    ("probe", "name", "size"),
    [
        ("wdd01-nostyles", "Aptos", 12),
        ("wdd07-nodefaults", "Aptos", 12),
        ("wdd22-rpr-only", TNR, 10),
        ("wdd23-ppr-only", "Aptos", 12),
        ("wdd28-normal-size", "Aptos", 14),
    ],
)
def test_the_content_api_reads_word_s_face_and_size(probe: str, name: str, size: float) -> None:
    """``Font.name`` and ``Font.size`` of the first paragraph, as Word drew it."""
    package = _load(probe)
    before = _parts(package)
    font = package.body.paragraphs[0].font
    assert (font.name, font.size) == (name, size)
    assert _parts(package) == before


def test_a_resolver_over_a_tree_with_no_doc_defaults_has_word_s() -> None:
    from docx4j_py.model.property_resolver import PropertyResolver
    from docx4j_py.wml import wml

    styles = wml(f'<w:styles xmlns:w="{W_NS}"><w:style w:type="paragraph" w:styleId="Body"/></w:styles>')
    resolver = PropertyResolver(styles=styles)
    assert resolver.get_effective_rpr(None, None).sz.val == 24
    assert resolver.get_effective_ppr(None).spacing.after == 160
    assert resolver.get_document_default_rpr().kern.val == 2
    assert styles.doc_defaults is None, "nothing is written into the tree"
    assert PropertyResolver().get_effective_rpr(None, None).sz.val == 24


# ---------------------------------------------------------------------------
# a table's cell margins
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("form", FORMS, ids=[form[0] for form in FORMS])
def test_cell_margins_without_a_table_style(form: tuple[Any, ...]) -> None:
    """DocumentDefaultsTest.cellMarginsWithoutATableStyle: 10 where the package has no built-in Normal Table, else 108."""
    probe = form[0]
    package = _load(probe)
    assert _table(package) is not None
    expected = 108 if probe.startswith(("wdd35", "wdd36")) else 10
    assert _margins(package) == (expected, expected, 0, 0)


def test_a_table_style_added_later_is_seen() -> None:
    """DocumentDefaultsTest.aTableStyleAddedLaterIsSeen, as phase 1b holds it (wps04)."""
    from docx4j_py.wml import wml

    package = _load("wdd07-nodefaults")
    styles = package.style_definitions_part.contents  # unmarshalled first, so the resolver is over the live tree
    resolver = package.get_property_resolver()
    assert _margins(package, None)[:2] == (10, 10)
    head = f'<w:style xmlns:w="{W_NS}" w:type="table"'
    # neither the default nor Normal Table: still 10
    styles.style.append(wml(f'{head} w:styleId="Mine"><w:name w:val="Mine"/></w:style>'))
    assert _margins(package, None)[:2] == (10, 10)
    # one named Normal Table: the built-in's 108
    styles.style.append(wml(f'{head} w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style>'))
    assert _margins(package, None)[:2] == (108, 108)
    assert resolver is package.get_property_resolver()


def test_a_table_style_activated_is_seen() -> None:
    from docx4j_py.wml import wml

    package = _load("wdd07-nodefaults")
    _ = package.style_definitions_part.contents
    resolver = package.get_property_resolver().refresh()
    assert _margins(package, None)[:2] == (10, 10)
    resolver.activate_style(wml(f'<w:style xmlns:w="{W_NS}" w:type="table" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style>'))
    assert _margins(package, None)[:2] == (108, 108)


@pytest.mark.parametrize("path", sorted(p for p in CELL_MARGINS_ROUND.glob("*.docx") if not p.name.endswith(".word.docx")), ids=lambda p: p.stem)
def test_cr089_w2_s_inputs_read_10(path: Path) -> None:
    """CR-044's inputs have no styles part: beneath what the table states, 10 twips left and right."""
    package = _load(path)
    assert package.style_definitions_part is None
    assert _margins(package, None) == (10, 10, 0, 0)


# ---------------------------------------------------------------------------
# phase 1b: the three style rules
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("row", DEFAULT_PARAGRAPH_STYLE, ids=[row[0] for row in DEFAULT_PARAGRAPH_STYLE])
def test_the_default_paragraph_style(row: tuple[Any, ...]) -> None:
    """StyleFallbacksTest.theDefaultParagraphStyle: the marked one, else the one named Normal which isn't custom."""
    from docx4j_py.model.property_resolver import default_paragraph_style_id_of
    from docx4j_py.model.values import effective, on_off

    probe, style_id, face, sz = row
    package = _load(probe)
    resolver = package.get_property_resolver()
    assert resolver.get_default_paragraph_style_id() == style_id
    assert default_paragraph_style_id_of(package.style_definitions_part.read_contents().style) == style_id
    paragraph = _body(package)[1]
    assert paragraph.p_pr is None
    r_pr = resolver.get_effective_rpr(None, paragraph.p_pr)
    assert (r_pr.r_fonts.ascii, r_pr.sz.val) == (face, sz)
    # the numbering emulator's default is the resolver's
    from docx4j_py.model.listnumbering import emulator_of

    emulator = emulator_of(package)
    if emulator is not None:
        assert emulator.default_paragraph_style_id == style_id
    # a read: nothing is marked in the package
    for style in package.style_definitions_part.read_contents().style:
        if probe.startswith(("wnd01", "wnd09")):
            assert not on_off(effective(style, "default")), style.style_id
    assert not package.style_definitions_part.is_unmarshalled


def test_the_rule_over_facts() -> None:
    """The emulator's lxml reading takes the same rule, over (id, type, marked, custom, name)."""
    from docx4j_py.model.property_resolver import (
        default_paragraph_style_id_among as among,
    )

    assert among([("A", "paragraph", False, False, "Normal")]) == "A"
    assert among([("A", "paragraph", False, True, "Normal")]) is None
    assert among([("A", "paragraph", False, False, "Normal"), ("B", "paragraph", True, False, "Body")]) == "B"
    assert among([("Normal", "paragraph", False, False, "Body Copy")]) is None
    assert among([("A", None, True, False, "Normal")]) is None, "a style with no w:type is never the default"
    assert among([("A", "character", True, False, "Normal")]) is None
    assert among([(None, "paragraph", True, False, "Normal")]) is None
    # docx4j's unmeasured fallbacks, for OpenOffice's conversions: named Default, else id style0
    assert among([("style0", "paragraph", False, False, "x"), ("D", "paragraph", False, True, "Default")]) == "D"
    assert among([("style0", "paragraph", False, False, "x")]) == "style0"
    # in any case, as Word reads a built-in's name (round styleids-w1, p1 and p2; CR-051 section 3.1)
    assert among([("N", "paragraph", False, False, "normal")]) == "N"


def test_the_emulator_s_lxml_reading_takes_the_rule() -> None:
    from docx4j_py.model.listnumbering.emulator import _read_styles

    for probe, style_id, *_ in DEFAULT_PARAGRAPH_STYLE:
        assert _read_styles(_load(probe))[1] == style_id, probe


@pytest.mark.parametrize("row", CELL_MARGINS, ids=[row[0] for row in CELL_MARGINS])
def test_the_built_in_normal_table_and_custom_ones(row: tuple[Any, ...]) -> None:
    """StyleFallbacksTest.theBuiltInNormalTableAndCustomOnes: the margin Word's text position shows."""
    probe, margin = row
    package = _load(probe)
    assert _margins(package)[:2] == (margin, margin)


def test_reaches_default_table_style_is_the_built_in_underlying() -> None:
    expected = {"wcs01": True, "wcs02": False, "wcs03": False, "wcs04": True, "wcs05": False, "wcs06": True,
                "wcs07": False, "wcs08": True, "wps04": True}
    for probe, _margin in CELL_MARGINS:
        if probe[:5] in expected:
            package = _load(probe)
            reaches = package.get_property_resolver().reaches_default_table_style(_table(package).tbl_pr)
            assert reaches is expected[probe[:5]], probe


def test_the_content_api_s_table_style_reads_the_default_s_id() -> None:
    """A table naming none resolves to the default table style, whatever its name: ``effective_style_id`` reads the id."""
    package = _load("wcs02-normaltable-custom-0")
    table = package.body.tables[0]
    assert table.style_id == ""
    assert table.effective_style_id == "TableNormal"
    assert table.reaches_default_table_style is False
    assert _load("wcs08-no-table-style").body.tables[0].effective_style_id == "TableNormal"


def test_custom_is_what_makes_a_style_named_normal_table_a_style() -> None:
    """StyleFallbacksTest.customIsWhatMakesAStyleNamedNormalTableAStyle: ``is_built_in_normal_table``'s five forms."""
    from docx4j_py.model.property_resolver import is_built_in_normal_table
    from docx4j_py.wml import wml

    head = f'<w:style xmlns:w="{W_NS}" w:type="table"'
    name = '<w:name w:val="Normal Table"/></w:style>'
    assert is_built_in_normal_table(wml(f'{head} w:styleId="a">{name}'))
    assert is_built_in_normal_table(wml(f'{head} w:customStyle="0" w:styleId="a">{name}'))
    assert not is_built_in_normal_table(wml(f'{head} w:customStyle="1" w:styleId="a">{name}'))
    assert not is_built_in_normal_table(wml(f'{head} w:styleId="TableNormal"><w:name w:val="Table Normal"/></w:style>'))
    assert not is_built_in_normal_table(wml(f'{head} w:styleId="TableNormal"/>'))
    assert not is_built_in_normal_table(None)


@pytest.mark.parametrize("row", PSTYLE, ids=[row[0] for row in PSTYLE])
def test_a_p_style_naming_no_paragraph_style_is_the_default(row: tuple[Any, ...]) -> None:
    """StyleFallbacksTest.aPStyleNamingNoParagraphStyleIsTheDefault."""
    from docx4j_py.model.values import is_on

    probe, style_id, face, sz, bold, italic = row
    package = _load(probe)
    resolver = package.get_property_resolver()
    paragraph = _body(package)[1]
    assert paragraph.p_pr.p_style is not None
    assert resolver.paragraph_style_id_for(paragraph.p_pr.p_style.val) == style_id
    r_pr = resolver.get_effective_rpr(None, paragraph.p_pr)
    assert (r_pr.r_fonts.ascii, r_pr.sz.val, is_on(r_pr.b), is_on(r_pr.i)) == (face, sz, bold, italic)
    # the paragraph's own properties are the default style's too (Normal: no space after)
    assert resolver.get_effective_ppr(paragraph.p_pr).spacing.after == 0
    # and its mark's
    mark = resolver.get_effective_paragraph_mark_rpr(paragraph.p_pr)
    assert (mark.r_fonts.ascii, mark.sz.val) == (face, sz)


def test_paragraph_style_id_for() -> None:
    """StyleFallbacksTest.paragraphStyleIdFor."""
    resolver = _load("wps05-pstyle-linked").get_property_resolver()
    assert resolver.paragraph_style_id_for(None) == "Normal"
    assert resolver.paragraph_style_id_for("") == "Normal"
    assert resolver.paragraph_style_id_for("Big") == "Big"
    assert resolver.paragraph_style_id_for("BigChar") == "Normal"
    assert resolver.paragraph_style_id_for("NoSuchStyle") == "Normal"
    # no default paragraph style: none
    assert _load("wnd04-id-normal-name-other").get_property_resolver().paragraph_style_id_for(None) is None


def test_a_style_id_given_directly_reads_as_a_p_style_does() -> None:
    """``get_effective_ppr(style_id)`` of a character style is the default paragraph style's (CR-047 section 15).

    As docx4j's ``getEffectivePPr(String)`` since 17.3.9, and as a paragraph's ``w:pStyle`` naming it. The style's own
    paragraph properties are ``get_chain_ppr``'s, and its run properties its own.
    """
    from docx4j_py.model.property_resolver import PropertyResolver
    from docx4j_py.wml import PPr, el, wml

    styles = wml(
        f'<w:styles xmlns:w="{W_NS}"><w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>'
        '<w:pPr><w:jc w:val="right"/></w:pPr></w:style>'
        '<w:style w:type="character" w:styleId="C"><w:name w:val="C"/><w:pPr><w:jc w:val="center"/></w:pPr>'
        '<w:rPr><w:b/></w:rPr></w:style></w:styles>'
    )
    resolver = PropertyResolver(styles=styles)
    assert str(resolver.get_effective_ppr("C").jc.val.value) == "right"
    assert str(resolver.get_chain_ppr("C").jc.val.value) == "center"
    assert resolver.get_effective_rpr("C").b is not None
    p_pr = PPr(p_style=el.pStyle(val="C"))
    assert str(resolver.get_effective_ppr(p_pr).jc.val.value) == "right"
    assert resolver.get_effective_rpr(None, p_pr).b is None
    assert _load("wps01-pstyle-char").get_property_resolver().get_effective_rpr("BigChar").sz.val == 36


def test_a_p_style_naming_a_character_style_is_logged_once(caplog: pytest.LogCaptureFixture) -> None:
    package = _load("wps01-pstyle-char")
    resolver = package.get_property_resolver()
    with caplog.at_level(logging.WARNING, logger="docx4j_py.model.property_resolver"):
        for paragraph in package.body.paragraphs:
            resolver.get_effective_rpr(None, paragraph.element.p_pr)
    named = [r for r in caplog.records if "BigChar" in r.getMessage()]
    assert len(named) == 1 and "character style" in named[0].getMessage()


def test_a_p_style_naming_a_character_style_numbers_as_the_default() -> None:
    """The emulator reads the paragraph's style through ``paragraph_style_id_for``, as docx4j's ``getEffectivePPr(String)`` does."""
    from docx4j_py.model.listnumbering import emulator_of

    package = _load("wps01-pstyle-char")
    numbered = emulator_of(package)
    assert numbered is None or numbered.effective_numbering("BigChar").num_id is None


@pytest.mark.parametrize("p_style", ["Char", "Table", "Numbering", "Missing", "Real"])
def test_a_style_that_is_no_paragraph_style_puts_the_default_ones_font_in_use(p_style: str) -> None:
    """docx4j's FontsInUseTest.aStyleWhichIsNoParagraphStyleIsTheDefaultOne (``7fec31c53``): the text is set in the default's face."""
    from docx4j_py import create_package
    from docx4j_py.fragments import wml

    package = create_package()
    package.style_definitions_part.set_contents(wml(
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Default Font" w:hAnsi="Default Font"/></w:rPr></w:rPrDefault></w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>'
        '<w:rPr><w:rFonts w:ascii="Normal Font" w:hAnsi="Normal Font"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Real"><w:name w:val="Real"/></w:style>'
        '<w:style w:type="character" w:styleId="Char"><w:name w:val="Char"/></w:style>'
        '<w:style w:type="table" w:styleId="Table"><w:name w:val="Table"/></w:style>'
        '<w:style w:type="numbering" w:styleId="Numbering"><w:name w:val="Numbering"/></w:style></w:styles>'
    ))
    package.refresh_property_resolver()
    main = package.main_document_part
    main.contents.body.content[:] = [wml(
        '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr>'
        f'<w:pStyle w:val="{p_style}"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>')]
    falls_back = p_style != "Real"
    assert ("Normal Font" in main.fonts_in_use()) is falls_back
    in_use = main.styles_in_use()
    assert ("Normal" in in_use) is falls_back
    assert p_style in in_use, "the id the paragraph names counts too"
    assert package.body.paragraphs[0].font.name == ("Normal Font" if falls_back else "Default Font")


# ---------------------------------------------------------------------------
# nothing added, and the save
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("probe", ALL_PROBES)
def test_nothing_is_added_by_a_read_or_a_save(probe: str) -> None:
    """The part list after every read and after a default save is the source's; the ``w:pStyle`` is kept (Q7)."""
    path = FIXTURES / f"{probe}.docx"
    package = _load(path)
    before = _parts(package)
    resolver = package.get_property_resolver()
    resolver.get_effective_rpr(None, None)
    if _table(package) is not None:
        _margins(package)
    package.main_document_part.fonts_in_use()
    for paragraph in package.body.paragraphs:
        _ = (paragraph.font.name, paragraph.font.size, paragraph.style)
    assert _parts(package) == before
    styles = package.style_definitions_part
    assert styles is None or not styles.is_unmarshalled, "the styles part is read, never unmarshalled"
    untouched = [part.part_name.name[1:] for part in package.parts.values() if not getattr(part, "is_unmarshalled", False)]
    saved = package.save()
    assert _parts(_load(saved)) == before
    with zipfile.ZipFile(path) as source, zipfile.ZipFile(io.BytesIO(saved)) as out:
        for name in untouched:
            if name.startswith("word/") and not name.endswith(".rels"):
                assert out.read(name) == source.read(name), f"{probe}: {name} not byte for byte"


def test_the_save_keeps_a_p_style_naming_a_character_style() -> None:
    """Q7: an edited save keeps the ``w:pStyle`` as it stands, as docx4j's does; Word's own save drops it."""
    package = _load("wps01-pstyle-char")
    package.body.paragraphs[1].insert_text(" More.", location="End")
    saved = _document_xml(package.save())
    styles = [p_style.get(W + "val") for p_style in saved.iter(W + "pStyle")]
    assert styles and set(styles) == {"BigChar"}


# ---------------------------------------------------------------------------
# section 4.3: the two writes that follow the effective read, on wdd07 (Phase B's inputs)
# ---------------------------------------------------------------------------


def _across_two(package: Any) -> Any:
    paragraphs = package.body.paragraphs
    return paragraphs[0].get_range("Whole").expand_to(paragraphs[1].get_range("Whole"))


def _sizes(package: Any) -> list[str | None]:
    """Each run's ``w:sz/@w:val`` in the first two paragraphs."""
    out: list[str | None] = []
    for paragraph in _document_xml(package.save()).find("w:body", NS).findall("w:p", NS)[:2]:
        for run in paragraph.findall("w:r", NS):
            sz = run.find("w:rPr/w:sz", NS)
            out.append(None if sz is None else sz.get(W + "val"))
    return out


def test_format_span_writes_10_pt_and_nothing_for_12() -> None:
    """``font.size`` over a range across two paragraphs goes only where a run doesn't read the value already."""
    package = _load("wdd07-nodefaults")
    _across_two(package).font.size = 10
    assert set(_sizes(package)) == {"20"}, "the runs read 12 pt, as Word draws them: 10 is written"
    package = _load("wdd07-nodefaults")
    _across_two(package).font.size = 12
    assert set(_sizes(package)) == {None}, "the runs read 12 pt already: nothing is written"
    # the control, Word's defaults stated (wdd15), behaves the same
    package = _load("wdd15-word365")
    _across_two(package).font.size = 12
    assert set(_sizes(package)) == {None}


def test_look_of_carries_word_s_12_pt_into_a_heading() -> None:
    """A replacement carried into a paragraph of another style keeps the first replaced character's look: 12 pt Aptos."""
    package = _load("wdd07-nodefaults")
    body = package.body
    body.paragraphs[2].style = "Heading 1"  # ensure_style adds Heading1 to the styles part
    start = body.paragraphs[1].search("short")[0]
    end = body.paragraphs[2].search("quick")[0]
    start.expand_to(end).insert_text("Carried", location="Replace")
    paragraph = next(p for p in body.paragraphs if "Carried" in p.text)
    assert paragraph.style_id == "Heading1"
    carried = paragraph.search("Carried")[0]
    assert (carried.font.size, carried.font.name) == (12, "Aptos")
    run = next(
        r for r in _document_xml(package.save()).iter(W + "r") if "Carried" in "".join(r.itertext())
    )
    assert run.find("w:rPr/w:sz", NS).get(W + "val") == "24", "Word's 12 pt, where the resolver's 10 pt was carried"
    assert run.find("w:rPr/w:rFonts", NS).get(W + "asciiTheme") == "minorHAnsi"
