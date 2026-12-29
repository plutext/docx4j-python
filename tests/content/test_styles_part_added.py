"""A style used in a package with no styles part adds one, holding only what is added. CR-047 Phase C (Q8, option (b)).

Word reads a ``w:pStyle`` that nothing defines as Normal and drops it on save (round ``cr047-b``), so a heading set in
such a document was lost. ``ensure_style`` now adds ``/word/styles.xml`` with the one definition, and its linked
style's (CR-051 Q4): no ``w:docDefaults``, no ``w:latentStyles`` and no language, so every paragraph the edit doesn't touch keeps Word's defaults. The documents
are docx4j's probes with no styles part (``fixtures/word-defaults/``).
"""

from __future__ import annotations

import io
import zipfile
from collections.abc import Callable
from pathlib import Path
from typing import Any

import pytest
from lxml import etree

from docx4j_py import load
from docx4j_py.model.content.errors import StyleError
from docx4j_py.model.content.styles import ensure_style

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures" / "word-defaults"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
NO_STYLES = [
    "wdd01-nostyles", "wdd02-nostyles-2013", "wdd03-nostyles-notheme", "wdd04-nostyles-mode12", "wdd05-nostyles-nosettings",
    "wdd06-document-only", "wdd17-nostyles-notheme-mode11", "wdd18-nostyles-notheme-mode12", "wdd19-nostyles-notheme-mode14",
    "wdd20-nostyles-2013-mode12", "wdd21-nostyles-notheme-mode15", "wdd32-nostyles-hf",
]
STYLES = "/word/styles.xml"


def _load(probe: str = "wdd01-nostyles") -> Any:
    package = load(FIXTURES / f"{probe}.docx")
    assert package.style_definitions_part is None
    return package


def _styles(data: bytes) -> etree._Element:
    return etree.fromstring(zipfile.ZipFile(io.BytesIO(data)).read("word/styles.xml"))


def _ids(data: bytes) -> list[str]:
    return [style.get(f"{W}styleId") for style in _styles(data).iter(f"{W}style")]


def _reads(package: Any) -> list[tuple[Any, ...]]:
    """What the content API reads of each paragraph: its text, style, face, size and spacing."""
    return [
        (p.text, p.style, p.font.name, p.font.size, p.space_before, p.space_after, p.line_spacing)
        for p in package.body.paragraphs
    ]


def _margins(package: Any) -> list[tuple[Any, Any]]:
    resolver = package.get_property_resolver()
    margins = [resolver.get_effective_table_style(table.element.tbl_pr).tbl_pr.tbl_cell_mar for table in package.body.tables]
    return [(mar.left.w, mar.right.w) for mar in margins]


@pytest.mark.parametrize("probe", NO_STYLES)
def test_the_heading_is_defined_and_nothing_else_moves(probe: str) -> None:
    package = _load(probe)
    before, margins = _reads(package), _margins(package)
    package.body.paragraphs[0].style = "Heading 1"
    assert STYLES in package.last_change.parts_touched
    saved = package.save()

    root = _styles(saved)
    assert {child.tag for child in root} == {f"{W}style"}, "no w:docDefaults, no w:latentStyles"
    assert _ids(saved) == ["Heading1", "Heading1Char"]
    assert not list(root.iter(f"{W}lang")), "a part an engine adds states no language (the language policy, rule 4)"

    for reading in (package, load(saved)):
        after = _reads(reading)
        assert after[0][1] == "Heading 1" and after[0][3] == 14, "drawn as the definition says"
        assert after[1:] == before[1:], "every paragraph the edit doesn't touch"
        assert _margins(reading) == margins


def test_the_part_is_related_and_typed_once() -> None:
    package = _load()
    package.body.paragraphs[0].style = "Heading 1"
    package.body.paragraphs[1].style = "Heading 2"
    package.body.paragraphs[2].style = "Heading 1"
    saved = package.save()
    assert _ids(saved) == ["Heading1", "Heading1Char", "Heading2", "Heading2Char"]
    archive = zipfile.ZipFile(io.BytesIO(saved))
    assert archive.namelist().count("word/styles.xml") == 1
    assert archive.read("word/_rels/document.xml.rels").count(b"relationships/styles") == 1
    assert archive.read("[Content_Types].xml").count(b'"/word/styles.xml"') == 1


def _bullet(package: Any) -> None:
    package.body.paragraphs[0].style = "List Bullet"


ROUTES: dict[str, tuple[Callable[[Any], Any], set[str]]] = {
    "a list": (lambda package: package.body.paragraphs[0].start_new_list(), {"ListParagraph"}),
    "a comment": (
        lambda package: package.body.paragraphs[0].insert_comment("c"), {"CommentText", "CommentTextChar", "CommentReference"}),
    "a Markdown import": (
        lambda package: package.body.insert_markdown("# H\n\n- a\n\n`x`\n\n|a|b|\n|-|-|\n|1|2|\n", location="End"),
        {"Heading1", "Heading1Char", "ListParagraph", "CodeChar", "TableGrid"}),
    "a table's style": (lambda package: setattr(package.body.tables[0], "style", "Table Grid"), {"TableGrid"}),
    "a hyperlink": (
        lambda package: setattr(package.body.paragraphs[0].get_range(), "hyperlink", "https://example.com/"), {"Hyperlink"}),
    "a list style": (_bullet, {"ListBullet"}),
}


@pytest.mark.parametrize("route", ROUTES)
def test_every_route_defines_what_it_names(route: str) -> None:
    """Every style named in the document is defined, with a linked style's partner, and nothing more is."""
    edit, expected = ROUTES[route]
    package = _load()
    edit(package)
    saved = package.save()
    assert set(_ids(saved)) == expected
    document = etree.fromstring(zipfile.ZipFile(io.BytesIO(saved)).read("word/document.xml"))
    named = {e.get(f"{W}val") for tag in ("pStyle", "rStyle", "tblStyle") for e in document.iter(f"{W}{tag}")}
    assert named and named <= expected


def test_a_list_styles_numbering_is_defined_too() -> None:
    package = _load()
    _bullet(package)
    saved = package.save()
    [num_id] = [e.get(f"{W}val") for e in _styles(saved).iter(f"{W}numId")]
    numbering = etree.fromstring(zipfile.ZipFile(io.BytesIO(saved)).read("word/numbering.xml"))
    assert num_id in [num.get(f"{W}numId") for num in numbering.iter(f"{W}num")]


def test_the_facade_s_heading() -> None:
    from docx4j_py.docx import Document

    document = Document(FIXTURES / "wdd01-nostyles.docx")
    document.add_heading("A heading", 2)
    out = io.BytesIO()
    document.save(out)
    assert _ids(out.getvalue()) == ["Heading2", "Heading2Char"]


def test_a_trial_leaves_no_part_behind() -> None:
    package = _load()
    parts = sorted(str(part.part_name) for part in package.parts.parts())
    with package.dry_run() as trial:
        trial.body.paragraphs[0].style = "Heading 1"
        trial.body.insert_markdown("# H\n", location="End")
        assert trial.body.paragraphs[0].font.size == 14
        assert trial.style_definitions_part is not None
    assert package.style_definitions_part is None
    assert sorted(str(part.part_name) for part in package.parts.parts()) == parts
    archive = zipfile.ZipFile(io.BytesIO(package.save()))
    assert "word/styles.xml" not in archive.namelist()
    assert b"styles" not in archive.read("[Content_Types].xml")
    # and the edit after the trial is as it would have been without it
    package.body.paragraphs[0].style = "Heading 1"
    assert _ids(package.save()) == ["Heading1", "Heading1Char"]


def test_what_nothing_defines_adds_no_part() -> None:
    package = _load()
    with pytest.raises(StyleError) as raised:
        ensure_style(package, "NoSuchStyle")
    assert raised.value.code == "style.not_creatable"
    with pytest.raises(StyleError):
        package.body.paragraphs[0].style = "No Such Style"
    package.body.paragraphs[0].style_id = "Heading1"  # raw: written as given
    package.body.tables[0].style = "Plain Table 1"  # a built-in KnownStyles.xml has no definition of
    assert package.style_definitions_part is None
    assert ensure_style(None, "Heading1") == "Heading1"
