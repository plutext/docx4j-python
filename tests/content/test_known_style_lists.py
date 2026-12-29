"""A built-in style added to a document never joins one of the document's own lists. CR-051 Phase A.

docx4j 17.3.9's ``KnownStyles.xml`` gives the headings ``w:numId`` 3, the List Bullet and List Number styles 4 to 13 and
the three list styles 1 to 3, with none of those lists. ``ensure_style`` kept the number where the document defined it,
so a heading added to a document with lists of its own read as the next item of its third list (0.1.0 and 0.2.0).
"""

from __future__ import annotations

import io
from pathlib import Path
from typing import Any

import pytest

from docx4j_py import load
from docx4j_py.fragments import to_xml
from docx4j_py.model.content.styles import _known_styles, ensure_style
from docx4j_py.model.text import TextOptions, extract, plain_text

SAMPLE = Path(__file__).resolve().parents[2] / "samples" / "2010-sample1.docx"
#: More lists than KnownStyles.xml's highest numId, 13, so that every number it names is one of the document's.
OWN_LISTS = 14
HEADINGS = [f"Heading {n}" for n in range(1, 10)]
BULLETS = ["List Bullet", *(f"List Bullet {n}" for n in range(2, 6))]
NUMBERS = ["List Number", *(f"List Number {n}" for n in range(2, 6))]


def _with_lists() -> Any:
    """A document with fourteen numbered lists of its own, one item each, and none of the styles under test."""
    package = load(SAMPLE)
    for n in range(1, OWN_LISTS + 1):
        package.body.insert_paragraph(f"own {n}", location="End").start_new_list(kind="Number")
    assert sorted(num.num_id for num in _nums(package)) == list(range(1, OWN_LISTS + 1))
    return package


def _nums(package: Any) -> list[Any]:
    return list(package.numbering_definitions_part.contents.num)


def _definition(package: Any, style_id: str) -> Any:
    [found] = [s for s in package.style_definitions_part.contents.style if s.style_id == style_id]
    return found


def _saved(package: Any) -> Any:
    return load(io.BytesIO(package.save()))


def _lines(package: Any) -> list[str]:
    return plain_text(extract(package, TextOptions(list_labels=True))).splitlines()


@pytest.mark.parametrize("style", HEADINGS)
def test_a_heading_joins_no_list(style: str) -> None:
    package = _with_lists()
    package.body.insert_paragraph("The heading", location="End").style = style
    for each in (package, _saved(package)):
        heading = each.body.paragraphs[-1]
        assert (heading.style, heading.is_list_item) == (style, False)
        assert _definition(each, heading.style_id).p_pr.num_pr is None
        assert _lines(each)[-1] == "The heading"
        assert len(_nums(each)) == OWN_LISTS, "and it brings no list"


@pytest.mark.parametrize(("style", "label"), [*((s, "\u2022") for s in BULLETS), *((s, "1.") for s in NUMBERS)])
def test_a_list_style_gets_a_list_of_its_own(style: str, label: str) -> None:
    package = _with_lists()
    package.body.insert_paragraph("The item", location="End").style = style
    for each in (package, _saved(package)):
        item = each.body.paragraphs[-1]
        assert item.style == style
        assert item.list_item.list_string == label
        assert _definition(each, item.style_id).p_pr.num_pr.num_id.val == OWN_LISTS + 1


def test_the_documents_lists_go_on_as_they_were() -> None:
    package = _with_lists()
    before = [to_xml(num) for num in _nums(package)]
    for style in ("Heading 1", "List Bullet", "List Number"):
        package.body.insert_paragraph(f"in {style}", location="End").style = style
    for own in (3, 4, 9):
        [first] = [p for p in package.body.paragraphs if p.text == f"own {own}"]
        package.body.insert_paragraph(f"own {own} again", location="End").attach_to_list(first.list.id, 0)
    assert [to_xml(num) for num in _nums(package)][:OWN_LISTS] == before
    assert [p.list_item.list_string for p in _saved(package).body.paragraphs[-3:]] == ["2.", "2.", "2."]


def test_no_known_style_names_a_list_of_the_documents() -> None:
    """Every style in KnownStyles.xml that has a style-level numPr, added to one document."""
    package = _with_lists()
    present = {s.style_id for s in package.style_definitions_part.contents.style}
    numbered = [i for i, s in _known_styles().items() if s.p_pr is not None and s.p_pr.num_pr is not None and i not in present]
    assert len(numbered) >= 24, "9 headings, 10 list paragraph styles, 3 list styles, Subtitle and TOC Heading"
    used = {}
    for style_id in numbered:
        ensure_style(package, style_id)
        num_pr = _definition(package, style_id).p_pr.num_pr
        used[style_id] = None if num_pr is None or num_pr.num_id is None else num_pr.num_id.val
    named = {i: n for i, n in used.items() if n not in (None, 0)}
    assert set(named) == {s.replace(" ", "") for s in BULLETS + NUMBERS}
    assert sorted(named.values()) == list(range(OWN_LISTS + 1, OWN_LISTS + 11)), "one list each, all of them new"
    # these name no list, so they are kept: a level alone, and the 0 that turns numbering off
    assert _definition(package, "Subtitle").p_pr.num_pr.ilvl.val == 1
    assert used["TOCHeading"] == 0


def test_a_style_the_document_defines_is_left_alone() -> None:
    """A document that numbers its own headings keeps doing so."""
    package = _with_lists()
    package.body.insert_paragraph("One", location="End").style = "Heading 1"
    from docx4j_py.wml import el

    _definition(package, "Heading1").p_pr.num_pr = el.numPr(num_id=el.numId(val=3))
    again = _saved(package)
    again.body.insert_paragraph("Two", location="End").style = "Heading 1"
    assert _definition(again, "Heading1").p_pr.num_pr.num_id.val == 3
    assert again.body.paragraphs[-1].list_item.list_string == "3."


def test_a_markdown_import_and_the_facade_go_the_same_way() -> None:
    package = _with_lists()
    package.body.insert_markdown("# Alpha\n\n## Bravo\n", location="End")
    assert _lines(package)[-2:] == ["Alpha", "Bravo"]

    from docx4j_py.docx import Document

    document = Document(io.BytesIO(_with_lists().save()))
    document.add_heading("Charlie", level=1)
    document.add_paragraph("Delta", style="List Bullet")
    assert [line.split("\t")[-1] for line in _lines(document.package)[-2:]] == ["Charlie", "Delta"]
    assert document.paragraphs[-2].view.is_list_item is False
    assert document.paragraphs[-1].view.list_item.list_string == "\u2022"


def test_a_trial_leaves_no_list_behind() -> None:
    package = _with_lists()
    with package.dry_run() as trial:
        trial.body.insert_paragraph("x", location="End").style = "List Bullet"
    assert len(_nums(package)) == OWN_LISTS
    assert "ListBullet" not in {s.style_id for s in package.style_definitions_part.contents.style}
