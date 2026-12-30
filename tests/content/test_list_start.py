"""A list level with no ``w:start`` counts from 0, and a 0 in letters or Roman numerals has no numeral. CR-033 section 17.2.

Word's own labels for this package's round ``cr033-l``, then docx4j's ``LevelWithoutStartTest`` (``c107a79c3``).
"""

from __future__ import annotations

import hashlib

import pytest
from conftest import FIXTURES

from docx4j_py import create_package, load
from docx4j_py.fragments import wml
from docx4j_py.model.content.lists import numbering_part_of
from docx4j_py.model.listnumbering import invalidate
from docx4j_py.model.text import extract, plain_text

WORD = FIXTURES / "list-start"
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
NONE = ""


def _start(value: int | None) -> str:
    return "" if value is None else f'<w:start w:val="{value}"/>'


def _lvl(ilvl: int, num_fmt: str, text: str, start: int | None) -> str:
    return f'<w:lvl w:ilvl="{ilvl}">{_start(start)}<w:numFmt w:val="{num_fmt}"/><w:lvlText w:val="{text}"/></w:lvl>'


def _package(levels: str, overrides: str, *ilvls: int):
    """A document of one list of these levels, an item at each of `ilvls`."""
    package = create_package()
    package.body.insert_paragraph("seed")
    numbering_part_of(package, create=True).set_bytes(
        f'<w:numbering {W}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>{levels}</w:abstractNum>'
        f'<w:num w:numId="1"><w:abstractNumId w:val="0"/>{overrides}</w:num></w:numbering>'.encode()
    )
    invalidate(package)
    content = package.main_document_part.contents.body.content
    del content[:]
    for ilvl in ilvls:
        num_pr = f'<w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="1"/></w:numPr>'
        content.append(wml(f"<w:p {W}><w:pPr>{num_pr}</w:pPr><w:r><w:t>x</w:t></w:r></w:p>"))
    return package


def _labels(levels: str, overrides: str, *ilvls: int) -> str:
    """The labels, by the content API's reader and the text model, which must agree."""
    package = _package(levels, overrides, *ilvls)
    items = [p.list_item.list_string for p in package.body.paragraphs]
    assert plain_text(extract(package)) == "".join(f"{label}\tx\n" for label in items)
    return " ".join(items)


def _two(first: int | None, second: int | None) -> str:
    return _lvl(0, "decimal", "%1.", first) + _lvl(1, "decimal", "%1.%2.", second)


def test_words_labels() -> None:
    """All 152 lines of Word's text save, each item with its label, by both readers."""
    for line in (WORD / "SHA1SUMS").read_text().splitlines():
        digest, name = line.split("  ")
        assert hashlib.sha1((WORD / name).read_bytes()).hexdigest() == digest, name
    word = [" ".join(line.split()) for line in (WORD / "ask-start-word365.txt").read_text(encoding="utf-8-sig").splitlines()]
    package = load(WORD / "ask-start.docx")
    assert [" ".join(line.split()) for line in plain_text(extract(package)).splitlines()] == word
    ours = [f"{p.list_item.list_string} {p.text}" if p.is_list_item else p.text for p in package.body.paragraphs]
    assert ours == word
    assert len(word) == 152


def test_decimal() -> None:
    assert _labels(_lvl(0, "decimal", "%1.", None), NONE, 0, 0) == "0. 1."
    assert _labels(_lvl(0, "decimal", "%1.", 0), NONE, 0, 0) == "0. 1."
    assert _labels(_lvl(0, "decimal", "%1.", 1), NONE, 0, 0) == "1. 2."


@pytest.mark.parametrize("start", [None, 0])
@pytest.mark.parametrize(("num_fmt", "one"), [("upperLetter", "A"), ("lowerLetter", "a"), ("upperRoman", "I"), ("lowerRoman", "i")])
def test_letters_and_roman_have_no_zero(num_fmt: str, one: str, start: int | None) -> None:
    assert _labels(_lvl(0, num_fmt, "%1.", start), NONE, 0, 0) == f". {one}."


def test_a_second_level_and_its_restart() -> None:
    assert _labels(_two(1, None), NONE, 0, 1, 1, 0, 1) == "1. 1.0. 1.1. 2. 2.0."
    assert _labels(_two(None, None), NONE, 0, 1, 1, 0, 1) == "0. 0.0. 0.1. 1. 1.0."
    # with no item of the first level before
    assert _labels(_two(None, None), NONE, 1, 1, 0, 1) == "0.0. 0.1. 1. 1.0."


def test_overrides() -> None:
    without = _lvl(0, "decimal", "%1)", None)
    five = _lvl(0, "decimal", "%1.", 5)
    # the abstract level's start is kept
    assert _labels(five, f'<w:lvlOverride w:ilvl="0">{without}</w:lvlOverride>', 0, 0) == "5) 6)"
    nine = f'<w:lvlOverride w:ilvl="0"><w:startOverride w:val="9"/>{without}</w:lvlOverride>'
    assert _labels(five, nine, 0, 0) == "9) 10)"
    restart = '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride>'
    assert _labels(_lvl(0, "decimal", "%1.", None), restart, 0, 0) == "5. 6."


def test_a_start_with_no_value_counts_from_one() -> None:
    """Word repairs such a file, replacing the definition with one that starts at 1."""
    level = _lvl(0, "decimal", "%1.", 1).replace(' w:val="1"/><w:numFmt', "/><w:numFmt")
    assert "<w:start/>" in level
    assert _labels(level, NONE, 0, 0) == "1. 2."


def test_what_the_text_model_and_the_result_say_of_it() -> None:
    package = _package(_lvl(0, "lowerRoman", "%1.", None), NONE, 0, 0)
    assert [(b.numbering.start, b.numbering.value) for b in extract(package).blocks] == [(0, 0), (0, 1)]
    assert [p.list_item.sibling_index for p in package.body.paragraphs] == [0, 1]


@pytest.mark.parametrize("shared", [False, True])
def test_a_level_a_setter_makes_starts_at_one(shared: bool) -> None:
    """``set_level_*`` on a level the definition lacks wrote one with no ``w:start``, which Word counts from 0."""
    package = _package(_lvl(0, "decimal", "%1.", 1), NONE, 0, 0)
    if shared:  # another w:num over the same definition: the level goes in a w:lvlOverride
        numbering = package.numbering_definitions_part.contents
        numbering.num.append(wml(f'<w:num {W} w:numId="2"><w:abstractNumId w:val="0"/></w:num>', wrapper="numbering"))
        invalidate(package)
    listing = package.body.paragraphs[0].list
    listing.set_level_numbering(1, "Arabic")
    listing.set_level_bullet(2, "Solid")
    listing.set_level_indents(3, 72, -18)
    numbering = package.numbering_definitions_part.contents
    made = [o.lvl for o in numbering.num[0].lvl_override] if shared else numbering.abstract_num[0].lvl[1:]
    assert [(lvl.ilvl, lvl.start.val) for lvl in made] == [(1, 1), (2, 1), (3, 1)]
    # w:start before w:numFmt, the schema's order
    xml = package.numbering_definitions_part.xml.decode()
    assert xml.index("<w:start ", xml.index('w:ilvl="1"')) < xml.index("<w:numFmt ", xml.index('w:ilvl="1"'))
