"""List labels in the text by default. CR-052 Phase B, WD REQ-510.

docx4j's ``ListLabelsAndStruckTest`` where Phase B's (its document, ``fixtures/list-labels/``), and Word's own
``ListString`` of docx4j's clause-numbers probe, tracked changes shown (``cn-1-word-labels.tsv``).
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import pytest

from docx4j_py import create_package, load
from docx4j_py.model.content.lists import numbering_part_of
from docx4j_py.model.listnumbering import NumberingState, emulator_of, is_mark_deleted
from docx4j_py.model.text import extract, markdown, plain_text
from docx4j_py.wml import wml

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures" / "list-labels"
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
DELETED = '<w:del w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z"/>'
AUTHOR = 'w:author="A" w:date="2026-01-01T00:00:00Z"'

LABELS = (
    "\u2022\tSymbol item\n"  # U+F0B7 in Symbol
    "\u2013\tArial item\n"  # a dash is ordinary text
    "\u2610\tMS Gothic item\n"  # so is a box
    "\u2022\tCourier New item\n"  # Word's second-level o
    "o\tArial item\n"  # an o in any other font
    "\u2022\tWingdings item\n"  # n in Wingdings
    "Arial item\n"  # a level with no text
    "1.2 Payment\n"  # its w:suff is a space
)


def _probe() -> Any:
    return load(FIXTURES / "text-labels-and-struck.docx")


def _level(fmt: str, text: str, extra: str = "", r_pr: str = "") -> str:
    return (
        f'<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/>{extra}<w:lvlText w:val="{text}"/>'
        f'{f"<w:rPr>{r_pr}</w:rPr>" if r_pr else ""}</w:lvl>'
    )


def _package(numbering: str, *paragraphs: str) -> Any:
    """A package of these numbering definitions and paragraphs."""
    package = create_package()
    part = numbering_part_of(package, create=True)
    part.set_xml(f"<w:numbering {W}>{numbering}</w:numbering>")
    package.body.container.content[:] = [wml(f"<w:p {W}>{p}</w:p>") for p in paragraphs]
    return package


def _item(text: str, num_id: int = 1, mark: str = "", ilvl: int = 0) -> str:
    r_pr = f"<w:rPr>{mark}</w:rPr>" if mark else ""
    return (
        f'<w:pPr><w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/></w:numPr>{r_pr}</w:pPr>'
        f"<w:r><w:t>{text}</w:t></w:r>"
    )


NUMBERED = f'<w:abstractNum w:abstractNumId="0">{_level("decimal", "%1.")}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'


# -- the default, and what a label is ---------------------------------------------------------------


def test_a_label_is_in_the_text_by_default() -> None:
    """docx4j's ``byDefault``: each kind of bullet, a numbered heading, and what follows each."""
    assert plain_text(extract(_probe())).startswith(LABELS)


def test_the_option_gives_the_text_without_them() -> None:
    text = plain_text(extract(_probe(), list_labels=False))
    assert text.startswith("Symbol item\nArial item\nMS Gothic item\nCourier New item\nArial item\nWingdings item\nArial item\nPayment\n")


def test_a_label_is_never_in_a_blocks_text() -> None:
    """What finds, replaces and addresses text works on ``text`` (REQ-510)."""
    first = extract(_probe()).blocks[0]
    assert (first.text, first.list_label) == ("Symbol item", "\u2022\t")


def test_a_picture_bullet_is_a_bullet() -> None:
    level = _level("bullet", "").replace("</w:lvl>", '<w:lvlPicBulletId w:val="0"/></w:lvl>')
    package = _package(NUMBERED.replace(_level("decimal", "%1."), level), _item("item"))
    assert plain_text(extract(package)) == "\u2022\titem\n"


def test_a_level_a_list_overrides_is_the_lists_own() -> None:
    """docx4j's ``anOverriddenLevel``: the bullet's font and the suffix are those of the ``w:num``'s own level."""
    number = _level("decimal", "%1.", '<w:suff w:val="space"/>')
    bullet = _level("bullet", "\uf0b7", '<w:suff w:val="nothing"/>', '<w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/>')
    numbering = (
        f'<w:abstractNum w:abstractNumId="0">{number}</w:abstractNum><w:abstractNum w:abstractNumId="1">{bullet}</w:abstractNum>'
        f'<w:num w:numId="1"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0">{bullet}</w:lvlOverride></w:num>'
        f'<w:num w:numId="2"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0">{number}</w:lvlOverride></w:num>'
    )
    assert plain_text(extract(_package(numbering, _item("item", 1), _item("item", 2)))) == "\u2022item\n1. item\n"


# -- the count where changes are shown --------------------------------------------------------------


def _word_labels() -> dict[str, str]:
    lines = (FIXTURES / "cn-1-word-labels.tsv").read_text(encoding="utf-8").splitlines()[1:]
    return dict(line.split("\t") for line in lines)


def test_every_number_of_the_probe_is_words() -> None:
    """``list_item.list_string`` against Word's ``ListString``, 79 paragraphs; the Symbol bullet as the character it looks like."""
    paragraphs = load(FIXTURES / "cn-1-labels.docx").body.paragraphs
    ours = {p.get_text(view="markup").replace("{++", "").replace("{--", "").split(" ")[0]: p.list_item for p in paragraphs}
    word = _word_labels()
    assert len(word) == 79 and word["N1"] == "\uf0b7"
    assert {name: ours[name].list_string for name in word} == {**word, "N1": "\u2022"}


def test_the_markup_view_has_words_numbers() -> None:
    """The text model's labels in the view that shows the changes, cells included; T2's mark is deleted, and it has its
    number in the original, as Word prints it, where its ``ListString`` is ``1.``."""
    found: dict[str, str] = {}

    def collect(blocks: list) -> None:
        for block in blocks:
            if block.list_label is not None:
                found[block.text.split(" ")[0]] = block.list_label.strip()
            for row in block.rows:
                for cell in row.cells:
                    collect(cell.blocks)

    collect(extract(load(FIXTURES / "cn-1-labels.docx"), view="markup").blocks)
    # Word's ListString is empty for N5, whose w:numFmt is none: no label
    assert found == {name: label for name, label in {**_word_labels(), "N1": "\u2022", "T2": "2."}.items() if label}


#: The numbers Word prints with markup inline, list by list (docx4j's ``TrackedNumberTest``, round ``delcount-w1``); of the
#: two it prints for a live paragraph whose number changed, the new one. In dc3 Word prints Q 1. 1. 1. and S3 2., a
#: ``w:startOverride`` applying again after a deleted item no live one has preceded: not followed, as in docx4j.
PRINTED = {
    "dc1-one-level": "A 1. 2. 2. 4. 3.; B 1. 1. 3. 2.; C 1. 2. 3. 4. 5. 3.; E 1. 2. 2. 4. 5. 3.; F 1. 2. 2. 3. 4. 4.; "
    "G 1. 2. 1. 2. 3.; H 1. 2. 3.",
    "dc2-levels-moves": "J 1. (a) 2. (b) (c) (c) (d) 2. (a); K 1. (a) (b) (a) 2. (a) 2.; N 1. 2. 2. 3. 4.; P 1. 2. 3. 4. 4. 5.",
    "dc3-start-override": "Q 1. 2. 3.; R 1. 2. 2. 4. 5. 3.; S 1. 1. 3. 2.",
    "dc4-headings": "U 1 1.1 1.2 1.2 2 2.1 2 2.1 3 4 4",
}


def _numbers(text: str) -> str:
    """Each item's number, by its marker ("A2 deleted"), list by list."""
    lists: dict[str, list[str]] = {}
    marker = r"(\(?[0-9a-z.]+\)?)\s+(?:\{\+\+|\{--)?([A-Z])\d+ (?:live|deleted|inserted|move|text|mark)"
    for number, name in re.findall(marker, text):
        lists.setdefault(name, []).append(number)
    return "; ".join(f"{name} {' '.join(numbers)}" for name, numbers in lists.items())


@pytest.mark.parametrize("name", PRINTED)
def test_the_markup_view_has_the_numbers_word_prints(name: str) -> None:
    """A deleted or moved-away paragraph its number in the original, any other its accepted one (WD 0.113 REQ-510)."""
    assert _numbers(plain_text(extract(load(FIXTURES / f"{name}.docx"), view="markup"))) == PRINTED[name]


def test_the_accepted_view_counts_as_before() -> None:
    accepted = "A 1. 2. 3.; B 1. 2.; C 1. 2. 3.; E 1. 2. 3.; F 1. 2. 3. 4.; G 1. 2. 3."
    assert _numbers(plain_text(extract(load(FIXTURES / "dc1-one-level.docx")))) == accepted


def _markup(numbering: str, *paragraphs: str) -> str:
    return plain_text(extract(_package(numbering, *paragraphs), view="markup")).replace("\t", " ")


def test_a_paragraph_inserted_and_deleted_is_in_neither_count() -> None:
    both = '<w:ins w:id="8" w:author="A" w:date="2026-01-01T00:00:00Z"/>' + DELETED
    assert _markup(NUMBERED, _item("a"), _item("b", mark=both), _item("c")) == "1. a\n2. b\n2. c\n"


def _changed(recorded: str, num_id: int | None, text: str, mark: str = "") -> str:
    """A paragraph whose list was changed with tracking on: in the list `num_id` now, `recorded` before."""
    now = f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{num_id}"/></w:numPr>' if num_id is not None else ""
    r_pr = f"<w:rPr>{mark}</w:rPr>" if mark else ""
    return (
        f'<w:pPr>{now}{r_pr}<w:pPrChange w:id="7" {AUTHOR}><w:pPr>{recorded}</w:pPr></w:pPrChange></w:pPr>'
        f"<w:r><w:t>{text}</w:t></w:r>"
    )


LIST_1 = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'


def test_a_paragraph_taken_out_of_a_list_still_counts_in_the_original() -> None:
    """docx4j's ``aNumberTakenAway``."""
    text = _markup(NUMBERED, _item("a"), _changed(LIST_1, None, "b"), _item("c", mark=DELETED), _item("d"))
    assert text == "1. a\nb\n3. c\n2. d\n"


def test_a_deleted_paragraph_with_no_number_in_the_original_shows_none_but_a_bullet() -> None:
    bullet = _level("bullet", "\uf0b7", r_pr='<w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/>')
    numbering = NUMBERED.replace("<w:num ", f'<w:abstractNum w:abstractNumId="1">{bullet}</w:abstractNum><w:num ', 1)
    numbering += '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>'
    text = _markup(numbering, _item("a"), _changed("", 1, "b", DELETED), _changed("", 2, "c", DELETED), _item("d"))
    assert text == "1. a\nb\n\u2022 c\n2. d\n"


def test_the_two_counts_run_in_a_table() -> None:
    package, table = _table([["one"], ["gone"], ["two"]], "")
    for row, mark in zip(table.rows, ("", DELETED, ""), strict=True):
        [paragraph] = row.cells[0].body.paragraphs
        paragraph.element.p_pr = wml(f"<w:p {W}>{_item('x', mark=mark)}</w:p>").p_pr
    assert plain_text(extract(package, view="markup")).endswith("3.\tone\n4.\tgone\n4.\ttwo\n")


def test_a_copied_state_has_a_copy_of_both_counts() -> None:
    package = _package(NUMBERED, _item("one"), _item("two", mark=DELETED))
    first, second = (p.element.p_pr for p in package.body.paragraphs)
    emulator, state = emulator_of(package), NumberingState()
    emulator.shown_number(first, state)
    assert state.original is None, "one count until a tracked change"
    copy = state.copy()
    assert emulator.shown_number(second, state).num_string == "2." and state.original is not None
    assert emulator.shown_number(second, state).num_string == "3." and copy.original is None
    again = state.copy()
    assert emulator.shown_number(second, again).num_string == "4."
    assert emulator.shown_number(second, state).num_string == "4.", "the copy's count is its own"
    state.reset()
    assert state.original is None and state.is_empty


OFFICE_JS = [
    line.split("\t") for line in (FIXTURES / "dc-office-js.tsv").read_text(encoding="utf-8").splitlines()[1:]
]


@pytest.mark.parametrize("name", sorted({row[0] for row in OFFICE_JS}))
def test_every_list_item_is_office_jss(name: str) -> None:
    """``listItem`` of every paragraph as Word answered it, tracked changes shown: 114 in four documents, 35 deleted."""
    expected = [(row[1], *((row[3], int(row[4]), int(row[5])) if row[3] else ())) for row in OFFICE_JS if row[0] == name]
    paragraphs = load(FIXTURES / name).body.paragraphs
    items = [p.list_item for p in paragraphs]
    ours = [
        (row[0], *(() if item is None else (item.list_string, item.level, item.sibling_index)))
        for row, item in zip(expected, items, strict=True)
    ]
    assert ours == expected


def test_a_list_item_whose_mark_is_deleted_is_not_counted() -> None:
    """``list_string`` as Word's: its level's first number, and the next the number it will have."""
    package = _package(NUMBERED, _item("one"), _item("two", mark=DELETED), _item("three"))
    assert plain_text(extract(package, view="markup")) == "1.\tone\n2.\ttwo\n2.\tthree\n"
    assert plain_text(extract(package, view="accepted")) == "1.\tone\n2.\ttwothree\n"
    assert plain_text(extract(package, view="original")) == "1.\tone\n2.\ttwo\n3.\tthree\n"
    items = [p.list_item for p in package.body.paragraphs]
    assert [i.list_string for i in items] == ["1.", "1.", "2."]
    assert [i.sibling_index for i in items] == [0, 0, 1]


def test_a_moved_paragraph_is_counted_where_it_goes() -> None:
    """Its source is as a deleted paragraph; the others have the number they will have once the move is accepted."""

    def moved(way: str, range_id: int) -> str:
        num_pr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
        return (
            f'<w:pPr>{num_pr}<w:rPr><w:{way} w:id="{range_id + 10}" {AUTHOR}/></w:rPr></w:pPr>'
            f'<w:{way}RangeStart w:id="{range_id}" w:name="move1" {AUTHOR}/>'
            f'<w:{way} w:id="{range_id + 20}" {AUTHOR}><w:r><w:t>two</w:t></w:r></w:{way}>'
        )

    def ending(way: str, range_id: int, text: str) -> str:
        return _item(text).replace("<w:r>", f'<w:{way}RangeEnd w:id="{range_id}"/><w:r>')

    package = _package(
        NUMBERED, _item("one"), moved("moveFrom", 1), ending("moveFrom", 1, "three"), moved("moveTo", 2), ending("moveTo", 2, "four")
    )
    assert plain_text(extract(package, view="markup")) == "1.\tone\n2.\t{--two--}\n2.\tthree\n3.\t{++two++}\n4.\tfour\n"
    assert [p.list_item.list_string for p in package.body.paragraphs] == ["1.", "1.", "2.", "3.", "4."]
    assert plain_text(extract(package, view="accepted")) == "1.\tone\n2.\tthree\n3.\ttwo\n4.\tfour\n"


def test_a_deleted_item_has_its_levels_first_number() -> None:
    """Wherever its list stands (Office JS)."""
    package = _package(NUMBERED, _item("gone", mark=DELETED), _item("one"), _item("two"), _item("three"), _item("gone too", mark=DELETED))
    assert [p.list_item.list_string for p in package.body.paragraphs] == ["1.", "1.", "2.", "3.", "1."]


def test_asking_for_an_uncounted_number_counts_nothing() -> None:
    package = _package(NUMBERED, _item("one"), _item("two", mark=DELETED))
    first, second = (p.element.p_pr for p in package.body.paragraphs)
    emulator, state = emulator_of(package), NumberingState()
    assert not is_mark_deleted(first) and is_mark_deleted(second)
    assert emulator.number(first, state).num_string == "1."
    assert emulator.uncounted_number(second).num_string == "1."
    assert emulator.number(second, state).num_string == "2."


# -- Markdown ---------------------------------------------------------------------------------------


def _headings() -> Any:
    return _package(
        NUMBERED,
        '<w:pPr><w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Payment</w:t></w:r>',
        _item("an item"),
    )


def test_a_numbered_heading_has_its_number_in_markdown() -> None:
    """A tab after the label is a space; a list item's marker is its label."""
    package = _headings()
    whole = "# 1. Payment\n\n2. an item\n"
    assert markdown(extract(package), package) == whole
    assert package.to_markdown() == package.body.to_markdown() == whole
    assert package.body.markdown_budget().text == whole
    assert package.body.paragraphs[0].to_markdown() == "# 1. Payment"


def test_every_exporter_can_leave_it_out() -> None:
    package = _headings()
    whole = "# Payment\n\n2. an item\n"
    assert package.to_markdown(list_labels=False) == package.body.to_markdown(list_labels=False) == whole
    assert package.body.markdown_budget(list_labels=False).text == package.markdown_budget(list_labels=False).text == whole
    assert package.body.paragraphs[0].to_markdown(list_labels=False) == "# Payment"
    with package.dry_run() as trial:
        assert trial.to_markdown(list_labels=False) == whole


def _table(values: list[list[str]], numbered: str) -> tuple[Any, Any]:
    """A package of a heading, an item and a table, the table's cells holding `numbered` as text numbered 3 and on."""
    package = _headings()
    table = package.body.insert_table(len(values), len(values[0]), values=values)
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.body.paragraphs:
                if paragraph.text == numbered:
                    paragraph.element.p_pr = wml(f"<w:p {W}>{_item('x')}</w:p>").p_pr
    return package, table


def test_a_numbered_paragraph_in_a_table_has_its_label_in_markdown() -> None:
    """A cell has no list items, so the label is text (REQ-510; CR-052 section 11.3)."""
    package, table = _table([["cell", "plain"], ["cell", "plain"]], "cell")
    assert package.to_markdown().endswith("|3. cell|plain|\n|---|---|\n|4. cell|plain|\n")
    # the table read alone has the document's numbers, not its own
    assert table.to_markdown().rstrip() == "|3. cell|plain|\n|---|---|\n|4. cell|plain|"
    assert table.to_markdown(list_labels=False).rstrip() == "|cell|plain|\n|---|---|\n|cell|plain|"


def test_a_column_word_numbers_keeps_its_numbers() -> None:
    """Cells with a number and no text: the number is all they show."""
    package, _ = _table([["", "first"], ["", "second"]], "")
    assert package.to_markdown().endswith("|3. |first|\n|---|---|\n|4. |second|\n")
    assert package.to_markdown(list_labels=False).endswith("||first|\n|---|---|\n||second|\n")


def test_a_numbered_cell_with_no_text_counts_in_a_header_of_two_rows() -> None:
    """The header rows' cells are joined, and one holding only its number isn't empty (docx4j's case)."""
    package, table = _table([["Part"], [""], ["body"]], "")
    for row in table.rows[:2]:
        row.element.tr_pr = wml(f"<w:tr {W}><w:trPr><w:tblHeader/></w:trPr></w:tr>").tr_pr
    assert table.to_markdown().rstrip() == "|Part / 3. |\n|---|\n|body|"
    assert table.to_markdown(list_labels=False).rstrip() == "|Part|\n|---|\n|body|"


def test_get_text_has_no_labels_in_any_view() -> None:
    """``get_text`` is the text a caller finds and replaces by."""
    package = _package(NUMBERED, _item("one"), _item("two", mark=DELETED))
    for view in ("accepted", "original", "markup"):
        assert "1." not in package.body.get_text(view=view), view
