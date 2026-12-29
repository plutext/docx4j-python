"""A bound content control round a table cell, a row or several cells. CR-049 Phase A, its row and cell part.

The files and what Word 365 did with each (``fixtures/binding-cr049/``) are the save round ``cr049-w0``'s: a control bound to a
node of ``NEWVALUE``, every paragraph in it holding old text and an alignment of its own.
"""

from __future__ import annotations

import io
import logging
from pathlib import Path
from typing import Any

import pytest

from docx4j_py import create_package, load
from docx4j_py.model.content.controls import is_bound_cell_control
from docx4j_py.model.customxml.bindings import runs_for_value
from docx4j_py.w15 import el as w15_el
from docx4j_py.wml import P
from docx4j_py.wml.sdt import W_NS

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures" / "binding-cr049"
WORD = {
    row["shape"]: row
    for row in (
        dict(zip(("shape", "opened", "cells", "paragraphs", "text"), line.split("\t"), strict=True))
        for line in (FIXTURES / "word.tsv").read_text(encoding="utf-8").splitlines()[1:]
    )
}
#: A control round several cells, which goes with the rows.
SEVERAL_CELLS = ("tc-cells", "same-tc-cells")
#: An empty node: the control's placeholder, by CR-019, where Word writes five spaces or keeps what is shown.
EMPTY = ("tc-empty", "tc-empty-plc")
CELLS = [name for name in WORD if "tc-" in name and name not in SEVERAL_CELLS]
ROWS = [name for name in WORD if "tr-" in name]


def _load(name: str) -> tuple[Any, Any]:
    package = load(FIXTURES / f"{name}.docx")
    [control] = [c for c in package.body.content_controls if c.xml_mapping.is_mapped]
    return package, control


def _text(control: Any) -> str:
    """The control's text as ``word.tsv`` writes it: ``/`` for a break, ``|`` between paragraphs."""
    return "|".join(p.text.replace("\v", "/") for p in control.paragraphs)


def test_the_round_is_all_here() -> None:
    assert (len(CELLS), len(ROWS), len(WORD)) == (17, 11, 30)
    assert {WORD[name]["opened"] for name in ROWS + list(SEVERAL_CELLS)} == {"repaired"}


# -- a cell -----------------------------------------------------------------------------------------


@pytest.mark.parametrize("name", CELLS)
def test_a_bound_cell_holds_the_value_in_one_paragraph(name: str) -> None:
    """What Word shows, in the shape it opens silently; before, every one of these stopped the pass."""
    package, control = _load(name)
    kept = len(control.element.sdt_content.content[0].content) - 1
    result = package.custom_xml_parts.apply_bindings()
    assert result.skipped == () and result.bound == 1
    [cell] = control.element.sdt_content.content
    assert [type(item) for item in cell.content] == [P]
    if name not in EMPTY:
        assert _text(control) == ("NEWVALUE" if name == "same-tc-nested" else WORD[name]["text"])
    assert cell.tc_pr.shd.fill == bytes.fromhex("FFFF00")
    notes = [note.code for note in result.applied[0].notes]
    assert notes == (["binding.blocks_removed"] if kept else [])
    assert package.misplaced() == []
    package.save(io.BytesIO(), check=True)


@pytest.mark.parametrize("name", CELLS)
def test_the_paragraph_kept_is_the_first_with_its_own_alignment(name: str) -> None:
    """docx4j's choice (its ``5ea8dc826``); Word's repair keeps the last one's."""
    package, control = _load(name)
    [cell] = control.element.sdt_content.content
    first = next(item for item in cell.content if isinstance(item, P))
    alignment = first.p_pr.jc.val
    package.custom_xml_parts.apply_bindings()
    assert cell.content[0] is first and first.p_pr.jc.val == alignment


def test_the_rest_of_the_table_is_as_it_was() -> None:
    package, control = _load("tc-two")
    package.custom_xml_parts.apply_bindings()
    [table] = package.body.tables
    assert table.values == [["HEADA", "HEADB"], ["NEWVALUE", "RIGHT"], ["LASTA", "LASTB"]]


def test_a_note_says_a_cell_was_cut() -> None:
    package, _ = _load("tc-two")
    [entry] = package.custom_xml_parts.apply_bindings().applied
    assert "held 1 other block besides its first paragraph" in entry.notes[0].message
    assert "Word holds a bound cell control to one paragraph" in entry.notes[0].message
    assert any("held 1 other block" in warning for warning in package.last_change.warnings)


def test_a_cell_is_read_back() -> None:
    package, control = _load("tc-one-rich")
    [paragraph] = control.paragraphs
    paragraph.element.content[:] = runs_for_value("typed", None, False)
    result = package.custom_xml_parts.update_from_content_controls()
    assert result.updated == 1 and control.xml_mapping.resolved_node.text == "typed"


def test_a_cell_shows_its_placeholder() -> None:
    """It raised, as the binding pass did, the paragraph being looked for beside the cell."""
    package, control = _load("tc-one")
    control.show_placeholder()
    assert control.is_showing_placeholder
    assert control.docx4j_text == "Click or tap here to enter text."
    assert package.misplaced() == []


def test_a_cell_control_of_other_kinds_isnt_held_to_one_paragraph() -> None:
    """As at block level: the text kinds alone (CR-014 section 3.1)."""
    assert is_bound_cell_control(_load("tc-one-none")[1])
    assert not is_bound_cell_control(_load("tc-check")[1])
    assert not is_bound_cell_control(_load("tc-cells")[1])
    assert not is_bound_cell_control(_load("tr-single")[1])
    unbound = create_package().body.insert_paragraph("x").insert_content_control("PlainText")
    assert not is_bound_cell_control(unbound)


# -- a row, and several cells -----------------------------------------------------------------------


@pytest.mark.parametrize("name", [*ROWS, *SEVERAL_CELLS])
def test_a_bound_row_is_left_alone_with_a_warning(name: str, caplog: pytest.LogCaptureFixture) -> None:
    """Word repairs every such file, whatever is written into it (Q2)."""
    package, control = _load(name)
    before = package.main_document_part.get_xml()
    with caplog.at_level(logging.WARNING, "docx4j_py.model.customxml.bindings"):
        result = package.custom_xml_parts.apply_bindings()
    code = "bound_cells" if name in SEVERAL_CELLS else "bound_row"
    assert result.applied == () and [entry.code for entry in result.skipped] == [code]
    assert result.skipped[0].address == control.address
    assert package.main_document_part.get_xml() == before
    assert any("damaged" in warning for warning in package.last_change.warnings)
    assert [record.levelname for record in caplog.records] == ["WARNING"]


@pytest.mark.parametrize("name", ["tr-pair", "tr-pair-rich", "tc-cells"])
def test_a_rows_old_text_never_reaches_the_data(name: str) -> None:
    """The reverse pass wrote its cells' joined text into the node, over the value it doesn't show."""
    package, control = _load(name)
    package.custom_xml_parts.apply_bindings()
    result = package.custom_xml_parts.update_from_content_controls()
    assert result.applied == () and result.skipped[0].code in ("bound_row", "bound_cells")
    assert control.xml_mapping.resolved_node.text == "NEWVALUE"


def test_text_written_in_a_bound_row_says_word_wont_show_it() -> None:
    package, control = _load("tr-pair")
    control.paragraphs[0].insert_text("typed", location="Replace")
    assert control.paragraphs[0].text == "typed"
    assert control.xml_mapping.resolved_node.text == "NEWVALUE"
    assert any("damaged" in warning for warning in package.last_change.warnings)


def test_the_pass_goes_on_after_a_row() -> None:
    """One control's shape stopped the others being bound."""
    package, control = _load("tr-pair")
    mapping = control.xml_mapping
    later = package.body.paragraphs[-1].insert_content_control("PlainText")
    later.xml_mapping.set_mapping(mapping.xpath, mapping.prefix_mappings, mapping.resolved_part)
    result = package.custom_xml_parts.apply_bindings()
    assert [entry.code for entry in result.skipped] == ["bound_row"]
    assert len(result.applied) == 1 and later.text == "NEWVALUE"


def test_a_repeating_section_round_a_row_is_still_a_container() -> None:
    package, control = _load("tr-pair")
    control.remove_property("text", W_NS)
    control.put_property(w15_el.repeatingSection())
    result = package.custom_xml_parts.apply_bindings()
    assert [entry.code for entry in result.skipped] == ["container"]
