"""A bound content control round a whole table: one of one cell is bound, one of several left alone. CR-049 sections 7.3, 12 and 13.

The files and what Word 365 did with each (``fixtures/binding-cr049-w2/``) are the save round ``cr049-w2``'s: Word repairs a bound
control holding more than one cell, to one, whatever the others hold, and opens a table of one cell silently. Only
``LoadOptions(repair="word")`` follows that repair (``test_bound_repairs.py``).
"""

from __future__ import annotations

import io
import logging
from pathlib import Path
from typing import Any

import pytest

from docx4j_py import LoadOptions, create_package, load
from docx4j_py.fragments import to_xml
from docx4j_py.model.content.controls import is_bound_cell_control
from docx4j_py.model.content.errors import BindingError, BuilderError
from docx4j_py.model.customxml.bindings import is_container
from docx4j_py.wml import P, Tbl, el
from docx4j_py.wml.builders import p, tbl, tc, tr
from docx4j_py.wml.sdt import W_NS, sdt, sdt_property

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures" / "binding-cr049-w2"
WORD = {
    row["shape"]: row
    for row in (
        dict(zip(("shape", "opened", "cells", "paragraphs", "text"), line.split("\t"), strict=True))
        for line in (FIXTURES / "word.tsv").read_text(encoding="utf-8").splitlines()[1:]
    )
}
#: The cells and blocks that go, and whether they hold text.
CUT = {"tbl-first": 3, "tbl-last": 3, "tbl-first-one": 3, "tbl-merged": 2, "tbl-para": 4}


def _load(name: str) -> tuple[Any, Any]:
    package = load(FIXTURES / f"{name}.docx")
    [control] = package.body.content_controls
    return package, control


def _saved(package: Any) -> Any:
    """The control of the package saved with the check on, and read back."""
    out = io.BytesIO()
    package.save(out, check=True)
    [control] = load(io.BytesIO(out.getvalue())).body.content_controls
    return control


def _is_text(control: Any) -> bool:
    return sdt_property(control.sdt_pr, "text", W_NS) is not None


def test_the_round_is_all_here() -> None:
    assert len(WORD) == 12
    assert {WORD[name]["opened"] for name in CUT} == {"repaired"}
    assert WORD["tbl-one-old"]["opened"] == WORD["unbound-tbl-rich"]["opened"] == "silent"


@pytest.mark.parametrize("name", CUT)
def test_a_bound_table_of_several_cells_is_left_alone_with_a_warning(name: str, caplog: Any) -> None:
    """Section 13: Word's repair deletes the other cells' text, so the pass doesn't."""
    package, control = _load(name)
    before = to_xml(control.element)
    with caplog.at_level(logging.WARNING, logger="docx4j_py.model.customxml.bindings"):
        result = package.custom_xml_parts.apply_bindings()
    assert result.applied == () and [entry.code for entry in result.skipped] == ["bound_cells"]
    assert to_xml(control.element) == before
    assert [record.levelname for record in caplog.records] == ["WARNING"] and "body/1" in caplog.text


@pytest.mark.parametrize("name", CUT)
def test_under_word_a_bound_table_is_cut_to_one_cell_showing_the_value(name: str, caplog: Any) -> None:
    """The node wasn't there at the load, as in a template: the pass follows Word's repair, which the caller asked for."""
    package, control = _load(name)
    package.load_options = LoadOptions(repair="word")
    [table] = [item for item in control.content if isinstance(item, Tbl)]
    row = table.content[0]
    cell = row.content[0]
    kept = to_xml(table.tbl_pr), to_xml(row.tr_pr), to_xml(cell.tc_pr), to_xml(cell.content[0].p_pr)
    with caplog.at_level(logging.WARNING, logger="docx4j_py.model.customxml.repairs"):
        result = package.custom_xml_parts.apply_bindings()
    assert result.skipped == ()
    [entry] = result.applied
    assert entry.value == WORD[name]["text"] == "NEWVALUE"
    [note] = entry.notes
    assert note.code == "binding.cell_text_removed" and f"{CUT[name]} other cells" in note.message
    assert any(note.message in warning for warning in package.last_change.warnings)
    assert [record.levelname for record in caplog.records] == ["WARNING"] and "body/1" in caplog.text
    saved = _saved(package)
    if name == "tbl-para":  # Word leaves the paragraph, and no table
        assert [type(item) for item in control.content] == [P] and saved.text == "NEWVALUE"
    else:  # the first cell stays, in its own look, the table's and the row's
        assert control.content == [table] and table.content == [row] and row.content == [cell]
        assert [type(item) for item in cell.content] == [P]
        assert kept == (to_xml(table.tbl_pr), to_xml(row.tr_pr), to_xml(cell.tc_pr), to_xml(cell.content[0].p_pr))
        assert [c.text for t in saved.tables for r in t.rows for c in r.cells] == ["NEWVALUE"]
    # and again, with nothing left to cut
    [entry] = package.custom_xml_parts.apply_bindings().applied
    assert entry.notes == ()


def test_a_table_of_one_cell_is_bound_with_no_note() -> None:
    package, control = _load("tbl-one-old")
    [entry] = package.custom_xml_parts.apply_bindings().applied
    assert entry.notes == () and package.last_change.warnings == ()
    assert _saved(package).text == "NEWVALUE"
    assert control.type == "PlainText" and not is_container(control)


def test_empty_cells_go_where_the_text_is_the_value_and_nothing_else_does() -> None:
    """Word repairs the file and keeps them (``same-tbl``); cut, the file saved is one it opens (section 15)."""
    for label in ("", "a label"):
        package, control = _load("tbl-first-one")
        control.tables[0].rows[1].cells[1].value = label
        if label:
            control.xml_mapping.resolved_node.text = "NEWVALUEa label"  # as Word compares them, all the cells' text together
        [entry] = package.custom_xml_parts.apply_bindings().skipped
        assert entry.code == "bound_cells" and len(control.tables[0].rows) == 2
        package.load_options = LoadOptions(repair="word")
        result = package.custom_xml_parts.apply_bindings()
        if label:  # Word's repair of the file would delete a label Word itself keeps
            assert [entry.code for entry in result.skipped] == ["bound_cells"] and control.tables[0].rows[1].cells[1].value == label
        else:
            assert result.applied and [len(row.cells) for row in control.tables[0].rows] == [1]


@pytest.mark.parametrize("last", ["table", "paragraph"])
def test_a_table_of_one_cell_and_a_paragraph(last: str) -> None:
    """Left alone, as round several cells; Word's repair keeps the last block (round ``cr049-d``, section 14)."""
    package, control = _load("tbl-one-old")
    control.content.insert(0 if last == "table" else 1, p("OLD2"))
    before = to_xml(control.element)
    node = control.xml_mapping.resolved_node
    for run in (package.custom_xml_parts.apply_bindings, package.custom_xml_parts.update_from_content_controls):
        [entry] = run().skipped
        assert entry.code == "bound_cells" and "a table and a paragraph" in entry.reason
        assert to_xml(control.element) == before and node.text == "NEWVALUE"
    package.load_options = LoadOptions(repair="word")
    [entry] = package.custom_xml_parts.apply_bindings().applied
    assert "1 other cell or block removed, with the text in them" in entry.notes[0].message
    assert [type(item) for item in control.content] == [Tbl if last == "table" else P]
    assert _saved(package).text == "NEWVALUE"


def test_an_empty_node_shows_the_prompt_in_one_cell() -> None:
    package, control = _load("tbl-first")
    package.load_options = LoadOptions(repair="word")
    control.xml_mapping.resolved_node.text = ""
    package.custom_xml_parts.apply_bindings()
    assert control.is_showing_placeholder
    assert [type(item) for item in control.content] == [Tbl] and len(control.paragraphs) == 1
    control.tables[0].rows[0].cells[0].value = "typed"
    assert not control.is_showing_placeholder and len(control.paragraphs) == 1
    assert control.docx4j_text == control.xml_mapping.resolved_node.text == "typed"


def test_a_comment_in_a_cell_that_goes_goes_too() -> None:
    package, control = _load("tbl-first")
    package.load_options = LoadOptions(repair="word")
    control.tables[0].rows[1].cells[1].body.paragraphs[0].get_range("Content").insert_comment("a note")
    assert len(package.body.get_comments()) == 1
    package.custom_xml_parts.apply_bindings()
    assert len(package.body.get_comments()) == 0
    _saved(package)


def test_a_table_holding_other_controls_is_left_alone() -> None:
    """Its items are bound, as a template has them; it is named, since Word repairs the file (section 15)."""
    package, control = _load("tbl-first")
    cell = control.tables[0].rows[0].cells[0].element
    cell.content[:] = [sdt([cell.content[0]], kind="PlainText", tag="inner"), p("")]
    before = to_xml(control.element)
    result = package.custom_xml_parts.apply_bindings()
    assert [entry.code for entry in result.skipped] == ["bound_cells"] and result.applied == ()
    assert to_xml(control.element) == before


@pytest.mark.parametrize("name", CUT)
def test_the_old_text_of_a_bound_table_is_never_put_in_the_data(name: str) -> None:
    package, control = _load(name)
    node = control.xml_mapping.resolved_node
    [entry] = package.custom_xml_parts.update_from_content_controls().skipped
    assert node.text == "NEWVALUE"
    assert entry.code == "bound_cells"
    control.tables[0].rows[0].cells[0].value = "typed"
    assert node.text == "NEWVALUE"
    assert any("damaged" in warning for warning in package.last_change.warnings), "the edit is lost when Word opens it"


EDITS: dict[str, Any] = {
    "the cell's value": lambda c: setattr(c.tables[0].rows[0].cells[0], "value", "typed"),
    "text in the cell": lambda c: c.tables[0].rows[0].cells[0].insert_text("typed", location="Replace"),
    "the paragraph's text": lambda c: setattr(c.paragraphs[0], "text", "typed"),
    "text in the control": lambda c: c.insert_text("typed", location="Replace"),
}


@pytest.mark.parametrize("edit", EDITS)
def test_an_edit_in_a_bound_table_of_one_cell_reaches_the_data(edit: str) -> None:
    """Word opens one silently and shows the node's value, so an edit that changed the cell alone was lost."""
    package, control = _load("tbl-one-old")
    EDITS[edit](control)
    assert control.docx4j_text == control.xml_mapping.resolved_node.text == "typed"
    assert is_bound_cell_control(control) and len(control.paragraphs) == 1
    assert package.custom_xml_parts.update_from_content_controls().applied == ()


def test_a_bound_table_of_one_cell_holds_one_paragraph() -> None:
    _package, control = _load("tbl-one-old")
    before = to_xml(control.element)
    for add in (
        lambda: control.insert_paragraph("x"),
        lambda: control.tables[0].rows[0].cells[0].insert_paragraph("x"),
        lambda: control.paragraphs[0].insert_paragraph("x", location="After"),
    ):
        with pytest.raises(BindingError) as refused:
            add()
        assert refused.value.code == "binding.one_paragraph"
    assert to_xml(control.element) == before


@pytest.mark.parametrize("name", [*CUT, "tbl-one-old"])
def test_describe_names_the_same_kind_read_or_not(name: str) -> None:
    package, control = _load(name)
    for described in (load(FIXTURES / f"{name}.docx"), package):
        [binding] = described.custom_xml_parts.describe().bindings
        assert binding.kind == control.type == "PlainText"
    control.remove_property("text", W_NS)
    out = io.BytesIO()
    package.save(out)
    [binding] = load(io.BytesIO(out.getvalue())).custom_xml_parts.describe().bindings
    assert binding.kind == control.type == ("PlainText" if name == "tbl-one-old" else "RichText")


# -- making one --------------------------------------------------------------------------------------


@pytest.mark.parametrize("name", ["tbl-first", "tbl-para", "tbl-merged"])
def test_deleting_the_mapping_leaves_no_plain_text_control_round_a_table(name: str) -> None:
    """Word repaired ``unbound-tbl``, which is what this left."""
    package, control = _load(name)
    text = control.text
    control.xml_mapping.delete()
    assert not _is_text(control) and control.type == "RichText" and control.text == text
    assert any("plain-text type" in warning for warning in package.last_change.warnings)


def test_deleting_the_mapping_of_a_table_of_one_cell_keeps_the_type() -> None:
    package, control = _load("tbl-one-old")
    control.xml_mapping.delete()
    assert _is_text(control) and package.last_change.warnings == ()


def test_the_builder_makes_no_plain_text_control_round_several_cells() -> None:
    square = tbl([["a", "b"], ["c", "d"]])
    for content in ([square], [p("x"), square], [tc("a"), tc("b")]):
        with pytest.raises(BuilderError) as refused:
            sdt(content, kind="PlainText")
        assert refused.value.code == "sdt.form_mismatch" and "several table cells" in str(refused.value)
        assert sdt(content) is not None
    assert sdt([tbl([["a"]])], kind="PlainText") is not None
    with pytest.raises(BuilderError):
        sdt([tr(["a"])], kind="PlainText")


def test_a_body_with_a_table_takes_no_plain_text_control() -> None:
    package = create_package()
    package.body.insert_paragraph("before")
    package.body.insert_table(2, 2)
    before = to_xml(package.main_document_part.contents)
    with pytest.raises(BuilderError):
        package.body.insert_content_control("PlainText")
    assert to_xml(package.main_document_part.contents) == before
    assert package.body.insert_content_control("RichText").form == "block"


def test_a_mapping_is_set_round_a_table_of_one_cell_alone() -> None:
    for name, takes in (("tbl-first", False), ("tbl-one-old", True)):
        _package, control = _load(name)
        mapping = control.xml_mapping
        xpath, prefixes, part = mapping.xpath, mapping.prefix_mappings, mapping.resolved_part
        mapping.delete()
        if takes:
            assert control.xml_mapping.set_mapping(xpath, prefixes, part)
            continue
        with pytest.raises(BindingError) as refused:
            control.xml_mapping.set_mapping(xpath, prefixes, part)
        assert refused.value.code == "binding.one_paragraph" and not control.xml_mapping.is_mapped


def test_a_date_control_round_a_table_is_left_alone() -> None:
    """As a text control is; Word's repair of it isn't measured (section 15)."""
    package, control = _load("tbl-first")
    control.remove_property("text", W_NS)
    control.put_property(el.date())
    assert [entry.code for entry in package.custom_xml_parts.apply_bindings().skipped] == ["bound_cells"]
