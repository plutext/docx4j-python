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
from docx4j_py.fragments import to_xml
from docx4j_py.model.content.controls import is_bound_cell_control
from docx4j_py.model.content.errors import BindingError, BuilderError
from docx4j_py.model.customxml.bindings import runs_for_value
from docx4j_py.w15 import el as w15_el
from docx4j_py.wml import P
from docx4j_py.wml.builders import p, tc, tr
from docx4j_py.wml.sdt import W_NS, sdt, sdt_property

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
CELLS = [name for name in WORD if "tc-" in name and name not in SEVERAL_CELLS and "nested" not in name]
#: A cell that holds a table is left alone since section 15 (test_linked_places.py)
ROWS = [name for name in WORD if "tr-" in name]


def _load(name: str) -> tuple[Any, Any]:
    package = load(FIXTURES / f"{name}.docx")
    [control] = [c for c in package.body.content_controls if c.xml_mapping.is_mapped]
    return package, control


def _text(control: Any) -> str:
    """The control's text as ``word.tsv`` writes it: ``/`` for a break, ``|`` between paragraphs."""
    return "|".join(p.text.replace("\v", "/") for p in control.paragraphs)


def test_the_round_is_all_here() -> None:
    assert (len(CELLS), len(ROWS), len(WORD)) == (15, 11, 30)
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
        assert _text(control) == (WORD[name]["text"])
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


# -- the editing calls, as at block level ------------------------------------------------------------

P_XML = f'<w:p xmlns:w="{W_NS}"><w:r><w:t>x</w:t></w:r></w:p>'
T_XML = (
    f'<w:tbl xmlns:w="{W_NS}"><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>'
)
#: Each edit of a body holding one paragraph, a cell's or a block control's.
EDITS: dict[str, Any] = {
    "insert_paragraph": lambda body: body.insert_paragraph("x"),
    "insert_paragraph start": lambda body: body.insert_paragraph("x", location="Start"),
    "insert_table": lambda body: body.insert_table(1, 1),
    "insert_xml paragraph": lambda body: body.insert_xml(P_XML),
    "insert_xml table": lambda body: body.insert_xml(T_XML),
    "insert_markdown": lambda body: body.insert_markdown("one\n\ntwo"),
    "beside the paragraph": lambda body: body.paragraphs[0].insert_paragraph("x", location="After"),
    "xml beside the paragraph": lambda body: body.paragraphs[0].insert_xml(P_XML, location="After"),
    "insert_content_control": lambda body: body.paragraphs[0].insert_content_control("PlainText"),
    "text": lambda body: body.insert_text("x", location="End"),
    "text of two lines": lambda body: body.insert_text("x\ny", location="End"),
    "text in its place": lambda body: body.insert_text("x", location="Replace"),
    "two lines in its place": lambda body: body.insert_text("x\ny", location="Replace"),
    "the paragraph's text": lambda body: setattr(body.paragraphs[0], "text", "x\ny"),
    "the paragraph's range": lambda body: body.paragraphs[0].get_range("Content").insert_text("x\ny", location="Replace"),
    "two lines in the paragraph": lambda body: body.paragraphs[0].insert_text("x\ny", location="End"),
}
REFUSED = [name for name in EDITS if "insert" in name or "beside" in name]


def _edited(name: str, edit: str, tracked: bool) -> tuple[str, str, int, str]:
    package, control = _load(name)
    if tracked:
        package.change_tracking_mode = "TrackAll"
    body = package.body.tables[0].rows[1].cells[0].body if name.startswith("tc-") else control.body()
    node = control.xml_mapping.resolved_node
    try:
        EDITS[edit](body)
    except BindingError as error:
        return error.code, control.docx4j_text, len(control.paragraphs), node.text
    return "", control.docx4j_text, len(control.paragraphs), node.text


@pytest.mark.parametrize("tracked", [False, True])
@pytest.mark.parametrize("edit", EDITS)
def test_an_edit_in_a_bound_cell_does_what_it_does_in_a_bound_block_control(edit: str, tracked: bool) -> None:
    cell = _edited("tc-one", edit, tracked)
    assert cell == _edited("block-one", edit, tracked)
    code, text, paragraphs, node = cell
    assert paragraphs == 1, "Word repairs a file with a second one there"
    if edit in REFUSED:
        assert (code, text, node) == ("binding.one_paragraph", "OLD1", "NEWVALUE"), "refused before anything changed"
    else:
        assert code == "" and node == text != "OLD1", "Word shows the node's text, so it has the edit"


def test_a_cells_value_reaches_the_data() -> None:
    """``value`` and ``values`` changed the text alone, which Word replaces with the node's when it opens the file."""
    package, control = _load("tc-two")
    [table] = package.body.tables
    table.rows[1].cells[0].value = "typed"
    assert control.xml_mapping.resolved_node.text == control.docx4j_text == "typed"
    table.values = [["a", "b"], ["c", "d"], ["e", "f"]]
    assert table.values == [["a", "b"], ["c", "d"], ["e", "f"]]
    assert control.xml_mapping.resolved_node.text == "c" and len(control.paragraphs) == 1


def test_a_replace_across_two_paragraphs_writes_its_text_to_the_data() -> None:
    """The node had a line feed alone, written between the two cuts; in a bound block control too, in 0.2.0."""
    package, control = _load("tc-two")
    first, last = control.paragraphs
    first.get_range("Content").expand_to(last.get_range("Content")).insert_text("typed", location="Replace")
    assert control.docx4j_text == control.xml_mapping.resolved_node.text == "typed"
    package, control = _load("tc-two")
    first, last = control.paragraphs
    first.get_range("Content").expand_to(last.get_range("Content")).delete()
    assert control.docx4j_text == control.xml_mapping.resolved_node.text == ""


@pytest.mark.parametrize("kind", ["none", "rich"])
def test_a_bound_cell_control_is_plain_text(kind: str) -> None:
    """Word's save gives one ``w:text``, untyped or ``w:richText``; ``describe`` says the same, the part read or not."""
    package, control = _load(f"tc-one-{kind}")
    unread = load(FIXTURES / f"tc-one-{kind}.docx").custom_xml_parts.describe()
    assert control.type == "PlainText" and not control.is_multi_line
    for described in (unread, package.custom_xml_parts.describe()):
        assert [binding["kind"] for binding in described.to_dict()["bindings"]] == ["PlainText"]
    assert _load("tr-pair-none")[1].type == "RichText", "a row's isn't read as any one value"


def test_a_cell_of_two_paragraphs_takes_no_mapping() -> None:
    package, control = _load("tc-two")
    mapping = control.xml_mapping
    xpath, prefixes, part = mapping.xpath, mapping.prefix_mappings, mapping.resolved_part
    mapping.delete()
    with pytest.raises(BindingError) as refused:
        control.xml_mapping.set_mapping(xpath, prefixes, part)
    assert refused.value.code == "binding.one_paragraph" and not control.xml_mapping.is_mapped
    control.paragraphs[1].delete()
    control.xml_mapping.set_mapping(xpath, prefixes, part)
    assert control.xml_mapping.is_mapped


def test_an_unbound_cell_control_takes_paragraphs_as_before() -> None:
    package, control = _load("tc-one")
    control.xml_mapping.delete()
    cell = package.body.tables[0].rows[1].cells[0]
    cell.insert_paragraph("x")
    cell.insert_text("y\nz")
    assert len(control.paragraphs) == 3


PROMPTED: dict[str, Any] = {
    "Replace": lambda cell: cell.body.paragraphs[0].insert_text("typed", location="Replace"),
    "End": lambda cell: cell.body.paragraphs[0].insert_text("typed", location="End"),
    "text": lambda cell: setattr(cell.body.paragraphs[0], "text", "typed"),
    "splice": lambda cell: cell.body.paragraphs[0].splice(0, 0, "typed"),
    "value": lambda cell: setattr(cell, "value", "typed"),
    "body": lambda cell: cell.insert_text("typed", location="Replace"),
}


@pytest.mark.parametrize("tracked", [False, True])
@pytest.mark.parametrize("route", PROMPTED)
def test_text_in_a_bound_cell_replaces_its_prompt(route: str, tracked: bool) -> None:
    """The flag stayed on and the node empty, so Word showed the prompt again and the text was lost."""
    package, control = _load("tc-empty-plc")
    if tracked:
        package.change_tracking_mode = "TrackAll"
    PROMPTED[route](package.body.tables[0].rows[1].cells[0])
    assert not control.is_showing_placeholder
    assert control.docx4j_text == control.xml_mapping.resolved_node.text == "typed"
    assert len(control.paragraphs) == 1 and package.misplaced() == []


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


# -- making one: CR-049 section 10, "Open", closed ---------------------------------------------------


def _is_text(control: Any) -> bool:
    return sdt_property(control.sdt_pr, "text", W_NS) is not None


@pytest.mark.parametrize(("name", "code"), [("tr-pair", "binding.bound_row"), ("tc-cells", "binding.bound_cells")])
@pytest.mark.parametrize("by_node", [False, True])
def test_a_control_round_a_row_or_several_cells_takes_no_mapping(name: str, code: str, by_node: bool) -> None:
    """Word repairs the file, whatever the row holds, so nothing is written."""
    package, control = _load(name)
    mapping = control.xml_mapping
    xpath, prefixes, part, node = mapping.xpath, mapping.prefix_mappings, mapping.resolved_part, mapping.resolved_node
    mapping.delete()
    before = to_xml(control.element)
    with pytest.raises(BindingError) as refused:
        if by_node:
            control.xml_mapping.set_mapping_by_node(node)
        else:
            control.xml_mapping.set_mapping(xpath, prefixes, part)
    assert refused.value.code == code and "in each cell" in str(refused.value)
    assert to_xml(control.element) == before and not control.xml_mapping.is_mapped


def test_a_bound_row_is_not_bound_to_another_node() -> None:
    """A mapping there already is refused a new XPath too, and kept as it was."""
    _package, control = _load("tr-pair")
    before = to_xml(control.element)
    with pytest.raises(BindingError):
        control.xml_mapping.set_mapping(control.xml_mapping.xpath, control.xml_mapping.prefix_mappings)
    assert to_xml(control.element) == before


def test_a_cell_in_that_row_takes_the_mapping() -> None:
    """What the refusal's hint says to do."""
    package, control = _load("tr-pair")
    mapping = control.xml_mapping
    xpath, prefixes, part = mapping.xpath, mapping.prefix_mappings, mapping.resolved_part
    mapping.delete()
    content = control.element.sdt_content.content[0].content
    content[0] = sdt([content[0]], kind="PlainText", tag="cell")
    [cell] = [c for c in package.body.content_controls if c.tag == "cell"]
    assert cell.xml_mapping.set_mapping(xpath, prefixes, part)
    result = package.custom_xml_parts.apply_bindings()
    assert [entry.tag for entry in result.applied] == ["cell"] and result.skipped == ()
    assert _text(cell) == "NEWVALUE"
    package.save(io.BytesIO(), check=True)


@pytest.mark.parametrize("name", ["tr-pair", "tc-cells"])
def test_deleting_the_mapping_leaves_no_plain_text_control_there(name: str) -> None:
    """Word repaired ``unbound-row`` (round ``cr049-w1``), which is what this left: ``w:text`` round a row, unbound."""
    package, control = _load(name)
    text = _text(control)
    assert _is_text(control)
    control.xml_mapping.delete()
    assert not control.xml_mapping.is_mapped and not _is_text(control)
    assert control.type == "RichText" and _text(control) == text and control.tag == "bound"
    assert any("plain-text type" in warning for warning in package.last_change.warnings)


def test_deleting_a_cells_mapping_keeps_its_type() -> None:
    package, control = _load("tc-one")
    control.xml_mapping.delete()
    assert _is_text(control) and control.type == "PlainText" and package.last_change.warnings == ()


def test_the_builder_makes_no_plain_text_control_round_a_row() -> None:
    row = tr([tc([p("a")]), tc([p("b")])])
    for options in ({}, {"form": "row"}):
        with pytest.raises(BuilderError) as refused:
            sdt([row], kind="PlainText", **options)
        assert refused.value.code == "sdt.form_mismatch"
    assert sdt([row]).sdt_content.content == [row]
    assert sdt([tc([p("a")])], kind="PlainText") is not None


def test_a_repeating_section_round_rows_is_still_bound() -> None:
    package = create_package()
    part = package.custom_xml_parts.add("<d><i/><i/></d>")
    package.body.insert_table(1, 2)
    rows = package.body.tables[0].element.content
    rows[0] = sdt([sdt([rows[0]], kind="RepeatingSectionItem")], kind="RepeatingSection", form="row", tag="repeat")
    [control] = [c for c in package.body.content_controls if c.tag == "repeat"]
    assert control.form == "row"
    assert control.xml_mapping.set_mapping("/d/i", "", part)
