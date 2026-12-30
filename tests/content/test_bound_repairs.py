"""A bound content control round more than one value, under each ``LoadOptions(repair=...)``. CR-049 sections 13 to 15.

Round a row, several cells, a table of several, or a table and a paragraph. What Word 365 did with each file is rounds
``cr049-w0``'s, ``cr049-w2``'s and ``cr049-d``'s (``word.tsv``): it repairs every one, and keeps the value alone unless the
cells' text together is the value already.
"""

from __future__ import annotations

import io
import logging
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest

from docx4j_py import LoadOptions, load
from docx4j_py.child import deep_copy
from docx4j_py.docx import Document
from docx4j_py.fragments import to_xml
from docx4j_py.model.customxml.bindings import every_control_of
from docx4j_py.model.customxml.repairs import BoundControlRepaired
from docx4j_py.model.text import extract, plain_text
from docx4j_py.model.text.bound_values import CORE_PROPERTIES_STORE_ITEM_ID
from docx4j_py.model.text.result import TextWarning
from docx4j_py.openpackaging.exceptions import Docx4JException
from docx4j_py.wml import CTSdtCell, el
from docx4j_py.wml.builders import p
from docx4j_py.wml.sdt import W15_NS, W_NS, sdt_kind_of, sdt_property

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures"
WORD = {
    row["shape"]: row | {"file": FIXTURES / folder / f"{row['shape']}.docx"}
    for folder in ("binding-cr049", "binding-cr049-w2", "binding-cr049-d")
    for row in (
        dict(zip(("shape", "opened", "cells", "paragraphs", "text"), line.split("\t"), strict=True))
        for line in (FIXTURES / folder / "word.tsv").read_text(encoding="utf-8").splitlines()[1:]
    )
}
#: Word cuts these to one cell.
CUT = [
    *("tc-cells", "tr-empty", "tr-pair", "tr-pair-none", "tr-pair-rich", "tr-pair-two", "tr-rows", "tr-single"),
    *("tbl-first", "tbl-first-one", "tbl-last", "tbl-merged", "tbl-para", "tc-cells-first", "tr-first", "tr-rows-first"),
    *("tbl-one-para", "para-tbl-one"),
]
#: And these, a ``w:text`` bound by ``w15:dataBinding``.
W15 = ["w15-row", "w15-cells", "w15-tbl"]
#: And repairs these too, every cell kept: their text together is the value.
KEPT = ["d4j-tr-pair", "same-tc-cells", "same-tr-pair", "same-tr-rows", "tr-empty-plc"]
#: These lose nothing but empty paragraphs, so that the file saved is one Word opens (section 15).
EMPTIED = {"same-tc-cells": 1, "same-tr-pair": 1, "same-tr-rows": 3}
#: A cell holding a second paragraph, or a table: one paragraph of the value (section 15).
IN_A_CELL = {"tc-two": "paragraphs", "tc-two-none": "paragraphs", "tc-two-rich": "paragraphs", "tc-nested": "nested_table"}
#: Read, and left as it is: Word opens one silently; its repair of the other would leave the value's table where it is.
LOOKED_AT = ["same-tc-two", "same-tc-nested"]
#: Nothing to repair.
OTHERS = [
    name for name in WORD if name not in (*CUT, *KEPT, *W15, *IN_A_CELL, *LOOKED_AT) and not name.startswith("unbound-")
]


def _load(name: str, repair: str) -> Any:
    return load(WORD[name]["file"], options=LoadOptions(repair=repair))


def _bytes(package: Any, **options: Any) -> bytes:
    out = io.BytesIO()
    package.save(out, check=True, **options)
    return out.getvalue()


def _read(package: Any) -> tuple[str, list[str], str]:
    result = extract(package)
    return plain_text(result), [w.kind for w in result.warnings], result.metadata["repaired"]


def _document(data: bytes) -> bytes:
    return zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml")


def test_every_shape_is_in_one_list() -> None:
    unbound = {name for name in WORD if name.startswith("unbound-")}
    assert len(WORD) == 47 and {*CUT, *KEPT, *W15, *IN_A_CELL, *LOOKED_AT, *OTHERS, *unbound} == set(WORD)
    assert {WORD[name]["opened"] for name in (*CUT, *KEPT, *W15)} == {"repaired"}


# -- word ---------------------------------------------------------------------------------------------


@pytest.mark.parametrize("name", [*CUT, *W15])
def test_word_mode_keeps_one_cell_holding_the_value(name: str, caplog: Any) -> None:
    with caplog.at_level(logging.WARNING, logger="docx4j_py.model.customxml.repairs"):
        package = _load(name, "word")
    [record] = package.warnings
    assert isinstance(record, BoundControlRepaired) and record.repair == "word" and record.differs
    assert record.cells_removed > 0 or name == "tr-single"
    assert [entry.levelname for entry in caplog.records] == ["WARNING"] and record.message in caplog.text
    [control] = package.body.content_controls
    assert control.address == record.address
    assert "|".join(paragraph.text for paragraph in control.paragraphs) == WORD[name]["text"].strip()
    # everything reads the one document: the text model, the content API, the pass and the save
    out, warned, repaired = _read(package)
    assert "OLD" not in out and "KEEP" not in out
    assert warned == [TextWarning.SDT_BINDING_DIFFERS] and repaired == "word"
    assert package.last_change is None and package.misplaced() == []
    [entry] = package.custom_xml_parts.apply_bindings().applied
    assert entry.notes == () and (_read(package)[0] == out or name == "tr-empty")  # the pass writes a prompt there


@pytest.mark.parametrize("name", [*CUT, *W15])
def test_a_save_in_word_mode_holds_nothing_word_repairs(name: str) -> None:
    """Word's own save leaves the control round the row, and repairs that file again; here it goes to the cell."""
    package = _load(name, "word")
    again = load(io.BytesIO(_bytes(package)))
    [control] = again.body.content_controls
    assert control.form == ("block" if "tbl" in name else "cell")
    table, cells = WORD[name]["cells"] == "1", [cell for t in control.tables for row in t.rows for cell in row.cells]
    assert control.form == "cell" or len(cells) == (1 if table else 0)  # a paragraph or a table, whichever Word keeps
    assert _read(again) == (_read(package)[0], [], "none")
    assert load(io.BytesIO(_bytes(again)), options=LoadOptions(repair="word")).warnings == []


def test_a_rows_columns_are_skipped_and_its_look_kept() -> None:
    """As Word writes the row its repair leaves: ``w:gridAfter`` for the columns the lost cells had."""
    plain, package = _load("tr-pair", "refuse"), _load("tr-pair", "word")
    before = plain.body.tables[0].element.content[1].sdt_content.content[0]
    row = package.body.tables[0].element.content[1]
    [height, skipped] = row.tr_pr.content
    assert to_xml(height) == to_xml(before.tr_pr.content[0]) and skipped.val == 1
    [cell] = row.content
    assert isinstance(cell, CTSdtCell) and cell.parent is row
    [tc] = cell.sdt_content.content
    assert to_xml(tc.tc_pr) == to_xml(before.content[0].tc_pr)
    assert to_xml(tc.content[0].p_pr) == to_xml(before.content[0].content[0].p_pr)
    assert package.body.tables[0].values == [["HEADA", "HEADB"], ["NEWVALUE"], ["LASTA", "LASTB"]]


@pytest.mark.parametrize("name", KEPT)
@pytest.mark.parametrize("repair", ["word", "all"])
def test_cells_whose_text_is_the_value_are_kept(name: str, repair: str) -> None:
    plain, package = _load(name, "refuse"), _load(name, repair)
    [record] = package.warnings
    gone = EMPTIED.get(name, 0) if repair == "word" else 0
    assert not record.differs and record.cells_removed == gone and not record.text_removed
    text, warned, repaired = _read(package)
    assert text.split() == _read(plain)[0].split() or gone  # a row of one cell reads as a list of its headed cells
    assert text.count("NEWVALUE") == _read(plain)[0].count("NEWVALUE") and warned == []
    assert repaired == ("word" if repair == "word" else "own")
    [control] = package.body.content_controls
    assert control.xml_mapping.is_mapped is (repair == "word")
    # looked at again before a fill and a save, and recorded once
    package.custom_xml_parts.apply_bindings()
    _bytes(package)
    assert package.warnings == [record] and _read(package)[0] == text


@pytest.mark.parametrize("name", IN_A_CELL)
@pytest.mark.parametrize("repair", ["word", "all"])
def test_a_cell_of_more_than_one_paragraph(name: str, repair: str) -> None:
    """Several paragraphs are one value's lines, and both modes leave one; a table in the cell ``all`` keeps."""
    plain, package = _load(name, "refuse"), _load(name, repair)
    [record] = package.warnings
    keeps = repair == "all" and name == "tc-nested"
    assert (record.shape, record.repair, record.differs) == (IN_A_CELL[name], "own" if keeps else "word", True)
    [control] = package.body.content_controls
    assert control.xml_mapping.is_mapped is not keeps
    out, warned, repaired = _read(package)
    assert warned == [TextWarning.SDT_BINDING_DIFFERS] and repaired == record.repair
    if keeps:
        assert out == _read(plain)[0] and "OLD1" in out
    else:
        assert "OLD" not in out and [paragraph.text for paragraph in control.paragraphs] == ["NEWVALUE"]
        assert record.cells_removed == 1 and record.text_removed
    assert load(io.BytesIO(_bytes(package)), options=LoadOptions(repair=repair)).warnings == []


def test_a_node_that_comes_later_is_repaired_by_the_pass() -> None:
    """A template loaded with data its bindings don't fit yet."""
    data = WORD["tr-rows"]["file"].read_bytes()
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as zin, zipfile.ZipFile(out, "w") as zout:
        for name in zin.namelist():
            content = zin.read(name)
            zout.writestr(name, content.replace(b"value1", b"other1") if name == "customXml/item1.xml" else content)
    package = load(io.BytesIO(out.getvalue()), options=LoadOptions(repair="word"))
    assert package.warnings == [] and len(package.body.content_controls[0].element.sdt_content.content) == 2
    [part] = [part for part in package.custom_xml_parts.items if part.namespace_uri == "urn:check56"]
    part.set_xml(part.get_xml().replace("other1", "value1"))
    [entry] = package.custom_xml_parts.apply_bindings().applied
    assert entry.value == "NEWVALUE" and "3 other cells" in entry.notes[0].message
    [control] = package.body.content_controls
    assert entry.address == control.address and control.form == "cell" and control.text == "NEWVALUE"


# -- all ----------------------------------------------------------------------------------------------


@pytest.mark.parametrize("name", [*CUT, *W15])
def test_all_mode_drops_the_binding_and_keeps_every_cell(name: str) -> None:
    plain, package = _load(name, "refuse"), _load(name, "all")
    [record] = package.warnings
    assert record.repair == "own" and record.differs and record.cells_removed == 0
    out, warned, repaired = _read(package)
    assert out == _read(plain)[0] and warned == [TextWarning.SDT_BINDING_DIFFERS] and repaired == "own"
    [control] = package.body.content_controls
    assert not control.xml_mapping.is_mapped and sdt_kind_of(control.sdt_pr) == "RichText"
    assert sdt_property(control.sdt_pr, "text", W_NS) is None and control.tag == plain.body.content_controls[0].tag != ""
    assert to_xml(control.element.sdt_content) == to_xml(plain.body.content_controls[0].element.sdt_content)
    # nothing is left to repair, or to warn of
    again = load(io.BytesIO(_bytes(package)), options=LoadOptions(repair="all"))
    assert again.warnings == [] and _read(again) == (out, [], "none")
    assert package.custom_xml_parts.apply_bindings().bound == 0


def test_a_type_that_is_one_value() -> None:
    """A date round several cells: ``word`` gives its value as it is displayed, as Word does round a row (``date-row``)."""
    package = _load("tr-pair", "refuse")
    [control] = package.body.content_controls
    control.remove_property("text", W_NS)
    control.put_property(el.date())
    data = _bytes(package)
    as_word = load(io.BytesIO(data), options=LoadOptions(repair="word"))
    [record], [control] = as_word.warnings, as_word.body.content_controls
    assert record.repair == "word" and record.text_removed and control.xml_mapping.is_mapped
    assert sdt_kind_of(control.sdt_pr) == "DatePicker" and "OLD" not in _read(as_word)[0]
    repaired = load(io.BytesIO(data), options=LoadOptions(repair="all"))
    [control] = repaired.body.content_controls
    assert sdt_kind_of(control.sdt_pr) == "RichText" and not control.xml_mapping.is_mapped


# -- and nothing else -----------------------------------------------------------------------------------


@pytest.mark.parametrize("repair", ["word", "all"])
@pytest.mark.parametrize("name", OTHERS)
def test_nothing_else_is_read_or_changed(name: str, repair: str) -> None:
    package = _load(name, repair)
    assert package.warnings == [] and package.main_document_part._contents is None
    assert _document(_bytes(package)) == _document(WORD[name]["file"].read_bytes())


@pytest.mark.parametrize("name", LOOKED_AT)
def test_one_word_keeps_as_it_is(name: str) -> None:
    plain, package = _load(name, "refuse"), _load(name, "word")
    assert [record.is_left for record in package.warnings] == ([] if name == "same-tc-two" else [True])
    controls = plain.body.content_controls[0], package.body.content_controls[0]
    assert to_xml(controls[0].element) == to_xml(controls[1].element) and _read(plain)[:2] == _read(package)[:2]


def test_a_rich_text_w15_binding_with_no_node_is_left() -> None:
    """Nothing says its node holds plain text; one that does is repaired in both modes (section 15.7, ``test_linked_places.py``)."""
    for repair in ("word", "all"):
        package = _load("w15-tbl", "refuse")
        [control] = package.body.content_controls
        control.remove_property("text", W_NS)
        bytes_of_plain = _bytes(package)
        assert load(io.BytesIO(bytes_of_plain), options=LoadOptions(repair=repair)).warnings != []
        sdt_property(control.sdt_pr, "dataBinding", W15_NS).xpath = "/nowhere"
        repaired = load(io.BytesIO(_bytes(package)), options=LoadOptions(repair=repair))
        assert repaired.warnings == [] and repaired.body.content_controls[0].xml_mapping.is_mapped


def test_a_w15_cells_other_blocks_go() -> None:
    """Word shows the value alone; the pass takes a ``w:dataBinding``'s other paragraphs, and the cut takes these."""
    package = _load("w15-cells", "refuse")
    [control] = package.body.content_controls
    control.content[0].content.append(p("MORE"))
    repaired = load(io.BytesIO(_bytes(package)), options=LoadOptions(repair="word"))
    [control] = repaired.body.content_controls
    assert [paragraph.text for paragraph in control.paragraphs] == ["NEWVALUE"] and "MORE" not in _read(repaired)[0]


@pytest.mark.parametrize("name", [*CUT, *KEPT, *W15])
def test_the_default_leaves_every_one_alone(name: str) -> None:
    """Read as stored, flagged where that isn't the value; neither pass touches it (sections 13 and 14)."""
    package = _load(name, "refuse")
    before = _read(package)
    assert before[1] == ([] if name in KEPT else [TextWarning.SDT_BINDING_DIFFERS])
    assert name in KEPT or ("OLD" in before[0] or "KEEP" in before[0])
    [control] = package.body.content_controls
    xml = to_xml(control.element)
    for run in (package.custom_xml_parts.apply_bindings, package.custom_xml_parts.update_from_content_controls):
        [entry] = run().skipped
        assert entry.code in ("bound_row", "bound_cells") and to_xml(control.element) == xml
    assert _read(package) == before


@pytest.mark.parametrize("name", [*CUT, *KEPT, *W15])
def test_the_default_repairs_nothing(name: str) -> None:
    package = _load(name, "refuse")
    assert package.warnings == [] and package.main_document_part._contents is None
    assert _document(_bytes(package)) == _document(WORD[name]["file"].read_bytes())


def _square() -> Any:
    [control] = _load("tbl-first", "refuse").body.content_controls
    return control.element


@pytest.mark.parametrize("repair", ["word", "all"])
def test_a_control_in_a_header(repair: str) -> None:
    document = Document(WORD["tbl-first"]["file"])
    document.sections[0].header.is_linked_to_previous = False
    package = document.package
    [header] = package.header_parts()
    header.contents.content[:] = [deep_copy(_square()), p("")]
    repaired = load(io.BytesIO(_bytes(package)), options=LoadOptions(repair=repair))
    assert [record.part_name for record in repaired.warnings] == ["/word/document.xml", str(header.part_name)]
    [header] = repaired.header_parts()
    assert ("KEEP" in to_xml(header.contents)) is (repair == "all")


@pytest.mark.parametrize("repair", ["word", "all"])
def test_a_control_in_a_text_box_and_its_fallback(repair: str) -> None:
    """Each branch of a kept ``mc:AlternateContent``, as the pass binds each (CR-049 section 11)."""
    package = load(FIXTURES / "binding-cr049-w1" / "box-pair.docx")
    for control, _place in every_control_of(package):
        control.element.sdt_content.content[:] = [deep_copy(_square().sdt_content.content[0])]
    data = _bytes(package)
    assert _document(data).count(b"KEEP4") == 2
    repaired = load(io.BytesIO(data), options=LoadOptions(repair=repair))
    assert [(record.address, record.cells_removed) for record in repaired.warnings] == [(None, 3 if repair == "word" else 0)] * 2
    saved = _document(_bytes(repaired))
    assert saved.count(b"KEEP4") == (0 if repair == "word" else 2) and saved.count(b"w:dataBinding") == (2 if repair == "word" else 0)


def test_a_part_that_cant_be_read_is_refused_where_it_is_read() -> None:
    out = io.BytesIO()
    with zipfile.ZipFile(WORD["tr-pair"]["file"]) as zin, zipfile.ZipFile(out, "w") as zout:
        for name in zin.namelist():
            content = zin.read(name)
            zout.writestr(name, content.replace(b"</w:body>", b"") if name == "word/document.xml" else content)
    package = load(io.BytesIO(out.getvalue()), options=LoadOptions(repair="word"))
    assert package.warnings == []
    with pytest.raises(Exception, match=r"/word/document\.xml"):
        _ = package.main_document_part.contents


@pytest.mark.parametrize("name", ["tr-pair", "tr-rows", "tc-cells", "tbl-first"])
def test_a_document_property_is_a_value_too(name: str) -> None:
    """Word shows the title in such a control; the binding pass writes only custom XML."""
    document = Document(io.BytesIO(_rebound(name, "/*/*[local-name()='title']", "bound")))
    document.core_properties.title = "The title"
    package = document.package
    package.body.content_controls[0].xml_mapping.data_binding.store_item_id = CORE_PROPERTIES_STORE_ITEM_ID
    data = _bytes(package)
    assert "The title" not in _read(load(io.BytesIO(data)))[0]
    repaired = load(io.BytesIO(data), options=LoadOptions(repair="word"))
    [record] = repaired.warnings
    [control] = repaired.body.content_controls
    assert record.differs and record.cells_removed and control.text == "The title"
    before = _read(repaired)
    assert "OLD" not in before[0] and "KEEP" not in before[0] and before[2] == "word"
    repaired.custom_xml_parts.apply_bindings()
    assert _read(repaired) == before


def _rebound(name: str, xpath: str, tag: str) -> bytes:
    """A round's file with its control's XPath and tag changed."""
    out = io.BytesIO()
    with zipfile.ZipFile(WORD[name]["file"]) as zin, zipfile.ZipFile(out, "w") as zout:
        for part in zin.namelist():
            content = zin.read(part)
            if part == "word/document.xml":
                content, bindings = re.subn(rb"/ns0:check56\[1\]/ns0:value1\[1\]", xpath.encode(), content)
                content, tags = re.subn(rb'w:tag w:val="[^"]*"', f'w:tag w:val="{tag}"'.encode(), content)
                assert bindings == tags == 1
            zout.writestr(part, content)
    return out.getvalue()


@pytest.mark.parametrize("repair", ["refuse", "word", "all"])
@pytest.mark.parametrize("xpath", ["position()=last()", "position()&lt;last()-1"])
@pytest.mark.parametrize("name", ["tr-pair", "tr-pair-none", "tr-rows", "tc-cells", "tbl-first"])
def test_an_opendope_position_condition_is_never_touched(name: str, xpath: str, repair: str) -> None:
    """Its binding is a condition on a repeated item's position, which a later OpenDoPE run needs, and it wraps rows by design."""
    data = _rebound(name, xpath, "od:RptPosCon=R1")
    package = load(io.BytesIO(data), options=LoadOptions(repair=repair))
    assert package.warnings == []
    out, warned, repaired = _read(package)
    assert out == _read(_load(name, "refuse"))[0] and warned == [] and repaired == "none"
    assert _document(_bytes(package)) == _document(data)


@pytest.mark.parametrize("xpath", ["position()=last()", "local-name(/*)", "/a[", "no-such-function()"])
def test_an_xpath_that_gives_no_node_never_fails_the_load(xpath: str) -> None:
    package = load(io.BytesIO(_rebound("tr-pair", xpath, "bound")), options=LoadOptions(repair="word"))
    assert package.warnings == [] and package.body.tables[0].values[1] == ["OLD1", "OLD2"]


@pytest.mark.parametrize("repair", ["refuse", "word", "all"])
@pytest.mark.parametrize("name", ["tc-one", "tc-one-none", "tc-runs", "tr-pair", "tr-rows", "tc-cells", "tbl-first", "tbl-one-para"])
@pytest.mark.parametrize(
    ("xpath", "tag", "code"),
    [
        ("position()=last()", "od:RptPosCon=R1", "position_condition"),
        ("position()&lt;last()-1", "od:RptPosCon=R1", "position_condition"),
        ("/ns0:check56[1]/ns0:value1[1]", "od:RptPosCon=R1", "position_condition"),
        ("position()=last()", "bound", "bad_xpath"),
        ("/a[", "bound", "bad_xpath"),
        ("/nosuch:a", "bound", "bad_xpath"),
    ],
)
def test_one_binding_that_cant_be_read_doesnt_stop_the_others(name: str, xpath: str, tag: str, code: str, repair: str) -> None:
    """Section 14: both passes raised for the whole document, in 0.2.0 too."""
    package = load(io.BytesIO(_rebound(name, xpath, tag)), options=LoadOptions(repair=repair))
    if not package.body.content_controls[0].xml_mapping.is_mapped:
        assert repair == "all" and code == "bad_xpath"
        return  # its own repair dropped the binding
    beside = package.body.insert_paragraph("old").insert_content_control("PlainText")
    beside.xml_mapping.set_mapping("/ns0:check56[1]/ns0:value1[1]", 'xmlns:ns0="urn:check56"')
    [control, other] = package.body.content_controls
    before, node = to_xml(control.element), other.xml_mapping.resolved_node
    result = package.custom_xml_parts.apply_bindings()
    [entry] = result.skipped
    assert (entry.code, result.updated) == (code, 1) and entry.reason and other.text == "NEWVALUE"
    assert bool(package.last_change.warnings) is (code == "bad_xpath"), "a condition is what its author meant"
    other.insert_text("typed", location="Replace")
    node.text = "again"
    [entry] = package.custom_xml_parts.update_from_content_controls().skipped
    assert entry.code == code and node.text == "typed" and to_xml(control.element) == before
    assert package.custom_xml_parts.fill({xpath.replace("&lt;", "<"): "x"}).bindings.updated == 1


def test_a_strict_load_is_as_lazy_as_before() -> None:
    """A part strict refuses is refused where it is read, as without the option."""
    out = io.BytesIO()
    with zipfile.ZipFile(WORD["tr-pair"]["file"]) as zin, zipfile.ZipFile(out, "w") as zout:
        for name in zin.namelist():
            content = zin.read(name)
            zout.writestr(name, content.replace(b"</w:body>", b"<w:nosuch/></w:body>") if name == "word/document.xml" else content)
    for repair in ("refuse", "word", "all"):
        package = load(io.BytesIO(out.getvalue()), options=LoadOptions(repair=repair, strict=True))
        assert package.warnings == []
        with pytest.raises(Docx4JException, match="nosuch"):
            _ = package.main_document_part.contents


def test_a_row_of_one_cell_loses_nothing() -> None:
    [record] = _load("tr-single", "word").warnings
    assert record.differs and record.cells_removed == 0 and "the value put in its one cell, as Word does" in record.message
    package = _load("tr-single", "refuse")
    package.load_options = LoadOptions(repair="word")
    [entry] = package.custom_xml_parts.apply_bindings().applied
    assert [note.code for note in entry.notes] == ["binding.moved_to_cell"] and entry.value == "NEWVALUE"


def test_the_record_is_json_ready() -> None:
    [record] = _load("tbl-last", "word").warnings
    assert record.to_dict() == {
        "code": "binding.repaired",
        "part_name": "/word/document.xml",
        "address": "body/1",
        "xpath": "/ns0:check56[1]/ns0:value1[1]",
        "repair": "word",
        "differs": True,
        "cells_removed": 3,
        "text_removed": True,
        "shape": "table",
        "breaks_signature": False,
        "message": record.message,
    }
    assert "3 other cells or blocks removed, with the text in them, as Word does" in str(record) and "element" not in repr(record)
