"""A bound content control in a branch of a kept ``mc:AlternateContent``, or in a text box. CR-049 Phase A, Q3 and Q4.

The files and what Word 365 did with each (``fixtures/binding-cr049-w1/``) are the save round ``cr049-w1``'s: Word shows the
node's value in each, and writes it in both branches of a text box's pair.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest

from docx4j_py import LoadOptions, load
from docx4j_py.child import deep_copy
from docx4j_py.docx import Document
from docx4j_py.fragments import to_xml
from docx4j_py.model.content.errors import AddressError
from docx4j_py.model.customxml.bindings import (
    bound_bodies,
    controls_of,
    every_control_of,
)

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures" / "binding-cr049-w1"
SAMPLES = Path(__file__).resolve().parents[2] / "samples"
WORD = {
    row[0]: tuple(row[1:])
    for row in (line.split("\t") for line in (FIXTURES / "word.tsv").read_text(encoding="utf-8").splitlines()[1:])
}
#: Where each file's controls stand: the note's code, None for one with an address.
PLACES: dict[str, tuple[str | None, ...]] = {
    "mc-block": (None, "binding.other_branch"),
    "mc-cell": (None, "binding.other_branch"),
    "mc-run": ("binding.in_branch", "binding.other_branch"),
    "box-pair": ("binding.in_text_box", "binding.other_branch"),
    "box-pair-run": ("binding.in_text_box", "binding.other_branch"),
    "box-pair-two": ("binding.in_text_box", "binding.other_branch"),
    "box-dml": ("binding.in_text_box",),
    "box-vml": ("binding.in_text_box",),
}
_CHECKBOX = (
    '<w14:checkbox xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w14:checked w14:val="0"/>'
    '<w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/>'
    "</w14:checkbox>"
)
_DATE = (
    '<w:date><w:dateFormat w:val="d MMMM yyyy"/><w:lid w:val="en-US"/><w:storeMappedDataAs w:val="date"/>'
    '<w:calendar w:val="gregorian"/></w:date>'
)
#: Each kind's ``w:sdtPr`` child, its node's value and the text the control then shows.
KINDS = {
    "text": ("<w:text/>", "NEWVALUE", "NEWVALUE"),
    "an empty text": ("<w:text/>", "", "Click or tap here to enter text."),
    "a check box": (_CHECKBOX, "true", "\u2612"),
    "a date": (_DATE, "2026-12-29", "29 December 2026"),
    "a list": ('<w:dropDownList><w:listItem w:displayText="Shown" w:value="v1"/></w:dropDownList>', "v1", "Shown"),
}


def _bytes(name: str, kind: str = "text") -> bytes:
    element, value, _shown = KINDS[kind]
    out = io.BytesIO()
    with zipfile.ZipFile(FIXTURES / f"{name}.docx") as source, zipfile.ZipFile(out, "w") as target:
        for info in source.infolist():
            data = source.read(info)
            if info.filename == "word/document.xml":
                data = data.replace(b"<w:text/>", element.encode())
            elif info.filename.startswith("customXml/"):
                data = data.replace(b"NEWVALUE", value.encode())
            target.writestr(info.filename, data)
    return out.getvalue()


def _document_xml(package: Any) -> str:
    out = io.BytesIO()
    package.save(out, check=True)
    with zipfile.ZipFile(out) as saved:
        return saved.read("word/document.xml").decode()


def _shown_in(xml: str) -> list[str]:
    """The text of each control in a part, in document order."""
    return [
        "".join(re.findall(r"<w:t(?: [^>]*)?>([^<]*)</w:t>", control))
        for control in re.findall(r"<w:sdtContent>.*?</w:sdtContent>", xml, re.DOTALL)
    ]


def test_the_round_is_all_here() -> None:
    assert set(WORD) == set(PLACES)
    assert [name for name in WORD if WORD[name][0] == "repaired"] == ["box-pair-two"]


@pytest.mark.parametrize("name", PLACES)
def test_every_control_shows_the_value(name: str) -> None:
    package = load(FIXTURES / f"{name}.docx")
    result = package.custom_xml_parts.apply_bindings()
    assert result.skipped == () and result.bound == len(PLACES[name])
    xml = _document_xml(package)
    assert "OLD" not in xml
    shown = _shown_in(xml)
    assert shown == ["NEWVALUE"] * len(PLACES[name])
    # Word's save keeps its own branch alone round a block, a cell or a run, and gives a DrawingML box a VML copy
    assert set(shown) == set(WORD[name][1].split("|"))
    assert package.misplaced() == []


@pytest.mark.parametrize("name", PLACES)
def test_an_entry_says_where_its_control_stands(name: str) -> None:
    """One the content API gives no address has None and a note; standing there is no warning."""
    package = load(FIXTURES / f"{name}.docx")
    result = package.custom_xml_parts.apply_bindings()
    places = [next((n.code for n in e.notes if n.code != "binding.blocks_removed"), None) for e in result.applied]
    assert tuple(places) == PLACES[name]
    assert [entry.address is None for entry in result.applied] == [place is not None for place in places]
    report = package.last_change
    assert report.parts_touched == ("/word/document.xml",)
    assert len(report.warnings) == (1 if name == "box-pair-two" else 0)


@pytest.mark.parametrize("kind", KINDS)
@pytest.mark.parametrize("name", [name for name in PLACES if name != "box-pair-two"])
def test_every_kind_is_written_in_every_place(name: str, kind: str) -> None:
    """In a block's or a cell's branch, all but text with a value raised ``address.read_only``, which stopped the pass."""
    package = load(io.BytesIO(_bytes(name, kind)))
    result = package.custom_xml_parts.apply_bindings()
    assert result.skipped == () and result.bound == len(PLACES[name])
    assert _shown_in(_document_xml(package)) == [KINDS[kind][2]] * len(PLACES[name])


def test_an_edit_in_a_branch_is_still_refused() -> None:
    package = load(FIXTURES / "mc-block.docx")
    package.custom_xml_parts.apply_bindings()
    [control] = package.body.content_controls
    with pytest.raises(AddressError) as refused:
        control.insert_text("x", location="Replace")
    assert refused.value.code == "address.read_only"


@pytest.mark.parametrize("name", PLACES)
def test_the_data_is_read_back_from_words_branch_alone(name: str) -> None:
    """The reverse pass is as it was: one value for the node, from the branch Word reads, and none from a text box."""
    package = load(FIXTURES / f"{name}.docx")
    result = package.custom_xml_parts.update_from_content_controls()
    assert [entry.value for entry in result.applied] == ["OLDC"] * PLACES[name].count(None)


@pytest.mark.parametrize("name", PLACES)
def test_describe_and_fill_find_the_binding_whether_or_not_the_part_was_read(name: str) -> None:
    """Once the document had been read, ``fill`` skipped a text box's binding: "no binding has this XPath, tag or title"."""
    unread, read = (load(FIXTURES / f"{name}.docx") for _ in range(2))
    assert read.body.content
    for package in (unread, read):
        assert len(package.custom_xml_parts.describe().bindings) == len(PLACES[name])
        filled = package.custom_xml_parts.fill({"bound": "typed"})
        assert len(filled.applied) == 1 and filled.skipped == ()
        assert _shown_in(_document_xml(package)) == ["typed"] * len(PLACES[name])
        assert "/word/document.xml" in package.last_change.parts_touched


def test_a_text_box_in_a_header() -> None:
    document = Document(FIXTURES / "box-pair.docx")
    package = document.package
    blocks = package.main_document_part.contents.body.content
    [boxed] = [block for block in blocks if "txbxContent" in to_xml(block)]
    document.sections[0].header.is_linked_to_previous = False
    [header] = package.header_parts()
    header.contents.content.append(deep_copy(boxed))
    blocks.remove(boxed)
    result = package.custom_xml_parts.apply_bindings()
    assert [entry.address for entry in result.applied] == [None, None]
    assert package.last_change.parts_touched == (str(header.part_name),)
    assert "OLD" not in to_xml(header.contents)


def test_a_dry_run_writes_the_trials_text_box_alone() -> None:
    package = load(FIXTURES / "box-pair.docx")
    before = _document_xml(package)
    with package.dry_run() as trial:
        result = trial.custom_xml_parts.apply_bindings()
        assert result.bound == 2
        assert "OLD" not in to_xml(trial.main_document_part.contents)
    assert _document_xml(package) == before and "OLDC" in before


def test_a_control_holding_a_text_box_with_another_in_it_is_left() -> None:
    """It holds another control, in the text box, and its value would replace both (section 15): the inner one is bound."""
    package = load(FIXTURES / "box-vml.docx")
    [(inner, place)] = every_control_of(package)
    assert place is not None
    outer = deep_copy(inner.element)
    blocks = package.main_document_part.contents.body.content
    at = next(i for i, block in enumerate(blocks) if "txbxContent" in to_xml(block))
    outer.sdt_content.content[:] = [blocks[at]]
    blocks[at] = outer
    result = package.custom_xml_parts.apply_bindings()
    assert [(entry.address, entry.code) for entry in result.skipped] == [(f"body/{at}", "bound_controls")]
    assert [(entry.address, entry.value) for entry in result.applied] == [(None, "NEWVALUE")]
    # Word's repair keeps the outer value, and the text box goes
    package.load_options = LoadOptions(repair="word")
    [entry] = package.custom_xml_parts.apply_bindings().applied
    assert entry.address == f"body/{at}" and _shown_in(_document_xml(package)) == ["NEWVALUE"]
    assert "txbxContent" not in _document_xml(package)


def test_the_walk_holds_the_content_apis_listing_in_its_order() -> None:
    seen = 0
    for path in sorted(SAMPLES.glob("*.docx")):
        package = load(path)
        every = every_control_of(package)
        listed = controls_of(package)
        assert [control for control, place in every if place is None] == listed, path.name
        assert [c.address for c, place in every if place is None] == [c.address for c in listed]
        seen += len(listed)
        assert len(bound_bodies(package)) >= 1
    assert seen > 20
