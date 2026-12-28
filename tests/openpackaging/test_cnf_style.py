"""``w:cnfStyle``'s twelve attributes are kept, so a document whose tables Word formatted can be edited. CR-033 section 16.

Word writes ISO/IEC 29500's ``w:firstRow`` to ``w:lastRowLastColumn`` beside ``w:val`` on a table's rows, cells and
paragraphs. The model held ``w:val`` alone, so a save of a changed part holding them was refused (``SaveLossError``), and
0.2.0 dropped them. Schema patch 10 is docx4j's (``56c8370a4``, its CR-088 part 2), whose ``CnfStyleAttributesTest``
these cases follow.
"""

from __future__ import annotations

import hashlib
import io
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest

from docx4j_py import create_package, load
from docx4j_py.fragments import to_xml, wml
from docx4j_py.model.property_catalogue import CELL, PARAGRAPH
from docx4j_py.openpackaging import LoadOptions
from docx4j_py.traversal import iter_nodes
from docx4j_py.wml import CTCnf, SharedTypesStOnOff

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures" / "cnf-style"
ATTRIBUTES_ONLY = FIXTURES / "attributes-only.docx"
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

#: The twelve in the schema's order.
NAMES = (
    "firstRow", "lastRow", "firstColumn", "lastColumn", "oddVBand", "evenVBand", "oddHBand", "evenHBand",
    "firstRowFirstColumn", "firstRowLastColumn", "lastRowFirstColumn", "lastRowLastColumn",
)


def as_word_writes(on: str) -> str:
    """A ``w:cnfStyle`` in both forms, as Word writes one, with the condition `on`."""
    bits = "".join("1" if name == on else "0" for name in NAMES[:8]) + "0000"
    return f'<w:cnfStyle w:val="{bits}" ' + " ".join(f'w:{name}="{int(name == on)}"' for name in NAMES) + "/>"


def document_with(row: str, cell: str = "", paragraph: str = "") -> bytes:
    """A new document's bytes with a one-cell table put in its XML: a ``w:cnfStyle`` on the row, the cell, the paragraph."""
    table = (
        '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr>'
        f'<w:trPr>{row}</w:trPr><w:tc><w:tcPr>{cell}<w:tcW w:w="4000" w:type="dxa"/></w:tcPr>'
        f"<w:p><w:pPr>{paragraph}</w:pPr><w:r><w:t>a</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
    )
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(create_package().save())) as zin, zipfile.ZipFile(out, "w") as zout:
        for info in zin.infolist():
            content = zin.read(info.filename)
            if info.filename == "word/document.xml":
                assert content.count(b"<w:body>") == 1
                content = content.replace(b"<w:body>", b"<w:body>" + table.encode())
            zout.writestr(info, content)
    return out.getvalue()


def cnf_styles(data: bytes) -> list[dict[str, str]]:
    """Every ``w:cnfStyle`` of a package's main part, in order, as its attributes."""
    xml = zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml").decode()
    return [dict(re.findall(r'w:(\w+)="([^"]*)"', found)) for found in re.findall(r"<w:cnfStyle\b([^>]*)/>", xml)]


def edited(source: bytes, **save: Any) -> bytes:
    """`source` loaded, a paragraph added at the end, and saved, with nothing skipped, dropped or lost."""
    package = load(source, options=LoadOptions(strict=True))
    package.body.insert_paragraph("AN EDIT", location="End")
    saved = package.save(**save)
    assert not package.main_document_part.skipped
    assert package.last_save.dropped == [] and package.last_save.lost == []
    assert b"AN EDIT" in zipfile.ZipFile(io.BytesIO(saved)).read("word/document.xml"), "written anew"
    return saved


def test_the_fixture_is_docx4js() -> None:
    [line] = (FIXTURES / "SHA1SUMS").read_text().splitlines()
    digest, name = line.split()
    assert name == ATTRIBUTES_ONLY.name
    assert hashlib.sha1(ATTRIBUTES_ONLY.read_bytes()).hexdigest() == digest


@pytest.mark.parametrize("normalise", [True, False])
def test_both_forms_are_kept_by_an_edit(normalise: bool) -> None:
    """As Word writes them, on the row, the cell and the paragraph: the save that was refused."""
    source = document_with(as_word_writes("firstRow"), as_word_writes("firstColumn"), as_word_writes("oddHBand"))
    before = cnf_styles(source)
    assert [len(attributes) for attributes in before] == [13, 13, 13]
    assert cnf_styles(edited(source, normalise=normalise)) == before


@pytest.mark.parametrize("name", NAMES)
def test_each_attribute_alone_is_kept(name: str) -> None:
    """178 documents of the portfolio's 3,242,806 have some with no ``w:val``; none is added."""
    source = document_with(f'<w:cnfStyle w:{name}="1"/>')
    assert cnf_styles(edited(source)) == [{name: "1"}]


def test_docx4js_document_is_kept() -> None:
    """CnfStyleAttributesTest.keptThroughAReadAndASave."""
    source = ATTRIBUTES_ONLY.read_bytes()
    before = cnf_styles(source)
    assert len(before) > 20 and any("val" not in attributes for attributes in before)
    saved = edited(source)
    assert cnf_styles(saved) == before
    first = next(v for v in iter_nodes(load(saved).main_document_part.contents.body) if isinstance(v, CTCnf))
    assert first.val is None
    assert first.first_row is SharedTypesStOnOff.VALUE_1
    assert first.last_row is SharedTypesStOnOff.VALUE_0, "a stated 0 is kept"
    assert first.last_row_last_column is SharedTypesStOnOff.VALUE_0


def cnf(attributes: str) -> Any:
    return wml(f"<w:cnfStyle {W} {attributes}/>")


def test_both_forms_as_given() -> None:
    """CnfStyleAttributesTest.bothFormsAsGiven: nothing keeps the two in step, and a spelling Word reads stays."""
    value = cnf('w:val="100000000000" w:firstRow="false" w:oddHBand="on"')
    assert (value.val, value.first_row, value.odd_hband, value.last_row) == (
        "100000000000", SharedTypesStOnOff.FALSE, SharedTypesStOnOff.ON, None)
    written = to_xml(value)
    assert 'w:firstRow="false"' in written and 'w:oddHBand="on"' in written and "w:lastRow=" not in written


@pytest.mark.parametrize("catalogue", [PARAGRAPH, CELL], ids=["pPr", "tcPr"])
def test_a_merge_takes_one_form_or_the_other_never_half_of_each(catalogue: Any) -> None:
    """CnfStyleAttributesTest.styleUtilSeesTheAttributes, for the two catalogues that hold one."""
    [entry] = [entry for entry in catalogue if entry.name == "cnf_style"]
    first, value, empty = cnf('w:firstRow="1"'), cnf('w:val="000000100000"'), cnf("")
    assert entry.is_empty(None) and entry.is_empty(empty)
    assert not entry.is_empty(first) and not entry.is_empty(value)
    assert entry.merge(value, first) == value, "no w:firstRow left from the other"
    assert entry.merge(first, value) == first, "and no w:val"
    assert entry.merge(empty, first) is first and entry.merge(None, first) is first
    copied = entry.merge(first, None)
    assert copied == first and copied is not first, "the effective object aliases nothing"
