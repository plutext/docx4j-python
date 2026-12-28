"""The save's gate, measured against Word's own save: CR-033 Phase B (D3, D4; section 4.3's table).

What a lenient load skipped and Word's own save also leaves out is written without it and recorded on
``last_save.dropped``. What Word's save keeps, or has no reading of, refuses the save (``SaveLossError``,
``save.content_lost``) unless ``pkg.check_loss_on_save`` is False, and a part read and not changed is written from the
bytes it was read from. The oracle for "Word's own save leaves it out" is core-ts's check 76: Word's saves of each file,
in ``tests/fixtures/check76/``, built here from its ``build.mjs``'s definitions.
"""

from __future__ import annotations

import io
import logging
import zipfile
from pathlib import Path
from typing import Any

import pytest

import docx4j_py.wml as W
from docx4j_py import load
from docx4j_py.model.text import extract, plain_text
from docx4j_py.openpackaging import LoadOptions
from docx4j_py.openpackaging.api import create_package
from docx4j_py.openpackaging.save_gate import (
    ISO_W_ATTRIBUTES,
    ContentLost,
    SaveLossError,
    _model_w_attributes,
)
from docx4j_py.wml import p

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures"
CHECK76 = FIXTURES / "check76"
BASE = FIXTURES / "repeated" / "sm-00-control.docx"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
EXT = "urn:docx4j:check76"
LOGGER = "docx4j_py.openpackaging"

# core-ts's check 76, test/fixtures/check76/build.mjs
TARGET = '<w:r><w:t xml:space="preserve">TARGET TEXT</w:t></w:r>'
OPAQUE = '<ext:opaque ext:note="check 76"/>'
MADE_UP = '<w:madeUp w:val="1"/>'


def run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


def document(content: str, *, ignorable: bool = True, more: str = "") -> bytes:
    """check 76's document: `content` between a first and a last paragraph, ``ext`` declared, in ``mc:Ignorable`` or not."""
    listed = ' mc:Ignorable="ext"' if ignorable else ""
    return (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="{W_NS}" xmlns:mc="{MC_NS}" '
        f'xmlns:ext="{EXT}"{more}{listed}><w:body><w:p>{run("FIRST LINE")}</w:p>{content}<w:p>{run("LAST LINE")}</w:p>'
        "</w:body></w:document>"
    ).encode()


def package_of(xml: bytes, base: Path = BASE) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(base) as zin, zipfile.ZipFile(out, "w") as zout:
        for info in zin.infolist():
            zout.writestr(info, xml if info.filename == "word/document.xml" else zin.read(info.filename))
    return out.getvalue()


def main_part(data: bytes) -> bytes:
    return zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml")


def edited(data: bytes, **options: Any) -> Any:
    """`data` loaded, its main part read and a paragraph added, so that a save writes it anew and changed."""
    package = load(data, options=LoadOptions(**options)) if options else load(data)
    document = package.main_document_part.contents
    if document.body is None:  # REQ-320's reading: a w:document with no body
        document.body = W.Body(content=[p("AN EDIT")])
    else:
        document.body.content.append(p("AN EDIT"))
    return package


def word_save(name: str) -> bytes:
    return main_part((CHECK76 / f"{name}-word365.docx").read_bytes())


# --- dropped: what Word's own save leaves out too ------------------------------------------------------------

#: check 76's tier-1 rows: the file, its content and whether ``ext`` is ignorable, and the item the record names.
DROPPED = {
    "76a-ignorable-in-sdtPr": (
        f'<w:sdt><w:sdtPr><w:alias w:val="Check 76"/><w:id w:val="760001"/>{OPAQUE}</w:sdtPr><w:sdtContent><w:p>{TARGET}</w:p>'
        "</w:sdtContent></w:sdt>", True, "{urn:docx4j:check76}opaque"),
    "76b-ignorable-in-p": (f"<w:p>{OPAQUE}{TARGET}</w:p>", True, "{urn:docx4j:check76}opaque"),
    "76c-ignorable-in-r": (f"<w:p><w:r>{OPAQUE}<w:t>TARGET TEXT</w:t></w:r></w:p>", True, "{urn:docx4j:check76}opaque"),
    "76d-ignorable-in-tc": (
        '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>'
        f'<w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{OPAQUE}<w:p>{TARGET}</w:p></w:tc></w:tr></w:tbl>', True,
        "{urn:docx4j:check76}opaque"),
    "76f-madeup-in-p": (f"<w:p>{MADE_UP}{TARGET}</w:p>", True, "w:madeUp"),
    "76g-madeup-in-pPr": (f"<w:p><w:pPr>{MADE_UP}</w:pPr>{TARGET}</w:p>", True, "w:madeUp"),
    "76h-ignorable-attribute": (f'<w:p ext:note="check 76">{TARGET}</w:p>', True, "@{urn:docx4j:check76}note"),
    "76i-not-ignorable-attribute": (f'<w:p ext:note="check 76">{TARGET}</w:p>', False, "@{urn:docx4j:check76}note"),
    "76j-madeup-attribute": (f'<w:p w:madeUp="1">{TARGET}</w:p>', True, "@w:madeUp"),
    "76k-ignorable-holding-a-run": (
        f"<w:p>{run('TARGET TEXT, then ')}<ext:opaque>{run('HIDDEN WORDS')}</ext:opaque>{run(' and the rest.')}</w:p>", True,
        "{urn:docx4j:check76}opaque"),
    "76l-ignorable-in-b": (f"<w:p><w:r><w:rPr><w:b>{OPAQUE}</w:b></w:rPr><w:t>TARGET TEXT</w:t></w:r></w:p>", True,
                           "{urn:docx4j:check76}opaque"),
}


def _holds_the_item(xml: bytes) -> bool:
    return EXT.encode() in xml.replace(b'xmlns:ext="' + EXT.encode() + b'"', b"") or b"madeUp" in xml


@pytest.mark.parametrize("name", DROPPED)
def test_word_s_own_save_leaves_it_out_too(name: str) -> None:
    """The oracle: Word's save of each file holds nothing in ``ext`` and no ``w:madeUp``."""
    assert not _holds_the_item(word_save(name))
    assert b"TARGET" in word_save(name)


@pytest.mark.parametrize("name", DROPPED)
def test_what_word_s_save_leaves_out_is_dropped_and_recorded_never_refused(name: str, caplog: pytest.LogCaptureFixture) -> None:
    content, ignorable, item = DROPPED[name]
    data = package_of(document(content, ignorable=ignorable))
    package = edited(data)
    with caplog.at_level(logging.WARNING, logger=LOGGER):
        saved = package.save()
    report = package.last_save
    assert report.lost == []
    [record] = report.dropped
    assert (record.part_name, record.kind, record.items) == ("/word/document.xml", "skipped", (item,))
    assert not _holds_the_item(main_part(saved))
    [line] = [r.getMessage() for r in caplog.records if r.name.startswith(LOGGER) and "left out" in r.getMessage()]
    assert line.startswith("save left out 1 item the load skipped that Word's own save leaves out too: /word/document.xml: ")
    again = load(saved)
    again.main_document_part.contents
    assert not again.main_document_part.skipped
    words = plain_text(extract(again)).split()
    assert "AN" in words and "TARGET" in words and "HIDDEN" not in words


# --- lost: what Word keeps, or has no reading of ---------------------------------------------------------------

W14 = "http://schemas.microsoft.com/office/word/2010/wordml"

#: Each a package, and the items its main part's record names.
LOST = {
    # Word can't open these, so there's no reading of Word's to follow (check 76's 76e and 76o)
    "76e-not-ignorable-in-p": (package_of(document(f"<w:p>{OPAQUE}{TARGET}</w:p>", ignorable=False)),
                               ("{urn:docx4j:check76}opaque",)),
    "76o-not-ignorable-in-sdtPr": (
        package_of(document(f'<w:sdt><w:sdtPr><w:alias w:val="Check 76"/><w:id w:val="760002"/>{OPAQUE}</w:sdtPr>'
                            f"<w:sdtContent><w:p>{TARGET}</w:p></w:sdtContent></w:sdt>", ignorable=False)),
        ("{urn:docx4j:check76}opaque",)),
    # 1b: a namespace Word understands that the model doesn't hold this name of
    "1b-w14-unknown": (package_of(document(f"<w:p><w14:madeUp/>{TARGET}</w:p>", more=f' xmlns:w14="{W14}"')
                                  .replace(b'mc:Ignorable="ext"', b'mc:Ignorable="ext w14"')), ("w14:madeUp",)),
    # 1b in w: itself: ISO's names the model lacks, which 76j's made-up one isn't (section 15)
    "1b-w-iso-attribute": (
        package_of(document(f'<w:p><w:pPr><w:cnfStyle w:val="000000100000" w:oddHBand="1"/></w:pPr>{TARGET}</w:p>'
                            f'<w:p>{TARGET}</w:p>')), ("@w:oddHBand",)),
    "1b-w-iso-numfmt-format": (
        package_of(document(f'<w:p><w:pPr><w:sectPr><w:footnotePr><w:numFmt w:val="decimal" w:format="001, 002, 003, ..."/>'
                            f"</w:footnotePr></w:sectPr></w:pPr>{TARGET}</w:p>")), ("@w:format",)),
    # a second w:tblGrid: Word builds the grid again, so there's no reading to copy (ur-12)
    "ur-12-tblgrid-in-one-tbl": ((FIXTURES / "repeated" / "ur-12-tblgrid-in-one-tbl.docx").read_bytes(), ("w:tblGrid",)),
    # what an unexpected root held (REQ-320): Word's save moves a header's words into the separator footnote
    "req-320-hdr-root": (package_of(f'<w:hdr xmlns:w="{W_NS}"><w:p>{TARGET}</w:p></w:hdr>'.encode()), ("w:p",)),
}


@pytest.mark.parametrize("name", LOST)
def test_what_has_no_word_reading_refuses_the_save_and_writes_nothing(name: str, tmp_path: Path) -> None:
    data, items = LOST[name]
    package = edited(data)
    target = tmp_path / "out.docx"
    target.write_bytes(b"as it was")
    with pytest.raises(SaveLossError) as raised:
        package.save(target)
    assert target.read_bytes() == b"as it was", "the gate runs before the target is opened"
    error = raised.value
    assert error.code == "save.content_lost"
    [loss] = error.losses
    assert (loss.part_name, loss.items) == ("/word/document.xml", items)
    assert str(error).startswith("Saving would lose content the load skipped (part.skipped) that Word's own save isn't known "
                                 f"to leave out: /word/document.xml: {loss.count} item")
    assert str(error).endswith(f"pkg.check_loss_on_save = False writes the part without {'it' if loss.count == 1 else 'them'}")


@pytest.mark.parametrize("name", LOST)
def test_with_the_switch_off_it_is_written_without_and_recorded(name: str, caplog: pytest.LogCaptureFixture) -> None:
    data, items = LOST[name]
    package = edited(data)
    package.check_loss_on_save = False
    with caplog.at_level(logging.WARNING, logger=LOGGER):
        saved = package.save()
    [record] = package.last_save.lost
    assert record.items == items
    [line] = [r.getMessage() for r in caplog.records if r.name.startswith(LOGGER) and " lost " in r.getMessage()]
    assert "since pkg.check_loss_on_save is False" in line and line.endswith("last_save.lost holds " + ("it" if record.count == 1 else "them"))
    assert b"AN EDIT" in main_part(saved)


@pytest.mark.parametrize("name", LOST)
def test_a_part_read_and_not_changed_is_written_as_it_was_read(name: str) -> None:
    data, _items = LOST[name]
    package = load(data)
    package.main_document_part.contents
    saved = package.save()
    assert main_part(saved) == main_part(data)
    assert package.last_save.lost == [] and package.last_save.dropped == []


def test_the_copy_reads_the_bytes_again_through_the_passes() -> None:
    """core-ts's trap: a part holding a read-through element and a merge as well as a lost item, read and not changed.

    Re-read without CR-037's and CR-039's passes, it would differ from the live tree, and the save would be refused.
    """
    content = (f"<w:p><w:madeUp>{TARGET}</w:madeUp></w:p>"
               '<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:pPr><w:jc w:val="right"/></w:pPr>' + TARGET + "</w:p>"
               f"<w:p>{OPAQUE}{TARGET}</w:p>")
    data = package_of(document(content, ignorable=False))
    package = load(data)
    part = package.main_document_part
    part.contents
    names = {item.qname.split("}")[1] for item in part.skipped}
    assert {"madeUp", "jc", "opaque"} <= names
    assert main_part(package.save()) == main_part(data)
    with pytest.raises(SaveLossError) as raised:
        edited(data).save()
    assert raised.value.losses[0].items == ("{urn:docx4j:check76}opaque",), "the passes' items are Word's, and not lost"


def test_the_iso_attribute_list_holds_only_what_the_model_lacks() -> None:
    """A schema patch or a refresh that binds one of these takes it off the list (section 15)."""
    assert not ISO_W_ATTRIBUTES & _model_w_attributes()


def test_a_part_never_read_is_written_byte_for_byte() -> None:
    data, _items = LOST["76e-not-ignorable-in-p"]
    package = load(data)
    assert main_part(package.save()) == main_part(data)
    assert package.last_save.lost == [] and package.last_save.dropped == []


@pytest.mark.parametrize("options", [{"repair": "refuse"}, {"repair": "word"}, {"repair": "all"}])
def test_repair_never_opens_the_gate(options: dict[str, str]) -> None:
    data, _items = LOST["76e-not-ignorable-in-p"]
    with pytest.raises(SaveLossError):
        edited(data, **options).save()


def test_check_false_skips_the_walk_and_not_the_gate() -> None:
    data, _items = LOST["76e-not-ignorable-in-p"]
    with pytest.raises(SaveLossError):
        edited(data).save(check=False)


def test_the_switch_is_the_package_s_and_never_saved() -> None:
    package = create_package()
    assert package.check_loss_on_save is True
    package.check_loss_on_save = False
    again = load(package.save())
    assert again.check_loss_on_save is True


def test_an_api_removal_is_not_a_loss() -> None:
    package = create_package()
    body = package.main_document_part.contents.body
    body.content.append(p("ONE"))
    body.content.append(p("TWO"))
    again = load(package.save())
    content = again.main_document_part.contents.body.content
    content.remove(content[-1])
    again.save()
    assert again.last_save.lost == [] and again.last_save.dropped == []


def test_an_unreadable_part_beside_a_gated_one_is_written_byte_for_byte() -> None:
    source = (FIXTURES / "part-not-read" / "part-not-read-styles.docx").read_bytes()
    xml = document(f"<w:p>{OPAQUE}{TARGET}</w:p>", ignorable=True)
    data = package_of(xml, base=FIXTURES / "part-not-read" / "part-not-read-styles.docx")
    package = edited(data)
    saved = package.save()
    [record] = package.last_save.dropped
    assert record.part_name == "/word/document.xml"
    with zipfile.ZipFile(io.BytesIO(source)) as zin, zipfile.ZipFile(io.BytesIO(saved)) as zout:
        assert zout.read("word/styles.xml") == zin.read("word/styles.xml")


def test_the_record_is_plain_data() -> None:
    record = ContentLost("/word/document.xml", "skipped", 2, ("w:tblGrid", "@w:madeUp"))
    assert record.to_dict() == {"part_name": "/word/document.xml", "kind": "skipped", "count": 2, "items": ["w:tblGrid", "@w:madeUp"]}
    assert str(record) == "/word/document.xml: 2 items (w:tblGrid, @w:madeUp)"
