"""A content control linked to one value round more than one place, by either binding. CR-049 section 15.

The policy the user settled on 2026-12-30
(``../docx4j-portfolio/docs/bound_controls_round_more_than_one_value.md``): such a
control is never filled and what is linked inside it is; it is read as stored,
flagged; it is repaired where ``LoadOptions(repair=...)`` asks, at the load,
before each fill and before each save; and no call makes one. **The text read
before a fill is the text read after it, for every file and mode** (rule 6).

What Word 365 did is rounds ``cr014-nc``'s (controls in controls) and
docx4j-core-ts's ``core-ts-bound-kinds``'s (lists, dates, check boxes and
``w15:dataBinding``), and ``cr049-e``'s and ``cr049-f``'s (those round rows,
cells, tables and controls): each folder's ``word.tsv`` has the text of Word's own save.
"""

from __future__ import annotations

import io
import json
import logging
import zipfile
from html import escape
from pathlib import Path
from typing import Any

import pytest

from docx4j_py import LoadOptions, load
from docx4j_py.child import deep_copy
from docx4j_py.fragments import to_xml
from docx4j_py.model.content import Range
from docx4j_py.model.content.errors import BindingError
from docx4j_py.model.customxml.places import holds_only_controls, is_structure, shape_of
from docx4j_py.model.customxml.repairs import _SIGNATURE
from docx4j_py.model.text import extract, plain_text
from docx4j_py.model.text.result import TextWarning
from docx4j_py.wml.sdt import W_NS, sdt_kind_of
from tests.text.mini_docx import MiniDocx

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures"
MODES = ("refuse", "word", "all")


def _rows(folder: str) -> dict[str, tuple[str, str]]:
    lines = (FIXTURES / folder / "word.tsv").read_text(encoding="utf-8").splitlines()[1:]
    return {name: (opened, json.loads(text)) for name, opened, text in (line.split("\t") for line in lines)}


NESTED, KINDS, LATER = _rows("binding-cr014-nc"), _rows("binding-kinds"), _rows("binding-cr049-f")
#: The shapes nobody had run: round ``cr049-e``'s, and the 12 ``cr049-f`` ran after it.
NEW = _rows("binding-cr049-e") | LATER
#: Word runs the next paragraph into a block control a ``w15:dataBinding`` left with one paragraph of two.
SWALLOWED = {"block-two-w15", "block-same-w15"}
#: And round a row, several cells or a table: the next row's first cell, or the next paragraph. Each with this package's text.
JOINED = {
    "w15r-row": "Before new-w15r-row.\n[table: listed format]\nHEADA: NEWVALUE\nHEADA: LASTA; HEADB: LASTB\nAfter.\n",
    "w15r-cells": "Before new-w15r-cells.\n[table: listed format]\nHEADA: NEWVALUE\nHEADA: LASTA; HEADB: LASTB\nAfter.\n",
    "w15r-tbl": "Before new-w15r-tbl.\nNEWVALUE\nAfter.\n",
}
#: Each measured file: the rounds', and the binding probes'.
EVERY = [
    path
    for folder in (
        *("binding-cr014-nc", "binding-kinds", "binding-cr049", "binding-cr049-w1", "binding-cr049-w2", "binding-cr049-d"),
        *("binding-cr049-e", "binding-cr049-f"),
    )
    for path in sorted((FIXTURES / folder).glob("*.docx"))
]


def _bytes(package: Any, **options: Any) -> bytes:
    out = io.BytesIO()
    package.save(out, check=True, **options)
    return out.getvalue()


def _again(package: Any, repair: str = "refuse") -> Any:
    return load(io.BytesIO(_bytes(package)), options=LoadOptions(repair=repair))


def _load(name: str, repair: str = "refuse") -> Any:
    folder = "binding-cr049-f" if name in LATER else "binding-cr049-e"
    folder = "binding-cr014-nc" if name in NESTED else "binding-kinds" if name in KINDS else folder
    return load(FIXTURES / folder / f"{name}.docx", options=LoadOptions(repair=repair))


def _text(package: Any, **options: Any) -> str:
    return plain_text(extract(package, **options))


def _kinds(package: Any) -> list[str]:
    return [warning.kind for warning in extract(package).warnings]


# -- as Word has them ------------------------------------------------------------------------------


#: Over an empty node Word writes five spaces for the prompt; this package reads the empty value, or the prompt it stores.
EMPTY = {"w15r-empty", "w15r-empty-plc"}


@pytest.mark.parametrize("name", [name for name in (*NESTED, *KINDS, *NEW) if name not in SWALLOWED | EMPTY])
def test_word_mode_reads_what_words_save_holds(name: str) -> None:
    package = _load(name, "word")
    _opened, text = (NESTED | KINDS | NEW)[name]
    text = JOINED.get(name, text)
    assert _text(package) == text == _text(_again(package))
    package.custom_xml_parts.apply_bindings()  # which Word's opening does
    assert _text(package, bindings="surface") == text and _again(package, "word").misplaced() == []


@pytest.mark.parametrize("name", KINDS)
def test_every_kind_keeps_one_paragraph_when_filled(name: str) -> None:
    """A list, a date, a check box and a ``w15:dataBinding`` too, in a cell or not."""
    package = _load(name)
    before = _text(package)
    if name not in SWALLOWED:
        assert before == KINDS[name][1]
    [entry] = package.custom_xml_parts.apply_bindings().applied
    assert _text(package, bindings="surface") == before
    [control] = package.body.content_controls
    assert len(control.paragraphs) == 1 and "OLD" not in to_xml(control.element)
    assert [note.code for note in entry.notes] == ([] if "-one-" in name else ["binding.blocks_removed"])
    assert _again(package, "word").warnings == []


@pytest.mark.parametrize("path", EVERY, ids=lambda path: f"{path.parent.name}/{path.stem}")
@pytest.mark.parametrize("repair", MODES)
def test_the_text_before_a_fill_is_the_text_after_it(path: Path, repair: str) -> None:
    """Rule 6."""
    package = load(path, options=LoadOptions(repair=repair))
    before = _text(package)
    package.custom_xml_parts.apply_bindings()
    if "-empty" not in path.stem:  # a fill writes the control's prompt for an empty value
        assert _text(package, bindings="surface") == before == _text(_again(package))
    if repair != "refuse":  # and nothing is left for the mode to repair, but what Word keeps
        assert all(record.is_left for record in _again(package, repair).warnings if record.repair == "word")
        assert repair == "word" or _again(package, repair).warnings == []


@pytest.mark.parametrize("name", [name for name in NEW if not name.startswith(("w15r-empty", "mark-"))])
def test_all_mode_keeps_all_of_each_new_shape(name: str) -> None:
    """Point 1 of section 15.7: by ``w15:dataBinding`` too, where Word deletes all but the value without a prompt."""
    plain, package = _load(name), _load(name, "all")
    assert _text(package) == _text(plain) and _text(_again(package)) == _text(plain)
    [record] = [record for record in package.warnings if record.repair == "own"]
    outer = package.body.content_controls[0]
    assert record.element is outer.element and not outer.xml_mapping.is_mapped and sdt_kind_of(outer.sdt_pr) == "RichText"
    package.custom_xml_parts.apply_bindings()
    assert _text(package, bindings="surface") == _text(plain) and _again(package, "all").warnings == []


def test_word_keeps_a_w15_control_round_another_and_its_value() -> None:
    """``w15r-block``: a ``w:dataBinding``'s is taken away and the inner one kept (``block-none``); this one stays, with its value."""
    package = _load("w15r-block", "word")
    [record], [outer] = package.warnings, package.body.content_controls
    assert record.shape == "controls" and not record.is_left and outer.text == "OUTERNEW" and outer.xml_mapping.is_mapped


@pytest.mark.parametrize("name", sorted(SWALLOWED))
@pytest.mark.parametrize("repair", ["word", "all"])
def test_two_paragraphs_by_w15_become_one(name: str, repair: str) -> None:
    """One value's lines, as by ``w:dataBinding``: Word joins the next paragraph to the one it keeps, so a save leaves it none to join."""
    package = _load(name, repair)
    [record], [control] = package.warnings, package.body.content_controls
    assert record.shape == "paragraphs" and record.repair == "word" and control.xml_mapping.is_mapped
    assert len(control.paragraphs) == 1 and _text(package) == _text(_load(name)) and _again(package, repair).warnings == []


# -- other controls inside -------------------------------------------------------------------------


OUTER = [name for name in NESTED if not name.startswith(("unbound-", "w15-alone"))]


@pytest.mark.parametrize("name", OUTER)
def test_the_inner_controls_are_filled_and_the_outer_one_left(name: str, caplog: Any) -> None:
    package = _load(name)
    outer, *inner = package.body.content_controls
    before = _text(package)
    assert "INNERNEW" in before or name in ("inner-unbound",)
    assert "OUTERNEW" not in before and ("INNEROLD" in before) is (name == "inner-unbound")
    flagged = _kinds(package).count(TextWarning.SDT_BINDING_DIFFERS)
    assert flagged >= (0 if name == "same-para" else 1)
    node = outer.xml_mapping.resolved_node
    value = node.text if name != "parent-para" else None
    with caplog.at_level(logging.WARNING, logger="docx4j_py.model.customxml.bindings"):
        result = package.custom_xml_parts.apply_bindings()
    [entry] = result.skipped
    assert entry.address == outer.address and entry.code in ("bound_controls", "bound_row", "bound_cells")
    assert len(caplog.records) == 1 and "left as found" in caplog.text
    assert result.updated == sum(control.xml_mapping.is_mapped for control in inner)
    # nor is its text written to the data
    skipped = package.custom_xml_parts.update_from_content_controls().skipped
    assert entry.code in [entry.code for entry in skipped]
    assert value is None or outer.xml_mapping.resolved_node.text == value


@pytest.mark.parametrize("name", OUTER)
def test_all_mode_drops_the_outer_link_and_keeps_everything(name: str) -> None:
    plain, package = _load(name), _load(name, "all")
    assert _text(package) == _text(plain)
    outer = package.body.content_controls[0]
    [record] = package.warnings
    assert record.repair == "own" and extract(package).metadata["repaired"] == "own"
    assert not outer.xml_mapping.is_mapped and sdt_kind_of(outer.sdt_pr) == "RichText"
    assert len(package.body.content_controls) == len(plain.body.content_controls)
    assert _again(package, "all").warnings == []


@pytest.mark.parametrize("name", ["block-none", "block-text"])
def test_an_outer_control_round_nothing_else_is_taken_away(name: str) -> None:
    package = _load(name, "word")
    [record] = package.warnings
    [inner] = package.body.content_controls
    assert record.differs and record.element is inner.element and record.address == inner.address == "body/1"
    assert "taken from round the controls it held" in record.message
    assert inner.xml_mapping.is_mapped and package.custom_xml_parts.apply_bindings().updated == 1
    assert inner.text == "INNERNEW" and _kinds(_again(package)) == []


def test_word_keeps_what_an_outer_control_bound_to_their_parent_holds() -> None:
    """Its value is every inner one's together, with their labels beside them; Word keeps it all (``parent-para``)."""
    package = _load("parent-para", "word")
    [record] = package.warnings
    assert record.is_left and "what it holds kept" in record.message
    assert len(package.body.content_controls) == 2


def test_one_word_keeps_stays_kept_as_its_inner_controls_are_filled() -> None:
    """Word goes by the text in the file; the fill changes that, and a save must not then cut it. A new value of its own does."""
    package = document(control(p(r("a "), control(r("old"), "/a/w"))), "<a><v>a old</v><w>INNER</w></a>", "word")
    [record] = package.warnings
    assert record.is_left
    package.custom_xml_parts.apply_bindings()
    assert _text(package, bindings="surface") == _text(_again(package)) == "a INNER\n" and package.warnings == [record]
    package.body.content_controls[0].xml_mapping.resolved_node.text = "changed"
    _bytes(package)
    assert _text(package) == "changed\n" and len(package.warnings) == 2


# -- made documents ----------------------------------------------------------------------------------


STORE = "{5B2D8E10-3C4F-4A61-9D27-0F1E2D3C4B5A}"
W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"'
VALUES = "<a><v>VALUE</v><w>INNER</w><when>2026-12-29</when></a>"


def control(content: str, xpath: str = "/a/v", kind: str = "", prefix: str = "w") -> str:
    link = f'<{prefix}:dataBinding w:prefixMappings="" w:xpath="{xpath}" w:storeItemID="{STORE}"/>' if xpath else ""
    return f"<w:sdt {W15}><w:sdtPr>{link}{kind}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"


def p(*runs: str) -> str:
    return f"<w:p>{''.join(runs)}</w:p>"


def r(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


def tbl(*rows: tuple[str, ...]) -> str:
    cells = ("".join(f"<w:tc>{cell}</w:tc>" for cell in row) for row in rows)
    grid = '<w:tblGrid><w:gridCol w:w="900"/></w:tblGrid>'
    return f"<w:tbl><w:tblPr/>{grid}{''.join(f'<w:tr>{row}</w:tr>' for row in cells)}</w:tbl>"


def document(body: str, data: str = VALUES, repair: str = "refuse") -> Any:
    """A document over one custom XML part."""
    made = MiniDocx.body(body)
    kinds = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    made.relationship("rIdXml1", f"{kinds}/customXml", "../customXml/item1.xml")
    made.entry("customXml/item1.xml", None, data)
    made.entry(
        "customXml/_rels/item1.xml.rels",
        None,
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{kinds}/customXmlProps" Target="itemProps1.xml"/></Relationships>',
    )
    made.entry(
        "customXml/itemProps1.xml",
        "application/vnd.openxmlformats-officedocument.customXmlProperties+xml",
        f'<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="{STORE}"/>',
    )
    package = made.load()
    return package if repair == "refuse" else _again(package, repair)


CONDITION = '<w:tag w:val="od:condition=c1"/>'
LINKED = control(p(r("in")), "/a/w")


@pytest.mark.parametrize(
    ("body", "shape", "code"),
    [
        (control(p(r("a"))), None, None),
        (control(p(r("a")) + p(r("b"))), None, None),
        (control(tbl((p(r("a")),))), None, None),
        (control(tbl((p(r("a")), p("")))), "table", "bound_cells"),
        (control(tbl((p(r("a")),)) + p("")), "table", "bound_cells"),
        (control(tbl((tbl((p(""),)) + p(r("a")),))), "nested_table", "bound_nested_table"),
        (control(LINKED), "controls", "bound_controls"),
        (control(p(r("a")) + control(p(r("in")), "")), "controls", "bound_controls"),
        (control(p(r("a"), control(r("in"), ""))), "controls", "bound_controls"),
        # one that only states OpenDoPE's structure isn't counted, but this package decides no condition
        (control(p(r("a")) + control(p(r("in")), "", CONDITION)), None, "bound_controls"),
        # and one linked inside it is
        (control(p(r("a")) + control(LINKED, "", CONDITION)), "controls", "bound_controls"),
    ],
)
@pytest.mark.parametrize("kind", ["", "<w:text/>", "<w:date/>"])
def test_what_a_control_stands_round(body: str, shape: str | None, code: str | None, kind: str) -> None:
    package = document(body.replace("</w:sdtPr>", f"{kind}</w:sdtPr>", 1) if not body.startswith("x") else body)
    outer = package.body.content_controls[0]
    assert shape_of(outer.element) == shape
    skipped = {entry.address: entry.code for entry in package.custom_xml_parts.apply_bindings().skipped}
    assert skipped.get(outer.address) == code


def test_opendopes_structure_alone() -> None:
    """The user's exception (2026-12-30): its parent is read by its value, and neither filled nor repaired."""
    body = control(p(r("old")) + control(p(r("if")), "", CONDITION), kind="<w:text/>")
    for repair in MODES:
        package = document(body, repair=repair)
        assert _text(package) == "VALUE\n" and package.warnings == []
        xml = to_xml(package.body.content_controls[0].element)
        [entry] = package.custom_xml_parts.apply_bindings().skipped
        assert entry.code == "bound_controls" and to_xml(package.body.content_controls[0].element) == xml
        assert b"od:condition" in zipfile.ZipFile(io.BytesIO(_bytes(package))).read("word/document.xml")


@pytest.mark.parametrize(
    ("tag", "expected"),
    [("od:condition=c1", True), ("od:repeat=r1", True), ("od:rptd=r1", True), ("od:xpath=x1&amp;od:condition=c1", False), ("x", False)],
)
def test_is_structure(tag: str, expected: bool) -> None:
    package = document(control(p(""), "", f'<w:tag w:val="{tag}"/>'))
    assert is_structure(package.body.content_controls[0].sdt_pr) is expected


def test_holds_only_controls() -> None:
    for body, expected in ((LINKED, True), (LINKED + LINKED, True), (LINKED + p(""), False), (p(r("a")), False)):
        assert holds_only_controls(document(control(body)).body.content_controls[0].element) is expected


def test_two_controls_round_one_another_are_each_repaired() -> None:
    """The outermost first, by what is there when its turn comes."""
    package = document(control(control(LINKED, "/a/when")), repair="word")
    assert [record.shape for record in package.warnings] == ["controls", "controls"]
    [control_left] = package.body.content_controls
    assert control_left.xml_mapping.xpath == "/a/w" and _text(package) == "INNER\n"


def test_one_that_goes_with_what_a_repair_took_is_no_ones() -> None:
    package = document(control(tbl((p(r("a")), LINKED)), kind="<w:text/>"), repair="word")
    assert len(package.warnings) == 1 and len(package.body.content_controls) == 1 and _text(package) == "VALUE\n"


def test_a_table_beside_the_value_in_its_cell_goes_only_where_it_is_empty() -> None:
    """Word keeps everything where the text is the value already; so does this, unless nothing but empty paragraphs would go."""
    for inside, kept in (("", 0), (r(""), 0)):
        package = document(control(tbl((p(r("VALUE")) + tbl((p(inside),)) + p(""),)), kind="<w:text/>"), repair="word")
        [record] = package.warnings
        assert record.shape == "nested_table" and record.cells_removed == 2 and not record.differs
        [outer] = package.body.content_controls
        assert shape_of(outer.element) is None and len(outer.paragraphs) == 1 and kept == 0
    picture = '<w:r><w:drawing/></w:r>'
    package = document(control(tbl((p(r("VALUE")) + tbl((p(picture),)) + p(""),)), kind="<w:text/>"), repair="word")
    assert package.warnings[0].is_left and "drawing" in to_xml(package.body.content_controls[0].element)


def test_a_cut_that_uncovers_an_empty_table_takes_it_too() -> None:
    """One pass is enough: the cell kept is looked at again."""
    row = f"<w:tr>{control(f'<w:tc>{tbl((p(),))}{p(r('VA'))}</w:tc><w:tc>{p()}</w:tc>')}</w:tr>"
    body = f'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid>{row}</w:tbl>{p()}'
    package = document(body, "<a><v>VA</v></a>", "word")
    [record] = package.warnings
    [outer] = package.body.content_controls
    assert record.cells_removed == 2 and shape_of(outer.element) is None and outer.text == "VA"
    assert _again(package, "word").warnings == []


# -- when: before each fill, and each save ------------------------------------------------------------


@pytest.mark.parametrize("repair", ["word", "all"])
@pytest.mark.parametrize("fill", [True, False])
def test_a_value_that_comes_after_the_load(repair: str, fill: bool) -> None:
    """Rule 5a: by the data the package holds then."""
    body = control(tbl((p(r("one")), p(r("two")))), kind="<w:text/>") + p("")
    package = document(body, "<a><v></v></a>".replace("<v></v>", "") , repair=repair)
    [part] = [part for part in package.custom_xml_parts.items if part.get_xml().startswith("<a")]
    if repair == "word":
        assert package.warnings == [] and "two" in _text(package)
        part.set_xml("<a><v>LATE</v></a>")
        if fill:
            assert package.custom_xml_parts.apply_bindings().updated == 1
        saved = _again(package)
        assert _text(saved) == _text(package) == "LATE\n\n" and _kinds(saved) == []
        assert [record.shape for record in package.warnings] == ["table"]
    else:
        [record] = package.warnings
        assert record.repair == "own" and "two" in _text(package)


def test_all_mode_repairs_what_the_session_made_before_a_fill() -> None:
    package = document(control(p(r("one"))) + p(""), repair="all")
    package.body.content_controls[0].content.append(deep_copy(document(control(p(), "")).body.content_controls[0].element))
    [entry] = package.custom_xml_parts.apply_bindings().skipped
    assert (entry.code, entry.xpath) == ("binding_dropped", "/a/v") and "dropped" in entry.reason
    assert not package.body.content_controls[0].xml_mapping.is_mapped and "one" in _text(package)


def test_a_save_repairs_before_it_checks_and_the_callers_reports_stay() -> None:
    package = document(control(p(r("one")) + p(r("two"))) + p(""))
    package.load_options = LoadOptions(repair="word")
    package.body.insert_paragraph("mine")
    changes = list(package.changes)
    assert _text(_again(package)) == "VALUE\n\nmine\n"
    assert package.changes == changes and [record.shape for record in package.warnings] == ["paragraphs"]


def test_a_dry_run_records_its_repair_on_the_trial() -> None:
    package = document(control(p(r("one")) + p(r("two"))) + p(""))
    package.load_options = LoadOptions(repair="word")
    before = to_xml(package.main_document_part.contents)
    with package.dry_run() as trial:
        assert trial.custom_xml_parts.apply_bindings().updated == 1
        assert [record.shape for record in trial.warnings] == ["paragraphs"]
    assert package.warnings == [] and to_xml(package.main_document_part.contents) == before


def test_a_part_with_nothing_to_repair_is_saved_byte_for_byte() -> None:
    """A linked document's two paragraphs and its table with it, which are no one value's (Word 2013's rich-text binding)."""
    linked = control(p(r("a")) + tbl((p(r("b")), p(r("c")))) + p(r("d")), "/a/d", prefix="w15")
    body = control(p(r("VALUE"))) + control(tbl((p(r("VALUE")),))) + linked + p(control(r("x")))
    data = _bytes(document(body, f"<a><v>VALUE</v><d>{escape(_flat_opc('NEW'))}</d></a>"))
    for repair in ("word", "all"):
        package = load(io.BytesIO(data), options=LoadOptions(repair=repair))
        saved = _bytes(package)
        before, after = zipfile.ZipFile(io.BytesIO(data)), zipfile.ZipFile(io.BytesIO(saved))
        assert all(after.read(name) == before.read(name) for name in ("word/document.xml", "customXml/item1.xml"))
        assert package.main_document_part._contents is None


def test_a_signed_package_is_said_to_be_one() -> None:
    package = document(control(p(r("one")) + p(r("two"))))
    package.load_options = LoadOptions(repair="word")
    package.relationships_part.add_external_relationship(_SIGNATURE, "_xmlsignatures/origin.sigs")
    package.custom_xml_parts.apply_bindings()
    [record] = package.warnings
    assert record.breaks_signature and "breaks its signature" in record.message and record.to_dict()["breaks_signature"]


# -- a node holding a whole document ----------------------------------------------------------------


def _flat_opc(text: str) -> str:
    kinds = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    wml = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
    return (
        '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/_rels/.rels" '
        'pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships '
        'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" '
        f'Type="{kinds}/officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part>'
        f'<pkg:part pkg:name="/word/document.xml" pkg:contentType="{wml}"><pkg:xmlData>'
        f'<w:document xmlns:w="{W_NS}"><w:body>{p(r(text))}</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>'
    )


@pytest.mark.parametrize("kind", ["", "<w:richText/>"])
@pytest.mark.parametrize("repair", MODES)
def test_a_linked_document_is_never_written_over(kind: str, repair: str) -> None:
    """Until section 15 a fill wrote the document's raw XML as the control's text, and a write-back its text over the document."""
    data = f"<a><v>{escape(_flat_opc('NEW'))}</v></a>"
    package = document(control(p(r("old")) + LINKED, kind=kind, prefix="w15"), data, repair)
    assert _text(package) == "NEW\n" and package.warnings == []
    outer = package.body.content_controls[0]
    before, node = to_xml(outer.element), outer.xml_mapping.resolved_node.text
    for run in (package.custom_xml_parts.apply_bindings, package.custom_xml_parts.update_from_content_controls):
        assert run().skipped[0].code == "rich_text"
        assert to_xml(outer.element) == before and outer.xml_mapping.resolved_node.text == node


def test_words_own_file_with_a_linked_document() -> None:
    """docx4j's round ``delcount-w2``, sm2, which Word made."""
    package = load(FIXTURES / "opendope-cr072" / "sm2-w15-rich-binding.docx")
    before = _text(package)
    assert "pkg:package" not in before
    result = package.custom_xml_parts.apply_bindings()
    assert "rich_text" in [entry.code for entry in result.skipped]
    assert _text(package) == before and "pkg:package" not in _text(package, bindings="surface")


@pytest.mark.parametrize("tag", ["od:xpath=x1&amp;od:ContentType=application/xhtml+xml", "od:xpath=x1&amp;od:progid=Word.Document"])
def test_a_tag_that_says_xhtml_or_a_document_decides(tag: str) -> None:
    """Read as stored (WD REQ-509), and so not filled with the markup."""
    package = document(control(p(r("old")), kind=f'<w:tag w:val="{tag}"/>'), f"<a><v>{escape('<p>markup</p>')}</v></a>")
    before = _text(package)
    [entry] = package.custom_xml_parts.apply_bindings().skipped
    assert entry.code == "rich_text" and _text(package, bindings="surface") == before == "old\n"


# -- no call makes one (rule 8) ------------------------------------------------------------------------


INNER = f'<w:sdt xmlns:w="{W_NS}"><w:sdtPr/><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>'


def _refused(call: Any) -> None:
    with pytest.raises(BindingError) as caught:
        call()
    assert caught.value.code in ("binding.nested_control", "binding.one_paragraph")


@pytest.mark.parametrize("prefix", ["w", "w15"])
@pytest.mark.parametrize("kind", ["", "<w:text/>", "<w:date/>"])
def test_no_control_goes_inside_a_linked_one(prefix: str, kind: str) -> None:
    flat = f'<w:p xmlns:w="{W_NS}">{INNER}</w:p>'
    for body in (control(p(r("held")), kind=kind, prefix=prefix), p(r("beside "), control(r("held"), kind=kind, prefix=prefix), r(" after"))):
        package = document(body)
        paragraph = package.body.paragraphs[0]
        start = paragraph.text.index("held")
        before = to_xml(package.main_document_part.contents)
        inside = Range(paragraph, start + 1, start + 3)
        _refused(lambda span=inside: span.insert_content_control())
        _refused(lambda at=Range(paragraph, start + 2, start + 2): at.insert_content_control())
        _refused(lambda span=inside: span.insert_ooxml(flat, location="Before"))
        if start == 0:
            _refused(paragraph.insert_content_control)
            _refused(lambda: paragraph.insert_xml(flat, location="End"))
            _refused(lambda: paragraph.insert_ooxml(flat, location="Start"))
        assert to_xml(package.main_document_part.contents) == before
        if start:  # beside it, or round it, is no inside
            Range(paragraph, 0, 3).insert_content_control()
            paragraph.insert_xml(flat, location="End")
            assert len(package.body.content_controls) == 3


def test_a_linked_document_and_a_repeating_section_take_one() -> None:
    package = document(control(p(r("held")), prefix="w15"), f"<a><v>{escape(_flat_opc('NEW'))}</v></a>")
    Range(package.body.paragraphs[0], 0, 2).insert_content_control()
    assert len(package.body.content_controls) == 2
    package = document(control(p(r("held")), kind="<w15:repeatingSection/>", prefix="w15"))
    package.body.paragraphs[0].insert_content_control()
    assert len(package.body.content_controls) == 2


def test_a_rich_text_w15_link_is_taken_only_to_a_whole_document() -> None:
    """To plain text, Word drops the inner control and says nothing (``w15-para``; docx4j-core-ts's rule too)."""
    data = f"<a><v>VALUE</v><w>{escape(_flat_opc('NEW'))}</w></a>"
    package = document(control(p(r("a "), control(r("in"), "")), "/a/w", prefix="w15"), data)
    mapping = package.body.content_controls[0].xml_mapping
    [part] = [part for part in package.custom_xml_parts.items if part.get_xml().startswith("<a")]
    _refused(lambda: mapping.set_mapping("/a/v", "", part))
    _refused(lambda: mapping.set_mapping_by_node(part.select_single_node("/a/v")))
    assert mapping.xpath == "/a/w"
    assert mapping.set_mapping("/a/w", "", part) and mapping.set_mapping_by_node(part.select_single_node("/a/w"))


def test_a_control_that_holds_another_takes_no_link() -> None:
    for body in (control(p(r("a"), control(r("in"), "")), ""), p(control(r("a") + control(r("in"), ""), "")), control(LINKED, "")):
        package = document(body)
        outer = package.body.content_controls[0]
        before = to_xml(outer.element)
        _refused(lambda outer=outer: outer.xml_mapping.set_mapping("/a/v", "", package.custom_xml_parts.items[0]))
        assert to_xml(outer.element) == before and not outer.xml_mapping.is_mapped
        inner = package.body.content_controls[1]
        assert inner.xml_mapping.set_mapping("/a/v", "", inner.xml_mapping.custom_xml_part or package.custom_xml_parts.items[0])
