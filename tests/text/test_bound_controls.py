"""A bound content control read as Word shows it. CR-014 phase 1d, WD REQ-509.

The oracle is Word 365: the text of its own saves of the probes (``tests/fixtures/opendope-cr072/word.json``), and what
its rounds ``cr049-w0`` to ``-w2`` did with controls round cells, rows and tables. docx4j's ``BoundControlTextTest``
(``ff218c2e7``, ``c76369b03``) and ``XPathEnhancerTest`` are among them.
"""

from __future__ import annotations

import datetime
import json
import logging
from html import escape
from pathlib import Path
from typing import Any

import pytest
from mini_docx import MiniDocx

from docx4j_py import load
from docx4j_py.model.text import extract, markdown, plain_text
from docx4j_py.model.text import extractor as extractor_module
from docx4j_py.model.text.bound_values import RepeatedItem, repeat_base
from docx4j_py.model.text.result import TextWarning

FIXTURES = Path(__file__).parent.parent / "fixtures"
WORD: dict[str, list[str]] = json.loads((FIXTURES / "opendope-cr072" / "word.json").read_text(encoding="utf-8"))
DIFFERS = TextWarning.SDT_BINDING_DIFFERS
STORE = "{5B2D8E10-3C4F-4A61-9D27-0F1E2D3C4B5A}"
OTHER_STORE = "{5B2D8E10-3C4F-4A61-9D27-0F1E2D3C4B5B}"

#: Lines this reads otherwise than Word's save has them, by what they start with, and why.
DECIDED = {
    # typed over by hand while the file was open in Word
    "opendope-cr058/bind-plain": {"B1 ": "B1 inline, stale surface: B1_XML_VALUE (end)"},
    # Word's own fault: it rewrote the inner bindings to a prefix it doesn't declare, and emptied them (docx4j CR-072 D2)
    "opendope-cr072/bind-repeating": {
        "Item: RS_ITEM_STALE": "Item: RS_ITEM_A",
        "Item:      ": "Item: RS_ITEM_B",
    },
    # Word's five-space filler for an empty value is no text of the document's
    "opendope-cr058/typed-controls-dates": {"DF10 ": "DF10 format d MMMM yyyy, en-AU, XML empty:  (end)"},
}


def lines(package: Any, **options: Any) -> list[str]:
    return plain_text(extract(package, **options)).splitlines()


def expected(name: str) -> list[str]:
    """Word's lines, but for those of :data:`DECIDED`; the third of ``bind-repeating``'s items is ``RS_ITEM_C``."""
    decided = DECIDED.get(name, {})
    out = [next((ours for start, ours in decided.items() if line.startswith(start)), line) for line in WORD[name]]
    if name.endswith("/bind-repeating"):
        out[out.index("Item: RS_ITEM_B", out.index("Item: RS_ITEM_B") + 1)] = "Item: RS_ITEM_C"
    return out


# ---------------------------------------------------------------------------
# Word's own readings
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("name", WORD)
def test_the_text_is_what_word_shows(name):
    package = load(FIXTURES / f"{name}.docx")
    if "typed-controls-" in name:
        # Word converts a stored instant to its machine's zone, UTC+11 here; this package only where asked
        package.bound_dates_converted_as_word = True
        package.date_time_zone = datetime.timezone(datetime.timedelta(hours=11))
    assert lines(package) == expected(name)


def test_a_stored_time_is_shown_as_stored_unless_asked():
    """docx4j CR-072 D1: one document gives one text everywhere."""
    text = plain_text(extract(load(FIXTURES / "opendope-cr058/typed-controls-dates.docx")))
    assert "3:05 PM (end)" in text and "15:05 (end)" in text
    assert "22 Oktober 2026 (end)" in text and "Thursday, 22 October 2026 (end)" in text
    assert "not-a-date (end)" in text and "2026-13-45 (end)" in text


@pytest.mark.parametrize("name", WORD)
def test_the_surface_is_still_there_and_the_package_is_unchanged(name):
    """``bindings: surface`` reads what the document stores, with the same warnings; a reading writes nothing (REQ-204)."""
    package = load(FIXTURES / f"{name}.docx")
    before = package.save(check=False)
    bound = extract(package)
    surface = extract(package, bindings="surface")
    assert package.save(check=False) == before
    stale = [w for w in bound.warnings if w.kind == DIFFERS]
    # an item this read again adds none of its own: it is at the address of the first
    assert {w.address for w in surface.warnings if w.kind == DIFFERS} == {w.address for w in stale}
    if name.endswith("bind-repeating-zero") or "zero-items" in name:
        assert not stale
    else:
        assert stale and plain_text(surface) != plain_text(bound)


#: What ``apply_bindings`` fills: it leaves a repeating section's items, a flat OPC value and a run-level ``w:richText``
#: alone, and doesn't bind the document properties (CR-003 section 4).
BOUND_ALIKE = ["bind-plain", "bind-plain-no-part", "bind-plain-two-parts", "typed-controls-dates", "typed-controls-twelve"]


@pytest.mark.parametrize(
    "name", [*(f"opendope-cr058/{n}" for n in BOUND_ALIKE), "opendope-cr072/typed-controls-p-prefix", "opendope-cr072/typed-controls"]
)
def test_what_apply_bindings_writes_is_what_was_read(name):
    """docx4j ``theGeneratorAgrees``: the text after the bind, read with no binding, is the text before it."""
    package = load(FIXTURES / f"{name}.docx")
    before = plain_text(extract(package, placeholders=False))
    package.custom_xml_parts.apply_bindings()
    after = extract(package, bindings="surface", placeholders=False)
    assert plain_text(after) == before
    assert DIFFERS not in [w.kind for w in extract(package).warnings]


# ---------------------------------------------------------------------------
# made documents
# ---------------------------------------------------------------------------


W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"'


def binding(xpath: str, prefix: str = "w", store: str = STORE) -> str:
    return f'<{prefix}:dataBinding w:prefixMappings="" w:xpath="{escape(xpath)}" w:storeItemID="{store}"/>'


def control(kind: str, xpath: str, content: str, prefix: str = "w", store: str = STORE) -> str:
    pr = f"<w:sdtPr>{binding(xpath, prefix, store)}{kind}</w:sdtPr>"
    return f"<w:sdt {W15}>{pr}<w:sdtContent>{content}</w:sdtContent></w:sdt>"


def section(xpath: str, *items: str) -> str:
    inner = "".join(
        f"<w:sdt><w:sdtPr><w15:repeatingSectionItem/></w:sdtPr><w:sdtContent>{i}</w:sdtContent></w:sdt>" for i in items
    )
    return control("<w15:repeatingSection/>", xpath, inner, "w15")


def p(runs: str, properties: str = "") -> str:
    return f"<w:p>{f'<w:pPr>{properties}</w:pPr>' if properties else ''}{runs}</w:p>"


def r(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


def tc(*content: str) -> str:
    return f"<w:tc>{''.join(content)}</w:tc>"


def tbl(*rows: str) -> str:
    grid = '<w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="900"/></w:tblGrid>'
    return f"<w:tbl><w:tblPr/>{grid}{''.join(rows)}</w:tbl>"


def tr(*cells: str) -> str:
    return f"<w:tr>{''.join(cells)}</w:tr>"


def document(body: str, *stores: str) -> Any:
    """A document over one custom XML part, or two."""
    made = MiniDocx.body(body.replace("<w:body>", ""))
    relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    for n, (store, xml) in enumerate(zip((STORE, OTHER_STORE), stores, strict=False), 1):
        made.relationship(f"rIdXml{n}", f"{relationships}/customXml", f"../customXml/item{n}.xml")
        made.entry(f"customXml/item{n}.xml", None, xml)
        made.entry(
            f"customXml/_rels/item{n}.xml.rels",
            None,
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{relationships}/customXmlProps" Target="itemProps{n}.xml"/></Relationships>',
        )
        made.entry(
            f"customXml/itemProps{n}.xml",
            "application/vnd.openxmlformats-officedocument.customXmlProperties+xml",
            f'<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="{store}"/>',
        )
    return made.load()


def text(body: str, *stores: str, **options: Any) -> str:
    return plain_text(extract(document(body, *stores), **options))


TEXT = "<w:text/>"
VALUE = "<a><v>VALUE</v></a>"


# -- which controls, and what they show ------------------------------------------------


@pytest.mark.parametrize("kind", ["", "<w:richText/>", TEXT])
def test_plain_text_to_word_whatever_its_type(kind):
    assert text(p(control(kind, "/a/v", r("old"))), VALUE) == "VALUE\n"


def test_the_ones_left_as_stored():
    """OpenDoPE's XHTML and flat OPC, where the tag decides; a picture; a binding that selects nothing."""
    for tag in ("od:xpath=x1&amp;od:ContentType=application/xhtml+xml", "od:xpath=x1&amp;od:progid=Word.Document"):
        assert text(p(control(f'<w:tag w:val="{tag}"/>', "/a/v", r("old"))), VALUE) == "old\n"
    assert text(p(control('<w:tag w:val="od:xpath=x1"/>', "/a/v", r("old"))), VALUE) == "VALUE\n"
    assert text(p(control("<w:picture/>", "/a/v", r("old"))), VALUE) == "old\n"
    assert text(p(control("", "/a/other", r("old"))), VALUE) == "old\n"


LIST = '<w:listItem w:displayText="First" w:value="1"/><w:listItem w:value="second"/>'


@pytest.mark.parametrize("kind", ["dropDownList", "comboBox"])
@pytest.mark.parametrize(("value", "shown"), [("1", "First"), ("second", "second"), ("9", "9")])
def test_a_list_shows_the_item_the_value_matches(kind, value, shown):
    """An item with no ``w:displayText`` shows its value (docx4j ``ListControls.displayTextFor``), bound too."""
    package = document(p(control(f"<w:{kind}>{LIST}</w:{kind}>", "/a/v", r("old"))), f"<a><v>{value}</v></a>")
    assert plain_text(extract(package)) == f"{shown}\n"
    package.custom_xml_parts.apply_bindings()
    assert plain_text(extract(package, bindings="surface")) == f"{shown}\n"


def test_a_check_boxs_own_characters():
    """The character it declares for its state; and one in a symbol font that shows its state already raises nothing."""
    box = (
        '<w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="00FE" w14:font="Wingdings"/>'
        '<w14:uncheckedState w14:val="00A8" w14:font="Wingdings"/></w14:checkbox>'
    )
    symbol = '<w:r><w:sym w:font="Wingdings" w:char="00A8"/></w:r>'
    result = extract(document(p(control(box, "/a/v", symbol)), "<a><v>false</v></a>"))
    assert result.blocks[0].text == "\u00a8" and result.warnings == []
    assert text(p(control(box, "/a/v", r("old"))), "<a><v>1</v></a>") == "\u00fe\n"
    assert text(p(control("<w14:checkbox/>", "/a/v", r("old"))), "<a><v>true</v></a>") == "\u2612\n"
    assert text(p(control("<w14:checkbox/>", "/a/v", r("old"))), "<a><v>maybe</v></a>") == "\u2610\n"


#: What Word did with a box bound to each, rounds ``cr014-cb`` and ``cr049-d`` (CR-049 section 13.2); None is as stored.
WORDS_BOXES = {
    True: ["true", "1"],
    False: [
        *("", "false", "0", "on", "On", "off", "yes", "no", "True", "TRUE", "2", "-1", "maybe", " true ", "true ", "\ttrue\t"),
        *("\n", "\n1\n", "\nfalse\n", "\nmaybe\n", "\n    true\n  "),
    ],
    None: ["\ntrue\n", "\ntrue", "true\n"],
}


@pytest.mark.parametrize("stored", [True, False])
@pytest.mark.parametrize(("ticked", "value"), [(ticked, value) for ticked, values in WORDS_BOXES.items() for value in values])
def test_a_check_box_is_ticked_as_word_ticks_it(ticked, value, stored):
    """Read and bound alike: filling the control changes nothing that was read."""
    box = f'<w14:checkbox><w14:checked w14:val="{int(stored)}"/></w14:checkbox>'
    package = document(p(control(box, "/a/v", r("\u2612" if stored else "\u2610"))), f"<a><v>{value}</v></a>")
    shown = "\u2612" if (stored if ticked is None else ticked) else "\u2610"
    result = extract(package)
    assert plain_text(result) == f"{shown}\n"
    assert [w.kind for w in result.warnings] == ([DIFFERS] if ticked not in (None, stored) else [])
    bound = package.custom_xml_parts.apply_bindings()
    [entry] = bound.skipped if ticked is None else bound.applied
    assert entry.value == value and (entry.code == "checkbox_line_feeds") is (ticked is None)
    [view] = package.body.content_controls
    assert view.checkbox_content_control.is_checked is (stored if ticked is None else ticked)
    assert plain_text(extract(package, bindings="surface")) == f"{shown}\n"


@pytest.mark.parametrize("value", [True, False])
def test_fill_writes_a_bool_as_xml_has_it(value):
    """It wrote ``True``, which Word reads as unticked; in a repeat's entries too."""
    boxes = control("<w14:checkbox/>", "/a/v", r("\u2610")) + control(TEXT, "/a/v", r("old"))
    package = document(p(boxes) + section("/a/i", own(1)), "<a><v>0</v><i><n>one</n></i></a>")
    package.custom_xml_parts.fill({"/a/v": value, "/a/i": [{"n": value}, {"n": 1}]})
    said = "true" if value else "false"
    assert package.body.content_controls[0].checkbox_content_control.is_checked is value
    assert package.body.content_controls[1].text == said
    data = package.custom_xml_parts.items[0].get_xml()
    assert f"<v>{said}</v><i><n>{said}</n></i><i><n>1</n></i>" in data


def test_a_position_condition_is_never_a_value():
    """OpenDoPE's ``od:RptPosCon`` (WD REQ-525), though its XPath here selects a node."""
    condition = control(TEXT, "/a/v", r("old")).replace("<w:sdtPr>", '<w:sdtPr><w:tag w:val="od:RptPosCon=R1"/>', 1)
    result = extract(document(p(condition), VALUE))
    assert plain_text(result) == "old\n" and result.warnings == []


def test_an_empty_value_shows_the_placeholder_whatever_the_type():
    empty = "<a><v/></a>"
    for kind in ("", TEXT, '<w:date><w:dateFormat w:val="d MMMM yyyy"/></w:date>', f"<w:dropDownList>{LIST}</w:dropDownList>"):
        assert text(p(control(f"<w:showingPlcHdr/>{kind}", "/a/v", r("Click here"))), empty) == "Click here\n"
        assert text(p(r("[") + control(kind, "/a/v", r("old")) + r("]")), empty) == "[]\n"


def test_a_control_showing_its_value_raises_nothing():
    assert extract(document(p(control("", "/a/v", r("VALUE"))), VALUE)).warnings == []
    assert [w.kind for w in extract(document(p(control("", "/a/v", r("old"))), VALUE)).warnings] == [DIFFERS]


# -- at block level --------------------------------------------------------------------


def test_a_blocks_value_keeps_its_paragraphs_style_and_number():
    """docx4j ``cellsAndNumberedParagraphs``; the numbers after it count it."""
    numbered = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
    body = p(r("one"), numbered) + control("", "/a/v", p(r("old"), numbered) + p(r("older"))) + p(r("three"), numbered)
    package = document(body, VALUE)
    assert plain_text(extract(package)) == "1.\tone\n2.\tVALUE\n3.\tthree\n"
    package = document(control("", "/a/v", p(r("old"), '<w:pStyle w:val="Heading2"/>')), VALUE)
    block = extract(package).blocks[0]
    assert (block.text, block.style, block.address) == ("VALUE", "Heading2", "body/0")


def test_a_block_holding_no_paragraph_is_one():
    assert text(control(TEXT, "/a/v", "") + p(r("next")), VALUE) == "VALUE\nnext\n"


@pytest.mark.parametrize(("name", "kind"), [("binding-cr049-w2/tbl-one-old", "TABLE"), ("binding-cr049/block-one", "PARAGRAPH")])
def test_round_a_table_of_one_cell_that_cell(name, kind):
    """Round ``cr049-w2``: Word opens a table of one cell silently, the value in it."""
    result = extract(load(FIXTURES / f"{name}.docx"))
    block = next(b for b in result.blocks if b.kind == "TABLE" or b.text == "NEWVALUE")
    assert block.kind == kind
    if kind == "TABLE":
        assert [[cell.blocks[0].text for cell in row.cells] for row in block.rows] == [["NEWVALUE"]]
        address = block.rows[0].cells[0].blocks[0].address
        assert address.startswith(block.address + "/") and address.count("/") == block.address.count("/") + 3
    assert "OLD" not in plain_text(result)


# -- cells and rows --------------------------------------------------------------------


def test_a_cells_value_is_its_text():
    """docx4j ``cellsAndNumberedParagraphs``: one paragraph, at the address the stored one has."""
    row = tr(control("", "/a/v", tc(p(r("old")), p(r("older")))), tc(p(r("beside"))))
    package = document(tbl(row) + p(""), VALUE)
    assert plain_text(extract(package)).startswith("VALUE\tbeside\n")
    for options in ({}, {"bindings": "surface"}):
        cell = extract(package, **options).blocks[0].rows[0].cells[0]
        assert cell.blocks[0].address == "body/0/0/0/0/0"


def test_a_cell_that_holds_a_table_is_read_as_stored():
    """Word keeps the value alone, repairing the file (CR-049 section 15)."""
    nested = tbl(tr(tc(p(r("n1"))), tc(p(r("n2")))))
    row = tr(control("", "/a/v", tc(nested, p(r("old")))), tc(p(r("beside")), nested, p("")))
    out = extract(document(tbl(row) + p(""), VALUE))
    cells = out.blocks[0].rows[0].cells
    assert [b.kind for b in cells[0].blocks] == ["TABLE", "PARAGRAPH"] and [w.kind for w in out.warnings] == [DIFFERS]
    assert "VALUE" not in plain_text(out)
    assert [b.kind for b in cells[1].blocks] == ["PARAGRAPH", "TABLE", "PARAGRAPH"]


def stored(name: str) -> list[str]:
    """A round's file read as it stores its text: each ``w:t`` in the control."""
    result = extract(load(FIXTURES / f"{name}.docx"), bindings="surface")
    return plain_text(result).splitlines()


@pytest.mark.parametrize(
    "name",
    [
        *(f"binding-cr049/{name}" for name in ("tr-pair", "tr-pair-none", "tr-pair-rich", "tr-rows", "tr-single", "tr-empty", "tc-cells")),
        *(f"binding-cr049-w2/{name}" for name in ("tbl-first", "tbl-last", "tbl-first-one", "tbl-merged", "tbl-para", "tr-first")),
    ],
)
def test_round_a_row_or_several_cells_the_stored_text(name):
    """Word's repair of such a file deletes the other cells' text, so every cell is read, and the warning raised (CR-049 section 13)."""
    result = extract(load(FIXTURES / f"{name}.docx"))
    assert plain_text(result).splitlines() == stored(name)
    assert [w.kind for w in result.warnings] == [DIFFERS]
    assert result.metadata["repaired"] == "none"


@pytest.mark.parametrize("name", ["same-tr-pair", "same-tr-rows", "same-tc-cells", "d4j-tr-pair", "tr-empty-plc"])
def test_no_warning_where_the_cells_text_is_the_value(name):
    result = extract(load(FIXTURES / f"binding-cr049/{name}.docx"))
    assert plain_text(result).splitlines() == stored(f"binding-cr049/{name}")
    assert result.warnings == []


def test_a_date_round_several_cells_is_read_as_stored_too():
    when = '<w:date><w:dateFormat w:val="d MMMM yyyy"/><w:lid w:val="en-US"/></w:date>'
    square = tbl(tr(tc(p(r("old"))), tc(p(r("keep")))))
    out = extract(document(control(when, "/a/v", square) + p(""), "<a><v>2026-12-29</v></a>"))
    assert plain_text(out) == "old\tkeep\n\n" and [w.kind for w in out.warnings] == [DIFFERS]


@pytest.mark.parametrize("prefix", ["w", "w15"])
@pytest.mark.parametrize("last", ["table", "paragraph"])
def test_a_table_of_one_cell_and_a_paragraph_the_stored_text(last, prefix):
    """Word repairs it and keeps the last with the value (round ``cr049-d``; CR-049 section 14)."""
    table, beside = tbl(tr(tc(p(r("cell"))))), p(r("beside"))
    package = document(control(TEXT, "/a/v", beside + table if last == "table" else table + beside, prefix) + p(""), VALUE)
    out = extract(package)
    assert sorted(plain_text(out).split()) == ["beside", "cell"] and [w.kind for w in out.warnings] == [DIFFERS]


def test_a_cell_the_view_leaves_out_counts():
    """Word repairs the file for the cells that are there, whatever the view shows."""
    gone = '<w:tr><w:trPr><w:del w:id="9" w:author="A" w:date="2026-12-30T00:00:00Z"/></w:trPr>' + tc(p("")) + "</w:tr>"
    package = document(control("", "/a/v", tbl(tr(tc(p(r("old")))), gone)) + p(""), VALUE)
    assert plain_text(extract(package)).splitlines()[0] == "old"


# -- repeating sections ----------------------------------------------------------------

THREE = "<a><i><n>one</n></i><i><n>two</n></i><i><n>three</n></i></a>"


def own(n: int) -> str:
    return p(r(f"own {n}: ") + control(TEXT, f"/a/i[{n}]/n", r("old")))


def test_stored_items_keep_their_own_text():
    """docx4j ``storedItemsKeepTheirOwnText``; an item past the last node is left out (round ``delcount-w2``, sm1)."""
    assert text(section("/a/i", own(1), own(2), own(3)), THREE) == "own 1: one\nown 2: two\nown 3: three\n"
    assert text(section("/a/i", own(1), own(2)), THREE) == "own 1: one\nown 2: two\nown 1: three\n"
    fewer = document(section("/a/i", own(1), own(2), own(3)), "<a><i><n>one</n></i></a>")
    assert plain_text(extract(fewer)) == "own 1: one\n"
    assert plain_text(extract(fewer, bindings="surface")) == "own 1: old\nown 2: old\nown 3: old\n"
    none = document(section("/a/i", own(1), own(2)), "<a/>")
    assert plain_text(extract(none)) == "own 1: old\nown 2: old\n" and extract(none).warnings == []


def test_a_section_in_a_section():
    """docx4j ``nestedSectionsAndRows``."""
    inner = section("/a/i[1]/s", p(r("- ") + control(TEXT, "/a/i[1]/s[1]", r("old"))))
    body = section("/a/i", p(control(TEXT, "/a/i[1]/n[1]", r("old"))) + inner)
    xml = "<a><i><n>one</n><s>x</s><s>y</s></i><i><n>two</n><s>z</s></i><i><n>three</n><s>p</s><s>q</s><s>r</s></i></a>"
    assert text(body, xml) == "one\n- x\n- y\ntwo\n- z\nthree\n- p\n- q\n- r\n"


def test_rows_repeat():
    """docx4j ``nestedSectionsAndRows``."""
    row = tr(tc(p(control(TEXT, "/a/i[1]/n", r("old")))), tc(p(control(TEXT, "/a/i[1]/v", r("old")))))
    out = text(tbl(section("/a/i", row)) + p(""), "<a><i><n>one</n><v>1</v></i><i><n>two</n><v>2</v></i></a>")
    assert out.startswith("one\t1\ntwo\t2\n")


def test_a_list_in_a_repeated_item_is_numbered_on():
    numbered = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
    item = p(control(TEXT, "/a/i[1]/n", r("old")), numbered)
    assert text(section("/a/i", item) + p(r("last"), numbered), THREE) == "1.\tone\n2.\ttwo\n3.\tthree\n4.\tlast\n"


def test_an_item_is_bound_within_its_node():
    """Each node's own, wherever it is: the second group's items aren't the first's; another store's path is its own."""
    grouped = "<a><g><i><n>1</n></i><i><n>2</n></i></g><g><i><n>3</n></i></g></a>"
    item = p(control(TEXT, "/a/g/i[1]/n", r("old")))
    assert text(section("/a/g/i", item), grouped) == "1\n2\n3\n"
    item = p(control(TEXT, "/a/i[1]/n", r("old")) + r(" ") + control(TEXT, "/a/i[1]/n", r("old"), store=OTHER_STORE))
    assert text(section("/a/i", item), THREE, "<a><i><n>same</n></i></a>") == "one same\ntwo same\nthree same\n"
    # a name that only starts as the section's ends: docx4j's generator writes "NaN" for the second (a subtraction)
    for name in ("in", "i-total", "i.x", "i_y"):
        item = p(control(TEXT, "/a/i[1]/n", r("old")) + r(" ") + control(TEXT, f"/a/{name}[1]", r("old")))
        store = THREE.replace("</a>", f"<{name}>all</{name}></a>")
        assert text(section("/a/i", item), store) == "one all\ntwo all\nthree all\n"


def test_an_item_read_again_is_in_no_paragraphs_text():
    """core-ts CR-012 section 27.2: its text has no offset in ``Paragraph.text``, so nobody edits the first item for it."""
    blocks = extract(document(section("/a/i", own(1)), THREE)).blocks
    assert [b.text for b in blocks] == ["own 1: one", "own 1: two", "own 1: three"]
    assert blocks[0].runs[0].office_offset == 0
    assert [run.office_offset for b in blocks[1:] for run in b.runs] == [None] * sum(len(b.runs) for b in blocks[1:])


def test_a_small_file_with_a_large_store_stays_bounded(monkeypatch, caplog):
    many = "<a>" + "<i><n>value</n></i>" * 1000 + "</a>"
    package = document(section("/a/i", own(1)), many)
    assert len(extract(package).blocks) == 1000
    for name, left in (("REPEAT_BUDGET", 500), ("CHARACTER_BUDGET", 500)):
        with monkeypatch.context() as patch, caplog.at_level(logging.WARNING, logger=extractor_module.__name__):
            patch.setattr(extractor_module, name, left)
            caplog.clear()
            assert 10 < len(extract(package).blocks) < 100
            assert [record.message.split(":")[0] for record in caplog.records] == ["Too many repeated items to read"]


@pytest.mark.parametrize(
    ("base", "xpath", "rest"),
    [
        # docx4j's XPathEnhancerTest, whose /prefix[12]/further is here ./further from the twelfth
        ("/prefix", "/prefix", ""),
        ("/prefix", "/prefix/further/@hand", "/further/@hand"),
        ("/prefix", "/prefix/further[last()]", "/further[last()]"),
        ("/prefix", "/prefix[1]/further", "[1]/further"),
        ("/doc[17]/baskets/basket", "/doc[17]/baskets/basket/hay", "/hay"),
        ("/yaml/schemas[1]/*[1]", "/yaml/schemas[1]/*[1]/properties[1]", "[1]/properties[1]"),
        ("/prefix", "/prefix[@type='last()']/further", None),
        ("/prefix", "/", None),
        ("/prefix", "/prefi/x", None),
        ("/prefix", "/prefixed/x", None),
        ("/prefix", "/prefix-total[1]", None),
        ("/prefix", "/prefix.x", None),
        ("/prefix", "/prefix[last()]/further", None),
        ("/prefix", "/prefix[position()=last()]/further", None),
        ("/prefix", "/prefix[@type='a]'][last()]/further", None),
    ],
)
def test_an_xpath_within_an_item(base, xpath, rest):
    root = object()
    found = RepeatedItem(repeat_base(base), root, None).within(xpath, root)
    assert found == (None if rest is None else f"self::node(){rest}")


# -- a rich-text control's document ----------------------------------------------------


def flat_opc(body: str, declaration: str = '<?xml version="1.0" standalone="yes"?>') -> str:
    """A ``pkg:package`` whose document is this, escaped as a node's text."""
    ns = "http://schemas.openxmlformats.org"
    return escape(
        f'{declaration}<?mso-application progid="Word.Document"?>'
        '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'
        '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">'
        f'<pkg:xmlData><Relationships xmlns="{ns}/package/2006/relationships"><Relationship Id="rId1" '
        f'Type="{ns}/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
        '</pkg:xmlData></pkg:part><pkg:part pkg:name="/word/document.xml" pkg:contentType="'
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>'
        f'<w:document xmlns:w="{ns}/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>'
        "</pkg:xmlData></pkg:part></pkg:package>"
    )


def rich(content: str, kind: str = "") -> str:
    return control(kind, "/a/v", content, "w15")


@pytest.mark.parametrize("kind", ["", "<w:richText/>"])
def test_rich_text_bound_by_w15_is_its_document(kind):
    """Word shows the flat OPC document's content (round ``delcount-w2``, sm2); docx4j still reads the surface."""
    store = f"<a><v>{flat_opc(p(r('First')) + tbl(tr(tc(p(r('x'))), tc(p(r('y'))))) + p(r('Last')))}</v></a>"
    package = document(p(r("before")) + rich(p(r("old")), kind) + p(r("after")), store)
    result = extract(package)
    assert plain_text(result) == "before\nFirst\nx\ty\nLast\nafter\n"
    assert [b.address for b in result.blocks][1] == "body/1/binding:0/body/0"
    assert {b.story for b in result.blocks} == {"MAIN"}
    assert [(w.kind, w.address) for w in result.warnings] == [(DIFFERS, "body/1")]
    assert plain_text(extract(package, bindings="surface")) == "before\nold\nafter\n"


def test_a_document_in_a_paragraph_and_in_a_cell():
    store = f"<a><v>{flat_opc('<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r></w:p>')}</v></a>"
    package = document(p(r("a ") + rich(r("old")) + r(" z")), store)
    assert plain_text(extract(package)) == "a bold z\n"
    assert markdown(package) == "a **bold** z\n"
    out = text(tbl(tr(rich(tc(p(r("old")))), tc(p(r("beside"))))) + p(""), store)
    assert out.startswith("bold\tbeside\n")
    # a run-level control holds one paragraph: a document of more is left as stored, with the warning
    two = document(p(rich(r("old"))), f"<a><v>{flat_opc(p(r('1')) + p(r('2')))}</v></a>")
    assert plain_text(extract(two)) == "old\n"
    assert [w.kind for w in extract(two).warnings] == [DIFFERS]


def test_a_documents_declaration_and_what_is_no_document():
    declared = '<?xml version="1.0" encoding="utf-16"?>'  # what .NET writes in a string
    assert text(rich(p(r("old"))), f"<a><v>{flat_opc(p(r('New')), declared)}</v></a>") == "New\n"
    unreadable = escape("<pkg:package xmlns:pkg='http://schemas.microsoft.com/office/2006/xmlPackage'>")
    result = extract(document(rich(p(r("old"))), f"<a><v>{unreadable}</v></a>"))
    assert plain_text(result) == "old\n" and result.warnings == []
    # no document at all is text, which Word shows (``cr014-nc``, ``w15-alone``; CR-049 section 15)
    for value in ("VALUE", ""):
        result = extract(document(rich(p(r("old"))), f"<a><v>{value}</v></a>"))
        assert plain_text(result) == f"{value}\n" and [w.kind for w in result.warnings] == [DIFFERS]
    assert text(rich(p(r("old")), "<w:text/>"), VALUE) == "VALUE\n"  # typed, it is text
    # w:dataBinding shows the markup itself (the probe's RT1)
    shown = text(control("", "/a/v", p(r("old"))), f"<a><v>{flat_opc(p(r('New')))}</v></a>")
    assert shown.startswith("<?xml") and "New" in shown


# -- the readers over the text model ---------------------------------------------------


def test_the_content_apis_text_stays_the_documents():
    """``Paragraph.text`` reads what the document holds, as Office JS does; Markdown and the outline what Word shows."""
    package = document(control("", "/a/v", p(r("old"), '<w:pStyle w:val="Heading1"/>')) + p(control("", "/a/v", r("old"))), VALUE)
    assert package.body.paragraphs[0].text == "old"
    assert package.body.content_controls[0].text == "old"
    assert "VALUE" in package.body.to_markdown() and "old" not in package.body.to_markdown()
    package.custom_xml_parts.apply_bindings()
    assert package.body.paragraphs[0].text == "VALUE"
