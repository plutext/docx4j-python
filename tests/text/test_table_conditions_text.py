"""Text a table style hides or shows, read as Word reads it, by both readers. CR-008 Phase C.

The oracle is Word's (``tests/fixtures/table-conditions/README.md``): the
portfolio's round ``toggle-w1``, docx4j-core-ts's check 82 (Office JS's own
answers) and this repository's round ``cr008-w1`` (what Word drew). Then
docx4j's ``TableContextTextTest``, ported, and what the walk itself has to get
right: the views, a nested table, a text box, the offsets, an edit.

In 0.2.0 no reader passed the table, so text its style hides was read, and
text whose toggles cancel was left out: ``toggle-w1``'s T09 to T12.
"""

from __future__ import annotations

import csv
import hashlib
import io
import json
from collections.abc import Iterator
from pathlib import Path
from typing import Any

import pytest

from docx4j_py import create_package, load
from docx4j_py.fragments import wml
from docx4j_py.model import revisions
from docx4j_py.model.table import TableContextTracker
from docx4j_py.model.text import extract, extract_resolved, markdown, plain_text
from docx4j_py.model.values import is_on

ROOT = Path(__file__).resolve().parent.parent.parent
FIXTURES = ROOT / "tests" / "fixtures" / "table-conditions"
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

#: Check 82's three files, with Office JS's answers.
CHECK_82 = {
    "82a-toggle-styles": FIXTURES / "toggle-w1" / "tg1-styles.docx",
    "82b-toggle-defaults": FIXTURES / "toggle-w1" / "tg2-defaults.docx",
    "82c-table-vanish": FIXTURES / "check82" / "82-table-vanish.docx",
}


def office_js(job: str) -> dict[str, Any]:
    return json.loads((FIXTURES / "check82" / f"{job}.check-result.json").read_text(encoding="utf-8"))


def blocks_of(blocks: Any) -> Iterator[Any]:
    """Every block, those in a table's cells too."""
    for block in blocks:
        yield block
        for row in block.rows:
            for cell in row.cells:
                yield from blocks_of(cell.blocks)


def test_the_fixtures_are_the_copied_files() -> None:
    listed = {}
    for line in (FIXTURES / "SHA1SUMS").read_text(encoding="utf-8").splitlines():
        digest, name = line.split("  ", 1)
        listed[name] = digest
    present = {str(p.relative_to(FIXTURES)): p for p in FIXTURES.rglob("*") if p.is_file()}
    assert sorted(present) == sorted([*listed, "README.md", "SHA1SUMS"])
    assert {name: hashlib.sha1(present[name].read_bytes()).hexdigest() for name in listed} == listed


# ---------------------------------------------------------------- Word's rounds


#: docx4j ``ToggleWordTest``: the tokens Word hides, and every token of both probes.
WORD_HIDDEN = {
    "T00_DIRECT_HIDDEN", "T02_P_ONLY", "T03_C_ONLY", "T04_C_CHAIN", "T05_P_CHAIN", "T06_P_C_DIRECT_ON",
    "T08_P_C_FALSE", "T10_TBL_ONLY", "T12_TBL_P_C",
    "D01_DEFAULTS_ONLY", "D02_DEFAULTS_AND_P", "D03_DEFAULTS_AND_C", "D04_DEFAULTS_P_C",
}  # fmt: skip
WORD_SHOWN = {"T01_P_AND_C", "T07_P_DIRECT_OFF", "T09_TBL_AND_P", "T11_TBL_AND_C", "D05_DEFAULTS_DIRECT_OFF"}


def test_the_text_model_hides_as_word() -> None:
    seen, hidden = set(), set()
    for job in ("82a-toggle-styles", "82b-toggle-defaults"):
        for block in blocks_of(extract(load(CHECK_82[job]), hidden=True).blocks):
            for run in block.runs:
                for token in WORD_HIDDEN | WORD_SHOWN:
                    if token in run.text:
                        seen.add(token)
                        if run.hidden:
                            hidden.add(token)
    assert seen == WORD_HIDDEN | WORD_SHOWN
    assert hidden == WORD_HIDDEN


def test_strike_and_bold_toggle_and_double_strike_does_not() -> None:
    package = load(CHECK_82["82a-toggle-styles"])
    resolver = package.get_property_resolver()
    got = {}
    for paragraph in package.body.paragraphs:
        for run in (r for r in paragraph.element.content if type(r).__name__ == "R"):
            text = "".join(getattr(item, "value", None) or "" for item in run.content)
            if text[:3] in ("S01", "S02", "S03", "S04", "B01", "B02") and "_" in text:
                effective = resolver.get_effective_rpr(run.r_pr, paragraph.element.p_pr)
                got[text[:3]] = tuple(is_on(getattr(effective, name)) for name in ("strike", "dstrike", "b"))
    assert got == {
        "S01": (False, False, False),
        "S02": (True, False, False),
        "S03": (False, True, False),
        "S04": (False, True, False),
        "B01": (False, False, False),
        "B02": (False, False, True),
    }


@pytest.mark.parametrize("job", CHECK_82)
def test_office_js_reads_are_words(job: str) -> None:
    """``Paragraph.text``, ``Table.values`` and ``Body.text``, whole. A row's end is ``\\r\\n`` here and ``\\t\\t`` in Word (CR-013)."""
    word, body = office_js(job), load(CHECK_82[job]).body
    assert [p.text for p in body.paragraphs] == [p["text"] for p in word["paragraphs"]]
    assert [
        [[cell.replace("\r\n", "\t\t") for cell in row] for row in table.values] for table in body.tables
    ] == [table["values"] for table in word["tables"]]
    assert body.text.replace("\r\n", "\t\t") == word["bodyText"]


@pytest.mark.parametrize("job", CHECK_82)
def test_the_text_model_and_paragraph_text_agree(job: str) -> None:
    """Paragraph by paragraph, and each run stands at its ``office_offset`` in ``Paragraph.text``."""
    package = load(CHECK_82[job])
    office = [p.text for p in package.body.paragraphs]
    read = [b for b in blocks_of(extract(package, hidden=True).blocks) if b.runs]
    assert ["".join(r.text for r in b.runs if not r.hidden) for b in read] == [t for t in office if t]
    for block, text in zip(read, [t for t in office if t], strict=True):
        for run in block.runs:
            if run.hidden:
                assert run.office_offset is None
            else:
                assert text[run.office_offset : run.office_offset + len(run.text)] == run.text


@pytest.mark.parametrize("job", CHECK_82)
def test_search_finds_what_the_text_holds(job: str) -> None:
    """Hidden text isn't there to be found, whatever hides it (CR-013's rule; Word's ``search`` does find it)."""
    body = load(CHECK_82[job]).body
    for entry in office_js(job)["tokens"]:
        assert len(body.search(entry["token"], match_case=True)) == (0 if entry["hidden"] else 1), entry


def _drawn() -> dict[str, str]:
    with (FIXTURES / "cr008-w1" / "word-drew.tsv").open(encoding="utf-8", newline="") as file:
        rows = list(csv.reader(file, delimiter="\t"))[1:]
    return dict(rows)


def _round(name: str) -> Any:
    return load(FIXTURES / "cr008-w1" / name)


@pytest.mark.parametrize("name", list(_drawn()))
def test_the_conditions_fall_on_the_rows_word_gives_them_to(name: str) -> None:
    """Capitals and hidden text as Word drew them: a row tracked as deleted or inserted keeps its place (decision 4)."""
    package = _round(name)
    resolver = package.get_property_resolver()
    words = []
    for p, cell in TableContextTracker(resolver).paragraphs(package.main_document_part.contents.body):
        for run in (r for r in _runs(p) if cell is not None):
            effective = resolver.get_effective_rpr(run.r_pr, p.p_pr, cell)
            text = "".join(getattr(item, "value", None) or "" for item in run.content)
            if text and not is_on(effective.vanish):
                words.append(text.upper() if is_on(effective.caps) else text)
    assert " ".join(words) == _drawn()[name]


def _runs(p: Any) -> Iterator[Any]:
    for item in p.content:
        if type(item).__name__ == "R":
            yield item
        else:
            yield from (r for r in getattr(item, "content", None) or () if type(r).__name__ == "R")


REST = "cherry\tcedar\ndamson\tdogwood\nAfter the table.\n"


def test_a_hidden_first_row_that_is_deleted_still_takes_the_hiding() -> None:
    """Round ``cr008-w1``: with no markup Word shows banana, and once the row is really gone it hides it."""
    package = _round("van-del.docx")
    assert plain_text(extract(package)) == "Before the table.\nbanana\tbeech\n" + REST
    # Office JS's own answer, in Word: ["Before the table.", "", "", "banana", "beech", ...]
    assert [p.text for p in package.body.paragraphs][:5] == ["Before the table.", "", "", "banana", "beech"]
    for view in ("original", "markup"):
        assert "apple" not in plain_text(extract(package, view=view)), "hidden in the original too"
    assert "banana" not in plain_text(extract(_round("van-gone.docx")))


def test_so_the_accepted_view_differs_there_from_the_accepted_copy() -> None:
    """REQ-406's one exception (WD 0.115), which is Word's reading: the row the view leaves out is counted."""
    package = _round("van-del.docx")
    view = plain_text(extract(package))
    revisions.accept_all(package)
    assert "banana" in view and "banana" not in plain_text(extract_resolved(package))


# ---------------------------------------------------------------- docx4j's TableContextTextTest, and the walk


LOOK = '<w:tblLook w:val="0420" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>'
SHOWN = '<w:rPr><w:vanish w:val="0"/></w:rPr>'
HID = '<w:style w:type="table" w:styleId="Hid"><w:name w:val="Hid"/><w:rPr><w:vanish/></w:rPr></w:style>'
HIDE_HEAD = (
    '<w:style w:type="table" w:styleId="HideHead"><w:name w:val="HideHead"/>'
    '<w:tblStylePr w:type="firstRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style>'
)
HID_P = '<w:style w:type="paragraph" w:styleId="HidP"><w:name w:val="HidP"/><w:rPr><w:vanish/></w:rPr></w:style>'


def p(text: str, p_pr: str = "", r_pr: str = "") -> str:
    return f"<w:p>{f'<w:pPr>{p_pr}</w:pPr>' if p_pr else ''}<w:r>{r_pr}<w:t>{text}</w:t></w:r></w:p>"


def row(*cells: str) -> str:
    return "<w:tr>" + "".join(f'<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{c}</w:tc>' for c in cells) + "</w:tr>"


def table(style: str | None, *rows: str, columns: int = 1) -> str:
    named = f'<w:tblStyle w:val="{style}"/>' if style else ""
    grid = '<w:gridCol w:w="3000"/>' * columns
    return f'<w:tbl><w:tblPr>{named}<w:tblW w:w="0" w:type="auto"/>{LOOK}</w:tblPr><w:tblGrid>{grid}</w:tblGrid>{"".join(rows)}</w:tbl>'


def document(styles: str, body: str) -> Any:
    package = create_package()
    for style in wml(f"<w:styles {W}>{styles}</w:styles>").style:
        package.style_definitions_part.contents.style.append(style)
    contents = package.main_document_part.contents.body
    contents.content[:] = wml(f"<w:body {W}>{p('BEFORE')}{body}{p('AFTER')}</w:body>").content
    return load(io.BytesIO(package.save()))


def text(package: Any, **options: Any) -> str:
    return plain_text(extract(package, **options))


def test_a_header_row_hidden_by_the_table_style() -> None:
    package = document(HIDE_HEAD, table("HideHead", row(p("HEADTEXT")), row(p("BODYTEXT"))))
    assert "BODYTEXT" in text(package) and "HEADTEXT" not in text(package)
    assert "BEFORE" in text(package) and "AFTER" in text(package)
    assert "HEADTEXT" in text(package, hidden=True)
    assert "HEADTEXT" not in markdown(extract(package)) and "HEADTEXT" not in package.body.to_markdown()


@pytest.mark.xfail(strict=True, raises=AssertionError, reason="CR-029 Phase A: the text model prints no capitals yet (WD REQ-607)")
def test_caps_from_the_table_style() -> None:
    caps = '<w:style w:type="table" w:styleId="Caps"><w:name w:val="Caps"/><w:rPr><w:caps/></w:rPr></w:style>'
    assert "LOWER" in text(document(caps, table("Caps", row(p("lower")))))


def test_the_table_styles_toggle_cancels_the_paragraph_styles() -> None:
    package = document(HID + HID_P, table("Hid", row(p("BOTHSTYLES", '<w:pStyle w:val="HidP"/>') + p("TABLEONLY"))))
    assert "BOTHSTYLES" in text(package) and "TABLEONLY" not in text(package)
    assert [q.text for q in package.body.paragraphs] == ["BEFORE", "BOTHSTYLES", "", "AFTER"]


BOX = (
    '<w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:pict xmlns:v="urn:schemas-microsoft-com:vml">'
    '<v:shape style="width:100pt;height:50pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>INBOX</w:t></w:r></w:p>'
    "</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"
)


def test_a_text_box_in_a_cell_is_outside_the_table() -> None:
    cell = p("INCELL").replace("</w:p>", BOX + "</w:p>")
    package = document(HID, table("Hid", row(cell)))
    assert "INCELL" not in text(package) and "INBOX" in text(package)


def test_a_nested_table_and_what_follows_it() -> None:
    """The inner table is read by its own style, and the walk is back in the outer cell after it."""
    inner = table(None, row(p("INNER")))
    package = document(HID, table("Hid", row(p("OUTER1") + inner + p("OUTER2")), row(p("OUTER3"))))
    assert [q.text for q in package.body.paragraphs] == ["BEFORE", "", "INNER", "", "", "AFTER"]
    read = text(package)
    assert "INNER" in read and "OUTER" not in read


def test_a_paragraph_the_table_style_hides_whole_is_no_block() -> None:
    """Its runs and its mark are hidden, so it is no line of its cell (REQ-507), as with a paragraph style."""
    package = document(HID, table("Hid", row(p("GONE") + p("KEPT", r_pr=SHOWN))))
    [cell] = [c for b in extract(package).blocks for r in b.rows for c in r.cells]
    assert [[r.text for r in b.runs] for b in cell.blocks] == [["KEPT"]]
    [cell] = [c for b in extract(package, hidden=True).blocks for r in b.rows for c in r.cells]
    assert [(b.hidden, [r.text for r in b.runs]) for b in cell.blocks] == [(True, ["GONE"]), (False, ["KEPT"])]


def test_a_paragraph_moved_out_of_the_first_row_shows() -> None:
    """One story, two answers for one pair of styles: nothing is cached by the styles alone."""
    package = document(HIDE_HEAD, table("HideHead", row(p("A")), row(p("B")), row(p("C"))) + p("D"))
    assert [q.text for q in package.body.paragraphs] == ["BEFORE", "", "B", "C", "D", "AFTER"]
    package.body.tables[0].rows[0].delete()
    assert [q.text for q in package.body.paragraphs] == ["BEFORE", "", "C", "D", "AFTER"]
    assert "B" not in text(package).replace("BEFORE", "")


def test_the_table_styles_bold_is_the_rows_own_look_and_not_an_emphasis() -> None:
    """REQ-604's baseline is the paragraph's in its cell: a bold header isn't ``**``, a plain word in it isn't either."""
    bold = (
        '<w:style w:type="table" w:styleId="Head"><w:name w:val="Head"/><w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr>'
        "</w:tblStylePr></w:style>"
        '<w:style w:type="character" w:styleId="Loud"><w:name w:val="Loud"/><w:rPr><w:b/></w:rPr></w:style>'
    )
    loud = '<w:rPr><w:rStyle w:val="Loud"/></w:rPr>'
    package = document(bold, table("Head", row(p("Head"), p("quiet", r_pr=loud)), row(p("cell"), p("loud", r_pr=loud)), columns=2))
    assert "|Head|quiet|" in markdown(extract(package))
    assert "|cell|**loud**|" in markdown(extract(package))
    runs = {r.text: r.bold for b in blocks_of(extract(package).blocks) for r in b.runs}
    assert runs["Head"] is False, "as in a heading: `bold` is what the paragraph's look does not already give"
    assert (runs["quiet"], runs["cell"], runs["loud"]) == (False, False, True)


def test_a_view_reads_the_condition_its_paragraph_had() -> None:
    """A paragraph's own ``w:cnfStyle`` is a cache of its conditions, read from the view's properties (CR-008 section 11)."""
    who = 'w:author="A" w:date="2026-12-30T01:00:00Z"'
    change = f'<w:cnfStyle w:val="000000000000"/><w:pPrChange w:id="9" {who}><w:pPr><w:cnfStyle w:val="100000000000"/></w:pPr></w:pPrChange>'
    package = document(HIDE_HEAD, table("HideHead", row(p("X")), row(p("CACHED", change))))
    assert "CACHED" in text(package) and "CACHED" not in text(package, view="original")
    cached = package.body.paragraphs[2]
    assert (cached.get_text(), cached.get_text(view="original")) == ("CACHED", "")


def test_an_inserted_first_row_is_counted_in_the_original_view() -> None:
    """The other half of REQ-406's exception: the row after it doesn't take the first row's hiding, as it does once the insertion is rejected."""
    who = 'w:author="A" w:date="2026-12-30T01:00:00Z"'
    new = f'<w:p><w:pPr><w:rPr><w:ins w:id="1" {who}/></w:rPr></w:pPr><w:ins w:id="2" {who}><w:r><w:t>NEW</w:t></w:r></w:ins></w:p>'
    first = row(new).replace("<w:tr>", f'<w:tr><w:trPr><w:ins w:id="3" {who}/></w:trPr>')
    package = document(HIDE_HEAD, table("HideHead", first, row(p("SECOND")), row(p("THIRD"))))
    read = text(package, view="original")
    assert "NEW" not in read and "SECOND" in read and "THIRD" in read
    revisions.reject_all(package)
    copy = plain_text(extract_resolved(package, view="original"))
    assert "SECOND" not in copy and "THIRD" in copy


# ---------------------------------------------------------------- the offsets, and edits by them


def test_an_edit_beside_hidden_text_lands_where_the_text_says() -> None:
    cell = f"<w:p><w:r>{SHOWN}<w:t>one </w:t></w:r><w:r><w:t>HIDDEN</w:t></w:r><w:r>{SHOWN}<w:t>two</w:t></w:r></w:p>"
    package = document(HID, table("Hid", row(cell)))
    paragraph = package.body.paragraphs[1]
    assert paragraph.text == "one two"
    [hit] = paragraph.search("two")
    assert (hit.start, hit.end) == (4, 7)
    hit.insert_text("three", location="Replace")
    assert paragraph.text == "one three"
    stored = "".join(getattr(item, "value", None) or "" for run in _runs(paragraph.element) for item in run.content)
    assert stored == "one HIDDENthree", "the hidden text is kept"


# ---------------------------------------------------------------- the views agree with the resolved copies


def _tracked() -> Any:
    """Tracked text, a tracked style and tracked formatting in a table with conditions; no tracked row."""
    who = 'w:author="A" w:date="2026-12-30T01:00:00Z"'
    ins = f'<w:p><w:r><w:t>kept </w:t></w:r><w:ins w:id="1" {who}><w:r><w:t>new</w:t></w:r></w:ins></w:p>'
    gone = f'<w:p><w:r><w:t>kept </w:t></w:r><w:del w:id="2" {who}><w:r><w:delText>old</w:delText></w:r></w:del></w:p>'
    styled = p("restyled", f'<w:pStyle w:val="HidP"/><w:pPrChange w:id="3" {who}><w:pPr/></w:pPrChange>')
    shown = p("shown", r_pr=f'<w:rPr><w:vanish w:val="0"/><w:rPrChange w:id="4" {who}><w:rPr/></w:rPrChange></w:rPr>')
    rows = [row(ins, styled), row(gone, shown), row(styled, ins)]
    nested = row(p("lead") + table("Hid", row(styled)) + p("tail"), shown)
    return document(HIDE_HEAD + HID + HID_P, table("HideHead", *rows, nested, columns=2) + table("Hid", *rows, columns=2))


@pytest.mark.parametrize("view", ["accepted", "original"])
@pytest.mark.parametrize("options", [{}, {"hidden": True}, {"list_labels": True}], ids=["default", "hidden", "labels"])
def test_a_view_reads_as_its_resolved_copy(view: str, options: dict[str, Any]) -> None:
    """REQ-406 in a table with conditions, where no row or cell is itself tracked: its exception doesn't come into it."""
    data = _tracked().save()
    walk = extract(load(io.BytesIO(data)), view=view, **options)
    copy = load(io.BytesIO(data))
    (revisions.accept_all if view == "accepted" else revisions.reject_all)(copy)
    resolved = extract_resolved(copy, view=view, **options)
    assert plain_text(walk) == plain_text(resolved)
    assert markdown(walk) == markdown(resolved)


def test_the_two_views_of_that_document_differ_where_its_styles_do() -> None:
    """So the comparison above has something to hold: the tracked style's text is shown in one view and hidden in the other."""
    package = _tracked()
    counts = {view: text(package, view=view).count("restyled") for view in ("accepted", "original")}
    # accepted: HidP and the table style cancel in the first row, the plain rows' are hidden; original: the reverse
    assert counts["accepted"] != counts["original"] and all(counts.values())


def test_reading_text_leaves_the_file_as_it_was() -> None:
    data = _round("van-del.docx").save()
    package = load(io.BytesIO(data))
    for view in ("accepted", "original", "markup"):
        extract(package, view=view)
    assert package.save() == data
