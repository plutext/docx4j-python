"""A complex field with no ``end`` is no field: its code and what follows it are the document's text. CR-011 section 20.

docx4j's ``FieldWithNoEndTest`` (``9b5305623``), but for its list numbers (``LISTNUM``, not computed here) and its
inspector; then Word 365's own text save of the 16 files of the round ``core-ts-field-no-end``, and this package's cases:
a field that begins or ends in a ``w:fldSimple`` whose content is not read, and one in a branch that is a wildcard tree.
"""

from __future__ import annotations

import hashlib
import io
import re
import time
from pathlib import Path
from typing import Any

import pytest
from mini_docx import NS, MiniDocx

from docx4j_py import load
from docx4j_py.model.text import TextWarning, extract, markdown, plain_text

WORD = Path(__file__).resolve().parents[1] / "fixtures" / "field-no-end"
TRACKED = 'w:id="1" w:author="A" w:date="2025-01-01T00:00:00Z"'


def _char(kind: str) -> str:
    return f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'


BEGIN, SEPARATE, END = _char("begin"), _char("separate"), _char("end")


def _code(instr: str, r_pr: str = "") -> str:
    instr = instr.replace('"', "&quot;")
    return f'<w:r><w:rPr>{r_pr}</w:rPr><w:instrText xml:space="preserve"> {instr} </w:instrText></w:r>'


def _run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


def _p(*content: str) -> str:
    return f"<w:p>{''.join(content)}</w:p>"


def _field(instr: str, result: str) -> str:
    return BEGIN + _code(instr) + SEPARATE + _run(result) + END


def _simple(instr: str, *content: str) -> str:
    return f'<w:fldSimple w:instr="{instr.replace(chr(34), "&quot;")}">{"".join(content)}</w:fldSimple>'


def _del(content: str) -> str:
    return f"<w:del {TRACKED}>{content.replace('w:instrText', 'w:delInstrText').replace('w:t>', 'w:delText>').replace('w:t ', 'w:delText ')}</w:del>"


def _cells(*content: str) -> str:
    grid = '<w:gridCol w:w="2000"/>' * len(content)
    cells = "".join(f'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>{c}</w:tc>' for c in content)
    return f"<w:tbl><w:tblPr/><w:tblGrid>{grid}</w:tblGrid><w:tr>{cells}</w:tr></w:tbl>"


def _box(*content: str) -> str:
    return (
        '<w:r><w:pict><v:shape id="b1" type="#_x0000_t202" style="width:100pt;height:50pt"><v:textbox><w:txbxContent>'
        f"{''.join(content)}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"
    )


REST = _p(_run("AFTER1")) + _p(_run("sum "), _field("= 2+2", "4"), _run(" AFTER2"))

#: docx4j's shapes, each with its first line in the text model.
SHAPES = {
    "a formula": (_p(_run("before "), BEGIN, _code("= 1+1"), SEPARATE, _run("9"), _run(" same")), "before  = 1+1 9 same"),
    "a page": (_p(_run("before "), BEGIN, _code("PAGE"), SEPARATE, _run("9"), _run(" same")), "before  PAGE 9 same"),
    "no separator": (_p(_run("before "), BEGIN, _code("= 1+1"), _run(" same")), "before  = 1+1  same"),
    "a page, no separator": (_p(_run("before "), BEGIN, _code("PAGE"), _run(" same")), "before  PAGE  same"),
    "a beginning alone": (_p(_run("before "), BEGIN, _run(" same")), "before  same"),
    "a SET": (_p(_run("before "), BEGIN, _code('SET a "v"'), SEPARATE, _run("v"), _run(" same")), 'before  SET a "v" v same'),
    "a list number": (_p(_run("before "), BEGIN, _code("LISTNUM"), SEPARATE, _run("1)"), _run(" same")), "before  LISTNUM 1) same"),
    "a table of contents": (_p(_run("before "), BEGIN, _code("TOC \\o"), SEPARATE, _run("entry"), _run(" same")), "before  TOC \\o entry same"),
    "a table of contents, no separator": (_p(_run("before "), BEGIN, _code("TOC \\o"), _run(" same")), "before  TOC \\o  same"),
    "a link": (
        _p(_run("before "), BEGIN, _code('HYPERLINK "http://a.example/"'), SEPARATE, _run("link"), _run(" same")),
        'before  HYPERLINK "http://a.example/" link same',
    ),
    "in a cell": (_cells(_p(_run("c1 "), BEGIN, _code("= 1+1"), SEPARATE, _run("9")), _p(_run("c2"))), "c1  = 1+1 9\tc2"),
    "in a cell, no separator": (_cells(_p(_run("c1 "), BEGIN, _code("= 1+1")), _p(_run("c2"))), "c1  = 1+1 \tc2"),
    "two": (
        _p(_run("a "), BEGIN, _code("= 1+1"), _run("b "), BEGIN, _code('SET x "y"'), SEPARATE, _run("c")),
        'a  = 1+1 b  SET x "y" c',
    ),
    # the end closes the inner one, so it is the outer that has none
    "one round a whole field": (
        _p(_run("before "), BEGIN, _code('SET a "v"'), SEPARATE, _run("r "), _field("PAGE", "9"), _run(" same")),
        'before  SET a "v" r 9 same',
    ),
    "an end alone": (_p(_run("before "), END, _run(" same")), "before  same"),
    "a separator alone": (_p(_run("before "), SEPARATE, _run(" same")), "before  same"),
}
READINGS = [
    {},
    {"fields": "update"},
    {"toc": False},
    {"toc": True},
    {"fields": "update", "view": "original"},
    {"fields": "update", "view": "markup", "toc": False},
]


def _load(body: str) -> Any:
    return load(io.BytesIO(MiniDocx.body(body).save()))


def _text(body: str, **options: Any) -> str:
    return plain_text(extract(_load(body), options))


def _texts(target: Any, **options: Any) -> list[str]:
    return [b.text for b in extract(target, options).blocks]


@pytest.mark.parametrize("shape", SHAPES)
def test_its_code_and_what_follows_it_are_text(shape: str) -> None:
    body, first = SHAPES[shape]
    package = _load(body + REST)
    for options in READINGS:
        result = extract(package, options)
        assert plain_text(result) == f"{first}\nAFTER1\nsum 4 AFTER2\n", options
        runs = [r for b in _flat(result.blocks) for r in b.runs]
        assert all(r.kind == "TEXT" and r.link is None for r in runs), options


def _flat(blocks: list) -> list:
    return [inner for b in blocks for inner in (b, *_flat([x for row in b.rows for cell in row.cells for x in cell.blocks]))]


def test_field_codes_shows_only_the_codes_of_fields_and_the_fields_after_it_are_computed() -> None:
    body = SHAPES["a formula"][0]
    assert _text(body + REST, field_codes=True) == "before  = 1+1 9 same\nAFTER1\nsum  = 2+2 4 AFTER2\n"
    result = extract(_load(body + _p(_field('QUOTE "q"', "OLD"))), fields="update")
    assert plain_text(result) == "before  = 1+1 9 same\nq\n"
    assert [[(f.result, f.updated) for f in b.fields] for b in result.blocks] == [[], [("q", True)]]


def test_the_view_decides_whether_it_has_an_end() -> None:
    """Its end deleted, the field is deleted whole (WD REQ-409, CR-010 section 15): it is not one with no end."""
    body = _p(_run("A = "), BEGIN, _code('QUOTE "q"'), SEPARATE, _run("9"), _del(END), _run(" x")) + _p(_run("after"))
    assert _text(body, fields="update") == "A =  x\nafter\n"
    assert _text(body, fields="update", view="original") == "A = q x\nafter\n"


def test_code_left_over_by_a_tracked_deletion_is_not_text() -> None:
    """A field deleted in part (a real document's): what the accepted view has left of its code is not text."""
    body = _p(
        _run("to"), _del(BEGIN + _code("REF a")), _code("\\* MERGEFORMAT"), _del(SEPARATE + _run("Table 1") + END), _run(" and")
    )
    assert _text(body + _p(_run("after"))) == "to and\nafter\n"
    assert _text(body + _p(_run("after")), view="original") == "toTable 1 and\nafter\n"


def test_an_instruction_in_no_fields_code_is_text() -> None:
    """Word shows one in the result of a field that has its end (its file 10), and one near no field."""
    nested = _p(
        _run("before "), BEGIN, _code("IF 1 ="), BEGIN, _code('QUOTE "q"'), SEPARATE, _run("1"), _code('"yes" "no"'), SEPARATE,
        _run("OLDIF"), END, _run(" same"),
    )  # fmt: skip
    assert _text(nested) == 'before  IF 1 = 1 "yes" "no" OLDIF same\n'
    assert _text(nested, fields="update") == "before  IF 1 = q same\n"
    assert _text(_p(_run("a"), _code("bare"), _run("b"))) == "a bare b\n"
    assert _text(_p(_field("PAGE", "1"), _run(" "), BEGIN, _code("X"), SEPARATE, _code("in the result"), END)) == "1  in the result \n"


def test_hidden_code_is_hidden_text() -> None:
    body = _p(_run("a "), BEGIN, _code("secret", "<w:vanish/>"), _run("b"))
    assert _text(body) == "a b\n"
    assert _text(body, hidden=True) == "a  secret b\n"


def test_the_result_of_a_field_in_a_code_is_its_result() -> None:
    """Word writes a nested field's stored result as ``w:instrText``: after the separate it is no part of the instruction."""
    result = extract(_load(_p(BEGIN, _code("IF 1 ="), BEGIN, _code("PAGE"), SEPARATE, _code("7"), END, SEPARATE, _run("x"), END)))
    assert plain_text(result) == "x\n"
    assert [(f.instr, f.result) for f in result.blocks[0].fields] == [(" PAGE ", " 7 "), (" IF 1 = ", "x")]


def test_the_end_is_looked_for_in_the_whole_story() -> None:
    """Content read on its own: a field that ends further on has its end."""
    one = _p(BEGIN, _code("TOC \\o"), SEPARATE, _run("one"))
    package = _load(one + _p(_run("two"), END) + _p(_run("text")))
    assert _texts(package.body.paragraphs[0], toc=False) == []
    package = _load(one + _p(_run("two")))
    assert _texts(package.body.paragraphs[0], toc=False) == [" TOC \\o one"]
    # no field character in the paragraph: its code is code still
    package = _load(_p(BEGIN) + _p(_code("PAGE"), _run("x")) + _p(END))
    assert _texts(package.body.paragraphs[1]) == ["x"]


def test_each_story_has_its_own() -> None:
    header = f"<w:hdr {NS}>{_p(_run('h '), BEGIN, _code('= 1+1'), _run('header'))}{_p(END, _run('last'))}</w:hdr>"
    kind = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
    made = MiniDocx.body(
        _p(_run("b "), BEGIN, _code('SET a "v"'), SEPARATE, _run("body"))
        + '<w:sectPr><w:headerReference w:type="default" r:id="rId20"/></w:sectPr>'
    ).part("header1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml", kind, "rId20", header)
    assert _texts(load(io.BytesIO(made.save())), include="headers") == ["h ", "last", 'b  SET a "v" body']


def test_a_text_box_after_it_is_read() -> None:
    package = _load(_p(_run("a "), BEGIN, _code("= 1+1"), _box(_p(_run("IN THE BOX")))))
    assert [(b.address, b.text) for b in extract(package, fields="update").blocks] == [
        ("body/0", "a  = 1+1 "), ("body/0/textbox:0/0", "IN THE BOX"),
    ]  # fmt: skip


def test_in_a_simple_field_it_leaves_the_link_and_the_result_alone() -> None:
    body = _p(_simple('HYPERLINK "http://a.example/"', BEGIN, SEPARATE, END, END, _run("link")), _run(" after"))
    for content in (body, body.replace(END, "")):
        block = extract(_load(content + REST), fields="update").blocks[0]
        assert (block.text, block.runs[0].link, block.fields[-1].result) == ("link after", "http://a.example/", "link")


@pytest.mark.parametrize("instr", ["TOC \\o", "PAGE", 'QUOTE "q"'])
def test_a_field_that_ends_in_a_simple_field_ends_there(instr: str) -> None:
    """Whether the simple field's content is read or not: a table of contents left out, a result computed. It hid the rest."""
    body = _p(_run("a "), BEGIN, _code("PAGE"), SEPARATE, _run("1"), _simple(instr, _run("S"), END), _run(" b")) + _p(_run("last"))
    shown = {"TOC \\o": "", "PAGE": "S", 'QUOTE "q"': "S"}[instr]
    assert _text(body) == f"a 1{shown} b\nlast\n"
    assert _text(body, toc=True) == "a 1S b\nlast\n"
    assert _text(body, fields="update") == f"a 1{'q' if 'QUOTE' in instr else shown} b\nlast\n"


def test_a_field_that_begins_in_a_simple_field_not_read_begins_there() -> None:
    body = _p(_run("a "), _simple("TOC \\o", _run("S"), BEGIN), _code("PAGE"), SEPARATE, _run("1"), END, _run(" b"))
    assert _text(body, toc=True) == "a S1 b\n"
    assert _text(body, toc=False) == "a 1 b\n"


def test_what_follows_a_computed_field_that_ends_in_a_simple_field_is_read() -> None:
    body = _p(BEGIN, _code('QUOTE "q"'), SEPARATE, _run("OLD"), _simple("PAGE", _run("OLD"), END, _run(" shown")), _run(" b"))
    assert _text(body, fields="update") == "q shown b\n"


@pytest.mark.parametrize("separate", [True, False])
@pytest.mark.parametrize("outer", ["PAGE", "= 4+4", "SEQ y", "TOC \\o", "SET b"])
def test_nothing_after_an_end_in_a_simple_field_is_lost(outer: str, separate: bool) -> None:
    """docx4j's 40 shapes (its ``Fs2.java``, 2026-12-31): the rest of the story was lost in those round a field it doesn't read."""
    for inner in ("TOC \\o", "= 1+2", "SEQ x", "AUTHOR"):
        begun = BEGIN + _code(outer) + (SEPARATE + _run("9") if separate else "")
        body = _p(_run("before "), begun, _simple(inner, _run("inner"), END), _run(" after")) + _p(_run("second"))
        for options in ({}, {"toc": False}, {"toc": True}, {"fields": "update"}, {"toc": True, "fields": "update"}):
            text = _text(body, **options)
            assert text.startswith("before "), (inner, options)
            assert text.endswith(" after\nsecond\n"), (inner, options)


def test_a_wildcard_read_through_a_typed_copy() -> None:
    """A branch's ``w:moveTo`` is a wildcard tree, read through a typed copy: the pairing meets the copy the reading does."""
    moved = f"<w:moveTo {TRACKED}>{BEGIN}{_code('PAGE')}{SEPARATE}{_run('1')}</w:moveTo>"
    branch = f"<mc:AlternateContent><mc:Choice Requires=\"wps\">{moved}</mc:Choice><mc:Fallback/></mc:AlternateContent>"
    assert _text(_p(_run("a "), branch, _run(" b"))) == "a  PAGE 1 b\n"
    assert _text(_p(_run("a "), branch, END, _run(" b"))) == "a 1 b\n"


def test_a_bookmark_after_it_is_read_for_a_reference() -> None:
    mark = f'<w:bookmarkStart w:id="1" w:name="m"/>{_run("marked")}<w:bookmarkEnd w:id="1"/>'
    body = _p(BEGIN, _code("= 1+1"), _run("x")) + _p(mark) + _p(_field("REF m", "OLD"))
    assert _text(body, fields="update") == " = 1+1 x\nmarked\nmarked\n"


def test_nothing_is_changed_and_the_markdown_has_it() -> None:
    package = _load(SHAPES["a page"][0])
    before = package.main_document_part.xml
    assert markdown(extract(package)).split() == ["before", "PAGE", "9", "same"]
    assert not package.main_document_part.is_unmarshalled
    assert package.main_document_part.xml == before


def test_thousands_cost_no_more_than_fields_with_an_end() -> None:
    took = []
    for end in (END, ""):
        package = _load("".join(_p(_run(f"n{i} "), BEGIN, _code(f"PAGE {i}"), SEPARATE, _run("0"), end) for i in range(1500)))
        start = time.perf_counter()
        extract(package)
        took.append(time.perf_counter() - start)
    assert took[1] < took[0] * 4 + 1, took


# --- Word's own ---------------------------------------------------------------------------------------------


def test_the_fixtures_are_as_copied() -> None:
    listed = dict(reversed(line.split("  ")) for line in (WORD / "SHA1SUMS").read_text().splitlines())
    held = {f.name for f in WORD.iterdir()} - {"SHA1SUMS", "README.md"}
    assert held == set(listed)
    for name, digest in listed.items():
        assert hashlib.sha1((WORD / name).read_bytes()).hexdigest() == digest, name


@pytest.mark.parametrize("name", sorted(f.stem for f in WORD.glob("*.docx")))
def test_the_text_is_words(name: str) -> None:
    """Word's text save of it, character for character, a cell to a line."""
    word = (WORD / f"{name}-word365.txt").read_text(encoding="utf-8-sig")
    ours = plain_text(extract(load(WORD / f"{name}.docx")))
    assert re.sub(r"\t", "\n", ours).rstrip("\n") == word.rstrip("\n")


# -- the warning, field.no_end (section 20.6) -----------------------------------


def _warned(target: Any, **options: Any) -> list[str | None]:
    return [w.address for w in extract(target, options).warnings if w.kind == TextWarning.FIELD_NO_END]


@pytest.mark.parametrize("name", sorted(f.stem for f in WORD.glob("*.docx")))
def test_a_warning_says_where_the_field_begins(name: str) -> None:
    """docx4j-core-ts's test: none for an ``end`` or a ``separate`` alone (12, 13), nor for a whole field (16)."""
    number = int(name[:2])
    expected = {12: [], 13: [], 16: [], 14: ["body/0/0/0/0"], 15: ["body/0/0/0/0"]}.get(number, ["body/0"])
    for options in ({}, {"fields": "update"}, {"toc": False}):
        assert _warned(load(WORD / f"{name}.docx"), **options) == expected, options


def test_the_warning_is_once_a_paragraph_and_goes_by_the_view() -> None:
    assert _warned(_load(SHAPES["two"][0] + REST + _p(BEGIN))) == ["body/0", "body/3"]
    # an end inserted is one the original view hasn't; one deleted takes its field with it (CR-010 section 15)
    package = _load(_p(_run("A = "), BEGIN, _code("PAGE"), SEPARATE, _run("9"), _del(END).replace("w:del", "w:ins")))
    assert _warned(package) == []
    assert _warned(package, view="original") == ["body/0"]
    package = _load(_p(_run("A = "), BEGIN, _code("PAGE"), SEPARATE, _run("9"), _del(END)))
    assert _warned(package) == _warned(package, view="original") == []
    assert _warned(_load(_p(_field("PAGE", "1")) + _p(_code("PAGE")))) == []
    # content read on its own, its field ending further on in the story
    package = _load(_p(BEGIN, _code("PAGE"), SEPARATE, _run("1")) + _p(END))
    assert _warned(package.body.paragraphs[0].p) == []


def test_the_warning_as_data() -> None:
    (warning,) = extract(_load(SHAPES["a page"][0])).warnings
    assert warning.to_dict() == {"kind": "field.no_end", "address": "body/0", "selector": None}
    assert str(warning) == "field.no_end at body/0"
