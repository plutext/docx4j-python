"""The views read the formatting their resolved documents have. CR-052 Phase A, WD REQ-408 and REQ-510.

Reject All puts back what a ``w:pPrChange`` and a ``w:rPrChange`` recorded, so the ``original`` view reads a
paragraph's style, list and indent, and a run's formatting, from there: text hidden with tracking on was missing from it.
And text whose paragraph mark is gone takes the style of the paragraph it joins, in the ``accepted`` view too. The oracle is
the document after ``reject_all`` or ``accept_all``. docx4j's ``OriginalFormattingTest`` (``0a0b8e703``) is among them,
but for its capitals, which come with CR-029; its strike in plain text is ``test_struck.py``'s.
"""

from __future__ import annotations

import io
from typing import Any

import pytest

from docx4j_py import create_package, load
from docx4j_py.fragments import wml
from docx4j_py.model.revisions import accept_all, reject_all
from docx4j_py.model.text import extract, extract_resolved, markdown, plain_text
from docx4j_py.traversal import iter_nodes

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
AUTHOR = 'w:author="A" w:date="2026-12-29T00:00:00Z"'
RESOLVE = {"accepted": accept_all, "original": reject_all}
MONO = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>'
#: Styles whose own formatting the text or its Markdown shows.
STYLES = {"Hides": ("paragraph", "<w:vanish/>"), "Bolds": ("paragraph", "<w:b/>"), "HidesRun": ("character", "<w:vanish/>")}


def _change(kind: str, recorded: str) -> str:
    """A ``w:rPrChange`` or a ``w:pPrChange`` that recorded these properties."""
    return f'<w:{kind}Change w:id="9" {AUTHOR}><w:{kind}>{recorded}</w:{kind}></w:{kind}Change>'


def _run(text: str, now: str = "", before: str | None = None) -> str:
    change = "" if before is None else _change("rPr", before)
    return f'<w:r><w:rPr>{now}{change}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>'


def _package(*blocks: str) -> Any:
    """A document holding these blocks alone, saved and opened, so that a reading starts from an unread part."""
    package = create_package()
    for style_id, (kind, formatting) in STYLES.items():
        package.style_definitions_part.contents.style.append(
            wml(
                f'<w:style {W} w:type="{kind}" w:customStyle="1" w:styleId="{style_id}"><w:name w:val="{style_id}"/>'
                f"<w:rPr>{formatting}</w:rPr></w:style>",
                wrapper="styles",
            )
        )
    package.body.insert_paragraph("seed").start_new_list()
    content = package.main_document_part.contents.body.content
    num_id = next(p.p_pr.num_pr.num_id.val for p in content if getattr(getattr(p, "p_pr", None), "num_pr", None))
    del content[:]
    for block in blocks:
        name, _, rest = block.replace("LIST", str(num_id)).partition(">")
        content.append(wml(f"{name} {W}>{rest}"))
    return load(io.BytesIO(package.save(check=False)))


def _read(package: Any, view: str, *, resolved: bool = False) -> tuple[list[tuple[Any, ...]], str]:
    result = (extract_resolved if resolved else extract)(package, view=view, list_labels=True)
    blocks = [(b.text, b.list_label, b.style, b.outline_level, b.indent_left) for b in result.blocks]
    return blocks, markdown(result)


def _agree(view: str, *blocks: str) -> list[tuple[Any, ...]]:
    """The view's blocks, which are the resolved document's."""
    package = _package(*blocks)
    copy = load(io.BytesIO(package.save(check=False)))
    RESOLVE[view](copy)
    found = _read(package, view)
    assert found == _read(copy, view, resolved=True)
    return found[0]


def _numbered(level: int = 0) -> str:
    return f'<w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="LIST"/></w:numPr>'


def _paragraph(text: str, now: str = "", before: str | None = None) -> str:
    change = "" if before is None else _change("pPr", before)
    return f"<w:p><w:pPr>{now}{change}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"


# -- a paragraph's: its list, style and indent (REQ-510) --------------------------------------


def test_the_original_view_numbers_as_reject_all_does() -> None:
    blocks = (
        _paragraph("plain", _numbered()),
        _paragraph("list added", _numbered(), ""),
        _paragraph("list removed", "", _numbered()),
        _paragraph("level changed", _numbered(1), _numbered()),
        _paragraph("now a heading", '<w:pStyle w:val="Heading1"/>', _numbered()),
        _paragraph("indent changed", _numbered() + '<w:ind w:left="2000"/>', _numbered() + '<w:ind w:left="900"/>'),
        _paragraph("last", _numbered()),
    )
    read = _agree("original", *blocks)
    assert [(text, label) for text, label, *_ in read] == [
        ("plain", "1.\t"),
        ("list added", None),
        ("list removed", "2.\t"),
        ("level changed", "3.\t"),
        ("now a heading", "4.\t"),
        ("indent changed", "5.\t"),
        ("last", "6.\t"),
    ]
    assert read[4][2:4] == (None, None), "not a heading before the change"
    assert read[5][4] == 900
    _agree("accepted", *blocks)


def test_a_list_recorded_with_no_level_is_at_level_0() -> None:
    """The resolver's own list rules (CR-010, check 25) are the view's: the same function makes the properties."""
    before = '<w:numPr><w:numId w:val="LIST"/></w:numPr>'
    assert _agree("original", _paragraph("one", "", before))[0][1] == "1.\t"


# -- a run's ------------------------------------------------------------------------------------


@pytest.mark.parametrize("view", list(RESOLVE))
@pytest.mark.parametrize("formatting", ["<w:vanish/>", "<w:strike/>", "<w:b/>", "<w:i/>", MONO, '<w:rStyle w:val="HidesRun"/>'])
@pytest.mark.parametrize("added", [True, False])
def test_a_run_reads_as_the_resolved_document_has_it(view: str, formatting: str, added: bool) -> None:
    now, before = (formatting, "") if added else ("", formatting)
    [(text, *_)] = _agree(view, f"<w:p>{_run('x ')}{_run('word', now, before)}{_run(' y')}</w:p>")
    hides = "vanish" in formatting or "HidesRun" in formatting
    applies = added == (view == "accepted")
    assert text == ("x  y" if hides and applies else "x word y")


def test_a_hidden_paragraph_is_there_as_docx4js_test_has_it() -> None:
    """docx4j ``OriginalFormattingTest``'s second paragraph: hidden with tracking on, its mark too."""
    mark = f"<w:pPr><w:rPr><w:vanish/>{_change('rPr', '')}</w:rPr></w:pPr>"
    blocks = (f"<w:p>{mark}{_run('g', '<w:vanish/>', '')}</w:p>", f"<w:p>{_run('end')}</w:p>")
    assert [b[0] for b in _agree("original", *blocks)] == ["g", "end"]
    assert [b[0] for b in _agree("accepted", *blocks)] == ["end"]


def test_a_paragraph_moved_to_a_style_that_hides_is_there_in_the_original_view() -> None:
    blocks = (_paragraph("word", '<w:pStyle w:val="Hides"/>', ""), _paragraph("end"))
    assert [b[0] for b in _agree("original", *blocks)] == ["word", "end"]


# -- joined text ----------------------------------------------------------------------------------


@pytest.mark.parametrize(("view", "mark"), [("accepted", "del"), ("original", "ins")])
@pytest.mark.parametrize("style", ["Hides", "Bolds"])
@pytest.mark.parametrize("first", [True, False])
def test_joined_text_is_in_the_style_it_joins(view: str, mark: str, style: str, first: bool) -> None:
    styled = f'<w:pStyle w:val="{style}"/>'
    blocks = (
        f'<w:p><w:pPr>{styled if first else ""}<w:rPr><w:{mark} w:id="8" {AUTHOR}/></w:rPr></w:pPr>{_run("first ")}</w:p>',
        f"<w:p><w:pPr>{'' if first else styled}</w:pPr>{_run('second')}</w:p>",
        _paragraph("end"),
    )
    texts = [b[0] for b in _agree(view, *blocks)]
    assert texts == (["end"] if style == "Hides" and not first else ["first second", "end"])


def test_text_joining_a_tables_first_cell_is_in_that_cells_style() -> None:
    """A deleted mark with a table next (CR-010 section 13.3a): the text goes into its first cell's first paragraph."""
    blocks = (
        f'<w:p><w:pPr><w:pStyle w:val="Hides"/><w:rPr><w:del w:id="8" {AUTHOR}/></w:rPr></w:pPr>{_run("first ")}</w:p>',
        f"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>{_paragraph('cell')}</w:tc></w:tr></w:tbl>",
        _paragraph("end"),
    )
    package = _package(*blocks)
    copy = load(io.BytesIO(package.save(check=False)))
    accept_all(copy)
    assert plain_text(extract(package)) == plain_text(extract_resolved(copy)) == "first cell\nend\n"


# -- the reading itself ---------------------------------------------------------------------------


def test_reading_changes_nothing() -> None:
    """Over a part already read, whose own objects the view is given: neither its XML nor a parent pointer moves."""
    section = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>'
    # a deleted mark, which this view keeps: a paragraph whose mark is gone isn't asked for its own properties
    mark = f'<w:rPr><w:del w:id="7" {AUTHOR}/><w:b/>{_change("rPr", "<w:i/>")}</w:rPr>'
    package = _package(
        f"<w:p><w:pPr>{_numbered()}{mark}{section}{_change('pPr', '<w:jc w:val=\"center\"/>')}</w:pPr>{_run('a', '<w:b/>', '<w:i/>')}</w:p>",
        f"<w:p><w:pPr>{mark}{section}</w:pPr>{_run('b')}</w:p>",
        _paragraph("end"),
    )
    part = package.main_document_part
    root = part.contents
    before = part.get_xml(), {id(node): id(node.parent) for node in iter_nodes(root, mce="all") if hasattr(node, "parent")}
    for view in ("original", "accepted", "markup"):
        extract(package, view=view, list_labels=True)
        package.body.get_text(view=view)
    assert part.contents is root
    assert part.get_xml() == before[0]
    assert {id(node): id(node.parent) for node in iter_nodes(root, mce="all") if hasattr(node, "parent")} == before[1]


def test_an_element_in_no_document_reads_its_recorded_formatting() -> None:
    """With no package there is no plan (core-ts's planless mode), and the record is in the element."""
    cell = f'<w:p>{_run("x ")}{_run("word", "<w:vanish/>", "")}{_run(" y", "<w:b/>", "")}</w:p>'
    table = wml(f"<w:tbl {W}><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>")
    assert plain_text(extract(table, view="original")) == "x word y\n"
    assert plain_text(extract(table)) == "x  y\n"
    assert "**" not in markdown(extract(table, view="original"))


# -- the content API's get_text(view="original") (CR-052 Q1) --------------------------------------


@pytest.mark.parametrize(
    ("block", "original", "accepted"),
    [
        (f"<w:p>{_run('x ')}{_run('word', '<w:vanish/>', '')}</w:p>", "x word", "x "),
        (f"<w:p>{_run('x ')}{_run('word', '', '<w:vanish/>')}</w:p>", "x ", "x word"),
        (f"<w:p>{_run('x ')}{_run('word', '<w:rStyle w:val=\"HidesRun\"/>', '')}</w:p>", "x word", "x "),
        (_paragraph("word", '<w:pStyle w:val="Hides"/>', ""), "word", ""),
    ],
)
def test_get_text_reads_the_original_as_reject_all_leaves_it(block: str, original: str, accepted: str) -> None:
    package = _package(block, _paragraph("end"))
    paragraph = package.body.paragraphs[0]
    assert (paragraph.get_text(view="original"), paragraph.text) == (original, accepted)
    assert package.body.get_text(view="original") == f"{original}\rend"
    # the text model's runs say where they stand in that text
    runs = [r for b in extract(package, view="original").blocks[:1] for r in b.runs]
    assert all(original[r.office_offset :].startswith(r.text) for r in runs if r.office_offset is not None)
    reject_all(package)
    assert package.body.paragraphs[0].text == original
