"""Struck text is marked, in plain text and in Markdown. CR-052 Phase C, WD REQ-712 and REQ-703.

docx4j's ``ListLabelsAndStruckTest`` where Phase C's (its document, ``fixtures/list-labels/``), the rules one by one, and
the Markdown read back by a parser of GFM's strikethrough.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from docx4j_py import create_package, load
from docx4j_py.fragments import wml
from docx4j_py.model.revisions import accept_all, reject_all
from docx4j_py.model.text import (
    TextOptionError,
    TextOptions,
    extract,
    markdown,
    plain_text,
)

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures" / "list-labels"
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
BY = 'w:id="1" w:author="A" w:date="2026-12-29T00:00:00Z"'
MONO = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>'
STRIKE, DOUBLE, OFF = "<w:strike/>", "<w:dstrike/>", '<w:strike w:val="0"/>'
STYLES = {
    "Struck": ("paragraph", STRIKE),
    "StruckTwice": ("paragraph", DOUBLE),
    "StruckRun": ("character", STRIKE),
    "HeadStruck": ("paragraph", STRIKE),
}


def _probe() -> Any:
    return load(FIXTURES / "text-labels-and-struck.docx")


def r(text: str, r_pr: str = "") -> str:
    body = "".join("<w:br/>" if part == "\n" else f'<w:t xml:space="preserve">{part}</w:t>' for part in _lines(text))
    return f"<w:r>{f'<w:rPr>{r_pr}</w:rPr>' if r_pr else ''}{body}</w:r>"


def _lines(text: str) -> list[str]:
    out: list[str] = []
    for n, line in enumerate(text.split("\n")):
        out += ["\n"] if n else []
        out += [line] if line else []
    return out


def s(text: str, more: str = "") -> str:
    return r(text, more + STRIKE)


def ins(inner: str) -> str:
    return f"<w:ins {BY}>{inner}</w:ins>"


def dele(inner: str) -> str:
    return f"<w:del {BY}>{inner.replace('w:t>', 'w:delText>').replace('<w:t ', '<w:delText ')}</w:del>"


def _package(*blocks: str) -> Any:
    package = create_package()
    styles = package.main_document_part.style_definitions_part.contents
    for name, (kind, r_pr) in STYLES.items():
        styles.style.append(wml(f'<w:style {W} w:type="{kind}" w:styleId="{name}"><w:name w:val="{name}"/><w:rPr>{r_pr}</w:rPr></w:style>'))
    package.body.container.content[:] = [
        wml(b.replace(">", f" {W}>", 1) if b.startswith("<w:tbl>") else f"<w:p {W}>{b}</w:p>") for b in blocks
    ]
    return package


def text(*blocks: str, **options: Any) -> str:
    return plain_text(extract(_package(*blocks), **options)).removesuffix("\n")


def md(*blocks: str, **options: Any) -> str:
    return markdown(extract(_package(*blocks), **options)).removesuffix("\n")


# -- docx4j's own test --------------------------------------------------------------------------------


def test_struck_text_is_marked_by_default() -> None:
    """docx4j's ``byDefault``."""
    assert plain_text(extract(_probe())).endswith(
        "~~1.316~~1.335\n"
        "a ~~one two~~  b\n"  # one pair, whatever else differs, white space outside
        "~~up~~\n~~down~~\n"  # a pair a line
        "~~styled,~~ not this ~~but this~~\n"  # by the paragraph's style
        "~~by hand~~ ~~new~~\n"
        "   \n"
        "~~483~~\n"
    )


def test_a_revisions_marks_go_outside() -> None:
    """docx4j's ``inMarkup``."""
    assert "\n~~by hand~~ {--~~both~~tracked--}{++~~new~~++}\n" in plain_text(extract(_probe(), view="markup"))


def test_both_options_off_give_the_text_0_2_0_gave() -> None:
    """docx4j's ``bothOff``."""
    old = plain_text(extract(_probe(), list_labels=False, struck="asis"))
    assert old.startswith("Symbol item\nArial item\n")
    assert "\nPayment\n1.3161.335\na one two  b\nup\ndown\nstyled, not this but this\nby hand new\n" in old
    assert "~~" not in old


def test_the_option_by_name() -> None:
    """docx4j's ``byName``."""
    assert TextOptions.of({"struck": "asis"}).to_dict()["struck"] == "asis"
    assert TextOptions().to_dict()["struck"] == "mark"
    assert TextOptions(profile="word-text").struck == "asis", "Word's own text has no mark"
    assert TextOptions(profile="word-text", struck="mark").struck == "mark"
    with pytest.raises(TextOptionError) as refused:
        TextOptions(struck="yes")
    assert (refused.value.statement, refused.value.reason) == ("REQ-712", "invalid")


def test_a_blocks_text_has_no_mark() -> None:
    """docx4j's ``notInTheBlockModel``: what finds, replaces and addresses text works on ``text``."""
    figures = next(b for b in extract(_probe()).blocks if b.text.startswith("1.316"))
    assert figures.text == "1.3161.335"
    assert [run.struck for run in figures.runs] == [True, False]
    assert figures.runs[0].to_dict()["struck"] is True and "struck" not in figures.runs[1].to_dict()


# -- what is struck ------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("block", "struck"),
    [
        (r("x", STRIKE), True),
        (r("x", DOUBLE), True),
        (r("x", '<w:rStyle w:val="StruckRun"/>'), True),
        (f'<w:pPr><w:pStyle w:val="Struck"/></w:pPr>{r("x")}', True),
        (f'<w:pPr><w:pStyle w:val="StruckTwice"/></w:pPr>{r("x")}', True),
        (f'<w:pPr><w:pStyle w:val="Struck"/></w:pPr>{r("x", OFF)}', False),
        (
            f'<w:pPr><w:pStyle w:val="StruckTwice"/></w:pPr>{r("x", OFF)}',
            True,
        ),  # w:strike off says nothing of w:dstrike
        (r("x", OFF), False),
        (r("x", '<w:dstrike w:val="false"/>'), False),
        (r("x"), False),
    ],
)
def test_whichever_layer_strikes_it(block: str, struck: bool) -> None:
    expected = "~~x~~" if struck else "x"
    assert (text(block), md(block)) == (expected, expected)


def test_what_the_run_adds_to_its_style_is_still_known() -> None:
    """``strike`` stays what the run adds to its paragraph's style; ``struck`` is whether the text is struck."""
    by_style, by_run = extract(_package(f'<w:pPr><w:pStyle w:val="Struck"/></w:pPr>{r("x")}', r("x", DOUBLE))).blocks
    assert (by_style.runs[0].strike, by_style.runs[0].struck) == (False, True)
    assert (by_run.runs[0].strike, by_run.runs[0].struck) == (True, True)


# -- the pairs -----------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("block", "plain", "in_markdown"),
    [
        (s("one ") + s("two", "<w:b/>"), "~~one two~~", "~~one **two**~~"),
        (
            r("a") + s(" one ") + s("two", "<w:b/>") + r("b"),
            "a ~~one two~~b",
            "a ~~one **two**~~b",
        ),
        (r("a") + s(" one ") + r("b"), "a ~~one~~ b", "a ~~one~~ b"),
        (r("a") + s("  ") + r("b"), "a  b", "a  b"),
        (s("one") + s("  ") + s("two"), "~~one  two~~", "~~one  two~~"),
        (s("one") + s("  ", "<w:b/>") + r("two"), "~~one~~  two", "~~one~~  two"),
        (s("up\ndown"), "~~up~~\n~~down~~", "~~up~~  \n~~down~~"),
        (s("up \n") + r("on"), "~~up~~ \non", None),
        (s("\u00a0x\u00a0"), "\u00a0~~x~~\u00a0", "\u00a0~~x~~\u00a0"),
        (
            s("x\u0085"),
            "~~x\u0085~~",
            None,
        ),  # U+0085 is white space to Python and not to Java
        (s("a") + r("") + s("b"), "~~ab~~", "~~ab~~"),
        (s("a") + "<w:r><w:lastRenderedPageBreak/></w:r>" + s("b"), "~~ab~~", "~~ab~~"),
        (s("f()", MONO), "~~f()~~", "~~`f()`~~"),
        (
            s("call ") + s("f()", MONO) + s(" now"),
            "~~call f() now~~",
            "~~call `f()` now~~",
        ),
        (r("a") + s("  ", MONO) + r("b"), "a  b", "a`  `b"),
        (
            s("a~~b"),
            "~~a~~b~~",
            None,
        ),  # a document's own marks stand as written (REQ-602)
    ],
)
def test_one_pair_for_neighbours_with_the_white_space_outside(block: str, plain: str, in_markdown: str | None) -> None:
    assert text(block) == plain
    if in_markdown is not None:
        assert md(block) == in_markdown


def test_what_is_written_between_parts_them() -> None:
    math = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>'
    assert text(s("a") + math + s("b")) == "~~a~~$x$~~b~~"
    assert md(s("a") + math + s("b")) == "~~a~~$x$~~b~~"
    markers = s("a") + "<w:r><w:lastRenderedPageBreak/></w:r>" + s("b")
    assert text(markers, page_markers=True) == "~~a~~[page 2]~~b~~"


def test_in_every_view() -> None:
    block = s("a") + dele(s("b")) + ins(s("c")) + r("d")
    assert text(block) == "~~ac~~d"
    assert text(block, view="original") == "~~ab~~d"
    assert text(block, view="markup") == "~~a~~{--~~b~~--}{++~~c~~++}d"
    assert md(block) == "~~ac~~d"
    assert md(block, view="markup") == "~~a~~{--~~b~~--}{++~~c~~++}d"


@pytest.mark.parametrize(("view", "resolve"), [("accepted", accept_all), ("original", reject_all)])
def test_a_strike_that_is_itself_tracked(view: str, resolve: Any) -> None:
    """A ``w:rPrChange`` of a strike: each view marks what its resolved document does."""
    was = f"<w:r><w:rPr>{STRIKE}<w:rPrChange {BY}><w:rPr/></w:rPrChange></w:rPr><w:t>new strike</w:t></w:r>"
    now = f"<w:r><w:rPr><w:rPrChange {BY}><w:rPr>{DOUBLE}</w:rPr></w:rPrChange></w:rPr><w:t>old strike</w:t></w:r>"
    package = _package(was, now)
    result = extract(package, view=view)
    expected = {
        "accepted": "~~new strike~~\nold strike\n",
        "original": "new strike\n~~old strike~~\n",
    }[view]
    assert plain_text(result) == expected
    resolve(package)
    assert plain_text(extract(package)) == expected
    assert markdown(extract(package)) == markdown(result)


def test_a_table_in_each_form() -> None:
    row = "<w:tr><w:tc><w:p>{}</w:p></w:tc><w:tc><w:p>{}</w:p></w:tc></w:tr>"
    table = f"<w:tbl>{row.format(r('Item'), s('Price'))}{row.format(r('x'), s('1.316') + r('1.335'))}</w:tbl>"
    assert text(table) == "Item\t~~Price~~\nx\t~~1.316~~1.335"
    assert "| x    | ~~1.316~~1.335 |" in text(table, tables="grid")  # the marks are in the width
    assert md(table).splitlines()[-1] == "|x|~~1.316~~1.335|"


# -- Markdown ------------------------------------------------------------------------------------------


def test_the_option_is_plain_texts() -> None:
    """``struck: asis`` is plain text's (REQ-712): Markdown always marks struck text (REQ-703)."""
    assert (text(s("x"), struck="asis"), md(s("x"), struck="asis")) == ("x", "~~x~~")


def test_a_link_holds_its_own_pair() -> None:
    link = f'<w:hyperlink w:anchor="here">{s("in")}</w:hyperlink>'
    assert text(s("a ") + link) == "~~a in~~"
    assert md(s("a ") + link) == "~~a~~ [~~in~~](#here)"


def test_a_heading_struck_by_its_style() -> None:
    block = f'<w:pPr><w:pStyle w:val="HeadStruck"/><w:outlineLvl w:val="0"/></w:pPr>{r("Repealed")}'
    assert (text(block), md(block)) == ("~~Repealed~~", "# ~~Repealed~~")


@pytest.mark.parametrize(
    "block",
    [
        r("a") + s(" one ") + s("two", "<w:b/>") + r(" b"),
        s("one", "<w:i/>") + s(" two ", "<w:b/>") + s("three") + r(" four"),
        r("call ") + s("f()", MONO) + r(" now"),
        f'<w:pPr><w:pStyle w:val="Struck"/></w:pPr>{r("styled, ")}{r("not this", OFF)}{r(" but this")}',
        s("up\ndown"),
        r("a ") + s("  ") + r("b"),
    ],
)
def test_the_markdown_reads_back_as_struck(block: str) -> None:
    """Read by a parser of GFM's strikethrough: the same words are struck, and no tilde is text."""
    package = _package(block)
    again = create_package()
    again.body.insert_markdown(markdown(extract(package)))

    def struck(result: Any) -> list[tuple[str, bool]]:
        out: list[tuple[str, bool]] = []
        for b in result.blocks:
            for run in b.runs:
                for word in run.text.split():
                    out.append((word, run.struck))
        return out

    assert struck(extract(again)) == struck(extract(package))


# -- the text a caller finds and replaces by ---------------------------------------------------------


def test_get_text_has_no_marks_in_any_view() -> None:
    package = _package(s("a") + dele(s("b")) + ins(s("c")))
    paragraph = package.body.paragraphs[0]
    assert (
        paragraph.text,
        paragraph.get_text(),
        paragraph.get_text(view="original"),
    ) == ("ac", "ac", "ab")
    assert paragraph.get_text(view="markup") == package.body.get_text(view="markup") == "a{--b--}{++c++}"
