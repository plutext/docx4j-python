"""A built-in style is the document's own, whatever its id, and never added twice. CR-051 Phase A2.

Word in another language gives its built-in styles other ids: a German document's Normal is ``Standard``. Looking for
the English id only, an edit added a second style of the same name, and Word merges the two and keeps the last (round
``styleids-w1``, t1 to t3): a comment added to a German document redrew its other comments (0.1.0 and 0.2.0). And a style
added there was based on ``Normal``, which nothing defined, so it was drawn from the document defaults (q1).
"""

from __future__ import annotations

import io
from collections import Counter
from collections.abc import Callable
from pathlib import Path
from typing import Any

import pytest

from docx4j_py import load
from docx4j_py.fragments import wml
from docx4j_py.model.content.styles import (
    BUILT_IN_STYLES,
    _is_linked_char,
    _kind_of,
    _known_styles,
    ensure_style,
    find_own_style_id,
    own_style_id,
)
from docx4j_py.model.text import TextOptions, extract
from docx4j_py.model.values import effective, on_off
from docx4j_py.traversal import element_name, iter_nodes

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures" / "style-ids"
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
#: Built-ins this document's tests need, under the ids German Word gives them.
GERMAN = [
    ("paragraph", "berschrift1", "heading 1"),
    ("paragraph", "Listenabsatz", "List Paragraph"),
    ("paragraph", "Aufzhlungszeichen", "List Bullet"),
    ("paragraph", "Zitat", "Quote"),
    ("paragraph", "Kommentartext", "annotation text"),
    ("character", "Kommentarzeichen", "annotation reference"),
    ("character", "Link", "Hyperlink"),
    ("character", "Platzhaltertext", "Placeholder Text"),
    ("table", "Tabellenraster", "Table Grid"),
    ("table", "EinfacheTabelle1", "Plain Table 1"),
]


def _load(name: str) -> Any:
    return load(FIXTURES / f"{name}.docx")


def _again(package: Any) -> Any:
    return load(io.BytesIO(package.save()))


def _styles(part: Any) -> list[Any]:
    return list(part.contents.style)


def _german() -> Any:
    """The base with more of German Word's styles, saved and opened again, so that its styles part is unread."""
    package = _load("b0-german")
    styles = package.style_definitions_part.contents.style
    for kind, style_id, name in GERMAN:
        styles.append(wml(f'<w:style {W} w:type="{kind}" w:styleId="{style_id}"><w:name w:val="{name}"/></w:style>', wrapper="styles"))
    again = _again(package)
    assert not again.style_definitions_part.is_unmarshalled
    return again


def _references(part: Any) -> set[str]:
    names = {"pStyle", "rStyle", "tblStyle"}
    return {
        str(node.val)
        for node in iter_nodes(part.contents, mce="all")
        if (element_name(node) or "").rpartition("}")[2] in names
    }


def _check(package: Any) -> None:
    """No two styles of one name, and every style a part names is defined."""
    styles = _styles(package.style_definitions_part)
    names = Counter((_kind_of(s), s.name.val.lower()) for s in styles)
    assert [name for name, count in names.items() if count > 1] == []
    ids = {s.style_id for s in styles}
    assert len(ids) == len(styles)
    parts = [package.main_document_part, package.main_document_part.comments_part]
    for part in parts:
        if part is not None:
            assert _references(part) - ids == set(), part


def test_the_table_of_built_ins_agrees_with_known_styles() -> None:
    """The rule compares names, types and custom flags, so the table must have KnownStyles.xml's."""
    known = _known_styles()
    for entry in BUILT_IN_STYLES:
        style = known.get(entry.style_id)
        if style is None:
            continue  # the seven modern table styles
        facts = (_kind_of(style), style.name.val, on_off(effective(style, "custom_style")))
        assert facts == (entry.type, entry.stored_name or entry.name, _is_linked_char(entry)), entry.style_id


@pytest.mark.parametrize("unread", [True, False])
def test_every_built_in_is_found_under_any_id(unread: bool) -> None:
    """All 171, each defined under an id of its own: found, and nothing added."""
    package = _load("p4-another-type")
    styles = package.style_definitions_part.contents.style
    del styles[:]
    for n, entry in enumerate(BUILT_IN_STYLES):
        custom = ' w:customStyle="1"' if _is_linked_char(entry) else ""
        name = entry.stored_name or entry.name
        styles.append(wml(f'<w:style {W} w:type="{entry.type}"{custom} w:styleId="s{n}"><w:name w:val="{name}"/></w:style>', wrapper="styles"))
    if unread:
        package = _again(package)
    for n, entry in enumerate(BUILT_IN_STYLES):
        assert find_own_style_id(package, entry.style_id) == f"s{n}"
        assert ensure_style(package, entry.style_id) == f"s{n}"
    assert package.style_definitions_part.is_unmarshalled is not unread
    assert len(_styles(package.style_definitions_part)) == len(BUILT_IN_STYLES)


def _last(package: Any) -> Any:
    return package.body.insert_paragraph("the text", location="End")


def _comment(package: Any) -> None:
    comment = _last(package).insert_comment("one\rtwo")
    comment.reply("three")
    comment.content = "four"


def _link(package: Any) -> None:
    _last(package).get_range().hyperlink = "https://example.com/"


def _placeholder(package: Any) -> None:
    control = package.body.insert_paragraph("", location="End").insert_content_control("PlainText")
    control.placeholder_text = "type here"
    assert control.is_showing_placeholder
    assert "Platzhaltertext" in _references(package.main_document_part)


def _facade(package: Any) -> None:
    from docx4j_py.docx import Document

    document = Document(io.BytesIO(package.save()))
    document.add_heading("h", level=1)
    document.add_paragraph("x", style="List Bullet")
    document.add_table(1, 1, style="Table Grid")
    document.add_comment(document.paragraphs[0].runs, text="c")
    _check(document.package)
    assert len(_styles(document.package.style_definitions_part)) == 6 + len(GERMAN)


MARKDOWN = "# H\n\n## I\n\n- a\n\n> q\n\n[x](https://example.com)\n\n| a |\n|---|\n| b |\n"
ROUTES: dict[str, Callable[[Any], Any]] = {
    "a comment": _comment,
    "a list": lambda p: _last(p).start_new_list(),
    "a list over Standard": lambda p: p.body.paragraphs[1].start_new_list(),
    "a link": _link,
    "a placeholder": _placeholder,
    "a paragraph's style by name": lambda p: setattr(_last(p), "style", "Heading 1"),
    "a paragraph's style by id": lambda p: setattr(_last(p), "style", "Heading1"),
    "style_built_in": lambda p: setattr(_last(p), "style_built_in", "Heading2"),
    "style_built_in, Normal": lambda p: setattr(_last(p), "style_built_in", "Normal"),
    "a table's style by name": lambda p: setattr(p.body.tables[0], "style", "Table Grid"),
    "a table's style_built_in": lambda p: setattr(p.body.tables[0], "style_built_in", "PlainTable1"),
    "insert_table": lambda p: p.body.insert_table(1, 1, style="Table Grid"),
    "Markdown": lambda p: p.body.insert_markdown(MARKDOWN, location="End"),
    "the facade": _facade,
}


@pytest.mark.parametrize("route", ROUTES)
def test_no_route_adds_a_style_the_document_has(route: str) -> None:
    package = _german()
    before = package.style_definitions_part.read_xml()
    ROUTES[route](package)
    data = package.save()
    again = load(io.BytesIO(data))
    _check(again)
    assert len(_styles(again.style_definitions_part)) == 6 + len(GERMAN)
    if "paragraph" not in route:  # which reads the part, and so writes it anew
        assert load(io.BytesIO(data)).style_definitions_part.read_xml() == before, "and the styles part is not written"


def test_the_document_s_own_ids_are_what_is_written() -> None:
    package = _german()
    _comment(package)
    assert _references(package.main_document_part.comments_part) == {"Kommentartext", "Kommentarzeichen"}
    assert "Kommentarzeichen" in _references(package.main_document_part)
    paragraph = package.body.paragraphs[1]
    assert paragraph.style_id == "Standard"
    paragraph.start_new_list()
    assert paragraph.style_id == "Listenabsatz", "Standard is Normal, so the item takes List Paragraph"
    _link(package)
    assert "Link" in _references(package.main_document_part)
    package.body.paragraphs[-1].get_range().hyperlink = ""
    assert "Link" not in _references(package.main_document_part), "and the link's style goes with it"


def test_a_style_reads_back_as_it_was_set() -> None:
    """The getters go by the name too, before the styles part is read as after."""
    package = _german()
    heading = package.body.paragraphs[2]
    assert (heading.style_id, heading.style, heading.style_built_in) == ("berschrift2", "Heading 2", "Heading2")
    assert not package.style_definitions_part.is_unmarshalled
    for value, style_id, name in (("Heading1", "berschrift1", "Heading 1"), ("Quote", "Zitat", "Quote"), ("Normal", "Standard", "Normal")):
        heading.style_built_in = value
        assert (heading.style_id, heading.style, heading.style_built_in) == (style_id, name, value)
    table = package.body.tables[0]
    table.style_built_in = "PlainTable1"
    assert (table.style_id, table.style, table.style_built_in) == ("EinfacheTabelle1", "Plain Table 1", "PlainTable1")


def test_an_added_style_is_based_on_the_document_s_own() -> None:
    """Round styleids-w1's q2, which Word drew in the document's Normal; q1 is what was written before."""
    package = _load("b0-german")
    added = _last(package)
    added.style = "List Bullet"
    for each in (package, _again(package)):
        paragraph = each.body.paragraphs[-1]
        [style] = [s for s in _styles(each.style_definitions_part) if s.style_id == "ListBullet"]
        assert style.based_on.val == "Standard"
        assert (paragraph.font.name, paragraph.font.size) == ("Courier New", 14.0)
        _check(each)


@pytest.mark.parametrize(("probe", "face", "size"), [("q1-dangling-base", "Arial", 10.0), ("q2-base-mapped", "Courier New", 14.0)])
def test_word_s_reading_of_the_base(probe: str, face: str, size: float) -> None:
    font = _load(probe).body.paragraphs[-1].font
    assert (font.name, font.size) == (face, size)


def test_every_added_definition_names_only_the_document_s_styles() -> None:
    """All of KnownStyles.xml added to a German document: no id is left that another style of the name has."""
    package = _load("b0-german")
    for style_id in _known_styles():
        ensure_style(package, style_id)
    _check(package)
    styles = {s.style_id: s for s in _styles(package.style_definitions_part)}
    for style in styles.values():
        for reference in (style.based_on, style.next, style.link):
            assert reference is None or reference.val in styles, style.style_id
    assert styles["Heading3"].based_on.val == "Standard"
    assert styles["TableGrid"].based_on.val == "NormaleTabelle"
    assert styles["QuoteChar"].based_on.val == "Absatz-Standardschriftart"
    assert "Heading2Char" not in styles, "found through berschrift2's own link"
    assert own_style_id(package, "Heading2Char") == "berschrift2Zchn"
    defaults = Counter(_kind_of(s) for s in styles.values() if on_off(effective(s, "default")))
    assert defaults == {"paragraph": 1, "character": 1, "table": 1, "numbering": 1}


def _links(package: Any) -> dict[str, str]:
    return {s.style_id: s.link.val for s in _styles(package.style_definitions_part) if s.link is not None}


@pytest.mark.parametrize("asked", ["Heading3", "Heading3Char"])
def test_a_linked_style_brings_its_partner(asked: str) -> None:
    """CR-051 Q4: the two are added together, each linked to the other, as Word's files have them.

    Round ``cr051-a2``: Word's save dropped the link of a heading 3 added alone.
    """
    package = _load("b0-german")
    assert ensure_style(package, asked) == asked
    again = _again(package)
    for each in (package, again):
        links = _links(each)
        assert (links["Heading3"], links["Heading3Char"]) == ("Heading3Char", "Heading3")
        styles = {s.style_id: s for s in _styles(each.style_definitions_part)}
        assert len(styles) == 8
        assert styles["Heading3"].p_pr.num_pr is None, "and not one of the document's lists"
        assert styles["Heading3Char"].based_on.val == "Absatz-Standardschriftart"
    part = again.style_definitions_part.contents.style
    assert ensure_style(again, "Heading3") == "Heading3" and ensure_style(again, "Heading3Char") == "Heading3Char"
    assert len(part) == 8, "and neither is added again"


def test_every_link_added_names_a_style_that_links_back() -> None:
    package = _load("b0-german")
    for style_id in _known_styles():
        if _kind_of(_known_styles()[style_id]) == "paragraph":
            ensure_style(package, style_id)
    links = _links(package)
    assert len(links) == 80, "KnownStyles.xml's 40 pairs, one of them the document's own"
    assert {style_id: links[links[style_id]] for style_id in links} == {style_id: style_id for style_id in links}


def test_a_partner_the_document_has_is_linked_to_and_not_added() -> None:
    package = _load("b0-german")
    package.style_definitions_part.contents.style.append(
        wml(f'<w:style {W} w:type="character" w:customStyle="1" w:styleId="H3C"><w:name w:val="Heading 3 Char"/><w:link w:val="Heading3"/></w:style>', wrapper="styles")
    )
    ensure_style(package, "Heading3")
    assert len(_styles(package.style_definitions_part)) == 8
    assert (_links(package)["Heading3"], _links(package)["H3C"]) == ("H3C", "Heading3")


def test_a_partner_s_taken_id() -> None:
    """The pair links by the ids each was given."""
    package = _load("b0-german")
    for style_id in ("Heading3", "Heading3Char"):
        package.style_definitions_part.contents.style.append(
            wml(f'<w:style {W} w:type="paragraph" w:customStyle="1" w:styleId="{style_id}"><w:name w:val="Mine {style_id}"/></w:style>', wrapper="styles")
        )
    assert ensure_style(package, "Heading3") == "Heading31"
    assert (_links(package)["Heading31"], _links(package)["Heading3Char1"]) == ("Heading3Char1", "Heading31")


def test_an_id_another_style_has_is_left_to_it() -> None:
    """q4: Word reads Heading21 as heading 2, and "My Heading", of id Heading2, as a style like any other."""
    package = _load("q4-id-taken")
    assert own_style_id(package, "Heading2") == "Heading21"
    heading = _last(package)
    heading.style_built_in = "Heading2"
    assert (heading.style_id, heading.style) == ("Heading21", "Heading 2")
    assert package.body.paragraphs[-2].style == "My Heading"
    styles = package.style_definitions_part.contents.style
    del styles[[s.style_id for s in styles].index("Heading21")]
    assert ensure_style(package, "Heading2") == "Heading21", "a new id, as Word's save takes one"
    assert [s.name.val for s in styles if s.style_id in ("Heading2", "Heading21")] == ["My Heading", "heading 2"]


def test_a_base_whose_id_is_another_style_s_is_dropped() -> None:
    """A style of id Normal that isn't Normal gives an added one nothing (docx4j's wnd04)."""
    package = load(FIXTURES.parent / "word-defaults" / "wnd04-id-normal-name-other.docx")
    ensure_style(package, "ListBullet")
    [added] = [s for s in _styles(package.style_definitions_part) if s.style_id == "ListBullet"]
    assert added.based_on is None


@pytest.mark.parametrize(
    ("probe", "style_id", "own"),
    [
        ("p1-case", "Heading2", "X2"),
        ("p1-case", "Caption", "XC"),
        ("p2-lowercase-normal", "Normal", "Standard"),
        ("p2-lowercase-normal", "TableNormal", "NormaleTabelle"),
        ("p3-comma-and-aliases", "Heading2", "X2"),
        ("p3-comma-and-aliases", "Heading3", "X3"),
        ("p4-another-type", "Heading2", None),
    ],
)
def test_the_name_in_any_case_before_a_comma_and_of_the_same_type(probe: str, style_id: str, own: str | None) -> None:
    assert find_own_style_id(_load(probe), style_id) == own


@pytest.mark.parametrize("aliased_last", [True, False])
def test_a_name_with_a_comma_is_used_only_where_there_is_no_other(aliased_last: bool) -> None:
    """Word reads "heading 2,h2" as a custom style (p3), so a "heading 2" in the document is the one, wherever it stands."""
    package = _load("b0-german")
    styles = package.style_definitions_part.contents.style
    aliased = wml(f'<w:style {W} w:type="paragraph" w:styleId="X2"><w:name w:val="heading 2,h2"/></w:style>', wrapper="styles")
    styles.insert(len(styles) if aliased_last else 0, aliased)
    assert find_own_style_id(package, "Heading2") == "berschrift2"
    assert find_own_style_id(_again(package), "Heading2") == "berschrift2"


def test_the_later_of_two_of_one_name_is_used() -> None:
    """The definition Word keeps for both (t1 to t3)."""
    package = _load("b0-german")
    second = wml(f'<w:style {W} w:type="paragraph" w:styleId="Zweite"><w:name w:val="heading 2"/></w:style>', wrapper="styles")
    package.style_definitions_part.contents.style.append(second)
    assert find_own_style_id(package, "Heading2") == "Zweite"


@pytest.mark.parametrize("typed", [False, True])
def test_two_ids_of_one_name_are_one_style_to_a_list(typed: bool) -> None:
    """The level names ``Aufzhlungszeichen``; Word bullets ``ListBullet``, of the same name, too (round ``styleids-w3``, g2)."""
    package = _load("g2-list-copied")
    if typed:
        assert package.style_definitions_part.contents
    blocks = [b for b in extract(package, TextOptions(list_labels=True)).blocks if b.numbering is not None or "bullet" in b.text]
    assert [(b.style, b.list_label) for b in blocks] == [
        ("Aufzhlungszeichen", "\uf0b7\t"),
        ("ListBullet", "\uf0b7\t"),
        ("Aufzhlungszeichen", "\uf0b7\t"),
    ]


@pytest.mark.parametrize("change", ["custom", "name"])
def test_two_styles_that_are_not_one_to_word_stay_two_to_a_list(change: str) -> None:
    package = _load("g2-list-copied")
    [copy] = [s for s in _styles(package.style_definitions_part) if s.style_id == "ListBullet"]
    if change == "custom":
        copy.custom_style = True
    else:
        copy.name.val = "My Bullet"
    blocks = {b.style: b.list_label for b in extract(package, TextOptions(list_labels=True)).blocks if "bullet" in b.text}
    assert blocks == {"Aufzhlungszeichen": "\uf0b7\t", "ListBullet": None}


def test_a_custom_style_of_the_name_is_not_the_built_in() -> None:
    """As Word reads it (wcs02, wnd02). A name a caller gives still finds it: it is what the document shows."""
    package = _load("b0-german")
    [heading] = [s for s in _styles(package.style_definitions_part) if s.style_id == "berschrift2"]
    heading.custom_style = True
    assert find_own_style_id(package, "Heading2") is None
    paragraph = _last(package)
    paragraph.style = "Heading 2"
    assert paragraph.style_id == "berschrift2"
    assert paragraph.style_built_in == "Other"


def test_the_glossary_s_own_placeholder_style() -> None:
    """A placeholder written into a German glossary takes its Platzhaltertext, and adds no second one."""
    package = _german()
    _placeholder(package)
    first = _again(package)
    glossary = first.main_document_part.glossary_document_part
    for style in _styles(glossary.style_definitions_part):
        style.style_id = {"DefaultParagraphFont": "Absatz-Standardschriftart", "PlaceholderText": "Platzhaltertext"}[style.style_id]
        if style.based_on is not None:
            style.based_on.val = "Absatz-Standardschriftart"
    for node in iter_nodes(glossary.contents, mce="all"):
        if (element_name(node) or "").endswith("}rStyle"):
            node.val = "Platzhaltertext"
    second = _again(first)
    before = len(glossary.contents.doc_parts.doc_part)
    _last(second).insert_content_control("PlainText").placeholder_text = "type here too"
    glossary = _again(second).main_document_part.glossary_document_part
    assert sorted(s.style_id for s in _styles(glossary.style_definitions_part)) == ["Absatz-Standardschriftart", "Platzhaltertext"]
    assert len(glossary.contents.doc_parts.doc_part) == before + 1
    assert _references(glossary) == {"Platzhaltertext"}


def test_a_trial_adds_nothing() -> None:
    package = _load("b0-german")
    with package.dry_run() as trial:
        trial.body.insert_paragraph("x", location="End").style = "List Bullet"
    assert len(_styles(package.style_definitions_part)) == 6


def test_a_script_names_a_built_in_in_any_document() -> None:
    """``to_api_script`` writes the built-in's name, not this document's id for it."""
    script = str(_load("b0-german").body.to_api_script())
    assert 'style_built_in = "Heading2"' in script
    assert "style_id" not in script
