"""A paragraph's table context in the property resolver. CR-008, docx4j CR-030.

The parity goldens (``test_properties_goldens.py``) hold the resolver's answers
in a cell to docx4j's. Here are docx4j's own unit tests, ported
(``PropertyResolverTableStyleTest``, ``TableStyleConditionsTest``,
``TableContextResolutionTest``), and this package's shapes.
"""

from __future__ import annotations

import io
import zipfile
from typing import Any

import pytest

from docx4j_py import load
from docx4j_py.model.values import colour, is_on

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT = "application/vnd.openxmlformats-officedocument.wordprocessingml"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"

NORMAL = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>{}</w:style>'
TABLE_NORMAL = (
    '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="{}"/><w:tblPr>'
    '<w:tblCellMar><w:left w:w="300" w:type="dxa"/><w:right w:w="300" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
)


def styles(*more: str, defaults: str = "", normal: str = "", table_normal: str = "Normal Table") -> str:
    """A ``w:styles`` with a Normal, a default table style of 300 twip margins, and `more`."""
    doc_defaults = f"<w:docDefaults><w:rPrDefault><w:rPr>{defaults}</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>"
    return doc_defaults + NORMAL.format(normal) + TABLE_NORMAL.format(table_normal) + "".join(more)


def document(body: str, styles_xml: str | None = None, *, mode: int | None = 15, settings: str = "", **options: Any) -> Any:
    """A package of a body, a styles part and a settings part stating a compatibility mode (None: states none)."""
    names = f'xmlns:w="{W}" xmlns:r="{REL}" xmlns:mc="{MC}" xmlns:w14="{W14}"'
    stated = "" if mode is None else (
        f'<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/>'
    )
    parts = {
        "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        f'<Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/>'
        f'<Override PartName="/word/styles.xml" ContentType="{CT}.styles+xml"/>'
        f'<Override PartName="/word/settings.xml" ContentType="{CT}.settings+xml"/></Types>',
        "_rels/.rels": '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>',
        "word/_rels/document.xml.rels": '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{REL}/styles" Target="styles.xml"/>'
        f'<Relationship Id="rId2" Type="{REL}/settings" Target="settings.xml"/></Relationships>',
        "word/document.xml": f"<w:document {names}><w:body>{body}</w:body></w:document>",
        "word/styles.xml": f"<w:styles {names}>{styles() if styles_xml is None else styles_xml}</w:styles>",
        "word/settings.xml": f"<w:settings {names}><w:compat>{stated}{settings}</w:compat></w:settings>",
    }
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for name, text in parts.items():
            target.writestr(name, text)
    out.seek(0)
    return load(out, **options)


def p(text: str = "x", p_pr: str = "", r_pr: str = "") -> str:
    p_pr = f"<w:pPr>{p_pr}</w:pPr>" if p_pr else ""
    r_pr = f"<w:rPr>{r_pr}</w:rPr>" if r_pr else ""
    return f"<w:p>{p_pr}<w:r>{r_pr}<w:t>{text}</w:t></w:r></w:p>"


def tc(content: str, tc_pr: str = "") -> str:
    return f"<w:tc><w:tcPr>{tc_pr}</w:tcPr>{content}</w:tc>"


def tr(*cells: str, tr_pr: str = "") -> str:
    return f"<w:tr><w:trPr>{tr_pr}</w:trPr>{''.join(cells)}</w:tr>"


def tbl(*rows: str, style: str | None = None, look: str = "", tbl_pr: str = "", columns: int = 2) -> str:
    named = "" if style is None else f'<w:tblStyle w:val="{style}"/>'
    grid = '<w:gridCol w:w="2000"/>' * columns
    return f"<w:tbl><w:tblPr>{named}{tbl_pr}{look}</w:tblPr><w:tblGrid>{grid}</w:tblGrid>{''.join(rows)}</w:tbl>"


def _left(resolver: Any, table: Any) -> Any:
    margins = resolver.get_effective_table_style(table.element.tbl_pr).tbl_pr.tbl_cell_mar
    return None if margins is None or margins.left is None else margins.left.w


# ---------------------------------------------------------------- section 2.2: a w:tblStyle naming no table style

OTHERS = "".join(
    f'<w:style{kind} w:styleId="{name}"><w:name w:val="{name}"/><w:rPr><w:b/></w:rPr></w:style>'
    for name, kind in (
        ("SomeChar", ' w:type="character"'),
        ("SomePara", ' w:type="paragraph"'),
        ("SomeNum", ' w:type="numbering"'),
        ("NoType", ""),
    )
)
GRID = (
    '<w:style w:type="table" w:styleId="Grid2"><w:name w:val="Grid 2"/><w:tblPr><w:tblCellMar>'
    '<w:left w:w="50" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
)


@pytest.mark.parametrize("style", ["SomeChar", "SomePara", "SomeNum", "NoType", "Normal", "Nope"])
def test_a_tbl_style_naming_no_table_style_takes_the_default(style: str) -> None:
    """docx4j ``aTblStyleNamingNoTableStyleTakesTheDefault`` (Word's round ``cr089-ag1``)."""
    package = document(tbl(tr(tc(p())), style=style), styles(OTHERS, GRID, table_normal="My Default"))
    resolver, [table] = package.get_property_resolver(), package.body.tables
    assert resolver.get_table_style_id_of(table.element.tbl_pr) == "TableNormal"
    assert not resolver.names_table_style(style)
    assert _left(resolver, table) == 300, "the default as written, not Word's built-in"
    assert not table.reaches_default_table_style
    assert (table.style_id, table.effective_style_id, table.style) == (style, "TableNormal", "My Default")


def test_a_tbl_style_naming_a_table_style_is_that_one() -> None:
    package = document(tbl(tr(tc(p())), style="Grid2"), styles(OTHERS, GRID, table_normal="My Default"))
    resolver, [table] = package.get_property_resolver(), package.body.tables
    assert resolver.names_table_style("Grid2") and not resolver.names_table_style(None)
    assert (_left(resolver, table), table.effective_style_id, table.style) == (50, "Grid2", "Grid 2")


def test_a_character_style_named_with_words_own_default_table_style() -> None:
    """docx4j ``aCharacterStyleNamedWithTheTemplatesDefault``: the built-in."""
    package = document(tbl(tr(tc(p())), style="SomeChar"), styles(OTHERS))
    resolver, [table] = package.get_property_resolver(), package.body.tables
    assert _left(resolver, table) == 108 and table.reaches_default_table_style


def test_the_markup_is_left_alone_and_a_style_added_later_is_seen() -> None:
    package = document(tbl(tr(tc(p())), style="TableGrid"))
    [table] = package.body.tables
    assert table.effective_style_id == "TableNormal"
    assert table.style_id == "TableGrid", "a read writes nothing"
    table.style_built_in = "TableGrid"
    assert (table.effective_style_id, table.style) == ("TableGrid", "Table Grid")


def test_the_facade_reads_it_as_python_docx_does() -> None:
    import docx4j_py.docx as docx

    package = document(tbl(tr(tc(p())), style="Nope"), styles(table_normal="My Default"))
    out = io.BytesIO()
    package.save(out)
    out.seek(0)
    assert docx.Document(out).tables[0].style.name == "My Default"


# ---------------------------------------------------------------- resolved in a cell: docx4j's TableContextResolutionTest

BASE = (
    '<w:style w:type="table" w:styleId="Base"><w:name w:val="Base"/><w:basedOn w:val="TableNormal"/><w:rPr><w:sz w:val="18"/></w:rPr>'
    '<w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/></w:tblPr>'
    '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr><w:trPr><w:tblHeader/></w:trPr></w:tblStylePr>'
    '<w:tblStylePr w:type="firstCol"><w:rPr><w:i/></w:rPr></w:tblStylePr>'
    '<w:tblStylePr w:type="band1Horz"><w:rPr><w:u w:val="single"/></w:rPr></w:tblStylePr>'
    '<w:tblStylePr w:type="lastRow"><w:rPr><w:strike/></w:rPr></w:tblStylePr>'
    '<w:tblStylePr w:type="nwCell"><w:rPr><w:color w:val="0000FF"/></w:rPr></w:tblStylePr></w:style>'
)
CHILD = (
    '<w:style w:type="table" w:customStyle="1" w:styleId="Child"><w:name w:val="Child"/><w:basedOn w:val="Base"/>'
    '<w:tblStylePr w:type="firstRow"><w:rPr><w:b w:val="0"/></w:rPr></w:tblStylePr></w:style>'
)
NO_BOLD = (
    '<w:style w:type="paragraph" w:styleId="NoBold"><w:name w:val="No Bold"/><w:basedOn w:val="Normal"/>'
    '<w:rPr><w:b w:val="0"/></w:rPr></w:style>'
)
STYLES = styles(BASE, CHILD, NO_BOLD, defaults='<w:sz w:val="20"/>').replace(
    "<w:pPrDefault/>", '<w:pPrDefault><w:pPr><w:spacing w:after="200"/></w:pPr></w:pPrDefault>'
)
FULL_LOOK = '<w:tblLook w:firstRow="1" w:lastRow="1" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>'
ROW_LOOK = '<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/>'

NESTED = tbl(tr(tc(p("nested r0 c0"))), style="Base", columns=1)
BODY = (
    p("outside")
    + tbl(
        tr(tc(p("t1 r0 c0")), tc(p("t1 r0 c1"))),
        tr(tc(p("t1 r1 c0")), tc(p("t1 r1 c1 direct", r_pr='<w:u w:val="none"/>') + NESTED + p("t1 r1 c1 after"))),
        tr(tc(p("t1 r2 c0")), tc(p("t1 r2 c1"))),
        style="Child",
        look=FULL_LOOK,
    )
    + p("between")
    + tbl(tr(tc(p("t2 r0 c0"))), tr(tc(p("t2 r1 c0"))), style="Base", look='<w:tblLook w:val="0000"/>')
    + p("between")
    + tbl(
        tr(tc(p("t3 r0 c0")), tc(p("t3 r0 c1", '<w:pStyle w:val="NoBold"/>'))),
        tr(tc(p("t3 r1 c0")), tc(p("t3 r1 c1")), tr_pr='<w:cnfStyle w:val="100000000000"/>'),
        tr(tc(p("t3 r2 c0")), tc(p("t3 r2 c1"))),
        style="Base",
    )
)


class Resolved:
    """What a run, a paragraph and its mark resolve to in their cell, by the tracker's context, with the parents' checked."""

    def __init__(self, package: Any) -> None:
        from docx4j_py.model.table import TableContextTracker

        self.package, self.resolver = package, package.get_property_resolver()
        self.found = {
            _own_text(paragraph): (paragraph, context)
            for paragraph, context in TableContextTracker(self.resolver).paragraphs(
                package.main_document_part.contents.body
            )
        }
        for text, (paragraph, context) in self.found.items():
            other = self.resolver.cell_context_of(paragraph)
            assert (context is None) == (other is None), text
            assert context is None or (context.key, context.conditions) == (other.key, other.conditions), text

    def run(self, text: str) -> Any:
        paragraph, context = self.found[text]
        run = next(item for item in paragraph.content if type(item).__name__ == "R")
        return self.resolver.get_effective_rpr(run.r_pr, paragraph.p_pr, context)

    def paragraph(self, text: str) -> Any:
        paragraph, context = self.found[text]
        return self.resolver.get_effective_ppr(paragraph.p_pr, context)

    def look(self, text: str) -> str:
        """The size, and whatever of bold, italic, underlined and struck is on, a stated off in capitals."""
        r_pr = self.run(text)
        out = [str(r_pr.sz.val)]
        for name, letter in (("b", "b"), ("i", "i"), ("strike", "s")):
            value = getattr(r_pr, name)
            out += [] if value is None else [letter if is_on(value) else letter.upper()]
        out += [] if r_pr.u is None else ["U" if r_pr.u.val.value == "none" else "u"]
        out += [] if r_pr.color is None else [colour(r_pr.color.val)]
        return " ".join(out)


def _own_text(paragraph: Any) -> str:
    return "".join(
        text.value or ""
        for run in paragraph.content
        if type(run).__name__ == "R"
        for text in run.content
        if type(text).__name__ == "RT"
    )


@pytest.fixture(scope="module")
def resolved() -> Resolved:
    return Resolved(document(BODY, STYLES))


@pytest.mark.parametrize(
    ("text", "look"),
    [
        ("outside", "20"),
        # 9 pt from Base; firstCol's italic; firstRow's bold taken off by Child; nwCell's blue over firstRow's red
        ("t1 r0 c0", "18 B i 0000FF"),
        ("t1 r0 c1", "18 B FF0000"),
        ("t1 r1 c0", "18 i u"),
        ("t1 r2 c0", "18 i s"),
        # w:val="0000": no first row and no first column, so row 0 is the first band
        ("t2 r0 c0", "18 u"),
        ("t2 r1 c0", "18"),
        # no w:tblLook: Word's default; and row 1's w:cnfStyle says firstRow
        ("t3 r0 c0", "18 b i 0000FF"),
        ("t3 r1 c0", "18 b i 0000FF"),
        ("t3 r2 c1", "18"),
        # a paragraph style's w:b="0" over firstRow's w:b: two levels, and a false one changes nothing (17.7.3)
        ("t3 r0 c1", "18 b FF0000"),
        # direct formatting wins, and the outer table's band is the outer table's after a nested one
        ("t1 r1 c1 direct", "18 U"),
        ("t1 r1 c1 after", "18 u"),
        ("nested r0 c0", "18 b i 0000FF"),
    ],
)
def test_a_run_resolves_in_its_cell(resolved: Resolved, text: str, look: str) -> None:
    assert resolved.look(text) == look


def test_the_defaults_stand_beneath_the_table_and_direct_formatting_over_it(resolved: Resolved) -> None:
    from docx4j_py.fragments import wml

    assert resolved.paragraph("t1 r0 c1").spacing.after == 200
    paragraph, context = resolved.found["t3 r0 c1"]
    off = wml('<w:rPr><w:b w:val="0"/></w:rPr>')
    assert not is_on(resolved.resolver.get_effective_rpr(off, paragraph.p_pr, context).b)
    assert context.table_style_id == "Base" and context.conditions == {"firstRow"}
    assert resolved.found["nested r0 c0"][1].table_style_id == "Base"


def test_no_context_is_todays_answer(resolved: Resolved) -> None:
    for text, (paragraph, _context) in resolved.found.items():
        run = resolved.resolver.get_effective_rpr(None, paragraph.p_pr)
        assert run.sz.val == 20 and run.color is None, text
        assert resolved.resolver.get_effective_paragraph_mark_rpr(paragraph.p_pr, None).sz.val == 20


# ---------------------------------------------------------------- [MS-DOCX]'s size and justification exception

COMPAT = (
    styles(
        '<w:style w:type="paragraph" w:styleId="ProbeB"><w:name w:val="ProbeB"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style>',
        '<w:style w:type="paragraph" w:styleId="ProbeA"><w:name w:val="ProbeA"/><w:basedOn w:val="ProbeB"/></w:style>',
        '<w:style w:type="paragraph" w:styleId="ProbeC"><w:name w:val="ProbeC"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="32"/></w:rPr></w:style>',
        '<w:style w:type="table" w:styleId="ProbeCompat"><w:name w:val="ProbeCompat"/><w:pPr><w:jc w:val="right"/></w:pPr><w:rPr><w:sz w:val="18"/></w:rPr>'
        '<w:tblStylePr w:type="firstRow"><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:sz w:val="28"/></w:rPr></w:tblStylePr></w:style>',
        defaults='<w:sz w:val="24"/>',
        normal='<w:pPr><w:jc w:val="left"/></w:pPr><w:rPr><w:sz w:val="24"/></w:rPr>',
    )
)
COMPAT_BODY = tbl(
    *(
        tr(tc(p(f"a {row}")), tc(p(f"b {row}", '<w:pStyle w:val="ProbeA"/>')), tc(p(f"c {row}", '<w:pStyle w:val="ProbeC"/>')))
        for row in ("header", "body")
    ),
    style="ProbeCompat",
    look=ROW_LOOK,
    columns=3,
)
SETTING = (
    '<w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" '
    'w:uri="http://schemas.microsoft.com/office/word" w:val="{}"/>'
)


def _cells(package: Any) -> list[tuple[int, str]]:
    found = Resolved(package)
    names = [f"{column} {row}" for row in ("header", "body") for column in "abc"]
    return [(found.run(name).sz.val, found.paragraph(name).jc.val.value) for name in names]


PLAIN = [(24, "left"), (20, "left"), (32, "left")] * 2
#: Word 365 in modes 12 and 14 (docx4j CR-030's probe T6): the table's size and justification, except where a style of
#: the paragraph's own comes to another size.
EXCEPTION = [(28, "center"), (20, "center"), (32, "center"), (18, "right"), (20, "right"), (32, "right")]


@pytest.mark.parametrize(
    ("mode", "setting", "applies"),
    [(15, "", False), (15, "0", False), (15, "1", False), (None, "", True), (12, "", True), (14, "", True), (14, "0", True), (14, "1", False)],
)
def test_the_exception_applies_below_mode_15_where_the_setting_is_not_on(mode: int | None, setting: str, applies: bool) -> None:
    package = document(COMPAT_BODY, COMPAT, mode=mode, settings=SETTING.format(setting) if setting else "")
    assert package.get_property_resolver().applies_table_style_size_jc_exception() is applies
    assert _cells(package) == (EXCEPTION if applies else PLAIN)
    assert not package.document_settings_part.is_unmarshalled


def test_changing_the_mode_is_seen() -> None:
    package = document(COMPAT_BODY, COMPAT, mode=12)
    assert _cells(package) == EXCEPTION
    package.compatibility_mode = 15
    assert _cells(package) == PLAIN


def test_a_resolver_with_no_settings_is_mode_12() -> None:
    from docx4j_py.model.property_resolver import PropertyResolver

    package = document(COMPAT_BODY, COMPAT)
    assert not package.get_property_resolver().applies_table_style_size_jc_exception()
    bare = PropertyResolver(styles=package.style_definitions_part.read_contents())
    assert bare.applies_table_style_size_jc_exception()


TRIGGERS = {
    "TableGrid": '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>',
    "RPrColour": '<w:rPr><w:color w:val="1F3864"/></w:rPr>',
    "FirstRowOnly": '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr>',
    "PlainGrid": '<w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr>',
    "Nothing": "",
}


@pytest.mark.parametrize("mode", [12, 15])
@pytest.mark.parametrize("stated", [True, False])
def test_the_size_exception_applies_wherever_the_style_formats_text_at_all(mode: int, stated: bool) -> None:
    """docx4j ``900b6a212``, Word's probes ``table-style-size-trigger-a`` and ``-b``.

    A ``w:pPr`` alone, a colour alone, or a first row's format, in the second
    row too, give the document defaults' 11 pt over Normal's 12; and where the
    defaults state no size, Normal keeps its own.
    """
    own = "".join(
        f'<w:style w:type="table" w:styleId="{name}"><w:name w:val="{name}"/><w:basedOn w:val="TableNormal"/>{inside}</w:style>'
        for name, inside in TRIGGERS.items()
    )
    sheet = styles(own, defaults='<w:sz w:val="22"/>' if stated else "", normal='<w:rPr><w:sz w:val="24"/></w:rPr>')
    body = "".join(
        tbl(tr(tc(p(f"{name} 1"))), tr(tc(p(f"{name} 2"))), style=name, look=ROW_LOOK, columns=1) + p(f"after {name}")
        for name in TRIGGERS
    )
    found = Resolved(document(body, sheet, mode=mode))
    for name in TRIGGERS:
        formats = name not in ("PlainGrid", "Nothing")
        want = 22 if mode == 12 and formats and stated else 24
        assert [found.run(f"{name} {row}").sz.val for row in (1, 2)] == [want, want], name
        assert found.run(f"after {name}").sz.val == 24


def test_no_default_paragraph_style_below_mode_15() -> None:
    """docx4j ``77d96dad5``: the paragraph resolves to the document defaults, which lost its text there."""
    sheet = (
        "<w:docDefaults><w:pPrDefault/></w:docDefaults>"
        '<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:rPr><w:sz w:val="18"/></w:rPr></w:style>'
    )
    found = Resolved(document(tbl(tr(tc(p("x"))), style="Grid", columns=1), sheet, mode=12))
    assert found.resolver.default_paragraph_style_id is None and found.resolver.states_size, "Word's own 12 pt counts"
    assert found.run("x").sz.val == 18


# ---------------------------------------------------------------- which table style, and finding the context


@pytest.mark.parametrize(("default", "sizes"), [("Normal Table", (24, 24, 24)), ("My Default", (24, 40, 40))])
def test_the_table_style_goes_by_name(default: str, sizes: tuple[int, ...]) -> None:
    """Word's probes T1, T2 and T7: a style named Normal Table gives text nothing, and a renamed default applies as written."""
    big = '<w:rPr><w:sz w:val="40"/></w:rPr>'
    sheet = styles(
        f'<w:style w:type="table" w:styleId="OtherNormal"><w:name w:val="Normal Table"/>{big}</w:style>',
        '<w:style w:type="table" w:styleId="Grid2"><w:name w:val="Grid2"/><w:basedOn w:val="TableNormal"/><w:rPr><w:i/></w:rPr></w:style>',
        defaults='<w:sz w:val="24"/>',
        table_normal=default,
    ).replace("</w:tblPr></w:style>", f"</w:tblPr>{big}</w:style>", 1)
    body = "".join(
        tbl(tr(tc(p(name))), style=style, columns=1)
        for name, style in (("other", "OtherNormal"), ("none", None), ("grid2", "Grid2"))
    )
    found = Resolved(document(body, sheet))
    assert tuple(found.run(name).sz.val for name in ("other", "none", "grid2")) == sizes
    assert is_on(found.run("grid2").i) and found.found["none"][1].table_style_id == "TableNormal"


BOX = (
    '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:100pt;height:50pt"><v:textbox><w:txbxContent>'
    + p("in the box")
    + "</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"
)


def _sdt(content: str) -> str:
    return f"<w:sdt><w:sdtPr/><w:sdtContent>{content}</w:sdtContent></w:sdt>"


def _branches(content: str, other: str = "") -> str:
    return (
        f'<mc:AlternateContent><mc:Choice Requires="w14">{content}</mc:Choice>'
        f"<mc:Fallback>{other}</mc:Fallback></mc:AlternateContent>"
    )


def test_a_context_is_found_through_what_stands_between() -> None:
    """A control round a cell, a row or the paragraph, and a kept ``mc:AlternateContent`` round a row or a cell."""
    body = p("body") + tbl(
        tr(
            tc(p("header") + f"<w:p><w:r><w:t>anchor</w:t></w:r>{BOX}</w:p>" + p("after the box")),
            _sdt(tc(_sdt(p("in controls")))),
        ),
        _sdt(tr(tc(p("row in a control")), tc(p("beside")))),
        _branches(tr(tc(p("row in a branch"))), tr(tc(p("not read"))) + tr(tc(p("not read either")))),
        tr(_branches(tc(p("cell in a branch"))), tc(p("last"))),
        style="Base",
        look=FULL_LOOK,
    )
    found = Resolved(document(body, STYLES))
    assert found.found["body"][1] is None and found.found["in the box"][1] is None, "a text box is a story of its own"
    under = {text: sorted(context.conditions) for text, (_p, context) in found.found.items() if context is not None}
    assert under == {
        "header": ["firstCol", "firstRow", "nwCell"],
        "anchor": ["firstCol", "firstRow", "nwCell"],
        "after the box": ["firstCol", "firstRow", "nwCell"],
        "in controls": ["firstRow"],
        "row in a control": ["band1Horz", "firstCol"],
        "beside": ["band1Horz"],
        "row in a branch": ["band2Horz", "firstCol"],
        "cell in a branch": ["firstCol", "lastRow", "swCell"],
        "last": ["lastRow"],
    }


def test_grid_before_spans_and_the_last_column() -> None:
    look = '<w:tblLook w:firstRow="0" w:lastRow="0" w:firstColumn="1" w:lastColumn="1" w:noHBand="1" w:noVBand="0"/>'
    body = tbl(
        tr(tc(p("a0")), tc(p("a1")), tc(p("a2")), tc(p("a3"))),
        tr(tc(p("b1")), tc(p("b2"), '<w:gridSpan w:val="2"/>'), tr_pr='<w:gridBefore w:val="1"/>'),
        tr(tc(p("c0"), '<w:gridSpan w:val="2"/>'), tc(p("c2")), tr_pr='<w:gridAfter w:val="1"/>'),
        style="Base",
        look=look,
        columns=4,
    )
    found = Resolved(document(body, STYLES))
    under = {text: sorted(context.conditions) for text, (_p, context) in found.found.items()}
    assert under == {
        "a0": ["firstCol"], "a1": ["band1Vert"], "a2": ["band2Vert"], "a3": ["lastCol"],
        "b1": ["band1Vert"], "b2": ["lastCol"], "c0": ["firstCol"], "c2": ["band2Vert"],
    }  # fmt: skip
    context = found.resolver.table_context(found.package.body.tables[0].element)
    assert (context.row_count, context.col_count) == (3, 4)


def test_a_row_or_cell_the_table_does_not_hold_is_under_no_condition(resolved: Resolved) -> None:
    from docx4j_py.wml import Tc, Tr

    table = resolved.package.body.tables[0].element
    context = resolved.resolver.table_context(table)
    row = table.content[0]
    assert context.row_index_of(row) == 0 and context.row_index_of(Tr()) == -1
    for tr_, tc_ in ((Tr(), row.content[0]), (row, Tc())):
        assert context.for_cell(tr_, tc_).conditions == context.for_cell(None, None).conditions == frozenset()
    assert context.row_conditions(row) == {"firstRow"} and context.row_conditions(Tr()) == frozenset()


def test_several_tables_read_as_one_count_their_rows_together() -> None:
    body = "".join(tbl(tr(tc(p(f"{n}"))), style="Base", look=FULL_LOOK, columns=1) for n in (1, 2, 3))
    package = document(body, STYLES)
    tables = [table.element for table in package.body.tables]
    context = package.get_property_resolver().table_context(tables)
    rows = [table.content[0] for table in tables]
    assert [sorted(context.row_conditions(row)) for row in rows] == [["firstRow"], ["band1Horz"], ["lastRow"]]


def test_a_paragraph_with_no_parent_pointers_has_no_context(resolved: Resolved) -> None:
    from docx4j_py.wml import P

    assert resolved.resolver.cell_context_of(P()) is resolved.resolver.text_context_of(P()) is None


# ---------------------------------------------------------------- the caches


def test_style_ids_that_join_alike_do_not_collide() -> None:
    """docx4j ``hyphenatedIdsDoNotCollide``: paragraph style A-B in table style C, and A in B-C."""
    sheet = styles(
        '<w:style w:type="paragraph" w:styleId="A-B"><w:name w:val="A-B"/><w:rPr><w:color w:val="FF0000"/></w:rPr></w:style>',
        '<w:style w:type="paragraph" w:styleId="A"><w:name w:val="A"/></w:style>',
        '<w:style w:type="table" w:styleId="C"><w:name w:val="C"/><w:rPr><w:i/></w:rPr></w:style>',
        '<w:style w:type="table" w:styleId="B-C"><w:name w:val="B-C"/><w:rPr><w:b/></w:rPr></w:style>',
        defaults='<w:sz w:val="24"/>',
    )
    body = tbl(tr(tc(p("first", '<w:pStyle w:val="A-B"/>'))), style="C") + tbl(tr(tc(p("second", '<w:pStyle w:val="A"/>'))), style="B-C")
    found = Resolved(document(body, sheet))
    assert (found.look("first"), found.look("second")) == ("24 i FF0000", "24 b")


def test_a_missing_paragraph_style_in_a_cell_is_the_default() -> None:
    body = tbl(tr(tc(p("gone", '<w:pStyle w:val="Gone"/>'))), tr(tc(p("next"))), style="Base", look='<w:tblLook w:val="0600"/>')
    found = Resolved(document(body, STYLES))
    assert (found.look("gone"), found.look("next")) == ("18", "18")


def test_refresh_sees_a_changed_table_style() -> None:
    package = document(BODY, STYLES)
    assert Resolved(package).look("t2 r1 c0") == "18"
    style = next(s for s in package.style_definitions_part.contents.style if s.style_id == "Base")
    style.r_pr.sz.val = 30
    package.refresh_property_resolver()
    assert Resolved(package).look("t2 r1 c0") == "30"


def test_what_is_cached_is_not_the_styles_parts_own() -> None:
    package = document(BODY, STYLES)
    resolver = package.get_property_resolver()
    chain = resolver.get_table_style_chain("Child")
    assert chain is resolver.get_table_style_chain("Child")
    assert resolver.get_table_style_chain("Nope") is not resolver.get_table_style_chain("Nope")
    before = package.style_definitions_part.xml
    found = Resolved(package)
    for text in found.found:
        found.run(text), found.paragraph(text)
    style = resolver.get_effective_table_style(package.body.tables[0].element.tbl_pr)
    style.tbl_style_pr[0].r_pr.b = None
    assert found.look("t1 r0 c1") == "18 B FF0000", "a new w:style each call"
    assert package.style_definitions_part.xml == before and not package.style_definitions_part.is_unmarshalled


def test_the_cheap_context_reads_no_rows_where_they_cannot_matter(monkeypatch: pytest.MonkeyPatch) -> None:
    from docx4j_py.model.table import context as module

    sheet = styles(
        '<w:style w:type="table" w:styleId="Spaced"><w:name w:val="Spaced"/><w:pPr><w:spacing w:after="0"/></w:pPr></w:style>',
        '<w:style w:type="table" w:styleId="Lines"><w:name w:val="Lines"/><w:tblStylePr w:type="firstRow">'
        '<w:tcPr><w:shd w:val="clear" w:fill="FF0000"/></w:tcPr></w:tblStylePr></w:style>',
    )
    package = document(tbl(tr(tc(p("a"))), style="Spaced") + p("b") + tbl(tr(tc(p("c"))), style="Lines"), sheet)
    resolver = package.get_property_resolver()
    monkeypatch.setattr(module, "_rows_of", lambda _tbl: pytest.fail("the rows were read"))
    spaced, lines = (table.element.content[0].content[0].content[0] for table in package.body.tables)
    assert resolver.get_effective_ppr(spaced.p_pr, resolver.text_context_of(spaced)).spacing.after == 0
    assert resolver.text_context_of(lines) is None


# ---------------------------------------------------------------- Phase B: who reads in the cell

HEADED = styles(
    '<w:style w:type="table" w:styleId="Headed"><w:name w:val="Headed"/><w:pPr><w:spacing w:after="0"/></w:pPr>'
    '<w:rPr><w:sz w:val="32"/></w:rPr><w:tblStylePr w:type="firstRow"><w:pPr><w:jc w:val="center"/></w:pPr>'
    '<w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:b/><w:color w:val="FF0000"/></w:rPr></w:tblStylePr></w:style>',
    '<w:style w:type="paragraph" w:styleId="Strong1"><w:name w:val="Strong 1"/><w:rPr><w:b/></w:rPr></w:style>',
    defaults='<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/>',
).replace("<w:pPrDefault/>", '<w:pPrDefault><w:pPr><w:spacing w:after="160"/></w:pPr></w:pPrDefault>')
HEADED_BODY = (
    p("before")
    + tbl(
        tr(tc(p("Region") + f"<w:p><w:r><w:t>Total</w:t></w:r>{BOX}</w:p>"), tc(p("both", '<w:pStyle w:val="Strong1"/>'))),
        tr(tc(p("North")), tc(p("12"))),
        style="Headed",
        look=ROW_LOOK,
    )
    + p("after")
)


@pytest.fixture
def headed() -> Any:
    return document(HEADED_BODY, HEADED)


def _named(package: Any, text: str) -> Any:
    return next(paragraph for paragraph in package.body.paragraphs if paragraph.text.startswith(text))


def test_a_header_cell_reads_its_table_styles_formatting(headed: Any) -> None:
    font = _named(headed, "Region").font
    assert (font.bold, font.size, font.color, font.name) == (True, 16.0, "#FF0000", "Georgia")
    font = _named(headed, "North").font
    assert (font.bold, font.size, font.color, font.name) == (False, 16.0, "#000000", "Arial")
    font = _named(headed, "before").font
    assert (font.bold, font.size, font.color, font.name) == (False, 12.0, "#000000", "Arial")
    assert _named(headed, "both").font.bold is False, "the table style's bold and the paragraph style's cancel"


def test_the_direct_read_and_the_writes_are_direct(headed: Any) -> None:
    region = _named(headed, "Region")
    assert region.get_font(direct=True).bold is None or region.get_font(direct=True).bold is False
    region.font.italic = True
    r_pr = region.element.content[0].r_pr
    assert is_on(r_pr.i) and r_pr.b is None and r_pr.sz is None


def test_the_paragraphs_own_getters_read_in_the_cell(headed: Any) -> None:
    region, north, before = (_named(headed, text) for text in ("Region", "North", "before"))
    assert [q.alignment for q in (region, north, before)] == ["Centered", "Unknown", "Unknown"]
    assert [q.space_after for q in (region, north, before)] == [0.0, 0.0, 8.0]
    assert is_on(region.effective_paragraph_mark_r_pr.b) and north.effective_paragraph_mark_r_pr.b is None
    assert region.cell_context.conditions == {"firstRow"} and before.cell_context is None


def test_a_text_box_in_a_header_cell_is_outside_the_table(headed: Any) -> None:
    from docx4j_py.model.table import TableContextTracker

    resolver = headed.get_property_resolver()
    boxed = {
        _own_text(paragraph): context
        for paragraph, context in TableContextTracker(resolver).paragraphs(headed.main_document_part.contents.body)
    }
    assert boxed["in the box"] is None and boxed["Total"].conditions == {"firstRow"}


def test_a_range_across_cells_reads_each_in_its_own(headed: Any) -> None:
    span = _named(headed, "Region").get_range().expand_to(_named(headed, "North").get_range())
    assert span.font.bold is None and span.font.size == 16.0 and span.font.color == ""


def test_the_run_font_selector_takes_the_context(headed: Any) -> None:
    selector, resolver = headed.get_run_font_selector(), headed.get_property_resolver()
    element = _named(headed, "Region").element
    context = resolver.cell_context_of(element)
    assert selector.document_font_for(element.p_pr, None, ord("a")) == "Arial"
    assert selector.document_font_for(element.p_pr, None, ord("a"), cell_context=context) == "Georgia"
    [span] = selector.spans(element.p_pr, None, "abc", cell_context=context)
    assert (span.document_font, span.bold) == ("Georgia", True)


def test_text_replaced_across_paragraphs_keeps_the_look_it_had_in_the_cell() -> None:
    """The first replaced character's look (``look_of``), read in the cell.

    Regular in the first paragraph, whose style's bold cancels the table's;
    the text lands in the second, which the table makes bold, so regular is
    written on it.
    """
    package = document(
        tbl(tr(tc(p("lead", '<w:pStyle w:val="Strong1"/>') + p("Region"))), style="Headed", look=ROW_LOOK, columns=1), HEADED
    )
    lead, region = package.body.paragraphs
    assert (lead.font.bold, region.font.bold) == (False, True)
    [start], [end] = lead.search("ad"), region.search("Reg")
    start.expand_to(end).insert_text("NEW", location="Replace")
    runs = {_text(run): run for paragraph in package.body.paragraphs for run in paragraph.element.content if type(run).__name__ == "R"}
    assert not is_on(runs["NEW"].r_pr.b) and runs["NEW"].r_pr.b is not None
    assert runs["NEW"].r_pr.sz is None, "16 pt from the table in both"


def _text(run: Any) -> str:
    return "".join(item.value or "" for item in run.content if type(item).__name__ == "RT")


def test_a_font_write_goes_only_where_the_cell_does_not_read_it_already(headed: Any) -> None:
    """``format_span``'s rule: no ``w:b`` on a run its table style makes bold already."""
    span = _named(headed, "Region").get_range().expand_to(_named(headed, "North").get_range())
    span.font.bold = True
    region, north = (_named(headed, text).element.content[0].r_pr for text in ("Region", "North"))
    assert (region is None or region.b is None) and is_on(north.b)
    assert span.font.bold is True


def test_reading_leaves_the_parts_alone(headed: Any) -> None:
    for paragraph in headed.body.paragraphs:
        paragraph.font.to_dict(), paragraph.alignment
    assert not headed.style_definitions_part.is_unmarshalled
    assert not headed.document_settings_part.is_unmarshalled
