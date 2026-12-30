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
