"""CR-044 Phase A: ``w:start`` and ``w:end`` in a cell's own margins (``w:tcMar``), kept on load.

The oracle is docx4j's Word round ``cr089-w2`` (``tests/fixtures/cell-margins/``, its ``README.md``): 11
inputs and Word 365's save of each, every job opened silently. ``CT_TcMar`` had only ``w:top``, ``w:left``,
``w:bottom`` and ``w:right`` in this repository's schema copy, so c07 to c10's ``w:start`` and ``w:end`` were
skipped at load, ``strict=True`` refused them, and an edited save raised ``SaveLossError``. Schema patch 8
(``schemas/PATCHES.md``) gives the type both, after ``w:left`` and ``w:right``, as docx4j ``5a2d20619`` declares
them (D1, D2). The merge carries them beside ``w:left`` and ``w:right`` (D3), with no precedence (D4). A save
writes them where they were read, in the schema's order (D5); Word's own save writes the winner, ``w:start``
over ``w:left`` and ``w:end`` over ``w:right``, as ``w:left`` or ``w:right`` (section 2).

c00 to c06 are ``w:tblCellMar`` cases, which this copy already typed: they hold that nothing moved there.
"""

from __future__ import annotations

import hashlib
import io
import zipfile
from pathlib import Path
from typing import Any

import pytest
from lxml import etree

ROOT = Path(__file__).resolve().parents[2]
FIXTURES = ROOT / "tests" / "fixtures" / "cell-margins"
ROUND = FIXTURES / "cr089-w2"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"
NS = {"w": W_NS}

#: The table's margins and the cell's, as lxml paths below ``w:body``.
TABLE = "w:tbl/w:tblPr/w:tblCellMar"
CELL = "w:tbl/w:tr/w:tc/w:tcPr/w:tcMar"

#: Each case: (its margin element, its sides in document order as (side, ``w:w``), each ``w:type="dxa"``, and the
#: sides Word's save gives the measured margins, section 2's table). Word's save writes no ``w:start`` or ``w:end``.
CASES: dict[str, tuple[str, tuple[tuple[str, str], ...], dict[str, str]]] = {
    "c00-control": (TABLE, (("left", "280"), ("right", "420")), {"left": "280", "right": "420"}),
    "c01-tbl-left-then-start": (TABLE, (("left", "280"), ("start", "560")), {"left": "560"}),
    "c02-tbl-start-then-left": (TABLE, (("start", "560"), ("left", "280")), {"left": "560"}),
    "c03-tbl-right-then-end": (TABLE, (("right", "420"), ("end", "840")), {"right": "840"}),
    "c04-tbl-end-then-right": (TABLE, (("end", "840"), ("right", "420")), {"right": "840"}),
    "c05-tbl-start-end-bidi": (TABLE, (("start", "560"), ("end", "840")), {"left": "560", "right": "840"}),
    "c06-tbl-all-four-bidi": (
        TABLE, (("start", "560"), ("left", "280"), ("end", "840"), ("right", "420")), {"left": "560", "right": "840"},
    ),
    "c07-tc-start-only": (CELL, (("start", "560"),), {"left": "560"}),
    "c08-tc-left-then-start": (CELL, (("left", "280"), ("start", "560")), {"left": "560"}),
    "c09-tc-start-then-left": (CELL, (("start", "560"), ("left", "280")), {"left": "560"}),
    "c10-tc-end-only": (CELL, (("end", "840"),), {"right": "840"}),
}
#: The four cases a ``w:tcMar`` holds ``w:start`` or ``w:end`` in, which the copy skipped before patch 8.
CELL_CASES = ("c07-tc-start-only", "c08-tc-left-then-start", "c09-tc-start-then-left", "c10-tc-end-only")
#: The schema's order of a margin element's sides, the copy's (docx4j's): ``w:start`` after ``w:left``, ``w:end``
#: after ``w:right``. ECMA-376 orders ``w:start`` before ``w:left`` and ``w:end`` before ``w:right``, the order of
#: c02, c04, c06 and c09.
SCHEMA_ORDER = ("top", "left", "start", "bottom", "right", "end")


def _document(path: Path | bytes) -> bytes:
    source = io.BytesIO(path) if isinstance(path, bytes) else path
    return zipfile.ZipFile(source).read("word/document.xml")


def _sides(document: bytes, holder: str) -> list[tuple[str, str | None, str | None]]:
    """The margin element's children: (side, ``w:w``, ``w:type``), in document order."""
    body = etree.fromstring(document).find("w:body", NS)
    margins = body.find(holder, NS)
    assert margins is not None, holder
    return [(etree.QName(side).localname, side.get(W + "w"), side.get(W + "type")) for side in margins]


def _in_schema_order(sides: list[tuple[str, str | None, str | None]]) -> list[tuple[str, str | None, str | None]]:
    return sorted(sides, key=lambda side: SCHEMA_ORDER.index(side[0]))


def _load(path: Path | bytes, **options: Any) -> Any:
    from docx4j_py.openpackaging.api import load
    from docx4j_py.openpackaging.load import LoadOptions

    source = io.BytesIO(path) if isinstance(path, bytes) else path
    return load(source, options=LoadOptions(**options) if options else None)


def _tc_mar(package: Any) -> Any:
    from docx4j_py.traversal import iter_nodes
    from docx4j_py.wml import TcMar

    found = [node for node in iter_nodes(package.main_document_part.contents) if isinstance(node, TcMar)]
    assert len(found) == 1
    return found[0]


def _saved(stem: str, **save: Any) -> tuple[Any, bytes, bytes]:
    """The input loaded, its document part read (so re-marshalled), and saved: (package, source part, saved part)."""
    path = ROUND / f"{stem}.docx"
    package = _load(path)
    _ = package.main_document_part.contents
    data = package.save(**save)
    return package, _document(path), _document(data)


# ---------------------------------------------------------------------------
# the fixtures
# ---------------------------------------------------------------------------


def test_the_fixtures_are_as_copied() -> None:
    """Every file ``SHA1SUMS`` lists, byte for byte, and nothing else: the 11 inputs and Word's 11 saves (a runs)."""
    listed = {}
    for line in (FIXTURES / "SHA1SUMS").read_text(encoding="utf-8").splitlines():
        digest, name = line.split("  ", 1)
        listed[name] = digest
    for name, digest in listed.items():
        assert hashlib.sha1((FIXTURES / name).read_bytes()).hexdigest() == digest, name
    on_disk = sorted(f"{ROUND.name}/{p.name}" for p in ROUND.iterdir())
    expected = sorted(f"{ROUND.name}/{stem}{suffix}" for stem in CASES for suffix in (".docx", ".word.docx"))
    assert on_disk == sorted(listed) == expected
    assert len(CASES) == 11


@pytest.mark.parametrize("stem", sorted(CASES))
def test_each_input_holds_section_2_s_margins(stem: str) -> None:
    """Section 2's input column, read off the file: each side's ``w:w`` in document order, ``w:type="dxa"``."""
    holder, sides, _word = CASES[stem]
    assert _sides(_document(ROUND / f"{stem}.docx"), holder) == [(side, w, "dxa") for side, w in sides]


@pytest.mark.parametrize("stem", sorted(CASES))
def test_word_s_save_writes_the_winner_as_left_or_right(stem: str) -> None:
    """Section 2's save column: ``w:start`` over ``w:left`` and ``w:end`` over ``w:right``, written as ``w:left`` or ``w:right``.

    Word's saves add a ``w:tblCellMar`` of its own defaults (``w:left`` and ``w:right`` 10) where the input gives
    the table none, so only the measured sides are compared, and no save writes a ``w:start`` or ``w:end``.
    """
    holder, _sides_in, word = CASES[stem]
    saved = _sides(_document(ROUND / f"{stem}.word.docx"), holder)
    by_side = {side: w for side, w, _type in saved}
    assert {side: by_side.get(side) for side in word} == word
    assert not {"start", "end"} & set(by_side)
    assert all(kind == "dxa" for _side, _w, kind in saved)
    if holder == CELL:
        # a cell's own margins: exactly the winner
        assert saved == [(side, w, "dxa") for side, w in word.items()]


# ---------------------------------------------------------------------------
# the load (section 4)
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("stem", sorted(CASES))
def test_each_input_loads_with_nothing_skipped(stem: str) -> None:
    """``part.skipped`` empty (c07 to c10 listed ``w:start`` or ``w:end`` before patch 8), and ``strict=True`` loads it."""
    package = _load(ROUND / f"{stem}.docx")
    part = package.main_document_part
    _ = part.contents
    assert list(part.skipped) == []
    assert not package.skipped
    strict = _load(ROUND / f"{stem}.docx", strict=True)
    _ = strict.main_document_part.contents
    assert list(strict.main_document_part.skipped) == []


@pytest.mark.parametrize("stem", CELL_CASES)
def test_the_typed_tc_mar_holds_start_and_end(stem: str) -> None:
    """c07 to c10: each side the input gives, in its field; ``start`` and ``end`` beside ``left`` and ``right``."""
    _holder, sides, _word = CASES[stem]
    tc_mar = _tc_mar(_load(ROUND / f"{stem}.docx"))
    given = dict(sides)
    for side in SCHEMA_ORDER:
        width = getattr(tc_mar, side)
        if side in given:
            assert width.w == int(given[side]), side
            assert width.type_value.value == "dxa", side
        else:
            assert width is None, side


def test_the_model_s_tc_mar_has_six_sides_in_the_schema_s_order() -> None:
    """``TcMar``'s fields are ``CTTblCellMar``'s, both ``TblWidth``; ``el.start`` and ``el.end`` still make one."""
    import dataclasses

    from docx4j_py.wml import CTTblCellMar, TblWidth, TcMar, el

    assert [f.name for f in dataclasses.fields(TcMar)] == list(SCHEMA_ORDER)
    assert [f.name for f in dataclasses.fields(CTTblCellMar)] == list(SCHEMA_ORDER)
    assert type(el.start()) is TblWidth and type(el.end()) is TblWidth


# ---------------------------------------------------------------------------
# the saves (D5, section 4)
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("stem", sorted(CASES))
def test_an_edited_default_save_writes_them(stem: str) -> None:
    """An edit and the default save: nothing raised, nothing dropped or lost, each side written, in the schema's order.

    Before patch 8, c07 to c10 raised ``SaveLossError`` here (the gate can't call a cell's ``w:start`` Word's own
    loss).
    """
    holder, sides, _word = CASES[stem]
    package = _load(ROUND / f"{stem}.docx")
    package.body.paragraphs[0].insert_text(" (edited)", location="End")
    data = package.save()
    saved = _document(data)
    assert package.last_save.dropped == [] and package.last_save.lost == [] and package.last_save.introduced == []
    assert _sides(saved, holder) == _in_schema_order([(side, w, "dxa") for side, w in sides])
    assert b"(edited)" in saved
    # and the save loads with nothing skipped
    again = _load(data)
    _ = again.main_document_part.contents
    assert list(again.main_document_part.skipped) == []


@pytest.mark.parametrize("stem", sorted(CASES))
def test_the_canon_is_at_zero_both_ways(stem: str) -> None:
    """``normalise=False`` and the default save are canonically identical to the source, in the schema's order.

    Seven inputs give their sides in the schema's order and compare identical as they are. c02, c04, c06 and c09
    give ``w:start`` before ``w:left`` or ``w:end`` before ``w:right`` (ECMA-376's order); a save writes the
    schema's (D5), so ``canon`` counts each moved side as ``child-order`` (with its ``element-renamed``) in the
    margin element and nothing else, and the source with that element's children in the schema's order is
    identical. Word accepts the order the save writes: c08 and c01 are inputs in it, and opened silently.
    """
    import canon

    holder, sides, _word = CASES[stem]
    in_order = [side for side, _w in sides] == [side for side in SCHEMA_ORDER if side in dict(sides)]
    for save in ({}, {"normalise": False}):
        package, source, saved = _saved(stem, **save)
        assert package.last_save.normalised == []
        report = canon.compare(source, saved, normalise=not save)
        if in_order:
            assert report.identical, report.diffs[:5]
            continue
        assert not report.identical
        assert set(report.counts) == {"child-order", "element-renamed"}, report.counts
        tag = holder.rsplit(":", 1)[1]
        assert all(diff.path.endswith(f"/w:{tag}") for diff in report.diffs), report.diffs[:5]
        reordered = canon.compare(_reordered(source, holder), saved, normalise=not save)
        assert reordered.identical, reordered.diffs[:5]


def _reordered(document: bytes, holder: str) -> bytes:
    """The document with the margin element's children in the schema's order."""
    root = etree.fromstring(document)
    margins = root.find("w:body", NS).find(holder, NS)
    margins[:] = sorted(margins, key=lambda side: SCHEMA_ORDER.index(etree.QName(side).localname))
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


@pytest.mark.parametrize("stem", CELL_CASES)
def test_a_part_never_read_is_written_byte_for_byte(stem: str) -> None:
    package = _load(ROUND / f"{stem}.docx")
    assert _document(package.save()) == _document(ROUND / f"{stem}.docx")


# ---------------------------------------------------------------------------
# the merge (D3, D4)
# ---------------------------------------------------------------------------


def _widths(tc_mar: Any) -> dict[str, int]:
    return {side: getattr(tc_mar, side).w for side in SCHEMA_ORDER if getattr(tc_mar, side) is not None}


def test_each_level_s_start_is_taken_over_its_left_and_held_as_left() -> None:
    """D3 as amended after Phase A, docx4j's ``apply`` since ``5a2d20619`` (``CellMargins``, round ``cr089-w2``).

    At each level the start is taken over the left and the end over the right, as Word reads a margin, and the
    result is held as ``w:left`` and ``w:right``, as Word saves it; ``w:start`` and ``w:end`` are cleared. So a
    cell's left 280 over a style's start 560 is 280, as docx4j's ``CellMarginsTest`` has it. A margin holding only
    ``w:start`` or ``w:end`` is not empty.
    """
    from docx4j_py.child import deep_copy
    from docx4j_py.model import property_catalogue as catalogue
    from docx4j_py.wml import wml

    for properties, name, element in ((catalogue.CELL, "tc_mar", "tcMar"), (catalogue.TABLE, "tbl_cell_mar", "tblCellMar")):
        margin = catalogue.named_property(properties, name)
        style = wml(f"<w:{element}><w:start w:w='560' w:type='dxa'/><w:end w:w='840' w:type='dxa'/></w:{element}>")
        cell = wml(f"<w:{element}><w:left w:w='280' w:type='dxa'/><w:right w:w='420' w:type='dxa'/></w:{element}>")
        assert not margin.is_empty(wml(f"<w:{element}><w:start w:w='560' w:type='dxa'/></w:{element}>"))
        assert not margin.is_empty(wml(f"<w:{element}><w:end w:w='840' w:type='dxa'/></w:{element}>"))
        assert margin.is_empty(wml(f"<w:{element}><w:start w:type='dxa'/></w:{element}>"))  # no w:w: says nothing
        assert _widths(margin.merge(cell, deep_copy(style))) == {"left": 280, "right": 420}, element
        assert _widths(margin.merge(deep_copy(style), deep_copy(cell))) == {"left": 560, "right": 840}, element
        over = wml(f"<w:{element}><w:start w:w='100' w:type='dxa'/></w:{element}>")
        assert _widths(margin.merge(over, deep_copy(style))) == {"left": 100, "right": 840}, element
        assert _widths(margin.merge(deep_copy(style), None)) == {"left": 560, "right": 840}, element
        both = wml(f"<w:{element}><w:start w:w='560' w:type='dxa'/><w:left w:w='280' w:type='dxa'/></w:{element}>")
        assert _widths(margin.merge(both, None)) == {"left": 560}, element  # c02, c09: start wins, in either order


def test_a_table_style_s_start_reaches_the_effective_style() -> None:
    """Through the resolver: a based-on style's ``w:tcMar`` start is its left, and the derived style's left wins."""
    from docx4j_py.model.property_resolver import PropertyResolver
    from docx4j_py.wml import wml

    styles = wml(
        "<w:styles>"
        "<w:style w:type='table' w:styleId='Base'><w:tcPr><w:tcMar><w:start w:w='560' w:type='dxa'/>"
        "</w:tcMar></w:tcPr></w:style>"
        "<w:style w:type='table' w:styleId='Derived'><w:basedOn w:val='Base'/><w:tcPr><w:tcMar>"
        "<w:left w:w='280' w:type='dxa'/><w:end w:w='840' w:type='dxa'/></w:tcMar></w:tcPr></w:style>"
        "</w:styles>"
    )
    resolver = PropertyResolver(styles=styles)
    effective = resolver.get_effective_table_style(wml("<w:tblPr><w:tblStyle w:val='Derived'/></w:tblPr>"))
    assert _widths(effective.tc_pr.tc_mar) == {"left": 280, "right": 840}
    alone = resolver.get_effective_table_style(wml("<w:tblPr><w:tblStyle w:val='Base'/></w:tblPr>"))
    assert _widths(alone.tc_pr.tc_mar) == {"left": 560}
