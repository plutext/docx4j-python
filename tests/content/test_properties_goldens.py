"""The property resolver against docx4j's own answers. CR-002 §8, §15.1.

Every golden of ``../docx4j-core-ts/test/golden/`` whose fixture is here, over

* ``styles``: the default paragraph style id, the document defaults
  (``w:pPr`` and ``w:rPr``, and the ``w:docDefaults`` element as the part states
  it), and per style id ``effectivePPr(styleId)`` and ``effectiveRPr(styleId)``;
* per paragraph of every story: ``effectivePPr`` and ``paragraphMarkRPr``;
* per run: ``effectiveRPr``;
* ``tables``: the effective table style and whether the chain reaches the
  default table style, and the table's context: its look, its band sizes, and
  the conditions of each row and cell (CR-008);
* per paragraph and run in a cell: the same properties resolved in it (CR-008).

Everything is compared **as an object tree**: docx4j marshalled its answers
with its own prefixes, so both sides go through one unmarshal and ours through
a marshal first, and neither prefixes nor attribute order nor the class a
member happens to be is part of the contract (CR-002 §12.12).

A comparison named in ``goldens.PINS`` is expected to differ until the goldens
are regenerated (CR-009 Phase A: two, where this package already merges colours
as docx4j 17.3.3 does); its (test, golden) pair is ``xfail(strict=True)`` and
every other comparison of the golden is still held to zero differences.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import goldens
import pytest
from goldens import (
    W_PPR,
    W_RPR,
    W_STYLE,
    Comparisons,
    children_of,
    each_golden,
    fixture_for,
    read,
    runs_of,
    story,
    walk,
)

from docx4j_py import load
from docx4j_py.model.table import TableContextTracker, conditions
from docx4j_py.model.table.context import _cells_of, _rows_of
from docx4j_py.openpackaging.load import LoadOptions
from docx4j_py.wml import Tbl

pytestmark = pytest.mark.skipif(
    not goldens.GOLDENS.is_dir(),
    reason=f"the docx4j parity goldens are not checked out at {goldens.GOLDENS}",
)


def _resolver(golden: Path) -> tuple[Any, Any, dict[str, Any]]:
    recorded = read(golden)
    package = load(fixture_for(golden), options=LoadOptions(mce_preprocess=True))
    return package, package.get_property_resolver(), recorded


@each_golden
def test_the_styles_resolve_as_docx4j_resolves_them(
    golden: Path, request: pytest.FixtureRequest
) -> None:
    """The document defaults and every style id in the part."""
    _package, resolver, recorded = _resolver(golden)
    check = Comparisons(request.node.originalname, golden)
    styles = recorded["styles"]

    assert resolver.default_paragraph_style_id == styles["defaultParagraphStyleId"], (
        f"{golden.stem}: default paragraph style"
    )
    assert (
        resolver.applies_table_style_size_jc_exception() == styles["appliesTableStyleSizeJcException"]
    ), f"{golden.stem}: [MS-DOCX]'s exception"
    check.same(
        resolver.get_document_default_ppr(),
        styles["documentDefaults"]["pPr"],
        f"{golden.stem}: document default w:pPr",
        name=W_PPR,
    )
    check.same(
        resolver.get_document_default_rpr(),
        styles["documentDefaults"]["rPr"],
        f"{golden.stem}: document default w:rPr",
        name=W_RPR,
    )

    for style_id, want in styles["byId"].items():
        style = resolver.get_style(style_id)
        assert style is not None, f"{golden.stem}: no style {style_id!r}"
        assert str(getattr(style.type_value, "value", style.type_value)) == want["type"]
        assert getattr(style.based_on, "val", None) == want["basedOn"]
        assert bool(style.default) == want["isDefault"]
        check.same(
            resolver.get_effective_ppr(style_id),
            want["effectivePPr"],
            f"{golden.stem}: effectivePPr({style_id!r})",
            name=W_PPR,
        )
        check.same(
            resolver.get_effective_rpr(style_id),
            want["effectiveRPr"],
            f"{golden.stem}: effectiveRPr({style_id!r})",
            name=W_RPR,
        )
    check.finish()


@each_golden
def test_every_paragraph_and_run_resolves_as_docx4j_resolves_it(
    golden: Path, request: pytest.FixtureRequest
) -> None:
    """``effectivePPr``, ``paragraphMarkRPr`` and every run's ``effectiveRPr``."""
    package, resolver, recorded = _resolver(golden)
    check = Comparisons(request.node.originalname, golden)
    compared = 0

    for key, recorded_story in recorded["stories"].items():
        root, _part = story(package, key)
        found: list[Any] = []
        walk(children_of(root), None, found)
        expected = recorded_story["paragraphs"]
        assert len(found) == len(expected), (
            f"{golden.stem}/{key}: {len(found)} paragraphs, docx4j walked {len(expected)}"
        )

        for (paragraph, _state), want in zip(found, expected, strict=True):
            where = f"{golden.stem}/{key}[{want['index']}] {want['text']!r}"
            p_pr = paragraph.p_pr
            check.same(
                resolver.get_effective_ppr(p_pr),
                want["effectivePPr"],
                f"{where}: effectivePPr",
                name=W_PPR,
            )
            check.same(
                resolver.get_effective_paragraph_mark_rpr(p_pr),
                want["paragraphMarkRPr"],
                f"{where}: paragraphMarkRPr",
                name=W_RPR,
            )
            compared += 1

            runs = runs_of(paragraph)
            assert len(runs) == len(want["runs"]), (
                f"{where}: {len(runs)} runs, docx4j walked {len(want['runs'])}"
            )
            for index, (run, run_want) in enumerate(zip(runs, want["runs"], strict=True)):
                check.same(
                    resolver.get_effective_rpr(run.r_pr, p_pr),
                    run_want["effectiveRPr"],
                    f"{where} run {index}: effectiveRPr",
                    name=W_RPR,
                )
                compared += 1

    assert compared > 0
    check.finish()


@each_golden
def test_every_paragraph_and_run_in_a_cell_resolves_in_it_as_docx4j_resolves_it(
    golden: Path, request: pytest.FixtureRequest
) -> None:
    """The ``cell`` of every paragraph in a table, and its runs' ``effectiveRPrInCell`` (CR-008, docx4j CR-030).

    By each of the three ways to a context: the tracker's, the parent pointers'
    and the cheap one, which must resolve to the same.
    """
    package, resolver, recorded = _resolver(golden)
    check = Comparisons(request.node.originalname, golden)

    for key, recorded_story in recorded["stories"].items():
        root, _part = story(package, key)
        tracker = TableContextTracker(resolver)
        found = [pair for item in (root if isinstance(root, list) else [root]) for pair in tracker.paragraphs(item)]
        expected = recorded_story["paragraphs"]
        assert len(found) == len(expected)
        for (paragraph, context), want in zip(found, expected, strict=True):
            where = f"{golden.stem}/{key}[{want['index']}] {want['text']!r} in its cell"
            by_parents = resolver.cell_context_of(paragraph)
            cheap = resolver.text_context_of(paragraph)
            p_pr = paragraph.p_pr
            if want.get("cell") is None:
                assert (context, by_parents, cheap) == (None, None, None), where
                continue
            cell = want["cell"]
            assert context is not None and by_parents is not None, where
            assert context.key == by_parents.key and context.conditions == by_parents.conditions, where
            assert context.table_style_id == cell["tableStyleId"], where
            assert conditions.key(context.conditions) == cell["conditions"], where
            assert [conditions.condition_of(e) for e in context.text_conditions] == cell["textConditions"], where
            assert context.formats_text == cell["formatsText"], where
            for each in (context, cheap):
                check.same(
                    resolver.get_effective_ppr(p_pr, each), cell["effectivePPr"], f"{where}: effectivePPr", name=W_PPR
                )
                check.same(
                    resolver.get_effective_paragraph_mark_rpr(p_pr, each),
                    cell["paragraphMarkRPr"],
                    f"{where}: paragraphMarkRPr",
                    name=W_RPR,
                )
                for index, (run, run_want) in enumerate(zip(runs_of(paragraph), want["runs"], strict=True)):
                    check.same(
                        resolver.get_effective_rpr(run.r_pr, p_pr, each),
                        run_want["effectiveRPrInCell"],
                        f"{where} run {index}: effectiveRPr",
                        name=W_RPR,
                    )
    check.finish()


@each_golden
def test_every_table_resolves_as_docx4j_resolves_it(
    golden: Path, request: pytest.FixtureRequest
) -> None:
    """The effective table style of every ``w:tbl`` of the main story."""
    package, resolver, recorded = _resolver(golden)
    check = Comparisons(request.node.originalname, golden)
    tables = _tables_of(package.main_document_part.contents.body)
    assert len(tables) == len(recorded["tables"]), (
        f"{golden.stem}: {len(tables)} tables, docx4j found {len(recorded['tables'])}"
    )
    for table, want in zip(tables, recorded["tables"], strict=True):
        where = f"{golden.stem}: table {want['index']}"
        tbl_pr = table.tbl_pr
        assert getattr(getattr(tbl_pr, "tbl_style", None), "val", None) == want["tblStyle"]
        check.same(
            resolver.get_effective_table_style(tbl_pr),
            want["effectiveTableStyle"],
            f"{where}: effectiveTableStyle",
            name=W_STYLE,
        )
        assert resolver.reaches_default_table_style(tbl_pr) == want[
            "reachesDefaultTableStyle"
        ], f"{where}: reachesDefaultTableStyle"
        _same_context(resolver.table_context(table), table, want["context"], where)
    check.finish()


def _tables_of(root: Any) -> list[Any]:
    """Every ``w:tbl`` of the main story in document order, nested ones included."""
    from docx4j_py.child import iter_children

    out: list[Any] = []

    def collect(obj: Any, depth: int) -> None:
        if depth > 60:  # pragma: no cover
            return
        for _name, child in iter_children(obj):
            if isinstance(child, Tbl):
                out.append(child)
            if goldens.is_text_box(child):
                continue
            collect(child, depth + 1)

    collect(root, 0)
    return out


def _same_context(context: Any, table: Any, want: dict[str, Any], where: str) -> None:
    """A table's context against the golden's: its style, look, band sizes and shape, and each row's and cell's conditions."""
    look = context.look
    assert {
        "tableStyleId": context.table_style_id,
        "namesStyle": context.names_style,
        "look": {
            "firstRow": look.first_row,
            "lastRow": look.last_row,
            "firstColumn": look.first_column,
            "lastColumn": look.last_column,
            "hBand": look.h_band,
            "vBand": look.v_band,
        },
        "rowBandSize": context.row_band_size,
        "colBandSize": context.col_band_size,
        "rowCount": context.row_count,
        "colCount": context.col_count,
        "rows": [
            {
                "conditions": conditions.key(context.row_conditions(tr)),
                "cells": [
                    {"conditions": conditions.key(cell.conditions), "formatsText": cell.formats_text}
                    for cell in (context.for_cell(tr, tc) for tc in _cells_of(tr))
                ],
            }
            for tr in _rows_of(table)
        ],
    } == want, where
