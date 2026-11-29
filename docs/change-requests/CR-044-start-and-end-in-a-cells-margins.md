# CR-044: `w:start` and `w:end` in a cell's own margins (`w:tcMar`), kept on load (docx4j CR-089 phase 5, `5a2d20619`)

**Status:** Proposed and decided 2026-11-29, on the user's "items 2 and 4 yes": item 4 of docx4j's phase 5 hand-off,
relayed by the portfolio. The design is section 3, with no open questions.

**Depends on:** nothing. docx4j `5a2d20619` is the reference: its `CT_TcMar` gains `w:start` and `w:end`, and its
`org.docx4j.model.table.CellMargins` takes `w:start` over `w:left` and `w:end` over `w:right`. The oracle is docx4j's
Word round `cr089-w2` (Word 16.0.20326.20318, 2026-11-29, 24 jobs, all silent). docx4j-xsdata checked that the fork
needs no change: its parser binds the margin elements by name in any order.

## 1. Why

ECMA-376 gives a cell's own margins `w:start` and `w:end` from its second edition, beside `w:left` and `w:right`, as
`w:tblCellMar` has them. docx4j's schema, and so this copy, gave `CT_TcMar` only `w:top`, `w:left`, `w:bottom` and
`w:right`. Measured here on a file holding `<w:tcMar><w:start .../><w:end .../></w:tcMar>`:
- the load skips both elements ("Skipped unknown element ... start in CT_TcMar"), listed in `part.skipped`;
- `LoadOptions(strict=True)` refuses the file;
- an edited save raises `SaveLossError`, since the gate can't call the loss Word's own.

So a document whose cells give their margins as Word 2010 and later can write them can't be edited and saved by
default. `w:tblCellMar` already has `w:start` and `w:end` in this copy, and isn't affected.

## 2. What Word does (round `cr089-w2`, docx4j's)

The margins tried were left 280, start 560, right 420 and end 840.
- **`w:start` wins over `w:left`, and `w:end` over `w:right`,** in either order, in `w:tblCellMar` and `w:tcMar` alike.
- **Word's save writes the winner as `w:left` or `w:right`.**
- **Order:** nothing is refused, whatever order the elements come in.

| Case | Input | Word's save |
|---|---|---|
| c00 (control) | `w:tblCellMar` left 280, right 420 | left 280, right 420 |
| c01, c02 | `w:tblCellMar` left 280 and start 560, either order | left 560 |
| c03, c04 | `w:tblCellMar` right 420 and end 840, either order | right 840 |
| c05, c06 | `w:tblCellMar` start and end (and left and right), `w:bidiVisual` | left 560, right 840 |
| c07 | `w:tcMar` start 560 | `w:tcMar` left 560 |
| c08, c09 | `w:tcMar` left 280 and start 560, either order | left 560 |
| c10 | `w:tcMar` end 840 | `w:tcMar` right 840 |

## 3. Design

- **D1, the schema: a marked patch, not a refresh.** `schemas/wml/wml.xsd`'s `CT_TcMar` gains `w:start` after `w:left`
  and `w:end` after `w:right`, typed `CT_TblWidth`, as docx4j `5a2d20619` declares them. It's marked with a
  `docx4j-python` comment and recorded as patch 8 in `schemas/PATCHES.md`, which names that commit.
  - **Why not a refresh:** docx4j's `wml.xsd` has changed by about 440 lines since this copy's `46c727bf8`. Those
    changes include CR-091's `mc:AlternateContent` in run properties, which is this repository's CR-042 and its open
    Q2, and other changes that need checking one by one. A refresh waits for CR-042.
  - **Retirement:** the patch retires at the next refresh, if docx4j's copy then declares the same.
- **D2, regeneration.** `codegen/generate.sh`, then `--check`. `TcMar` gains `start` and `end`, `None | TblWidth`. The
  `el` tables and the CR-043 universal measures table are regenerated where they change. The table holds width pairs by
  element name, and `w:start` and `w:end` are already there from `w:tblCellMar`.
- **D3, the property merge.** `property_catalogue`'s `w:tcMar` merge (`_merge_tc_mar`, `_is_empty_tc_mar`) carries
  `start` and `end` side by side, as its `w:tblCellMar` merge does.
- **D4, no precedence here.** `w:start` over `w:left` is a reader's or a layout's rule, and this package has no
  cell-margin reader: the content API has no `getCellPadding`, and nothing lays a cell out. The values are kept and
  merged. A future reader takes `w:start` over `w:left` and `w:end` over `w:right`, as docx4j's `CellMargins` does, and
  this section is its reference.
- **D5, saving.** A save writes `w:start` and `w:end` where they were read, in the schema's order, which Word accepts.
  Writing the winner as `w:left` or `w:right`, as Word's save does, isn't done: Word reads either form the same, and
  CR-043's w15 and w16 (`cr043-d3`) showed it.

## 4. Tests and oracles

- **Fixtures:** `cr089-w2`'s 11 inputs and Word's 11 saves, from the a runs, unedited, in
  `tests/fixtures/cell-margins/cr089-w2/`, with `SHA1SUMS` and a `README.md`. Each save is checked against its
  `result.json`'s SHA-256.
- **Each fixture:**
  - it loads with `part.skipped` empty, and `strict=True` loads it;
  - the typed `w:tcMar` holds its `start` and `end` (c07 to c10);
  - an edited default save writes them, and raises nothing;
  - `normalise=False` and the default save are canonically identical to the source.
- **The merge:** a style's `w:tcMar` start under a cell's left keeps both.
- **The gates:**
  - the fast and slow suites;
  - `codegen/generate.sh --check`;
  - `scripts/roundtrip.py`, unchanged;
  - `tests/test_misplaced.py` and the placement census, which derive from the model.

## 5. Phases

- **A** (½ day): D1 to D5 and section 4.
- **B, the Word check:** a save round of this package's saves of the 11 inputs. Each should open silently, with Word's
  save and PDF matching its own `cr089-w2` results. It's staged with the user's go.

## 6. Sources

- docx4j `5a2d20619`: `xsd/wml/wml.xsd` (`CT_TcMar`), `org.docx4j.model.table.CellMargins`, and
  `docx4j-core-tests`' `CellMarginsTest` and `export-fo-tests`' `CellMarginStartEndTest`.
- The round: the bridge's `staging/cr089-w2/` and `portfolio/cr089-w2-*/`, and the portfolio's reading.
- This package: `schemas/PATCHES.md`, `docx4j_py/model/property_catalogue.py`, CR-043 sections 17 and 18 (w15 and w16).
