# CR-044: `w:start` and `w:end` in a cell's own margins (`w:tcMar`), kept on load (docx4j CR-089 phase 5, `5a2d20619`)

**Status:** Proposed and decided 2026-11-29, on the user's "items 2 and 4 yes": item 4 of docx4j's phase 5 hand-off,
relayed by the portfolio. The design is section 3, with no open questions.
**Phase A done 2026-11-29** (`16403db`, `08460fc`, `3807d30`, `377a217`; section 7) and verified by hand:
- the file `strict=True` refused now loads, with `part.skipped` empty;
- an edited save keeps `w:start`.

**D3 was amended the same day to docx4j's merge** (section 8). Each level's start is taken over its left and held as
left, in `w:tcMar` and `w:tblCellMar` alike. The fast suite is 11,048 passed, 1 failed (the Office JS subset's, which
was already failing); the parity goldens are unchanged.
**Phase B done 2026-11-30, Word-checked** (round `cr044-b`, section 9): Word reads, saves and draws each of this
package's saves of the 11 inputs as it does the input. **Complete, 2026-11-30.**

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
  `start` and `end` side by side, as its `w:tblCellMar` merge does. **Amended after Phase A** (section 8): the merge is
  docx4j's since `5a2d20619`, in both margin types. Each level's start is taken over its left, and its end over its
  right, and the result is held as `w:left` and `w:right`.
- **D4, no precedence here** (superseded by section 8, which takes it in the merge, as docx4j does). `w:start` over
  `w:left` is a reader's or a layout's rule, and this package has no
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

## 7. Phase A implementation notes (2026-11-29)

Phase A as built, D1 to D5 and section 4, on the user's "items 2 and 4 yes". Phase B (the Word check) is not started.
docx4j `5a2d20619` (`CT_TcMar`, `CellMargins`, `StyleUtil`, `CellMarginsTest`) was read for its declarations and
semantics; docx4j's round `cr089-w2` is the oracle.

**Commits.**
- `16403db`: the schema patch (patch 8) and the regeneration, in one commit, with `PATCHES.md`.
- `08460fc`: the merge (D3).
- `3807d30`: the fixtures, `tests/fixtures/cell-margins/`, and `tests/content/test_cell_margins.py`.
- the commit after `3807d30`: this section.

### 7.1 What landed

| piece | where | what |
|---|---|---|
| the schema (D1) | `schemas/wml/wml.xsd`, `schemas/PATCHES.md` | `CT_TcMar` gains `w:start` after `w:left` and `w:end` after `w:right`, `CT_TblWidth`, `minOccurs="0" maxOccurs="1"`, with docx4j's documentation; two `docx4j-python` markers, one per insertion (patch 3 has two as well); patch 8 recorded, with its retirement |
| the regeneration (D2) | `docx4j_py/wml/__init__.py`, `codegen/el_tables/wml.json` | 7.2 |
| the merge (D3) | `docx4j_py/model/property_catalogue.py` | `_merge_tc_mar` merges `start` beside `left` and `end` beside `right`, each over its own kind; `_is_empty_tc_mar` counts them |
| the fixtures | `tests/fixtures/cell-margins/` | 7.3 |
| the tests | `tests/content/test_cell_margins.py` | 67 tests (7.4) |
| the records | `tests/README.md`; `scripts/generate_universal_measures.py`'s and `test_universal_measures.py`'s docstrings | a fixture row and a test-map row; the width holders' docstrings name `w:tcMar`'s six sides |

**The patch is docx4j's declaration.** `CT_TcMar`'s region, comments removed, is the same text as docx4j's at
`5a2d20619`. lxml's report over `wml/wml.xsd` is the one it was (the chartex QName), before and after.
`grep -ro 'docx4j-python' schemas --include='*.xsd'` finds 30 (28 before).

**The census of `TcMar`'s sides** (`grep -rn "tc_mar\|tcMar" docx4j_py`, the generated modules aside): only
`property_catalogue`'s pair enumerates them. `word_integers.STORAGE` and `resources/integer-limits.json` hold one
`w:tcMar` row, `w:tcMar/w:top/@w:w`, measured on `w:top` alone, and "the other edges have no row" (CR-022 Q3), so
`w:start` and `w:end` take none, as `w:left` has none. The normaliser's and the universal measures' tables are by
element name and already held `w:start/@w:w` and `w:end/@w:w`, from `w:tblCellMar`. The validator, the placement rule
and `traversal` read the model, so they took the two fields with the regeneration.

### 7.2 The generated diff

- `docx4j_py/wml/__init__.py`, 14 lines added: `TcMar.start` and `TcMar.end`, `None | TblWidth`, an `Element` in
  the `w` namespace, after `left` and `right`. `TcMar`'s fields are now `CTTblCellMar`'s, in the same order.
- `codegen/el_tables/wml.json`, 4 lines: the `start` and `end` names' defaults (`TblWidth`, "most reachable scope")
  list `TcMar` beside `CTTblCellMar` in their `scopes`. `el.start` and `el.end` are `TblWidth` still, and `el.py` is
  unchanged.
- Nothing else: no other module, no other `el` table, no name, no `el_index.py` change; 328 modules, the 330
  `ClassNames` warnings `codegen/names/README.md` gives. `generate.sh --check` is byte identical.
- `resources/universal-measures.json` is unchanged (`--check` passes): its rows are by element name, and `TblWidth.w`
  was already a field row. Its counts (74 pairs, 59 fields) do not move, so `test_the_table_s_counts` is unchanged.

### 7.3 The fixtures

`tests/fixtures/cell-margins/cr089-w2/`: the 11 inputs and Word's 11 saves of the a runs, copied unedited on 2026-11-29.

- All 24 jobs (the 22 case jobs of `staging/cr089-w2.order.txt` and the two of `cr089-w2-control.order.txt`) say Word
  16.0.20326.20318, `"opened": "silent"`, no dialog, no problem, `"complete": true`, and both opens `"silent"`. Each
  output's SHA-256 and size match its `result.json`.
- Each a input is the same bytes as its b input, as its copy in `portfolio/`, and as `staging/cr089-w2.sha256`.
- Each copied save is the bytes its `result.json`'s SHA-256 names.

`README.md` holds the provenance and section 2's table, and says what Word's saves add (its default margins of 10, a
`w:tblInd` equal to the cell's left margin as Word reads it, a row's `w:tblPrEx`); `SHA1SUMS` lists the 22 files.

### 7.4 The tests and the per-fixture results

`tests/content/test_cell_margins.py`, 67 tests:
- the fixtures against `SHA1SUMS`;
- each input's sides, and each of Word's saves writing the winner as `w:left` or `w:right` and no `w:start` or `w:end`;
- the load: `part.skipped` empty, and `strict=True`;
- c07 to c10's typed `TcMar`, and `TcMar`'s six fields;
- an edited default save; the canon both ways; a part never read written byte for byte;
- the merge, directly and through `get_effective_table_style` (D3, D4).

The two merge tests fail on the previous merge (a start-only `w:tcMar` was empty, so a style's was dropped). The before
column was measured on `docx4j_py` at `28581e8` (the commit before `16403db`) over the same inputs: an edit (a paragraph's
`insert_text`), then the default save.

| Case | Before: skipped / `strict=True` / edited save | After: skipped / `strict=True` / edited save | Canon, the default save and `normalise=False` |
|---|---|---|---|
| c00-control | 0 / loads / saves | 0 / loads / saves | identical |
| c01-tbl-left-then-start | 0 / loads / saves | 0 / loads / saves | identical |
| c02-tbl-start-then-left | 0 / loads / saves | 0 / loads / saves | `child-order` 2 in `w:tblCellMar` (7.5 item 2) |
| c03-tbl-right-then-end | 0 / loads / saves | 0 / loads / saves | identical |
| c04-tbl-end-then-right | 0 / loads / saves | 0 / loads / saves | `child-order` 2 in `w:tblCellMar` |
| c05-tbl-start-end-bidi | 0 / loads / saves | 0 / loads / saves | identical |
| c06-tbl-all-four-bidi | 0 / loads / saves | 0 / loads / saves | `child-order` 4 in `w:tblCellMar` |
| c07-tc-start-only | 1 (`w:start`) / `Docx4JException` / `SaveLossError` | 0 / loads / saves | identical |
| c08-tc-left-then-start | 1 (`w:start`) / `Docx4JException` / `SaveLossError` | 0 / loads / saves | identical |
| c09-tc-start-then-left | 1 (`w:start`) / `Docx4JException` / `SaveLossError` | 0 / loads / saves | `child-order` 2 in `w:tcMar` |
| c10-tc-end-only | 1 (`w:end`) / `Docx4JException` / `SaveLossError` | 0 / loads / saves | identical |

Each `child-order` comes with as many `element-renamed` (canon's count of the same moved children), and nothing else
differs: with the margin element's children in the schema's order, the source is identical to both saves. The edited
saves drop, lose and introduce nothing, and write each side the input gives, in the schema's order.

### 7.5 Departures

1. **D3's model, `_merge_tbl_cell_mar`, doesn't carry `w:start` and `w:end`.** D3 says the `w:tcMar` merge carries them
   "as its `w:tblCellMar` merge does", but this package's `_merge_tbl_cell_mar` and `_is_empty_tbl_cell_mar` read only
   `w:top`, `w:left`, `w:bottom` and `w:right` (their comment: "docx4j's isEmpty / apply pair does not read them", the
   pair before 17.3.8). The `w:tcMar` pair was built as D3 describes it, side by side. The `w:tblCellMar` pair is
   unchanged: it's outside Phase A, and a change to it would need checking against the parity goldens. 7.6 item 1 is
   the question this raises.
2. **Canonically identical, in the schema's order.** Section 4 says both saves are canonically identical to the source.
   That holds for seven of the 11. c02, c04, c06 and c09 give `w:start` before `w:left` or `w:end` before `w:right`,
   which is ECMA-376's order: its `CT_TcMar` and `CT_TblCellMar` are `top`, `start`, `left`, `bottom`, `end`, `right`
   (checked against the transitional `wml.xsd` that Apache POI builds, `../poi/build/xmlbean-xsds/wml.xsd`). This copy's
   order, docx4j's, puts `w:start` after `w:left` and `w:end` after `w:right`. A save writes the schema's order (D5), so
   `canon` counts each moved side as `child-order`. The test holds those four to that and nothing else, and to identical
   once the source's margin element is in the schema's order. Word accepts the order the save writes: c01, c03 and c08
   are inputs in it, and opened silently. c02, c04 and c06 are `w:tblCellMar` cases, and were saved this way before
   CR-044.

### 7.6 Found, and not done

1. **docx4j's merge isn't D3's.** Since `5a2d20619`, docx4j's `StyleUtil.apply(TcMar, TcMar)` and
   `apply(CTTblCellMar, CTTblCellMar)` resolve each level first. They take that level's `w:start` over its `w:left`
   (`CellMargins.left`), apply the result to `w:left`, and set `w:start` to null, and the same for `w:end` and `w:right`.
   Its `isEmpty` counts `w:start` and `w:end`, and its `areEqual` compares `CellMargins.left` and `right`.
   `CellMarginsTest.eachLevelIsReadAsWordReadsItBeforeTheyAreMerged` pins it: a table's own `w:left` 280 over its
   style's `w:start` 560 is 280, with no `w:start`. The test's comment says this is "unmeasured across levels": the
   round measured one level. D3's merge gives `w:left` 280 and `w:start` 560 for that case. A future reader that takes
   `w:start` over `w:left` on the merged result (D4's sentence) would then read the style's 560 where docx4j reads the
   cell's 280. To agree with docx4j, the precedence has to be taken per level, before the merge, and the side-by-side
   result no longer says which level each side came from.
   - The options are to keep D3 and change D4's reader rule, or to follow docx4j's merge for both `w:tcMar` and
     `w:tblCellMar`. Following docx4j would also put the merged result in Word's saved form; whether it moves a parity
     golden needs checking.
   - The question is the user's. Phase A built D3 as written, and its test, "a style's `w:tcMar` start under a cell's
     left keeps both", holds that.
2. **`w:tblCellMar`'s merge drops a style's `w:start` and `w:end`** (7.5 item 1), and its `is_empty` ignores them. This
   is docx4j's behaviour before 17.3.8, not its behaviour now. Not changed here.
3. **The save's order isn't ECMA-376's** (7.5 item 2). It's docx4j's, as D1 asks, and Word accepts it. Writing
   ECMA-376's order would need the copy to depart from docx4j's declaration.
4. **CR-043 section 13.2's count of `CT_TblWidth`'s holders**, "15 elements", doesn't add up by its own list, which comes
   to 17. The copy declares 20 elements of the type, and 22 since patch 8. `generate_universal_measures.py`'s docstring
   no longer gives a number for the holders; it gives the 22 declarations. CR-043 isn't edited.
5. **Phase B**, the Word check of this package's saves of the 11 inputs, waits for the user's go. No round is staged. (Done, section 9.)
6. **The portfolio's registry.** Phase A's status change belongs in `../docx4j-portfolio/tasks.yaml`, through the
   docx4j-portfolio session; it isn't edited here. The CR index's row in `docs/change-requests/README.md` and this CR's
   Status line are also unchanged.

### 7.7 The gates

- `codegen/generate.sh --check`: byte identical.
- The fast suite (`-m "not slow"`): 11,048 passed, 8 skipped, 1 failed: the known
  `test_office_js_subset.py::test_the_script_would_write_what_is_committed` (core-ts section 67's `shadingColor`).
- The slow suite (`-m slow`): 2,119 passed, 1 skipped, 1 failed:
  `test_performance.py::test_the_list_check_leaves_the_parse_within_ten_percent`, `Symbols.docx`'s parse at 243 ms
  against its 211.2 ms limit (214 to 224 ms on three reruns alone). It isn't this change: interleaved runs of the
  same timing over the model at `28581e8` and at `3807d30` gave 222, 227, 223 ms and 227, 207, 219 ms. The machine
  was short of memory, deep in swap. The el regeneration test and the corpus round trip passed.
- `scripts/roundtrip.py --models-module docx4j_py.wml --runtime docx4j_xsdata`: "ROUND TRIP CLEAN: 50/50 parts
  canonically identical, 0 differences, 0 skipped (34 benign respellings)". Its `--json` records equal those of the
  same run at `28581e8` in every field but `parse_ms` and `ser_ms`. No corpus part holds a `w:tcMar` `w:start` or
  `w:end`.

## 8. D3 amended: docx4j's merge, in both margin types (2026-11-29)

Section 7.6 items 1 and 2 found that D3 departed from docx4j. This package follows docx4j's behaviour unless a CR records
a departure (`CLAUDE.md`), and D3's departure was a misreading of `w:tblCellMar`'s merge, not a decision. So the merge
is docx4j's `StyleUtil.apply` since `5a2d20619`:
- **Per level:** at each level the start is taken over the left and the end over the right (`_margin_side`, docx4j's
  `CellMargins`), as Word reads one margin (round `cr089-w2`, section 2).
- **The result** is merged onto the level beneath, held as `w:left` and `w:right`, as Word saves it. `w:start` and
  `w:end` are cleared (`_merge_margin_sides`).
- **Empty:** `_is_empty_tbl_cell_mar` and `_is_empty_tc_mar` both count `w:start` and `w:end`.

So a cell's `w:left` 280 over its style's `w:start` 560 is 280, as `CellMarginsTest.eachLevelIsReadAsWordReadsItBeforeTheyAreMerged`
pins it. A style's start 560 under nothing is left 560. Across levels this is unmeasured in Word, as docx4j's test notes;
it's docx4j's reading.
- **Tests:** `test_each_level_s_start_is_taken_over_its_left_and_held_as_left` (both margin types) and
  `test_a_table_style_s_start_reaches_the_effective_style` replace Phase A's side-by-side tests.
- **Suite:** the fast suite is 11,048 passed, 1 failed (the Office JS subset's, which was already failing). The parity
  goldens are unchanged, since none holds a `w:start` or `w:end` margin.
- **D4's "future reader"** isn't needed for the precedence: the merged result already holds the winner.
- **Section 7.6 items 1 and 2 are done.** Items 3 to 6 stand. Item 4 is corrected in CR-043 section 13.2.


## 9. Phase B, the Word check: round `cr044-b` (2026-11-30): passed

The user: "stage the phase B word check". The round was to-vm 579, go 540: the user's "Run it, and later ones" in the
VM's session, which the VM records as a standing permission for CR-044 save rounds. It ran on bridge `958f35f`, Word
16.0.20326.20318, from 09:55 to 10:00:18.
- **The inputs:** this package's default saves of `cr089-w2`'s 11 inputs (c00 to c10, renamed s00 to s10), each loaded,
  its main part read so it's re-marshalled, and saved by default. That makes 22 jobs (each run a and b), with docx and
  PDF, and the two controls (`cr044-b-mu-control-a`, `-b`). Built by `out/cr044-b/build.py`; read by
  `out/cr044-b/read_results.py`.
- **Each save writes its input's margin values,** and drops, loses and introduces nothing. s02, s04, s06 and s09 move
  the winner after its rival: `w:start` after `w:left`, `w:end` after `w:right`, docx4j's schema order (section 7.5
  item 2). The others are in the order they were given.
- **All 24 jobs opened silently,** with no dialog, `complete` true, a and b agreeing, and the inputs the bytes built here.
- **Word's save of each of our saves equals its own `cr089-w2` save of the input,** on every child of `w:tblCellMar` and
  `w:tcMar`, in order, including the default margins Word adds.
- **Each PDF equals `cr089-w2`'s** in the position of `LEFTLINE` and `RIGHTLINE`, in both runs.

| Case | Word's save, both rounds | `LEFTLINE` x |
|---|---|---|
| s00 | `w:tblCellMar` left 280, right 420 | 70.82 |
| s01, **s02** | left 560, right 10 | 84.74 |
| s03, **s04** | left 10, right 840 | 57.14 |
| s05, **s06** (`w:bidiVisual`) | left 560, right 840 | 316.68 |
| s07, s08, **s09** | `w:tcMar` left 560 | 84.74 |
| s10 | `w:tcMar` right 840 | 57.14 |

So the order this package's save writes changes nothing Word reads, saves or draws: the start still wins over the left,
and the end over the right. D5 stands. **CR-044 is complete.**
