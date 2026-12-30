# CR-008: Table conditions in the `PropertyResolver` --- a paragraph's table context handed to the resolver, and the table style decided by name

**Status:** Proposed 2026-10-04, on docx4j CR-030's hand-off (its section 9). **Amended 2026-12-30 after a review against docx4j's
current code** (the user: "have fable review CR-008 in light of current docx4j code", then "amend CR-008 with these four
recommendations"). Section 9 has the four decisions, section 10 what the review found. The fourth was measured in Word
the same day (the user: "measure it"; round `cr008-w1`, section 6.3). **Complete 2026-12-30** (the user's "yes" to building it, the same day):
Phases A0, A, B and C, section 11 the notes. No Word check of its own: nothing it changes is written to a file.
Earlier amendments: 2026-10-04 for CR-030's D11 (section 3.1), 2026-12-23 by CR-047 (sections 2.1 and 3.4), 2026-12-29 for docx4j CR-088 part 2
(section 3.1).
**Depends on:** nothing that is not done.
- docx4j CR-030 (`3577e5181`, `ecaa95c1d`, `8c387f484`, `446d65c5d`, `843ac12df`, `0349796f9`; 17.3.1) and what docx4j has changed in the same code since:
  `900b6a212` (17.3.2, section 3.4), `2c7c2707f` (17.3.8, section 2.2), `99112e16c` (17.3.8, section 4.1), `77d96dad5` and `56c8370a4` (sections 3.4 and 3.1).
- This repository's CR-002 Phase B, whose item 6 of section 15.1, "table conditional formatting stays out", this CR lifts, and CR-047 Phase A.
- The in-context goldens, which docx4j-core-ts committed with its CR-007 (section 6.1).

Two proposed CRs touch it, and neither holds it up: CR-029 (capitals in the text model) and CR-048 (touching tables).
**Counterparts:** docx4j's `docs/developer/change-requests/CR-030-table-conditions-in-the-resolver.md` (section 4 the design, 5 the Word probes), and
docx4j-core-ts's `CR-007-table-conditions-in-the-resolver.md`, implemented and released in its 0.3.2 (2026-10-04), with sections 7 to 9 following docx4j since.
**Port from docx4j's code, not from its CR-030's text**: section 4.2 there still says any style named "Normal Table" is the built-in, and it doesn't
have section 2.2's rule.

## 1. Why

CR-002 Phase B ported `PropertyResolver` as docx4j had it on 2026-09-19, when docx4j had no answer to "what does the table style give this
paragraph". So everything here that reads effective formatting answers for a paragraph in a table cell as though it were outside the table. docx4j CR-030
then moved the rule into the resolver: the caller hands it the paragraph's table context, and the resolver composes the table style's contribution
between the document defaults and the paragraph style.

**Text comes out wrong, not only formatting.** Run 2026-12-30 on this package, whose rule is 0.2.0's too:

| Case | Word | Text model and `Body.text` here |
|---|---|---|
| a header row hidden by its table style's `firstRow` `w:vanish` | hidden (check 82, X04a) | printed |
| a table style's own `w:vanish` alone (T10) | hidden (round `toggle-w1`) | printed |
| a table style and a paragraph style that both state `w:vanish` (T09), or a table style and a character style (T11) | shown: each level switches the toggle | **missing** |
| all three (T12) | hidden | printed |
| a header cell under a style of 16 pt whose `firstRow` is bold and red | bold, 16 pt, FF0000 (docx4j's answer) | `Font`: not bold, 12 pt, `#000000` |

So T09 to T12 come out inverted, as they did in docx4j until 17.3.8. WD 0.108 requires the first four (section 1.3's "effective property" names the table style and
its conditional formats; REQ-507). In core-ts's 16 table goldens, docx4j's answer in context differs from its answer without for 403 paragraph marks and 407 runs.
This package gives the answer without, exactly, so it is wrong on that many.

## 2. What already disagrees with docx4j

### 2.1 The table style decided by name: built by CR-047

As found 2026-10-04, in code Phase B shipped. `get_effective_table_style` and `reaches_default_table_style`
(`docx4j_py/model/property_resolver.py`) decided Word's built-in Normal Table by the default table
style's **id**, as docx4j did until 17.3.1 (from CR-015's probe `styles-table-default`). Word goes
by the style's **name** (CR-030 probes T1, T2 and T7), and docx4j does since:

| Case | docx4j at `843ac12df` (Word's reading) | This package until CR-047 |
|---|---|---|
| A table naming no style, where the `w:default` table style is not named "Normal Table" | that style as written, with nothing beneath it (T7: its margins of 300, or none) | the built-in (108 twips left and right) |
| A chain which reaches a `w:default` style named otherwise | every style as written, no built-in | the built-in, with the default style's own layer skipped |
| A chain which reaches a style named "Normal Table" that is not the default | the built-in stands in for it (T2 (a): margins of 108) | that style as written, no built-in |
| Styles above a style named "Normal Table" in its `w:basedOn` chain | never reached: the walk ends at "Normal Table" | applied |

The usual document --- default table style `TableNormal`, named "Normal Table", based on nothing
--- gets the same answer either way, which is why docx4j-core-ts's re-check of the goldens this
package consumes found zero differences against `843ac12df` (its CR-007 section 3; 46 fixtures,
none with a case from the table).

**Built by CR-047 (2026-12-23).** CR-047's Phase A ported docx4j CR-085 phase 1b's `getEffectiveTableStyle`
(`34b1c918b`), which needs this section's four rows: a table's style is its `w:tblStyle`, else the default table style
whatever its name (`get_table_style_id_of`); a style Word reads as its built-in Normal Table stands in for itself and
everything beneath it, and every other style applies as written. Phase 1b narrows "named Normal Table" to "named Normal
Table and not `w:customStyle` on" (`is_built_in_normal_table`; docx4j's round `style-fallbacks`, wcs01 to wcs07), and puts
10-twip cell margins where the built-in would underlie a package that has none. `reaches_default_table_style` is the
built-in underlying, as docx4j's.

### 2.2 A `w:tblStyle` that names no table style: not built, and released behaviour

Word reads a `w:tblStyle` naming a missing style, or a style of another type, as naming none: the table takes the default table style, and Word's own save writes that
style's id in its place (docx4j round `cr089-ag1`: a missing id, a character style, the character half of a linked pair, the default character style, Normal,
another paragraph style and a numbering style). docx4j has it since 17.3.8 (`2c7c2707f`: `getTableStyleIdOf`, `namesTableStyle`, `TableContext.namesStyle`). Here
(run 2026-12-30):

| Case | docx4j | This package today |
|---|---|---|
| `w:tblStyle="Nope"`, no such style; default table style "My Default" stating 300 twips | My Default, 300 | `Nope`, the built-in underlying, 10 |
| `w:tblStyle="Normal"`, a paragraph style; default `TableNormal` | `TableNormal`, 108 | `Normal`, no built-in, no margins |

`get_table_style_id_of` gains the rule, `names_table_style(style_id)` is new (a style of `w:type="table"`; one with no `w:type` is a paragraph style), and
`Table.effective_table_style`, `reaches_default_table_style`, `style` and `style_built_in` follow.

## 3. What is ported

Names are docx4j's in `snake_case`, as everywhere in `docx4j_py.model`. A new hand-written
package `docx4j_py/model/table/` mirrors `org.docx4j.model.table` (`model` is already in
`codegen/clean.py`'s `KEEP` as a directory, so nothing is added there).

### 3.1 `TableStyleConditions` (`model/table/conditions.py`)

The condition arithmetic, as static functions over the generated classes: `Look` (from
`w:tblLook`, the attributes or the legacy `w:val` bitmask; `DEFAULT` is Word's 04A0), the band
sizes, `from_cnf` (the `w:cnfStyle` cache of a row, cell or paragraph), `at_position` (the
conditions of a cell from its row and grid column), `resolve` (the caches where written, else the
position, gated by the look), `applicable` (a style's `w:tblStylePr` entries for a condition set,
in ECMA-376-1 17.7.6 order, `PRECEDENCE`), `formats_text`, and `key`. The writers' helpers
(`row_conditions`, `h_band_rows`, `v_band_cols`, `conditional_tr_pr`, `conditional_tc_pr`,
`has_tbl_header`) are ported with it although nothing here calls them yet: they are small, and
CR-003's table views read rows and cells the same way. core-ts already uses them for Office JS's `shadingColor` (its CR-002 section 67), which this package
doesn't have.

**`from_cnf` reads either form, and its corners are NE, NW, SE, SW** (added 2026-12-29; docx4j CR-088 part 2,
`56c8370a4`, whose `TableStyleConditionsTest.cnfAttributes` is the test to port). The model holds ISO's twelve
attributes since CR-033 section 16. The rule is docx4j's: the attributes where any is present, one that is absent being
off; else `w:val`; and an element with neither is no cache, so the position decides. The four corner bits after
`band2Horz` are NE, NW, SE, SW (ECMA-376 2nd edition, Part 4), where docx4j read NW, NE, SW, SE until then. Word itself
reads neither form when it draws: it goes by position and rewrites both on save (round `cr088-w1`). **Decided 2026-12-30 (decision 3): this package
believes a cache, as docx4j and docx4j-core-ts do**, so that the three give one answer and the goldens hold. It is a departure from Word, recorded in CR-002 section 12.3
when this is built, and going by position is put to all three together (section 9).

**A band size stated nowhere means no banding** (CR-030 D11, docx4j `0349796f9`, after the
hand-off; Word's probes T9 `tables-banding-merged-row` and T10 `tables-banding-band-size`). Word
bands no row of a table where neither the style chain nor the table's own `w:tblPr` states a
`w:tblStyleRowBandSize`, whatever `w:tblLook` and the style's band conditions say; a size stated
by the table alone is enough. So `row_band_size` and `col_band_size` return **0** where absent
(docx4j took it as 1 until this commit), and `at_position`, `h_band_rows` and `v_band_cols` treat
0 as no banding; a `w:cnfStyle` cache stays authoritative. The columns follow the rows' rule: Word was asked the same
day, and gives the same answer (probe T11 `tables-banding-col-band-size`, docx4j `cbe42ac9f`). T10 also confirms that a row whose every cell continues a
vertical merge still counts for the bands after it. The port is from `0349796f9`, not from the
hand-off's `843ac12df`.

### 3.2 `TableContext` and `CellContext` (`model/table/context.py`)

- **`TableContext`**, from `resolver.table_context(tbl)`: the table style the table resolves to
  (section 3.3's rule), the look (the table's `w:tblLook`, else the style's, else 04A0), the band
  sizes, each row's index, and each cell's first grid column and span (`w:gridBefore`, then the
  spans, nested tables excluded). `for_paragraph(tr, tc, p_pr)` and `for_cell(tr, tc)` give a
  `CellContext`. **The resolver keeps no `TableContext`**: it is a reading of the content, the
  resolver's contract covers the styles part only, and the caller holds it while in the table.
  It has `names_style` (section 2.2) and `row_index_of(tr)`. Rows and cells are counted as this package's `mce="resolve"` walk gives them, one branch of a kept
  `mc:AlternateContent`, as docx4j counts the branch it reads. A row the count doesn't hold is under no condition. Rows and cells are the stored ones, tracked
  or not, in every view, as Word counts them (section 6.3).
- **It can be built over several `w:tbl`**, whose rows are counted as one table's. Word joins touching tables, and core-ts's content API reads a cell in the
  joined table (its CR-038 D7); here that is CR-048's. The text model and docx4j's model read each `w:tbl` as its own table.
- **`CellContext`**, a frozen dataclass: the table style id, its merged chain, the conditions, the applicable `w:tblStylePr` entries which format text, and:
  - `formats_text`: whether the style's own `w:pPr` or `w:rPr`, or one of those entries, gives this cell's text anything;
  - `style_formats_text`: whether the style formats text anywhere, in a condition this cell isn't under too (`900b6a212`, section 3.4);
  - a cache key of the table style id and **only the conditions which format text** (docx4j's `CellContext.Key`): a frozen value with `__eq__` and `__hash__`, never a
    joined string.

### 3.3 The resolver

```python
resolver.table_context(tbl) -> TableContext
resolver.cell_context_of(p) -> CellContext | None

resolver.get_effective_ppr(p_pr, cell_context=None)
resolver.get_effective_rpr(r_pr, p_pr=None, cell_context=None)
resolver.get_effective_paragraph_mark_rpr(p_pr, cell_context=None)
resolver.get_table_style_chain(style_id)
resolver.names_table_style(style_id) -> bool
resolver.applies_table_style_size_jc_exception() -> bool
resolver.vanished_in_cell(p, p_pr=None) -> Callable | None
```

Java's overloads become a keyword argument. **`cell_context=None` gives exactly today's answer**; the 46 goldens with a fixture here are the proof that nothing
moved. A context is composed (docx4j's `composes`) where `formats_text` holds, or, where section 3.4's exception applies to the document, where `style_formats_text`
does. Any other context gives today's answer too.

    effective pPr = docDefaults.pPr + table(ctx).pPr + chain pPr(style) [+ exception] + direct
    effective rPr = docDefaults.rPr + level(table(ctx).rPr, chain rPr(style)) [+ exception]
                    + level(character style) + direct
    table(ctx)    = the table style's own pPr / rPr, then ctx's applicable conditions in order

The table and the paragraph style are two levels of the style hierarchy, so the twelve toggle
properties combine across them (`style_util`'s toggle rule, ECMA-376-1 17.7.3) rather than the
paragraph style's overriding. The composition is cached per (paragraph style id, `CellContext`
key), and each table style's merged `w:basedOn` chain per style id; `refresh()` clears both.
`get_effective_table_style` keeps its contract of a new `w:style` each call by copying the cached
chain before merging the table's own `w:tblPr` over it.

**The table style** is section 2's: the `w:tblStyle` where it names a table style, else the `w:default` one whatever its name. Walking the chain, a style named "Normal
Table" and not `w:customStyle` on contributes Word's built-in (108 twips left and right, nothing to text) in place of its own definition, and the walk ends there. Every other style
applies as written. The built-in also stands in where there is no default table style. A style with no `w:name` (Google Docs writes them) is not
"Normal Table".

**`cell_context_of(p)`** climbs the parent pointers to the nearest `Tc`, then the nearest `Tr`,
then the nearest `Tbl`, through whatever lies between (`w:sdt`, `w:customXml`, `w:smartTag`, and a kept `mc:AlternateContent` with its branch). It
returns `None` at a story root reached first --- `CTTxbxContent`, a footnote or endnote, a
comment, `Hdr`, `Ftr`, `Body` --- which is Word's reading: a text box anchored in a cell takes
none of the table's formatting (T3), and neither does a note referenced from one (T8). It also
returns `None` where the chain breaks. That is rarer here than in Java, since `ChildList` sets
the parent on append; the case to document is a single-valued assignment before the next
`link_parents`. Each call builds a `TableContext`, a walk of the table's rows, so it is for one
paragraph; code resolving every paragraph uses the tracker.

**`vanished_in_cell(p)`** (core-ts's `vanishedInCell`, its CR-012 section 32.2) answers, for a paragraph in a cell whose table style states `w:vanish` in its own `w:rPr` or a conditional
format's, which character styles leave a run hidden. It is None anywhere else, where `is_vanished_by_styles` answers as today. Whether a table style states one is
cached per style, so a table that hides nothing costs one climb a paragraph and no walk of its rows. `_states_vanish`, the present fast path, looks at each style's own `w:rPr` and must
look at its `w:tblStylePr` too, or it answers "nothing hides" for a document where only a header row's format does.

**`TableContextTracker`** (`model/table/tracker.py`): what a walker composes to keep the table
stack, with an empty stack inside a text box. It sits over `traversal.walk` /
`iter_children` in the default `mce="resolve"` mode. Paragraphs in a kept block-, row- or cell-level `mc:AlternateContent` are typed since CR-012, and get a context.

### 3.4 The [MS-DOCX] exception

`overrideTableStyleFontSizeAndJustification`: where it applies, a paragraph style which is the
default paragraph style, or which states no size (justification) of its own, and which resolves to
12pt (left), gives way to the table level's size (justification).

**What brings the size half in was corrected after this CR was written** (docx4j `900b6a212`, 17.3.2; probes `table-normal-style-rpr12` and `table-style-size-trigger-a` and `-b`):
- It applies wherever the table style formats text **at all** (`style_formats_text`): Table Grid's usual `w:pPr`, a colour, or a `firstRow` format, in its other rows too.
- The size it gives is the style's own, else the document defaults'.
- It applies only where one of those states a size (`states_size` here). Where neither does, Normal keeps its 12 pt.
- The justification half is unchanged: the table level must state a `w:jc`.

Measured with Word 365 (T5, T6): it applies **below compatibility mode 15 where the setting is not on** --- a document stating no
`compatibilityMode` is mode 12 --- and **never in mode 15**, where Word ignores a stated 0 and
re-saves it as 1. Read once per `refresh()`.

The resolver reads the mode and the setting from the settings part without unmarshalling it, as
it reads the styles part (`read_contents()`, CR-002 section 15) and as `pkg.compatibility_mode`
already does through lxml (CR-003 section 17.11). The reading moves to where the resolver can
reach it without importing the content API; `model/content/compatibility.py` keeps its public
names over it.

Two consequences worth stating. A document from `create_package()` declares mode 15 (CR-002
section 12.10), so the exception never applies to a created document. And a resolver built from a
styles tree alone, with no package, has no settings to read: it is mode 12, so the exception applies, as docx4j reads a package with no settings part
(`CompatibilityOptions.of`, `DEFAULT_MODE`) and core-ts a source with none.

**Word's 12 pt counts as a stated size** ([CR-047](CR-047-word-defaults-where-a-package-states-none.md) Q5, decided
2026-12-22). The exception takes the document defaults' size only where they state one (docx4j's
`docDefaultsStateSize`). Where a package states no `w:rPrDefault`, Word's own defaults stand in, 12 pt, and they count as
stated: Word's save writes them as the `w:docDefaults`. docx4j has it so (CR-085, `ab4ea1dfa`), unmeasured under the
exception. The resolver records it as `states_size` since CR-047. docx4j's `77d96dad5` goes with it: a paragraph with no
style at all (no `w:pStyle`, and no default paragraph style) resolves to the document defaults in the exception's test,
where `getEffectiveRPr(null)` threw and lost the paragraph's text in a table whose style formats text, below mode 15.
Word's 12 pt brought such documents to that path. Port both with section 3.4.

### 3.5 Not ported

The synthetic style ids (`styleIdFor`, `syntheticStyle`, `sourceStyleOf`) exist for docx4j's HTML
and FO XSLT pathways, which rewrite the document; nothing here does, so a paragraph never names
one and `sourceParagraphStyleOf` reduces to the paragraph's own style. The preprocess, the FO
visitor and the table writers have no counterpart here.

## 4. Who passes the context

### 4.1 The text model (decision 2)

docx4j's `Extractor` has read a cell's runs in its table context since 17.3.8 (`99112e16c`), and `model/text/extractor.py` follows it:
- **A frame carried by the walk** (docx4j's `CellFrame`): the table, its row and its cell, with one `TableContext` built when a paragraph first asks. Never the parent pointers, since this
  walk reads private trees through `read_contents`. A text box, a note or a comment in a cell is a story of its own, outside the table.
- **It reaches** hidden runs, hidden marks, and what a run shows: bold, italic, struck text, a monospaced font, `w:vertAlign`, and `w:caps`, `w:smallCaps` and their language once
  CR-029 is built. Bold and the rest are still what the run has **beyond its paragraph's own**, now both read in the cell, so a header row bold by its table style is not marked bold in Markdown,
  as today.
- **It doesn't reach** a paragraph's own properties, read without the table as docx4j reads them.
- `_style_rpr_of`'s and `_is_hidden_mark`'s caches, by style ids, hold outside a table only; in one the resolver's cache serves.
- **Markdown** is written from the text model, so it follows. (This CR used to say it ignores table styles, as docx4j's did before its CR-046.)

### 4.2 Office JS's text (decision 1)

`hidden_runs_of` (`model/content/text_model.py`) asks `vanished_in_cell` first. It is the one rule behind `Paragraph.text`, `Body.text`, ranges, `search`, comments, tracked changes' offsets, every
edit's offsets and the text model's `office_offset`, so all of them change together. Word's Office JS leaves such text out: core-ts's check 82 (round `core-ts-table-vanish`, 2026-12-01),
in every case. `Paragraph.text` keeps the stored case under a table style's `w:caps`, as Word's does.

### 4.3 Effective formatting

- **`RunFontSelector`** (`model/fonts/run_font_selector.py`): a `cell_context` beside the `p_pr` it already takes, so the font decided for a run in a cell follows the table style's `w:rFonts`,
  bold and italic.
- **The content API**: `Paragraph.effective_p_pr` (and so `alignment`, the indents and the spacing, which read it) and `effective_paragraph_mark_r_pr`, and `Font`'s effective reads (`font.py`, `_reading`),
  pass the paragraph's context; `Paragraph.cell_context` is new, core-ts's; `describe()`
  and anything else reading through those views follow. `span_edits.py` compares effective formatting before and after a join (its four calls) and takes the context too, as core-ts's does.
- **`DefaultNumberingResolver`** (`model/text/trees.py`, CR-034) stands in for the resolver and takes the same argument.

### 4.4 Unchanged, deliberately

- **`fonts_in_use`**, which this CR listed until 2026-12-30. It is the port of `MainDocumentPart.fontsInUse()`, a walk for names, which in docx4j takes no context. What docx4j moved to
  the tracker is `FontsAnalysis`'s usage walk, for embedding fonts in a PDF, which has no port here. core-ts's CR-007 section 6 found the same.
- **The numbering `Emulator`**: it resolves a style id.
- **The python-docx facade's `Font`**, and every `direct=True` read: they report direct formatting. (Until it was built this named `Paragraph.alignment` too, which reads the effective one.)
- Writes stay direct.

**These are changes of answers in a released package** (0.1.0 and 0.2.0). They go in `CHANGELOG.md` with section 2.2's rule.

## 5. Where each piece lives

| Piece | File |
|---|---|
| `TableStyleConditions`, `Look` | `docx4j_py/model/table/conditions.py` (new) |
| `TableContext`, `CellContext` | `docx4j_py/model/table/context.py` (new) |
| `TableContextTracker` | `docx4j_py/model/table/tracker.py` (new) |
| section 2.2's rule, the chain cache, `table_context`, `cell_context_of`, `vanished_in_cell`, the `cell_context` argument, the exception | `docx4j_py/model/property_resolver.py` |
| the mode and the setting, read without unmarshalling | beside the resolver; `model/content/compatibility.py` over it |
| the callers of 4.3 | `model/fonts/run_font_selector.py`, `model/content/paragraph.py`, `model/content/font.py`, `model/content/span_edits.py`, `model/text/trees.py`, `model/content/table.py` (docstrings) |
| the callers of 4.1 and 4.2 | `model/text/extractor.py`, `model/content/text_model.py` |

No generated file, schema, name table or `el` table changes. As everywhere under `model/`, the
generated classes are imported inside functions, never at module level.

## 6. Tests

### 6.1 Parity

**The in-context goldens exist** (this CR said they didn't): 16 `tables-*` files in `../docx4j-core-ts/test/golden/`, harness version 4, cut from docx4j 17.3.9. They give each cell paragraph's
`cell` (`tableStyleId`, `conditions`, `textConditions`, `formatsText`, `effectivePPr`, `paragraphMarkRPr`), each run's `effectiveRPrInCell`, each table's `context`, and
`appliesTableStyleSizeJcException`.
- **Copy the 15 fixtures this repository lacks** from `../docx4j-core-ts/test/fixtures/parity/` into `tests/fixtures/`, with provenance (`tables-numbered-in-cell.docx` is here). Their context-free
  comparisons already pass (run 2026-12-30 over scratch copies), so 61 of the 62 goldens have a fixture here from then on.
- **`tests/content/goldens.py` reads the new entries**, and the bar is Phase B's: **zero differences**, from Phase A's first commit.
- 14 of the 16 are Word probes. `tables-conditions` and `tables-conditions-mode12` are docx4j's answers, not Word's.

### 6.2 docx4j's and core-ts's own tests, ported

- `TableStyleConditionsTest` (15, `cnfAttributes` among them) and `TableContextResolutionTest` (14, `theExceptionWhereTheTableStyleFormatsTextWithoutASize` among them, a rule no golden reaches).
- `TableContextTextTest` (4) and `ToggleWordTest`'s two files (`toggle-w1/tg1-styles.docx` and `tg2-defaults.docx`, copied unedited with checksums): Word hides T10 and T12, and shows T09 and T11.
- Check 82's template and Word's answers (`../docx4j-core-ts/test/check82/`): `Paragraph.text` is Word's in every case of its three files.
- Units for `w:gridBefore`, spans, band sizes other than 1 and absent, the look's gates, nested tables, a row-level and a cell-level `w:sdt`, and a kept `mc:AlternateContent` round a row and a cell.
- **Section 2.2**: `cr089-ag1`'s seven cases.
- **Round `cr008-w1`'s files** (section 6.3), copied unedited with what Word drew: the text model in each view, and `Paragraph.text`.
- **The agreement test** (`tests/text/test_agreement.py`, REQ-406) gains a document with table conditions and no tracked row. One with a tracked row is decision 4's exception.
- **Cost**: `get_effective_rpr` with a context, cached, against today's; `Body.text` over a large table whose style hides nothing, and one whose style does; `tests/test_performance.py` unmoved.

The text conformance suite is pinned at docx4j 17.3.5, before docx4j's change, and docx4j's commit says its expected tables didn't move, so no row should. A row that does move is read, not re-pinned.

### 6.3 The Word round of decision 4: `cr008-w1`

Run 2026-12-30 on the user's "measure it" (Word 16.0.20326.20440, through the bridge; 74 jobs and the control set, each file twice, both runs alike, every one opened silently).
`out/cr008-w1/build.py`, 27 files: one table of four rows whose style puts its first row, its last row, a band or its first column in capitals, or hides its first row, so that the page's text says which rows Word
gives the condition to. The page was read with the markup showing, and by an Office JS check, which changes the view and puts it back, with no markup and as the original.

**Word counts the stored rows, in every view. A row tracked as deleted keeps its place, also where it isn't shown.** Capitals below are what Word drew:

| Tracked | Markup showing | No markup | Original | The row really gone |
|---|---|---|---|---|
| row 1 deleted, `firstRow` | **APPLE** banana cherry damson | banana cherry damson, **none** | **APPLE** banana cherry damson | **BANANA** cherry damson |
| rows 1 and 2 deleted, `firstRow` | **APPLE** banana cherry damson | cherry damson, none | **APPLE** banana cherry damson | not run |
| row 4 deleted, `lastRow` | apple banana cherry **DAMSON** | apple banana cherry, none | apple banana cherry **DAMSON** | apple banana **CHERRY** |
| row 1 deleted, `band1Horz` | **APPLE** banana **CHERRY** damson | banana **CHERRY** damson | **APPLE** banana **CHERRY** damson | **BANANA** cherry **DAMSON** |
| row 2 deleted, `band1Horz` | **APPLE** banana **CHERRY** damson | **APPLE** **CHERRY** damson | **APPLE** banana **CHERRY** damson | **APPLE** cherry **DAMSON** |
| the cells of column 1 deleted (`w:cellDel`), `firstCol` | column 1 in capitals | column 2, none | column 1 in capitals | column 2 in capitals |
| row 1 inserted, `firstRow` | **APPLE** banana cherry damson | the same | banana cherry damson, none | as the first line |

- **With hidden text** (`firstRow` `w:vanish`, row 1 deleted): with no markup Word shows banana; once the row is really gone it hides it. Office JS's `Paragraph.text` has banana too.
- **Word's own saves agree**: the `w:cnfStyle` it writes puts the first-row bit on the deleted row, and band bits by the stored rows.
- `w:revisionView w:markup="0"` in a file's settings didn't change the view Word opened it in.

**No other Word check is needed:** nothing in this CR changes what is written.

## 7. Phases

| Phase | What | Held by |
|---|---|---|
| A0 | Section 2.2's rule, alone: it corrects released behaviour and needs nothing else | `cr089-ag1`'s cases |
| A | `model/table/`, the chain cache, `table_context`, `cell_context_of`, `vanished_in_cell`, the `cell_context` argument, the exception; the fixtures; CR-002 section 15.1 item 6 amended | the 16 goldens at zero differences, 6.2's first line |
| B | Section 4.3's callers | content API tests: a `firstRow` header cell reads bold through `Font` and `describe()`, and the same paragraph in a text box in the cell doesn't |
| C | Sections 4.1 and 4.2, the text: built with A and B and **released with them** (decision 2), but a commit of its own, since it has its own Word evidence and moves released text and offsets | `toggle-w1`, check 82, `TableContextTextTest`, the agreement test |

Each phase's `CHANGELOG.md` entry goes with it; the readmes change where they show an effective read. A0 can ship before the rest.

## 8. Risks

- **Released answers change.** They change towards Word, in table cells only:
  - formatting, in any cell whose table style formats text;
  - **sizes below mode 15**, in any table whose style formats text at all (Table Grid's usual spacing is enough) where the paragraph's style resolves to exactly 12 pt. Since CR-047 a package with no
    `w:rPrDefault` counts as stating 12 pt;
  - text a table style hides goes, and text whose toggles cancel appears.
- **Offsets move** in such paragraphs: `Paragraph.text`'s, and so `search`, ranges, comments and `office_offset`. Word counts them so (decision 1).
- **Cost.** `cell_context_of` for every paragraph of a large table is quadratic, so the text model carries a frame, and `Body.text` is gated by `vanished_in_cell`. Nothing has been timed here.
- **`w:basedOn` chains.** docx4j cuts one at 23 levels, as Word does (`e39be3afd`); `ancestry` here stops at 32. A table style's chain inherits that. Not this CR's, and no golden reaches it.

## 9. Decisions

The three questions of 2026-10-04 are closed:
1. *Wait for core-ts's goldens, or go direct to the Java?* Neither: the goldens exist (section 6.1).
2. *Ship the name rule ahead?* CR-047 built it. Section 2.2's rule takes its place as Phase A0.
3. *A resolver with no package:* mode 12, the exception applying (section 3.4).

**Decided 2026-12-30** (the user: "amend CR-008 with these four recommendations"):
1. **`Paragraph.text`, and every offset counted in it, leaves out text a table style hides**, as Word's Office JS does (section 4.2).
2. **The text model takes the table context in this CR**, released with the rest and not left to a later one (section 4.1).
3. **A `w:cnfStyle` cache is believed, as docx4j and docx4j-core-ts believe it**, though Word goes by position (round `cr088-w1`). The departure is recorded, and going by position is suggested to all three packages
   together, through the portfolio.
4. **A row tracked as deleted still counts, as docx4j counts it, and as Word does**, in every view, whether the row is shown or not (measured the same day, section 6.3).
   **What follows for the text:** in the `accepted` view a table whose `firstRow` format hides text shows the row after a deleted first row, as Word's page with no markup does; after Accept All that row is the first, and Word
   hides it. So here the view and the resolved copy differ, in Word itself, where **REQ-406 has them identical**. The specification has it as REQ-406's one exception since 0.115 (the user, 2026-12-30: "add the deleted-row exception"). It takes a table style that
   hides text, or states capitals, in a condition by position, and a row or cell tracked in the same table.

## 10. The review of 2026-12-30

By Claude Fable, read-only, against docx4j `4f78b9c15` (`VERSION_17_3_10`), docx4j-core-ts and this repository; its main findings were then checked by hand, in the code and by running them. What this CR had wrong or lacked:

| Was | Is | Section |
|---|---|---|
| the text model and Office JS's text not mentioned; Markdown "ignores table styles as docx4j's does" | both read the table context in docx4j or core-ts since 2026-12-01, and both are inverted here | 1, 4.1, 4.2 |
| the exception applies where the table style states a size | wherever it formats text at all, with the defaults' size | 3.4 |
| a context whose `formats_text()` is false changes nothing | under the exception it may | 3.3 |
| core-ts's CR-007 proposed, its goldens to come | released, 16 goldens at 17.3.9 | 6.1 |
| a missing table style takes the built-in | the default table style, and so for a style of another type | 2.2 |
| `fonts_in_use` a caller | not one | 4.4 |
| the band rule for columns not asked of Word | asked, T11: the same | 3.1 |
| a paragraph in a kept `mc:AlternateContent` gets no context | typed since CR-012, it does | 3.3 |
| the cache key the whole condition set | only the conditions which format text | 3.2 |
| nothing on `vanished_in_cell`, a context over several `w:tbl`, `DefaultNumberingResolver`, `span_edits.py`, or a phase for the text | added | 3.2, 3.3, 4, 7 |

**Not checked:** the review ran no Java and no TypeScript, so docx4j's and core-ts's answers above are from their code, their goldens and their recorded Word rounds; and nothing was timed.

## 11. As built (2026-12-30)

A0 `cdb9d8b`, A `818ebea`, B `e321e20`, C `c997034` (the code) and the commit of this section (its tests). Zero differences on the 61 goldens with a fixture here, the 16 in-context ones among them (576 paragraphs in cells, 577 runs, each by three ways to a context). Differences from the sections above:
- **Conditions are their schema names** (`"firstRow"`), in a `frozenset`, where docx4j has an enumeration.
- **`TableContext` reads a row's cells when that row is asked about**, and every row's only where the look has the last column on. `resolver.text_context_of(p)` is new: `cell_context_of`'s answer for
  resolving with, None where the table style can change nothing, and no rows read where only its own properties count. 10,000 font reads in a 2,000-row table take 1.7 s, against 0.5 s with no table style.
- **`resolver.composes(context)`** is public; the text model asks it.
- **`TableContextTracker(resolver).paragraphs(root)`** is an iterator, where docx4j's is a callback to extend.
- **`get_effective_table_style`** still merges the chain's layers itself; it doesn't copy the cached chain.
- **The mode and the setting** are read by `model/compatibility_options.py` (docx4j's `CompatibilityOptions`, its reading of settings); `content/compatibility.py` is over it, and setting `pkg.compatibility_mode` refreshes the resolver.
- **`_states_vanish`** is unchanged: `vanished_in_cell` is asked first, with a fast path of its own over the table styles.
- **In the `original` view** the text model reads a paragraph's `w:cnfStyle` from what `w:pPrChange` recorded, as core-ts does and docx4j doesn't. A tracked change of the **table's** own properties (`w:tblPrChange`) isn't followed.

### 11.1 Phase C: the text

The extractor carries a `_CellFrame` (the table, the row, the cell), put back after a nested table, and a text box, a note and a comment start without one. `hidden_runs_of` asks `vanished_in_cell` at the
first run that needs it; a walk that knows the cell passes it (`cell_context=`), so `office_offset` costs no search for the row. The caches of a style pair's look are keyed by the cell's conditions too.

**Against Word, every case the same:**
- check 82's three files: `Paragraph.text` for all 57 paragraphs, `Table.values` and `Body.text` whole, but for a row's end (`\r\n` here, CR-013's choice). The text model has the same text, each run at its `office_offset`;
- `toggle-w1`: the 13 tokens Word hides and the 5 it shows, in the text model;
- `cr008-w1`: 19 files, the capitals and the hidden row on the rows Word drew them on, those tracked as deleted or inserted included.

**`search` doesn't find text a table style hides**, as it finds none hidden by other means (CR-013). Word's does find it, in both cases. Before this, `search` found what the table style hid.

**Over random documents** (`out/cr008/fuzz.py`: nested tables, controls round text, cells and rows, kept alternatives, text boxes, stale caches, tracked text and styles):
- the text model's walk and `Paragraph.text`, which find a paragraph's cell by different routes, agree in 200 documents and both views, about 90,000 paragraph reads, and in 120 with tracked rows, but for the text of the
  rows a view leaves out. With one route turned off they differ in 25 documents of 30;
- each view reads as its resolved copy (REQ-406) in all 200. With tracked rows it differs only where the style has conditional formats, and that is section 6.3's rule: Word counts the stored rows.
  `test_so_the_accepted_view_differs_there_from_the_accepted_copy` pins it, and `test_an_inserted_first_row_is_counted_in_the_original_view` the other view. It is REQ-406's one exception since WD 0.115 (decided 2026-12-30).

**Cost.** 5,000 cells in 1,000 rows, under a style that hides its first row: `Body.text` 0.59 s, against 0.05 s where no table style in the document says `w:vanish`; the text model 0.30 s against 0.22. `Body.text` finds each
paragraph's row anew, so its cost grows with the square of the rows; it does so only in a document whose table styles say `w:vanish`.

**A run's `bold`** in the text model is what its paragraph's own look doesn't give, as before, and that look now has the table style's in it: a header row the table style makes bold has no `**` in Markdown, and a word whose
character style's bold cancels the table's reads as not bold.

**Waits on CR-029:** capitals a table style gives, docx4j's `capsFromTheTableStyle`, an expected failure in `tests/text/test_table_conditions_text.py`. The style properties `_run` reads are the cell's already, so CR-029 Phase A has only to read them.
