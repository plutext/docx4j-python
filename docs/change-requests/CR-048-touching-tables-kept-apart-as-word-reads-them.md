# CR-048: Touching tables kept apart as Word reads them (docx4j CR-098's hand-off; docx4j-markdown `68e8cd41b`)

**Status:** Proposed 2026-12-13, on the user's "yes" to writing it, after docx4j CR-098's hand-off (docx4j-76,
2026-12-10) and the user's ruling on docx4j-markdown's importer, relayed by docx4j-76 the same day. Q1 to Q5 (section
8) are the user's.

**Depends on:**
- **Phase A:** nothing to wait for. docx4j `68e8cd41b` (`VERSION_17_3_9`, unpushed) is the reference. Its
  docx4j-markdown importer writes an empty `w:p` between tables in a row (Jason: "insert an empty w:p between them").
  The rule it serves is docx4j CR-098's R3 (done 2026-12-10).
- **Phase B:** docx4j-core-ts's CR-038, "tables that touch, as Word reads them" (proposed 2026-12-13, not yet
  committed or registered when this was written). Its phase 0 is an Office JS bridge round over gold-w19's inputs and
  Word's own writers. It measures:
  - Office JS's table count;
  - Word's own `insertTable` at the end beside a table;
  - Word's own `insertHtml` of two adjacent tables.

  This package's content API follows that round.

## 0. Summary

Word reads two tables with nothing between them but bookmarks as **one table**, unless their style, float, direction
or layout differ (docx4j CR-098's R3). Its re-save writes one `w:tbl`, and its PDF draws one grid. This package writes
such pairs today, from `insert_markdown` and from the content API's table inserts. Its table readers count each
`w:tbl`, where Word's model has one table.

- **Phase A, ready to build:** the Markdown importer separates its tables with an empty paragraph, as docx4j-markdown's
  does since `68e8cd41b`. That covers tables within one import, and an import placed beside a table the document
  already holds.
- **Phase B, after core-ts CR-038's phase 0 (its Office JS round):** the content API's other writers, and whether its
  table readers count a joined pair as one.
- **Unchanged:** text and Markdown output keep two tables, as docx4j's do (CR-098 D1 and D2). So does the python-docx
  facade, as python-docx does (Q4).

## 1. Why: what this package does today (measured 2026-12-13 at `261a646`, on new packages)

**The readers count `w:tbl` elements.** These are `Body.tables` (`model/content/body.py:404`), `Range.tables`
(`range.py:698`), `TableCell.tables` (`table.py:1031`) and a content control's `tables` (`controls.py:439`). Each table
has its own address. So a pair Word reads as one table is two views here.

**The Markdown importer writes touching tables.** `_Importer.table` (`model/markdown/importer.py:384-437`) appends each
table to a flat `results` list with nothing between. Every imported table is `TableGrid` with an auto width, so by R3
Word joins any two that touch. Placing the blocks (`model/markdown/__init__.py:75-111`, `paragraph.py:1433-1473`, both
through `Body.insert_element`) adds nothing beside a neighbouring table either.

| Case | Markdown, and where it goes | Body blocks today |
|---|---|---|
| two GFM tables in a row | `T1 + "\n" + T2`, at `End` | `tbl tbl` |
| a table in a block quote, then a table | `> T1` then `T2` | `tbl tbl` (the quote's table is a top-level `w:tbl`) |
| a table in a list item, then a table | `- x` holding `T1`, then `T2` | `p tbl tbl` |
| an HTML block between two tables | `T1`, `<div>x</div>`, `T2` | `tbl tbl` (the block skipped, with its warning) |
| a thematic break between | `T1`, `---`, `T2` | `tbl p tbl` (already apart) |
| `End` of a body ending in a table | `T2` | `tbl tbl` |
| `Start` of a body starting with a table | `T2` | `tbl tbl` |
| `Body.insert_markdown(..., "After", target=table)` | `T2` | `p tbl tbl p` |
| `Body.insert_markdown(..., "Before", target=table)` | `T2` | `p tbl tbl p` |
| `Paragraph.insert_markdown(..., "After")`, the next block a table | `T2` | `p tbl tbl p` |
| `Paragraph.insert_markdown(..., "Before")`, the previous block a table | `T2` | `tbl tbl p` |
| a cell's `body.insert_markdown`, two tables | `T1 + "\n" + T2` | in the cell: `p tbl tbl p` |

**The content API's other writers do the same** (Phase B):
- `Body.insert_table` at `End` after a table, or at `Start` before one, gives `tbl tbl`. With no style asked for, both
  tables take the default table style, so R3 joins them.
- `insert_xml` and `insert_ooxml` of a table beside one give `tbl tbl`.
- Deleting the only paragraph between two tables (`Paragraph.delete`) leaves `tbl tbl`.

**The python-docx facade:** `Document.add_table` twice gives `tbl tbl`, as python-docx's own does.

**Export already keeps them two:**
- `Body.to_markdown()` and the text model's `markdown` write two GFM tables, each with its own delimiter row, a blank
  line between.
- With an empty paragraph between, the exporter drops the paragraph and writes the same two tables. So a round trip
  after Phase A gives back what went in.

## 2. What Word does (docx4j CR-098 section 2: the ndb census, rounds gold-w19 and gold-w19b)

Word 16.0.20326.20440, 2026-12-09. Rounds gold-w19 (30 probes) and gold-w19b (11). The census is ndb's 122 touching
pairs read against Word's re-saves.

**R3.** Two `w:tbl` siblings in one block container (a body, a cell, a content control's content, a header or a note),
with nothing between them but `w:bookmarkStart` and `w:bookmarkEnd`, are one table. They're kept apart when:
- their `w:tblStyle` differs. No `w:tblStyle` counts as the default table style;
- their `w:tblpPr` differs: one floats and the other doesn't, or any attribute differs;
- `w:bidiVisual` differs;
- their effective `w:tblLayout` differs. A table stating none, with a `w:tblPrChange`, takes the old one in the rows
  that have old properties: a row carrying a `w:trPrChange`, or one of whose cells carries a `w:tcPrChange`,
  inserted, deleted or neither. Every other row is autofit (corrected 2026-12-22, below);
- or both carry a `w:tblPrChange` of their own.

Nothing else keeps them apart: widths, `jc`, `tblInd`, borders, cell margins, cell spacing, shading, `tblLook`, the
caption and the description. Neither does a different grid: the joined table's grid is the union.
- **A paragraph between them keeps them apart,** even one whose mark is deleted, read with the mark shown (gold-w19
  `delmark`).
- **So does a content control around either table** (`sdt`).

R3 agrees with all 122 census pairs and gold-w19's 30 probes, and gold-w19b's 11 agree with it. At row level it gives Word's re-save table count for all 872 ndb
documents.

**Corrected 2026-12-22: which rows have old properties** (docx4j CR-098 section 2.3, "Corrected 2026-12-22", docx4j
`4e947dc5a`, unpushed). This section first said, after CR-098, that only a row inserted by tracked change lacks old
properties.
- **The evidence:**
  - core-ts's Office JS probe tt-0b-split (2026-12-21);
  - gold-w24's no-trprchange;
  - docx4j's round rowsplit-w1 (2026-12-22, Word 16.0.20326.20440, golden, both controls matched).
- **What it measured.** A row reads the old layout exactly when it carries a `w:trPrChange` or one of its cells a
  `w:tcPrChange`:
  - plain rows are autofit, and so is a deleted row with neither change;
  - one cell's change is enough;
  - an inserted row with a row change is fixed.
- **Why the old form matched ndb.** On a compare's output the two forms agree, since every row not inserted carries
  a `w:trPrChange`.
- **What it changes here.** Nothing in Phase A, which only writes a paragraph between tables. Phase B's readers
  take the corrected form when they count Word's tables at row level, after docx4j-core-ts CR-038's D1 design.

**The joined table:**
- A's `w:tblPr`;
- a grid uniting both tables' column boundaries, measured from the joined table's left edge;
- B's differing borders, margins, spacing, `tblLook` and `jc` in `w:tblPrEx` on B's rows;
- B's header rows made plain, unless every row before them is a header row;
- the bookmarks between dropped.

**What a reader sees** is one table where the docx has two. That's Word's re-save, Word's PDF and, very likely, Office
JS in Word, which hasn't been measured. A writer that means two tables must put a paragraph between them.

## 3. What docx4j does

- **CR-098 D1 and D2:**
  - the join is a conversion pre-pass on a copy (`org.docx4j.convert.out.common.preprocess.TouchingTables`), for PDF
    (`6c4ec895f`) and HTML (`2b26ed2d6`);
  - it's on by default, and `docx4j.convert.out.joinTouchingTables=false` turns it off;
  - it never touches the loaded model, text extraction or Markdown output: the docx keeps two tables.
- **docx4j-markdown's importer** (`68e8cd41b`, `MarkdownToWmlVisitor` and `MarkdownImporter`):
  - **before a table that would follow a table:** a plain `createP()`, an empty `w:p` with no `w:pPr`. That's
    `separateFromPrecedingTable`, which tests the visitor's flat `results` list;
  - **before `IMPORT_XHTML` content that starts with a table:** the same;
  - **in `importToMainDocumentPart`:** the same before the content, where the body already ends in a table and the
    content starts with one (`endsWithTable`: the last block is a `Tbl`). The paragraph is in the list it returns;
  - **where a paragraph already stands between them:** nothing added;
  - **the exporter** drops empty paragraphs, so a round trip gives two GFM tables.
- **Its tests:** `MarkdownImportExtensionsTest`, five new: `tablesInARowKeptApart`,
  `noParagraphAddedWhereOneStandsBetween`, `tableImportedAfterABodyEndingInATable`, `tablesInARowStayTwoInHtml` and
  `tablesInARowRoundTrip`.
- **Where docx4j's importer adds nothing:** its import only appends, so it never meets a table *after* the imported
  content. Its end test is the last block alone, so a body ending in a table and then a `w:bookmarkEnd` adds nothing.

## 4. Design (Phase A)

- **D1, within one import.** `_Importer.table` appends an empty paragraph to `results` before its table, wherever
  `results` already ends in a `Tbl`.
  - `results` is flat, so this one test covers every case docx4j's covers, and the ones its tree walk reaches the same
    way: a table in a block quote or a list item, which this importer writes as a top-level `w:tbl`.
  - It also covers two tables an HTML block or an empty table stood between. Both are skipped, the HTML block with its
    warning, and that leaves the two tables touching.
- **D2, at the placement.** `insert_markdown_into` and `Paragraph.insert_markdown` find the blocks' neighbours where
  they will go, through `Body._place_for` (the function `insert_element` places them by, so the place is the same).
  They then add an empty paragraph:
  - **first**, where the first imported block is a table and the block before the place is a table;
  - **last**, where the last imported block is a table and the block after the place is a table.

  This covers `End` after a table (docx4j's `importToMainDocumentPart`). It also covers the mirror cases docx4j's
  append-only importer doesn't meet:
  - `Start` before a table;
  - a target, `Before` or `After`, beside a table, or a table as the target;
  - `Paragraph.insert_markdown` `Before` after a table, and `After` before one.

  Only a bare `w:tbl` sibling in the same container is a table here. A table inside a `w:sdt` isn't (R3, `sdt`). In a
  cell, a content control or a header, the container is that one. What lies between, a bookmark, is Q2.
  `Paragraph.insert_markdown`'s single-paragraph case, which merges runs, adds nothing: it places no table.
- **D3, the paragraph's shape.** `P()` with no `w:pPr`: docx4j's `createP()`, not the quote's or the list's context.
  It goes in with the other blocks, through `insert_element`, so it gets:
  - a `w14:paraId` where the part uses them, by `record_para_ids` (CR-038), the same as any added paragraph;
  - under a `ChangeTracker`, the inserted mark (`track_inserted_blocks`).

  Rejecting the insertion takes the separator with the tables it separated, so it never leaves two pre-existing tables
  touching.
- **D4, always, beside any table.** The paragraph goes in wherever a table would touch a table. Whether R3 would join
  the pair isn't evaluated (Q3). That's docx4j's rule: its importer doesn't compare styles.
- **D5, the report and the return value.** The separator is one of the inserted blocks. It's one of the
  `ChangeReport`'s touched addresses, and its `Paragraph` view is in the list `insert_markdown` returns, in document
  order, as docx4j's `importToMainDocumentPart` returns it.
- **D6, HTML.** docx4j's `IMPORT_XHTML` case has no counterpart. This importer skips an HTML block with a warning
  (CR-003 section 13; CR-011 E, the HTML reader, is only proposed). D1 covers the tables a skipped block leaves
  touching.
- **D7, unchanged:**
  - **the exporter and the text model:** two tables stay two GFM tables. The empty paragraph is dropped (section 1);
  - **CR-014's refusal** of a second block in a bound plain-text control: a table already counts as two blocks there
    (`_stand_ins`);
  - **CR-016's cell rule:** `_keep_cell_end` runs after, as now.

## 5. Phase B (after core-ts's Office JS round)

**The content API's writers** that can make touching tables:
- `Body.insert_table` at `Start` before a table and at `End` after one;
- `insert_xml` and `insert_ooxml` (`Body`, `Paragraph`, `Range`) of a fragment that begins or ends with a table beside
  one;
- a delete that leaves two tables touching: `Paragraph.delete` of the only paragraph between, or a `Range` delete
  across one.

These follow what Word's own `insertTable`, `insertOoxml` and delete do in core-ts's round:
- where Word adds or keeps a paragraph, so does this package;
- where Word writes the pair touching and reads it as one, this package records that, and the readers' rule decides.

**The readers** (`Body.tables` and the rest, section 1). This is to decide from the round's Office JS count:
- **(a) count `w:tbl`, as now.** That's a recorded departure if Word counts one;
- **(b) count each R3-joined run as one `Table` view over several `w:tbl` elements.** Its rows, cells and address span
  them, and its writes reach the right element. That's a larger change, with R3 evaluated at read time;
- **(c) count one, read-only:** the joined view refuses writes, as a kept `mc:AlternateContent` branch does.

The recommendation waits for the measurement. If Office JS counts two, Phase B is only the writers.

**The facade** stays python-docx's (Q4).

## 6. Tests and oracles

**Phase A** (`tests/content/test_markdown.py`, new cases):
- **Section 1's table:** each row gives its blocks with an empty `w:p` between every pair of touching tables, and
  nothing added where a paragraph, a break or a heading already stands between.
- **docx4j's five, ported:** `tablesInARowKeptApart`, `noParagraphAddedWhereOneStandsBetween`,
  `tableImportedAfterABodyEndingInATable`, `tablesInARowRoundTrip`, and the HTML one as "two tables in
  `Body.to_markdown()`".
- **The paragraph:** no `w:pPr`; a `w14:paraId` in a created package, by CR-038's rule; under tracking, an inserted
  mark. A `dry_run` leaves nothing.
- **The report:** the separator is one of the touched addresses, and its view is in the returned list.
- **A cell, a content control and a header:** the same, in their own containers. A table inside a `w:sdt` beside the
  place adds nothing.
- **`tests/content/test_para_ids.py`'s route list:** the importer's paragraph is listed, as that test requires of any
  new route that builds a block.

**The Word check, round `cr048-a`:**
- **The inputs:** this package's saves, after Phase A, of section 1's importer cases, one job each, runs a and b.
- **Expected for each:**
  - it opens silently;
  - Word's re-save holds as many `w:tbl` elements, in the body or the cell, as the save;
  - Word's PDF draws each table with its own top border. That's the 0.5 pt step gold-w19 measured between two tables
    kept apart.
- **Controls:**
  - the standing control set (`cr043-c-control`'s `mu-00-control`, renamed);
  - gold-w19's `touching-tables-same` (Word joins: one table) and `touching-tables-style` (kept apart by style: two),
    copied from the bridge share's `portfolio/gold-w19-1-props/`. gold-w19 has no plain paragraph-between input, so
    Phase A's own saves are that case;
  - one save from `261a646` of "two GFM tables in a row", which Word should join. That shows the defect Phase A
    removes.
- **The reading:** read like `cr044-b`'s: `w:tbl` counts by lxml from each re-save, and the tables' top edges by
  `pdftotext -bbox`.

**Phase B's** tests are core-ts's round's cases, held to its results.

## 7. Phases

- **A** (½ day): D1 to D7 and section 6's tests, then the Word check `cr048-a` on the user's go. `CHANGELOG.md` gets a
  "Changed" entry: an empty paragraph where an imported table would touch a table.
- **B** (after core-ts's round): section 5, sized then.

## 8. Questions for the user

- **Q1, the split.** (a) Phase A now, B after core-ts's Office JS round. (b) Wait and build both together.
  **Recommended: (a).** The importer's rule is Jason's ruling for docx4j, and it doesn't depend on Office JS.
- **Q2, bookmarks between.** R3 counts a pair with only `w:bookmarkStart` or `w:bookmarkEnd` between them as touching.
  docx4j's importer tests the last block alone.
  - (a) Look past bookmarks for the neighbouring table, as R3 reads it. That's a departure from docx4j's test, recorded
    here and told to docx4j-76.
  - (b) The neighbouring block only, as docx4j does.

  **Recommended: (a).** It's Word's measured rule (gold-w19 `bookmark`), and it adds a paragraph only where Word would
  otherwise join.
- **Q3, which neighbours.**
  - (a) An empty paragraph beside any table, as docx4j adds one whatever the styles.
  - (b) Only where R3 would join the pair.

  **Recommended: (a).** It's simpler and predictable. It holds where R3 is still incomplete (floating tables, tracked
  table changes, R3's open points), and the cost is one empty paragraph beside a table of another style.
- **Q4, the python-docx facade.**
  - (a) Keep python-docx's shape: `Document.add_table` and `_Cell.add_table` write touching tables, and `tables` counts
    them two, as python-docx does. Its docstrings say Word reads such a pair as one.
  - (b) Add a paragraph between, a departure from python-docx.

  **Recommended: (a).** The facade's oracle is python-docx (CR-003 Phase J), and its callers expect its document
  shape.
- **Q5, the Word check.** (a) Round `cr048-a` as section 6, staged on the user's go. (b) No round: the rule is docx4j's,
  already measured (gold-w19 `delmark`). **Recommended: (a).** The output changes, and every change to what the
  inserts write is Word-checked here (CLAUDE.md).

## 9. Risks

- **The output changes** for any import with tables in a row, or placed beside a table: there's one more empty
  paragraph, which shows as a blank line in the document's default paragraph style. That's the intent, as in docx4j.
  No existing test imports two tables in a row: `tests/content/test_table_rules.py`'s imports go into a cell beside a
  paragraph.
- **A caller who relies on the returned list's length** (one view per Markdown block) gets one more where a separator
  went in. D5 follows docx4j. `CHANGELOG.md` says so.
- **R3 itself** is docx4j's measurement, not this package's. Phase A rests on its narrowest result: a paragraph between
  keeps two tables two, which holds under every R3 clause. The `cr048-a` round checks it on this package's own output.

## 10. Sources

- docx4j `docs/developer/change-requests/CR-098-touching-tables-joined-as-word-joins-them.md`: sections 2.1 to 2.4
  (the census, gold-w19, the row rule, gold-w19b) and 4.3 (the ports' hand-off and the importer fix).
- docx4j `4e947dc5a` (unpushed): CR-098 section 2.3's correction of which rows have old properties, after
  core-ts's tt-0b-split and round rowsplit-w1 (`TouchingTablesTest.splitWhereOldPropertiesChange`).
- docx4j `68e8cd41b`: `docx4j-markdown`'s `MarkdownToWmlVisitor` (`separateFromPrecedingTable`, `endsWithTable`),
  `MarkdownImporter.importToMainDocumentPart`, and `MarkdownImportExtensionsTest`.
- docx4j-core-tests `org.docx4j.convert.out.common.preprocess.TouchingTablesTest` (36) and `HtmlTouchingTablesTest`
  (12): the joined table, for reference. This package draws nothing.
- The bridge share: `portfolio/gold-w19-{1-props,2-shapes,3-markup}` and `gold-w19b-*`, with Word's re-saves and PDFs.
- This package: `docx4j_py/model/markdown/importer.py`, `model/markdown/__init__.py`, `model/content/body.py`
  (`insert_element`, `_place_for`), `model/content/paragraph.py` (`insert_markdown`) and
  `model/content/addresses.py` (`record_para_ids`).
