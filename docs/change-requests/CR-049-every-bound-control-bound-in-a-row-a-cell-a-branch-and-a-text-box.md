# CR-049: Every bound content control bound: in a row or a cell, in each `mc:` branch, and in a text box (docx4j's `bind.xslt`)

**Status:** Complete 2026-12-29. Proposed 2026-12-22, on the user's "write CR-049 for the binder bugs". The bugs were found on 2026-12-18
while checking docx4j 17.3.10's OpenDoPE fixes (`66c815478`, `b45f6a587`) against this package, and the third
(section 3.3) on 2026-12-22 while writing this. **Q2 is measured**
(2026-12-29, the user: "clarify with the docx4j agent whether there is a difference between its behaviour and Word's. Order
any measurements required"): Word round `cr049-w0`, run and read the same day (section 7.1). Word opens a bound cell of one
paragraph, and repairs a bound cell of more and every bound row. **Q1 to Q4 decided 2026-12-29 as recommended** (the user:
"CR-049 decisions as recommended"). **Phase 0 and Phase A done 2026-12-29:** rows and cells
(section 10), then branches and text boxes (Q3, Q4; section 11) once Word round `cr049-w1` had measured them (section 7.2). **Phase
B, the Word check, passed the same day** (round `cr049-b`). **A bound control round a whole table is cut to one cell, as docx4j
writes it** (the user's "yes", 2026-12-29, after round `cr049-w2`; sections 7.3 and 12), Word-checked the same day (round
`cr049-c`). **Complete, 2026-12-29. Amended 2026-12-30** (section 13): what a control round a row, several cells or a larger table
gives goes by the load's repair mode, and by default nothing is cut. Word-checked the same day (round `cr049-d`), and **five fixes
that followed from it done the same day** (section 14). **The portfolio's settled policy built the same day** (section 15): controls
inside a linked one, nested tables, several paragraphs, the repairs before each fill and save, and the calls that made such a file
refused. **Its Word check, round `cr049-e`, passed the same day** (section 15.6); what it showed of shapes nobody had run is
built, on the user's word (section 15.7), and Word-checked the same day (round `cr049-f`, passed).

**Depends on:**
- **Building:** nothing. docx4j's two binders (`BindingTraverserNonXSLT`, the default, and `bind.xslt`, at
  `origin/VERSION_17_3_10`) are the reference for where a control is bound.
- **Phase 0:** Word rounds through the bridge, both run: `cr049-w0` (section 7.1) and `cr049-w1` (section 7.2).
- **Phase B:** round `cr049-b`, run and passed.
- **Phase A's shape for a row and a cell:** the user's answer to Q2, now measured.

## 0. Summary

`apply_bindings` has three gaps.
- **A bound row- or cell-level control raises.** Wrapping a `w:tr` or a `w:tc`, with or without an
  `mc:AlternateContent` around it, it raises `MisplacedContentError` and stops the pass. The binder looks for the
  control's first paragraph among its own items, where a row or a cell has none, and appends a `w:p` to the
  `w:sdtContent`, which CR-020's check refuses. CR-003 section 4 and CR-014 section 3.4 say the value goes into the
  first paragraph inside. Released in 0.1.0 and 0.2.0.
- **In a kept `mc:AlternateContent`, only Word's branch is bound.** The binder writes the `mc:Choice`'s control and
  leaves the `mc:Fallback`'s showing the old value.
- **A bound control in a text box isn't bound at all.** This holds in a VML text box, in a DrawingML one, and in Word's
  pair of the two. No entry or warning says so.

docx4j's binders, the default and `bind.xslt`, bind every bound control wherever it stands: in a row or a cell, in
either branch, and in a text box.

The change:
- the value goes into a cell control's one paragraph, and a bound row is left alone with a warning (Q2 as recommended since the
  measurement);
- every bound control in every kept branch is bound, as docx4j binds them (Q3);
- the binder's walk takes in text boxes (Q4).

Phase 0 is a Word round that measures what nothing here has: Word's reading of each of these shapes. Phase B checks
this package's saves in Word.

## 1. What Word does

**Measured:**
- **A bound cell or row** (round `cr049-w0`, 2026-12-29; section 7.1). Word opens a bound cell of one paragraph silently, and
  repairs a bound cell of more and every bound row.
- **A bound block control holding a second block** (core-ts check 56; CR-014 section 2.7; amended in section 7.1: this Word
  offers a repair). Word can't open one,
  whether the second block is a paragraph or a table. It reads each bound block control as plain text.
- **On open, Word refreshes a bound control from its node** (CR-003 section 4's reason for writing through; CR-013
  section 11.2 measured a `w:richText` one shown as its node's text).
- **Word's save of a block-, row- or cell-level `mc:AlternateContent`** writes Word's branch alone (CR-012 section 4.1
  item 3). So a stale `mc:Fallback` doesn't survive a Word save. It is seen by any reader that takes the Fallback.

- **A bound control in a branch or a text box** (round `cr049-w1`, section 7.2). Word shows the node's value in each: a VML text
  box, a DrawingML one and Word's pair.

## 2. What docx4j does (`origin/VERSION_17_3_10`)

docx4j has two binders. `BindingTraverserNonXSLT` has been the default since 17.0.4, and `BindingTraverserXSLT`
(`bind.xslt`) was the default before (`BindingHandler`, lines 62 to 66 and 363).

- **Where they bind.** Both bind every bound control, each from its own `w:dataBinding`, wherever it stands:
  - in either branch of an `mc:AlternateContent`;
  - in a text box's `w:txbxContent` (VML `v:textbox` or DrawingML `wps:txbx`).

  How each gets there:
  - **The default** walks with `TraversalUtil` in `McMode.ALL`, every branch, and `TraversalUtil` enters a `w:pict`
    and a `wps:wsp`'s text box (`TraversalUtil.java`, line 365).
  - **`bind.xslt`'s** identity template (line 34) copies every node, and its `w:sdt` template (line 96) matches a
    control wherever it stands.

  Two commits bear on this:
  - `66c815478` (17.3.10, CR-051 section 13) made a control directly in a branch bind on the XSLT path when the load
    keeps `mc:AlternateContent` (`McBranchControlBindTest`, 8).
  - `bff2315ea` (17.3.8) made the integrity stylesheet treat a text box's content as it treats the body's: VML or
    wps, in a branch or not (`OpenDoPETablesInTextBoxesTest`, 10).
- **What `bind.xslt` writes** (the `xsl:when` at line 944: `w:dataBinding and not(w:richText) and
  not(w:docPartGallery)`). It replaces the `w:sdtContent` with one structure holding one `w:p` of the value's runs:
  - **a table:** one `w:tbl` of one row of one cell;
  - **a row:** one `w:tr` of one cell;
  - **a cell:** one `w:tc`;
  - **a block:** one `w:p`.

  Since `5ea8dc826` (2026-12-22, docx4j-76; `BoundControlShapesTest`), each structure keeps the first source's
  properties: `w:tbl[1]`'s `w:tblPr` and `w:tblGrid`, `w:tr[1]`'s `w:trPr`, `w:tc[1]`'s `w:tcPr` and `w:p[1]`'s
  `w:pPr`. The fix is in all three bound-value templates (`od:xpath`, `w15:dataBinding`, `w:dataBinding`) and in the
  rich-text, date and flat OPC templates' cell forms.
- **What it did before, found while writing this CR.**
  - The table and row forms selected the cell's `w:tcPr` by a path that matches nothing (`w:tr/w:trPr/w:tc/w:tcPr`).
  - Every copy took every source's properties, so a cell of two paragraphs gave one `w:p` holding two `w:pPr`. docx4j's
    load then kept the last, and the value took the last paragraph's properties.

  docx4j takes the first paragraph's, the one the value replaces. Word's repair keeps the last's (section 7.1).
- **The default binder now writes as `bind.xslt` does** (`6a52e7820`, 2026-12-22, docx4j-76).
  `BindingTraverserCommonImpl.applyBoundContent`, shared by the default binder and the StAX one, cuts a bound
  control's content to its first block: one paragraph, cell, row or table. Only a placeholder entry's further
  paragraphs still follow, as docx4j CR-063 has them.
  - **Before,** over a bound block text control of several paragraphs, it wrote the value into the first paragraph and
    kept the rest.
  - **Why it changed:** Word can't open a file holding such a control (check 56; CR-013 section 10.10; CR-014
    section 2.2). This package already writes one paragraph there, by CR-014 Q5.
  - **Row and cell levels** follow `bind.xslt` in both binders. Word was unmeasured there until 2026-12-29 (section 7.1), which was news to docx4j
    too.

## 3. What this package does today (measured 2026-12-22, main `ad59fe2`)

Each probe is a package with one custom XML part, `<data xmlns="urn:d"><v>NEW</v></data>`, and plain-text controls
(`w:text`) bound to `/ns0:data[1]/ns0:v[1]`, each holding `old-…`. The probes are the scratchpad's `mc_bind.py`,
`cell_bind.py`, `forms_bind.py`, `txbx_bind.py` and `txbx_bind_plain.py`, to be turned into Phase A's tests.

### 3.1 Row and cell

| Control | `apply_bindings` |
|---|---|
| around a `w:tc`, one paragraph | `MisplacedContentError`: `` `CTSdtContentCell.content` can't hold a `P` `` |
| around a `w:tc`, two paragraphs | the same |
| around a `w:tr` of two cells | `MisplacedContentError`: `` `CTSdtContentRow.content` can't hold a `P` `` |
| around a `w:tc` in an `mc:Choice`, another in the `mc:Fallback` | the first error |
| a block control holding a `w:tbl` | skipped, `container` ("a container is never bound; its items are"), as CR-003 section 4 decided; not changed here |

- **The cause.** `ContentControl.set_bound_content` (`model/content/controls.py:1755`) looks for the first `w:p`
  among the control's own items, which for a row or cell control are a `w:tr` or a `w:tc`. It finds none, and
  appends a new one to the `w:sdtContent` (line 1781).
- **The effect on the pass.** The exception ends it: controls after the failing one aren't bound, and those before it
  stay written in memory.
- **Why no test caught it.** Neither release's tests bind such a control. `test_value_controls.py`'s
  `test_a_row_or_cell_control_keeps_the_first_paragraph_rule` builds a bound cell control and reads it, but never
  calls `apply_bindings`. The code is the same in `v0.1.0` and `v0.2.0`.

### 3.2 A kept `mc:AlternateContent`

A block-level element, the control in each branch, the default load (`mc_load_mode="preserve"`):
- **The binder sees one control.** It lists the controls the content API lists (`body.content_controls`), which reads
  Word's branch, so it sees one control, `choice`.
- **The result.** It writes `NEW` there and leaves the `mc:Fallback`'s control showing `old-fallback`. The result has
  one entry, and no note.
- **Not a problem for Word.** Word reads the `mc:Choice`, and its save drops the `mc:Fallback`.
- **A problem for any other reader.** A Word without `w14`, or another consumer that takes the `mc:Fallback`, shows
  the stale value.
- **Under `mc_load_mode="word"`** there is one control, bound correctly.
- **The content API refuses this edit.** Its own write into a kept branch is refused (`address.read_only`, CR-012
  Phase A). The binder's isn't, because it writes through `set_bound_content` directly.

### 3.3 Text boxes

| Where the control is | Seen by `apply_bindings` | After the pass |
|---|---|---|
| a VML text box (`w:pict/v:rect/v:textbox/w:txbxContent`) | no | `old-fallback`, no entry |
| Word's pair: a `wps:txbx` in the `mc:Choice` and the VML text box in the `mc:Fallback`, a control in each | no | both old, no entry |

`bound_bodies` gives the main part, the headers and the footers as docx4j's `BindingHandler` does. But each body's
`content_controls` doesn't enter a text box, so a header's text box is missed too. The text model reads text boxes;
the content API doesn't.

## 4. Design

### 4.1 One walk over every bound control

The binder walks each bound part's tree itself, as docx4j's binders do. Every `w:sdt` with a mapping is bound, in
document order:
- at every level (block, row, cell, run);
- in every branch of a kept `mc:AlternateContent` (`mce="all"`), the `mc:Choice` before the `mc:Fallback`;
- in every text box's `w:txbxContent`, VML or DrawingML.

**Building each view.** A control the content API lists is its own view, with its address. For any other, the binder
builds a view as `value_control_of` does (`ContentControl(sdt, [sdt], body)`) over the body that holds it, so that a
trial's parts stay the trial's (`body_of(part)`, CR-003 section 17).

**The result's entries.** An entry the content API gives no address to carries `address=None` and a note saying where
it stood:
- `binding.other_branch`: in a branch Word doesn't read;
- `binding.in_text_box`: in a text box.

The `ChangeReport` names the part.

**What doesn't change:**
- **The reverse,** `update_from_content_controls`, still reads the controls Word reads in the body: one value per
  node, taken from Word's branch.
- **The content API's refusal** of its own edits in a kept branch (`address.read_only`) stays. The binder is a pass
  over the data, as docx4j's is.

### 4.2 Row and cell

Rewritten 2026-12-29 after the measurement (section 7.1), as Q2 was then decided. Built (section 10).

- **A control round one cell:** the value goes into the cell's first `w:p`, whose `w:pPr` stays, as does the cell's `w:tcPr`. The
  cell keeps that one paragraph, by CR-014 section 3.4's rule and note (`binding.blocks_removed`), since Word repairs a bound
  cell holding more, a nested table included.
- **A control round a row, or round more than one cell:** left as it is. The result has an entry for it, skipped with a reason
  (`bound_row`, `bound_cells`), one WARNING is logged, and the pass goes on. Word repairs every such file, whatever a binder
  writes into it, and shows the value once it has. Other readers show the old text. A repeating section is a container, never
  bound itself, so it isn't affected.
- **A cell with no paragraph,** which Word doesn't write, is given one inside the `w:tc`, never in the `w:sdtContent`. So the cell
  ends with a paragraph (CR-016 Phase A), and `save(check=True)` passes.

### 4.3 Branches and text boxes

Under 4.1:
- **Branches:** each branch's control is bound from its own `w:dataBinding`. In a file from Word both name the same
  node, so both show the same value. At cell level the shape is 4.2's.
- **Text boxes:** a text box's control is bound like a body's. Its form is block or run, as it stands in the
  `w:txbxContent`, and CR-014's one-paragraph rule applies to a block one.

## 5. Tests

- **The probes of section 3 as tests:**
  - a cell control with one and two paragraphs, a row control of two cells, each with and without an
    `mc:AlternateContent` around it;
  - a block control in both branches;
  - a VML text box, a DrawingML one, Word's pair and a text box in a header.
- **What each test checks:**
  - every control shows `NEW`, but a bound row, or one round several cells, which is unchanged with its entry and warning (Q2);
  - the `w:tcPr`, `w:trPr` and `w:pPr` are kept;
  - each cell ends with a paragraph;
  - `save(check=True)` passes;
  - the result's entries, addresses and notes;
  - the untouched controls and parts are unchanged.
- **`test_a_row_or_cell_control_keeps_the_first_paragraph_rule`** gains the `apply_bindings` call it lacked.
- **A dry run's `apply_bindings`** over a text box edits only the trial.
- **The gates:**
  - the fast and slow suites, one at a time;
  - `scripts/roundtrip.py`, unchanged;
  - `tests/README.md`'s map;
  - CHANGELOG ("a bound row or cell control no longer stops `apply_bindings`; every branch and text box is bound").

## 6. Phases

- **0, the Word round** (½ day; the user's go). Round `cr049-w0`, with the control set. The inputs are built byte for
  byte by a script under `tests/fixtures/binding-cr049/`, each a bound plain-text control whose node says `NEW` and
  whose content says `old`:
  - a cell control, one paragraph and two;
  - a row control of two cells;
  - a block control in both branches of a block-level element;
  - a VML text box;
  - Word's pair.

  Word opens each, saves it and writes its PDF. The record says:
  - whether the file opens silently;
  - whether Word shows `NEW`, in which branch;
  - what its save writes.

  Section 1's open points are then measured, and Q2 is decided on them.

  **Done** 2026-12-29: rows and cells in section 7.1, branches and text boxes in section 7.2.
- **A, the binder** (1½ days): section 4 and the tests.
- **B, the Word check** (½ day; the user's go). Round `cr049-b`: this package's `apply_bindings` output on Phase 0's
  inputs. Each should open silently and show what Word's own refresh showed in Phase 0.

## 7. Questions (decided 2026-12-29, each as recommended)

- **Q1. Measure first?** (Done for rows and cells, on the user's word of 2026-12-29. Open for branches and text boxes.)
  - (a) Phase 0 before Phase A.
  - (b) No Phase 0: build 4.2's first-paragraph form as CR-003 recorded it, and check only the output in Phase B.

  **Recommended: (a).** A bound block control with a second paragraph is a file Word can't open (check 56), and
  nothing has measured a cell. Building first could make the binder write such files on purpose.
- **Q2. A row or cell control's shape.** Measured 2026-12-29, its options rewritten since (section 7.1). For a cell of one
  paragraph there is nothing to choose: the value goes into it, and Word opens it.
  - (a) A cell of more keeps one paragraph. A row, or a control round several cells, is left alone with a warning.
  - (b) docx4j's today: a cell as (a); a row cut to one cell of one paragraph, which Word repairs all the same.
  - (c) A cell as (a); the value in a row's first cell, the other cells kept, with a note. Word repairs it too.

  **Recommended: (a).** Nothing written into a bound row opens silently, so (b) and (c) change the file and leave the fault.
  docx4j's session proposes (a) for docx4j, after 17.3.10, which is the user's to decide there. It costs this: a program other
  than Word shows the row's old text.

  *The options until then:* (a) CR-003's first paragraph, the rest kept, but one paragraph in a cell if Word refuses more;
  (b) docx4j's; (c) CR-003's in every case. (a) was recommended.
- **Q3. A bound control in a kept branch.**
  - (a) Every branch bound, as docx4j.
  - (b) Word's branch only, with an entry for each control in the others, skipped with a reason (`other_branch`).
  - (c) As today.

  **Recommended: (a).** Every reader then shows the data. (b) at least says what wasn't written.
- **Q4. Text boxes** (found 2026-12-22, not one of the two bugs first reported).
  - (a) Bound, under 4.1, in this CR.
  - (b) Reported as skipped (`in_text_box`) and not bound.
  - (c) Left for a CR of their own.

  **Recommended: (a).** A form's fields in a text box are common in templates, docx4j binds them, and the walk is the
  one Q3 needs. Phase 0 checks that Word refreshes them.

### 7.1 Q2: does docx4j differ from Word? (2026-12-29)

**In short: docx4j ends with one cell of one paragraph, as Word's repair does.**
- **The difference** is what stays round the value. docx4j keeps the first paragraph's, row's or cell's properties. Word's
  repair keeps the last paragraph's, and of several rows the last. Word also leaves the other cells alone where the text is
  already the node's, and docx4j cuts them.
- **For a cell or a table,** what docx4j writes opens silently. Its input, unless it was one cell of one paragraph, needed
  Word's repair.
- **For a row it doesn't.** Word repairs any row control with a `w:dataBinding`, docx4j's one-cell row included. The input had
  the same fault, so docx4j doesn't cause it.

docx4j's session answered before the round: it holds no Word measurement of a bound control around a
row, or around a cell. One cell is what `bind.xslt` has always written and the default binder follows it. It knows of no
feature that depends on it, but `BoundControlShapesTest` pins it. Its CR-072's cell-level reading is REQ-509 applied, not
Word seen.

**What files show.** The test files and Word saves here and in the sibling checkouts have bound cell controls of one
paragraph (`DOCPROP_builtin.docx`, `invoice.docx`). None has a bound row, or a bound cell of several paragraphs.

**Round `cr049-w0`** (`out/cr049-w0/build.py`; 38 shapes, one to a file, each run twice, and the control set). Every
paragraph in a control has stale text and properties of its own, so Word's save says what it refreshed, kept and dropped.
- **Cell:** one paragraph, two, two runs, a nested table, two cells, a multi-line value, `w:gridSpan`, `w:vMerge`, a date
  and a check box.
- **Row:** one cell, two, two with one of two paragraphs, two rows.
- **Table:** 2 x 2, nothing after it in the control.
- **Types:** `w:text`, none and `w:richText` for the main ones.
- **An empty node,** with and without `w:showingPlcHdr`.
- **docx4j's own results** for the two-cell row and the table, to see whether Word opens them.
- **The surface already the node's,** to tell the open's refusal from the refresh's (docx4j's session's suggestion).
- **Check 56's block control,** of one paragraph and of two, as the known answers.

The branch and text box cases (Q3, Q4) are in section 7.2.

**What Word did** (16.0.20326, 78 of 78, the control set right). Each shape's two runs gave the same save. 15 shapes opened
silently. 23 were repaired ("Word found unreadable content", answered Yes). None was refused.

| The bound control | Word opens it | Word's save |
|---|---|---|
| a cell, one paragraph (any type, two runs, a multi-line value, spanned, merged, a date, a check box) | silently | the value, in the cell's and paragraph's own properties |
| a cell, two paragraphs | repaired | one paragraph of the value, with the **last** paragraph's properties |
| the same, the first already holding the value and the second empty | silently | the same |
| a cell holding a table and a paragraph | repaired | one paragraph, the table gone; unchanged where the table held the value |
| two cells | repaired | one cell, the control inside it; where the first held the value and the second was empty, both cells and no control |
| a row, of one cell or more, in all 11 shapes | repaired | one row of **one cell** holding the value: the other cells and their text are gone; both kept where the first held the value and the second was empty |
| two rows | repaired | the **last** row, one cell, the control inside it; where the first cell held the value and the rest were empty, both rows kept, in a table of their own |
| a 2 x 2 table | repaired | the last row, one cell, the control inside it; kept whole where the first cell held the value and the rest were empty |
| a table of one cell (docx4j's result) | silently | the control moved inside the cell |
| a block of two paragraphs (check 56's) | repaired | one paragraph, the last one's properties |
| an empty node, no placeholder flag | as its shape | five spaces under `w:showingPlcHdr` |
| an empty node, `w:showingPlcHdr` set | as its shape | the old text kept |

- **It is the binding, not a control round a row.** Word's own files here hold more than 300 row controls with no
  `w:dataBinding`, of one to five cells. None has a bound one, but for its saves of this round's files. The round had no unbound row
  as a control of its own; section 7.2 adds one, and amends this.
- **A row control needs repair even where its text is the node's already** (`same-tr-pair`), and with one cell of one
  paragraph (`tr-single`). So nothing a binder writes into a row control opens silently, unless it moves or drops the binding.
- **Check 56 is amended.** It had Word unable to open a bound block of two paragraphs. This Word offers a repair, which
  succeeds. It is silent where the first paragraph already holds the value and the rest are empty.

**What it means for Q2** is in Q2 above and section 4.2: a cell keeps one paragraph, and a bound row is left alone with a warning.
This section first recommended filling the row's first cell and keeping the others. That was changed the same day: Word repairs
the result anyway, and docx4j's session proposes leaving the row alone.

### 7.2 Branches and text boxes, and this package's cells (2026-12-29)

Round `cr049-w1`, on the user's go: 26 files, each run twice, 54 of 54 with the control set right (Word 16.0.20326). Each pair of
saves is the same but for the random ids Word gives shapes. The bound inputs and what Word did are in
`tests/fixtures/binding-cr049-w1/`.

| The bound control | Word opens it | Word's save |
|---|---|---|
| in each branch of an `mc:AlternateContent` between blocks, among a row's cells, among a paragraph's runs | silently | one control showing the value; no `mc:Fallback` |
| in Word's pair of text boxes, round a paragraph or in one | silently | the value in both branches |
| the same, holding two paragraphs | repaired | one paragraph of the value, in both branches |
| in a DrawingML text box alone | silently | the value, and Word adds a VML copy showing it too |
| in a VML text box alone | silently | the value |
| round a cell, as `apply_bindings` writes it (17 files) | silently, every one | the value; for an empty node the placeholder's text |
| **a row, `w:text` and no binding** | **repaired** | both cells and their text kept, and the control |

- **Q3 and Q4 stand as decided.** Word refreshes a text box's control as it does the body's, so writing the value there changes
  nothing for Word and corrects the file for every other reader. A text box's block control is held to one paragraph.
- **The last row amends section 7.1.** It isn't the binding alone: Word also repairs a plain-text control round a row that has no
  binding. The rich-text row controls in Word's own files open silently. The account that fits all of it is that Word reads a
  bound control as plain text, and a plain-text control can't hold a row. A row control bound and marked `w:richText` was repaired
  too (`tr-pair-rich`).

### 7.3 A table, and other cells holding text (2026-12-29)

The user asked: "what about a 2 × 2 table whose first cell already showed the value, the rest arbitrary non empty content?" In
section 7.1's files the other cells were empty. Round `cr049-w2`, on the user's go: 12 files, each run twice, 26 of 26 with the
control set right (Word 16.0.20326.20440), each pair of saves alike (`out/cr049-w2/build.py`, `read_results.py`).

| The control | Word opens it | Word's save |
|---|---|---|
| bound, a 2 x 2 table, the value in the first cell and text in the other three, or in one of them | repaired | a table of one cell showing the value, the control inside it; the other text gone |
| the same, the value in the last cell | repaired | the same |
| bound, a table with a merged cell | repaired | the same |
| bound, a table of one cell with old text | silently | the value; the control moved inside the cell |
| bound, a table and a paragraph | repaired | one paragraph of the value, no table |
| bound, a row or two rows, the value in the first cell and text in the others | repaired | one row of one cell showing the value; the other text gone |
| bound, two cells, the same | repaired | one cell showing the value; the other text gone |
| `w:text` and no binding, a 2 x 2 table | repaired | all four cells and the control |
| `w:text` and no binding, two cells | repaired | both cells, and no control |
| `w:richText` and no binding, a 2 x 2 table | silently | all four cells and the control |

- **Word goes by all the control shows**, not by its first cell. It kept section 7.1's cells because the others were empty.
- **Q2's answer for a row or several cells stands.** Word drops the other text there too, but no shape a binder could write there
  opens silently, where a table of one cell does.
- **Section 7.2's account holds for a table and several cells:** a plain-text control can't hold more than one cell, bound or not.

## 8. Risks

- **Phase 0 finds Word refuses a shape the binder writes today.** For a cell holding two paragraphs, the binder never
  wrote anything (section 3.1), so no released output is affected.
- **A trial's isolation.** The walk must reach a part through `body_of`, as `bound_bodies` does. Section 5's dry-run
  test holds it.
- **Two controls bound to one node.** Each branch, and a body control and a text box's control, get the same value;
  the reverse is unchanged (4.1).

## 9. Sources

- docx4j:
  - `docx4j-core/src/main/resources/org/docx4j/model/datastorage/bind.xslt`: lines 34, 96 and 944 to 1030;
  - `BindingHandler` (lines 62 to 66, 363), `BindingTraverserNonXSLT`, `TraversalUtil` (`McMode.ALL`, line 365);
  - `5ea8dc826` and `6a52e7820`, with `BoundControlShapesTest`;
  - `66c815478` and `McBranchControlBindTest`;
  - `bff2315ea` and `OpenDoPETablesInTextBoxesTest`;
  - `docs/developer/change-requests/CR-051-mc-alternate-content-block-level.md` section 13.
- This package:
  - CR-003 section 4 (bindings, the first-paragraph departure) and section 17;
  - CR-012 Phase A (kept branches, `address.read_only`);
  - CR-014 sections 2.6 to 2.8 and 3.4;
  - CR-016 Phase A;
  - `model/content/controls.py` (`set_bound_content`, `other_blocks_of`, `value_control_of`);
  - `model/customxml/bindings.py` (`apply_bindings`, `apply_binding_to`, `bound_bodies`, `is_container`).

## 10. Phase A, the row and cell part: implementation notes (2026-12-29)

**A cell.** `is_bound_cell_control` (`model/content/controls.py`) is `is_bound_block_control` for a control round one cell: a
`w:dataBinding`, a text kind or none, no container, no flat OPC package. Such a cell is cut to its first paragraph, with the note
`binding.blocks_removed`. A date, a check box or a list in a cell is written too, and its cell isn't cut, as at block level.
- `set_bound_content` now writes in the control's first cell. So `show_placeholder()` on a cell control works, where it raised as
  the binder did.
- A bound `w:richText` cell is bound as text. It was skipped as `rich_text`. Word shows the value there, whatever the type, and
  its save makes the control `w:text`.

**A row, or a control round several cells.** The pass leaves it, with an entry skipped under `bound_row` or `bound_cells`, a
warning on the change report and one WARNING logged for the pass, on `docx4j_py.model.customxml.bindings`.
- **The reverse skips it too.** `update_from_content_controls` wrote the cells' joined text into the node. With the row now left
  showing its old text, that would have put the old text over the data.
- **An edit in such a row** no longer writes the node, and the change report says so. Word will show the node's value.

**The editing calls hold a bound cell to one paragraph too** (the user's "yes to all", 2026-12-29, to "Shall I stop our editing
calls adding a second paragraph to a bound cell, and report an untyped bound cell as plain text?"). CR-014 left the cell level
out as unmeasured. `is_value_control` is now a bound block or cell control, and what CR-014 does for the first it does for both:
- `insert_paragraph`, `insert_table`, `insert_xml`, `insert_markdown`, `insert_content_control` and a paragraph split are refused
  in the cell before anything changes (`binding.one_paragraph`), and so is `set_mapping` on a cell of more than one paragraph.
- A line feed in text written there makes no paragraph.
- `ContentControl.type` reads `PlainText`, and `describe()` says the same of a part read and of one not.
- An unbound cell control takes any content, as before.

**Edits that never reached the data, found while building it.** All three are in 0.2.0, and the first two in 0.1.0, each run to check. Word shows a bound cell's node when it opens the
file, so each of these was lost there:
- `cell.value = ...`, `row.values = ...` and `table.values = ...`, and `insert_text(..., location="Replace")` on the cell or its
  body, changed the text and not the node.
- **Text written into a bound cell showing its prompt** left `w:showingPlcHdr` on and the node empty, by every route. It now
  replaces the prompt, as in a block control (CR-019 section 4.2), for a bound cell control of any kind. An unbound one's flag is
  still left to its cell's writes, as CR-019 has it.
- **A replace or delete across a bound control's two paragraphs** wrote a line feed to the node, at block level too: the node was
  written after each cut and not after the whole edit (`delete_span`, `Range._replace`).

**No new control of that kind** (the user's "yes", 2026-12-29, to "make those row control changes"). This package could still make
one Word repairs, in three ways, now closed:
- **`set_mapping` and `set_mapping_by_node`** refuse a control round a row (`binding.bound_row`) or several cells
  (`binding.bound_cells`), before anything changes. A repeating section and the other containers are bound there as before.
- **The `sdt` builder** refuses `kind="PlainText"` round rows (`sdt.form_mismatch`), which Word repairs without a binding too
  (section 7.2). Round several cells it is unmeasured, and allowed.
- **`xml_mapping.delete()`** on a control round a row or several cells takes its `w:text` too, with a warning on the change report.
  docx4j takes the two together only where a bound value becomes a hyperlink (`postBindSdtPrHygiene`).

**A bound control round a whole table, and a plain-text one round a table or several cells,** were open here. Section 12 has both.

**Tests.** `tests/content/test_bound_cells.py`, 120, over the round's 30 cell and row inputs: each cell holds what Word showed, in
one paragraph; each row is unchanged. Sixteen edits are each made in a bound cell and in a bound block control, tracked and
untracked, and must come out the same. On `0.2.0`'s code 55 of the binder's 59 fail, and 47 of the 50 added with the editing calls. The last 11 are the row control's; 8 of
them fail on the code before, and 3 hold what doesn't change. An empty node differs from Word's save by decision: the control's
placeholder, by CR-019.

**The whole suite,** the editing calls included: 14,759 passed, 8 skipped, 6 xfailed, 2 failed: the known `test_office_js_subset.py`, and
`test_performance.py`'s ten-percent timing check, which passes when run on its own.

**Word round `cr049-w1`** opened this package's output for the 17 bound cells silently, and showed the value in each (section
7.2). That is Phase B's check of this part. The editing calls' output is in round `cr049-b`, which passed (section 11).

## 11. Phase A, branches and text boxes: implementation notes (2026-12-29)

**One walk.** `every_control_of(package)` (`model/customxml/bindings.py`) lists every `w:sdt` in the body, the headers and the
footers, in document order, through `traversal.walk(mce="all")`. `apply_bindings` binds what it lists. The content API's own
listing, `controls_of`, is as it was, and the walk holds it in its order (tested over `samples/`). The walk took 38 ms for
`Symbols.docx`'s 24,757 nodes.

**Entries.** A control the content API doesn't list has `address=None` and a first note saying where it stands:
- `binding.other_branch`: a branch Word doesn't read;
- `binding.in_text_box`: a text box;
- `binding.in_branch`: Word's branch of an element among a paragraph's runs, which section 4.1 didn't name.

These notes make no warning on the change report. The report names the part.

**Found while building it:**
- **In a kept block-, row- or cell-level branch, only text with a value could be written.** A check box, a date, a list or an
  empty value raised `address.read_only`, which stopped the pass, as a row or cell control did. 0.2.0 has the defect. The pass now
  writes through a body of its own (`EveryBranchBody`). The content API still refuses its own edits there.
- **`fill()` missed a text box's binding once the document had been read.** `describe()` reads an unread part's bytes, which
  list every binding, and a read part's controls, which left out text boxes and other branches. So
  `fill({"tag": "x"})` worked or answered "no binding has this XPath, tag or title" by whether the caller had looked at the body
  first. Both releases have it. The two readings now list the same bindings.

**A control that goes with what a value replaced** has no entry: one in a text box inside a bound control's old content.

**Not reached:** a control below an element no class binds, which stays a wildcard tree (CR-010 section 3.5). No corpus document
has one.

**Tests.** `tests/content/test_bound_branches.py`, 73: the round's 8 files, five kinds of control in each place, a header, a dry
run, the reverse pass unchanged, `describe()` and `fill()` read and unread. On the old code 62 fail; the other 11 hold what
doesn't change.

**The whole suite:** 14,833 passed, 8 skipped, 6 xfailed, 1 failed, the known `test_office_js_subset.py`.

**Phase B, round `cr049-b`: passed** (2026-12-29, the user's "yes"; Word 16.0.20326.20440; `out/cr049-b/build.py` at
`cbd51af`, 27 files, each run twice, and the control set). The files are the 8 of `cr049-w1` bound by this package; a check box, a
date, a list and an empty node in four of them; and three edits of a bound cell. Every one opened silently. In Word's save every
control holds the expected text, with this package's paragraph count, alignment, shading, character style and placeholder flag
(`out/cr049-b/read_results.py`). As in `cr049-w1`, Word keeps one branch of the `mc-` shapes and adds a VML copy to a DrawingML box
alone.

## 12. A bound control round a table: implementation notes (2026-12-29)

The user's "yes" to "Shall I make `apply_bindings()` cut a bound control around a whole table to one cell with a warning, close the
two remaining ways of making a control Word repairs (the `sdt` builder, and deleting a table control's mapping), and push the result
to `main` on GitHub once the tests pass?"

**The cut** (`controls.cut_bound_table`) is docx4j's `applyBoundContent` (`6a52e7820`): the control's first block stays.
- **A table:** its first row's first cell, with the table's, the row's, the cell's and the first paragraph's own properties.
- **A paragraph,** where one comes before the table: that paragraph. Word's repair of a table followed by a paragraph leaves a
  paragraph; docx4j and this package leave the table's first cell, a shape Word opens silently.

Comments, notes and pictures in what goes go with it, as in any deletion (`queue_removed`).

**Which controls:** a block control Word reads as plain text, bound by `w:dataBinding` with no type, `w:text` or `w:richText`.
- One whose table holds other controls is still a container, and its items are bound.
- So is a date, a list or a check box round a table. Those are unmeasured, and docx4j cuts them.
- A binding by `w15:dataBinding`, or to a flat OPC package, is left as before.

This amends CR-003 section 4 and CR-014, which had every control holding a table a container.

**What it says:**
- the entry has a note, `binding.cell_text_removed` where text went and `binding.cells_removed` where the rest was empty;
- the note is a warning on the change report;
- where text went, one WARNING is logged for the pass, on `docx4j_py.model.customxml.bindings`.

**A table of one cell is a value's place** (`is_bound_cell_control`), since Word opens one silently and refreshes it. It is what the
pass now writes, and an edit in it would otherwise have been lost when Word opened the file. So the rules for a bound cell hold for
it: one paragraph, every write reaching the node, text over its prompt, `update_from_content_controls`, `PlainText` as its type.

**A bound table of more cells, edited or read back,** never puts its text in the data. The entry is skipped as `bound_cells`, where
it was `container` or `rich_text`, and an edit in it warns that Word will discard it. `cell.value = ...` in a bound row or table
warns too now; it was silent.

**No new plain-text control round several cells:**
- the `sdt` builder refuses `kind="PlainText"` round a table of more than one cell, or round several cells, and so does
  `body.insert_content_control("PlainText")` over a table, nothing being changed;
- `xml_mapping.delete()` takes the `w:text` off a control round a table of more than one cell, with the warning section 10 describes.

**Not done:** `control.insert_paragraph` and text at a bound table's end still add to a control the next `apply_bindings` will cut.

**Tests.** `tests/content/test_bound_tables.py`, 36, over round `cr049-w2`'s files (`tests/fixtures/binding-cr049-w2/`): 27 fail on
the code before. `test_value_controls.py`'s table test now expects the cut.

**The whole suite:** 14,880 passed, 8 skipped, 6 xfailed, 1 failed, the known `test_office_js_subset.py`.

**The Word check, round `cr049-c`: passed** (2026-12-29, the user's "yes"; Word 16.0.20326.20440; `out/cr049-c/build.py` at
`b1bdbbb`, 11 files, each run twice, and the control set). The files are round `cr049-w2`'s bound tables cut by this package; the
same with an empty node, with a paragraph first and with no type; an edit in the cell left; and a table control whose mapping was
deleted, all four cells there. Every one opened silently and shows the expected text (`out/cr049-c/read_results.py`). In Word's save:
- the control is inside the cell, as for docx4j's shape (section 7.1);
- the cell's shading, width and alignment and the row's height are as written here;
- the table's grid, two columns as the original's, is one column of the same total width, and a merged cell's `w:gridSpan` is gone.

## 13. More than one value, by repair mode (2026-12-30)

**Decided by the user, 2026-12-30.** First: "Word's behaviour when a bound control wraps more than one value is arguably a defect, since
it would be better to ignore or drop the binding rather than deleting content. Even so, it is not clear what to do for extraction.
repair mode Word is obvious; repair mode all: for A table of several cells show the stored text of every cell." Then "yes" to
"Shall I build this in docx4j-python as local commits: extraction by repair mode as above, `all` dropping the binding on save, and
`apply_bindings()` leaving rows, several cells and larger tables alone except under `word`?" So, for a bound control round a row,
several cells or a table of several:

| `LoadOptions(repair=...)` | What is read | `apply_bindings()` | A save |
|---|---|---|---|
| `refuse`, the default | every cell's stored text | leaves it alone, with a warning | writes the control as it is |
| `word` | the value alone | fills in the one cell | writes one cell holding the value |
| `all` | every cell's stored text | has nothing to bind | writes every cell, and no binding |

This amends section 12, whose cut is `word`'s alone now, and CR-014 section 14.6, which read a table's value in every mode.
`sdt.binding_differs` is raised in all three, where the text and the value differ. The result's `repaired` is `none`, `word` or `own`.

**The repair is made once, at the load** (`model/customxml/repairs.py`, called by `load_package`), so extraction, the content API, the
binding passes and a save have one document. A default load does no more than before. The other two look for such a control in the
main part, the headers and the footers without the model, and read a part into it only where there is one; any other part is still
saved byte for byte. Each repair is a **`BoundControlRepaired`** (`binding.repaired`) on `package.warnings`, and one WARNING is logged.

**`word`** follows what rounds `cr049-w0` and `cr049-w2` show:
- One cell stays, the first, in its own look, its row's and its table's. A row counts the columns it lost in `w:gridAfter`, as
  Word writes it. A table followed by a paragraph gives a paragraph.
- **Every cell stays where their text together is the value already** (`same-tbl`, `same-tr-pair`, `same-tr-rows`, `same-tc-cells`,
  `d4j-tr-pair`), or where the value is empty and the placeholder shows (`tr-empty-plc`). Word compares the whole text, not the first
  cell's: `tbl-first-one` has the value in its first cell and is cut.
- **A row's control goes to the cell.** Word leaves it round the row, and that file it repairs again the next time
  (`d4j-tr-pair`). Round a cell Word opens it silently.
- **An empty value** leaves an empty cell, where Word writes five spaces, unless the control names a placeholder, which is shown.
- A control whose node is missing at the load is left as it is; `apply_bindings()` cuts it if the node is there by then.
- A date, a list or a check box round rows or cells is left alone: nobody has measured one.
- A control bound to a document property, the title say, is cut like any other, though `apply_bindings()` writes only custom XML.

**`all`** is this package's own repair. The binding goes, and with it a type that is one value (`w:text`, a date, a list, a check box),
since Word repairs a plain-text control round several cells bound or not (`unbound-tbl`, `unbound-cells`) and opens a rich-text one
silently (`unbound-tbl-rich`). The title, the tag and the content stay.

**The specification.** REQ-207 has `all` follow every repair of Word's that `word` does. Here it follows its own instead, because
Word's deletes content. The portfolio is to draft that.

**OpenDoPE's `od:RptPosCon`** is left alone in every mode. Its `w:dataBinding` is a condition on a repeated item's position
(`position()=last()`), not a value, and it stands round rows and cells by design. As first built (`1586b05`), `word` failed the load of a
document with one round a row, cells or a table, and `all` dropped its binding; the portfolio asked, and it was put right the same day.
No other XPath that can't be evaluated fails the load either. Extraction reads such a control as stored, with no warning.

**Found, and put right in section 14:** `apply_bindings` and `update_from_content_controls` raised `BindingError` on any document with an
`od:RptPosCon`, or with any XPath that can't be evaluated, so nothing in it was bound. 0.2.0 does so too.

**Found, and left:** filling a control in a line, or one round a paragraph, takes out the markers beside its text: a bookmark or a comment
range that is in the paragraph with the old text goes, and where only one half is inside, the other is left alone in the document. 0.2.0
does so too. What Word does with one is not measured. A marker beside the paragraph, the cell, the row or the table stays, and none
stops the pass or the load, in any repair mode (168 cases run, 2026-12-30, after docx4j's bind was found to fail on one).

**Unchanged:** several paragraphs in one block or cell are still read as the value, and cut to one by `apply_bindings`, in every mode;
so is a table of one cell with a paragraph beside it.

**Tests.** `tests/content/test_bound_repairs.py` holds each mode to `word.tsv`, over the 21 shapes Word repairs, saves each and reads it
back; and checks that no other shape of the two rounds is read or changed at the load. `test_bound_tables.py` and
`tests/text/test_bound_controls.py` are changed to the new rule. Every one of the 21 reads in `word` mode as Word's own save does, but for
`tr-empty`'s five spaces.

165 tests in the new file; 7 of the changed tests in each of the other two fail on the code before.

**The whole suite:** 15,155 passed, 8 skipped, 6 xfailed, 1 failed, the known `test_office_js_subset.py`.

**The Word check, round `cr049-d`: passed** (2026-12-30, asked for by the user in the portfolio's session; Word 16.0.20326.20440;
`out/cr049-d/build.py`, 55 files, each run twice and alike, and the control set). The 40 files `word` and `all` saved, with one in a
header and a date's, all opened silently, their text as expected (`out/cr014-nc/read_results.py`). In Word's own save of them:
- **`all`:** the control that is no longer bound goes from round several cells, and one round two rows gets a table of its own. The text stays.
- **`word`:** a table's control goes inside the cell, as in round `cr049-c`, and the empty value shows five spaces.

**Five shapes nobody had run,** all repaired by Word:
- **A table of one cell with a paragraph beside it:** Word keeps the **last** block with the value, a paragraph after the table, the
  table after a paragraph. This package kept the first (section 12) until section 14.
- **A `w:text` control bound by `w15:dataBinding`** round a row, two cells or a table of four: as for `w:dataBinding`, the value alone in
  one cell. This package read it as stored in every mode until section 14.

### 13.1 A control round other controls: round `cr014-nc` (2026-12-30)

**Run on the user's word** ("do the check box and control holding other bound controls rounds"). 24 files made by
`out/cr014-nc/build.py`, each run twice and alike, Word 16.0.20326.20440; read by `out/cr014-nc/read_results.py`. The outer control's
node holds OUTERNEW, the inner one's INNERNEW.

| The outer control | Word | What is left |
|---|---|---|
| bound by `w:dataBinding` round runs, a paragraph, two paragraphs, a cell, a row or a table, of one cell too; untyped, `w:text` or `w:richText`; the inner control bound or not | repairs the file | the outer value; the inner controls and the text beside them are gone |
| the same, round nothing but another control (`block-none`, `block-text`) | repairs the file | the inner control and its value; the outer one is gone |
| the same, the text being the value already (`same-para`) | repairs the file | everything |
| bound to the parent element of the inner ones' nodes (`parent-para`) | repairs the file | everything, the inner control filled |
| not bound, `w:text` | repairs the file | everything, the inner control filled |
| not bound, no type | opens it silently | everything, the inner control filled |
| bound by `w15:dataBinding` to plain text, round a paragraph (`w15-alone`, `w15-para`) | opens it silently | the outer value; an inner control is gone |

**Here,** `apply_bindings` leaves the outer control alone and fills the inner ones, which loses nothing. The text model shows the outer
value alone for one in a paragraph or a cell, so the two disagree, and shows the contents for one round a row or a table of several. A
control bound by `w15:dataBinding` to plain text reads as stored, where Word shows its value. This package also still makes the
nested shape: `set_mapping` on a control holding another, and `insert_content_control` inside a bound one.

**Decided 2026-12-30** by the portfolio's settled policy (`../docx4j-portfolio/docs/bound_controls_round_more_than_one_value.md`, P3 and
rule 8): the contents are read, flagged, and both of those calls refused. Built, section 15.

### 13.2 A check box's value: round `cr014-cb` (2026-12-30)

18 files (`out/cr014-cb/build.py`), each a value over one unticked and one ticked box, all opened silently. **Word ticks for exactly
`true` or `1`.** It unticks for `false`, `0`, `on`, `On`, `off`, `yes`, `no`, `True`, `TRUE`, ` true `, `2`, `-1`, `maybe` and an empty
value. **`true` with nothing but line feeds beside it,** before, after or both, leaves each box as it was stored (round `cr049-d`, ten files
more). `1`, `false` and `maybe` with line feeds, a line feed alone, `true` with spaces and line feeds, with a tab, or with a space after it
all untick.

The text model read a check box so already, but for the line feed. `apply_bindings` ticked for `on` and `yes`, and for `true` in any
case or between spaces, which Word then unticks. Both follow Word since section 14.

## 14. Five fixes after round `cr049-d`: implementation notes (2026-12-30)

**The user's:** "yes, make the five fixes and push once tests pass", 2026-12-30.

1. **A check box is ticked as Word ticks it** (section 13.2): `kinds.checked_by`, read by `apply_bindings` and the text model. For
   `true` with only line feeds beside it the box is left as stored, the entry skipped (`checkbox_line_feeds`), and the text model reads
   what is stored. The entry's `value` is the node's text untrimmed. **`fill()` writes a Python bool as `true` or `false`**, in a
   repeat's entries too (`kinds.value_text`); it wrote `True`, which this package ticked for and Word doesn't.
2. **A table of one cell with a paragraph beside it is treated as a table of several** (section 13's table): stored text by default,
   with `sdt.binding_differs`, and skipped by both passes (`bound_cells`); `all` drops the binding. Under `word` the **last** block stays,
   as Word keeps it. That is the rule for a larger table too, so a paragraph before one now gives a table of one cell, where it gave a
   paragraph; Word was run with a larger table before a paragraph only (`tbl-para`), which both rules give alike.
3. **`repair="word"` repairs a `w:text` control bound by `w15:dataBinding`** round a row, several cells or a larger table
   (`controls.shows_one_value`). `all` leaves one alone, its part not read: taking that link off is the portfolio's rule 5a, the user's to confirm.
   The editing rules of a value control (`is_value_control`) are still `w:dataBinding`'s alone, what Word holds the other to being
   unmeasured. `apply_bindings` now fills such a control round a table of one cell, which it skipped as a container; the text model
   read the value there already.
4. **One binding that can't be evaluated no longer stops the rest.** Both passes skip it with the reason (`bad_xpath`), and `fill()`
   too. An `od:RptPosCon` is skipped as `position_condition`, with no warning, since it is what its author meant; it is never a value,
   whatever its XPath selects, to the passes, the repairs and the text model alike (`wml.sdt.is_position_condition`).
5. **`text_of()` reads a content control round a table, a row or a cell**, each paragraph a line, and so do `str(table)` and a
   deleted table's change report. It gave nothing for one, with nothing said. A control round paragraphs alone is still one line, its
   paragraphs run together, as core-ts's `textOf` has it: left, and to be raised with core-ts if it is ever changed.

**Tests:** the five measured inputs are `tests/fixtures/binding-cr049-d/`. 197 of the new and changed tests fail on the code before.
The 26 check box values Word was run on (CR LF apart, a line feed once parsed) are a table in `tests/text/test_bound_controls.py`, each read, bound and read again. docx4j's
`RptPosCon-issue690.docx` and `nested-condition-rptposcon.docx` were run by hand, in every mode: all their values are filled in, and every
condition stays. They aren't copied here, the first naming its author.

**The whole suite:** 15,411 passed, 8 skipped, 6 xfailed, 1 failed, the known `test_office_js_subset.py`. Regeneration is byte identical.

**No new Word round.** The 55 files of `cr049-d` are byte for byte what they were. `word` now also saves two kinds of shape that round
only measured as inputs (2 and 3); what it writes for them is one paragraph or one cell with the control round it, the forms Word
opened silently there, but a file with a `w15:dataBinding` in that form hasn't been opened in Word.

## 15. The settled policy: implementation notes (2026-12-30)

**The policy** is `../docx4j-portfolio/docs/bound_controls_round_more_than_one_value.md`, settled by the user in the portfolio's session
on 2026-12-30 ("decisions as recommended"), for docx4j, docx4j-core-ts and this package. Its rows for this package were built on
the user's "yes" the same day, with one exception (15.2). Section 13.1's open questions are answered by it.

### 15.1 What a linked control stands round

`model/customxml/places.py`, after docx4j's `LinkedPlace`: `value_link` says whether a control is linked to a value, and by which
binding; `shape_of` says what it is round that is more than one value's place: a **row**, several **cells**, a **table** (of several cells,
or with anything beside it), a cell that holds a table (**nested_table**), or other content **controls**. None is one paragraph, several,
one cell or a table of one cell. Everything below reads these two.

1. **Filling.** `apply_bindings` leaves each of those alone, with a reason, the change report's warning and one log line, and fills what is
   linked inside. The codes are `bound_row`, `bound_cells` (a table's too), `bound_nested_table` and `bound_controls`, where the last two were
   `container` or were filled. `update_from_content_controls` skips the same. A repeating section and the other container kinds stay
   `container`. **One paragraph is left in every other control**, a list's, a date's, a check box's and a `w15:dataBinding`'s to plain
   text too, with the note `binding.blocks_removed` (core-ts's round `core-ts-bound-kinds`).
2. **Reading.** A control round any of those is read as stored, flagged `sdt.binding_differs` where its value differs, and the controls
   inside by their own values. A `w15:dataBinding` whose node holds plain text gives that text, as Word shows it (`w15-alone`), and an
   empty node nothing.
3. **`repair="word"`** gives the outer value alone for all of them. The outer control goes where it holds nothing but other controls
   (`block-none`), but for an untyped `w15:dataBinding`'s, which Word keeps (15.7). **Where Word keeps everything** (the text is the value already, an empty
   value under a prompt, or the binding is to the element holding the inner ones' nodes), the control is cut to one place only if nothing
   but empty paragraphs goes, and otherwise left, binding and all: `same-tr-pair`, `same-tr-rows` and `same-tc-cells` are cut,
   `tr-empty-plc`, with labels in it, isn't.
4. **`repair="all"`** drops the outer binding and its type for each, by `w15:dataBinding` too (one with no type since 15.7).
5. **Several paragraphs** become one holding the value, in both modes, recorded as `repaired: word`. A cell of
   two whose text is the value already is left, since Word opens it silently (`same-tc-two`).
6. **When.** `repair_bound_controls` runs at the load, before each `apply_bindings()`, and before each save's check. Before a fill or a save
   it goes by the data the package holds then. A part never read is looked at as XML first (`_may_hold_one`), so that one with nothing to
   repair is still saved byte for byte. A body is looked at until a look repairs nothing, since an inner repair changes what the outer
   control is round; one left because Word keeps it stays left until its own value changes, since filling the inner ones changes its
   text. A dry run's repairs are the trial's. Each record goes on `package.warnings` once, with two new fields, `shape` and `breaks_signature`;
   the message says so where the package is signed. A binding `all` drops as the data is bound is in the result as `binding_dropped`.
7. **No call makes one.** `set_mapping` refuses a control that holds another (`binding.nested_control`), and one of a list, a date or a
   check box holding two paragraphs, which only a text control's was refused for. A new content control inside a linked one is refused on
   every route: `insert_content_control` on a range, a point or a paragraph, `insert_xml` and `insert_ooxml`. A repeating section takes
   one as before, and so does a control whose node holds a whole document. As first built, `set_mapping` took an untyped
   `w15:dataBinding` whatever its node held; it goes by the node since, as the inserts do and as core-ts's does (the portfolio's note of the
   same day): to plain text, Word drops the inner control without a prompt (`w15-para`).

### 15.2 The exception, the user's

**A linked control whose only inner controls state OpenDoPE's structure** (`od:condition` and the rest, with nothing linked in them) is left
alone when filled, and by both repairs, where the policy's P3 fills it. This package decides no condition, so a fill would delete one
nobody has decided; docx4j, whose OpenDoPE processing leaves such controls behind, fills it. core-ts takes the same exception (its
`00020fc`). It is still **read** by its value (WD REQ-509), so for this one shape the text before a fill isn't the text after it.

### 15.3 A linked document was written over, both ways: fixed

**0.2.0 has this.** Where a control's `w15:dataBinding` selects a node that holds a whole document, Word's own rich-text binding,
`apply_bindings()` wrote the document's raw XML as the control's text, and `update_from_content_controls()` wrote the control's plain text over
the document in the data. `sm2-w15-rich-binding.docx`, which Word made, shows both. Each now skips it (`rich_text`), and so does a control
whose OpenDoPE tag says its value is XHTML or a Word document, which was filled with the markup.

### 15.4 Left as they are

- **A `w:richText` control at run level,** or bound by `w15:dataBinding`, is read by its value and not filled (CR-014 section 13.3, O6). docx4j
  and core-ts skip it too. Under `repair="word"` one round other controls is given the value, as Word gives it (`run-rich`).
- **A cell control's prompt** is text to the text model under `placeholders=False` too, where a paragraph's or a run's isn't. docx4j is the same.
- **Bookmarks and comment ranges** in the paragraph a fill writes still go (308bcca's finding). Word drops one on part of the text too, but keeps a bookmark
  round all of it, or with one end outside the control, moving its ends out of the paragraph (15.6).
- **A file saved with a control left because Word keeps it,** its inner values changed by the fill, is a new file to Word, which goes by the
  text in it: the text is no longer the value, and its repair would cut it. The same holds of any control this package leaves alone.
- **What Word joins to a `w15:dataBinding`'s value**, the next paragraph or the next row's first cell (`block-two-w15`, `w15r-row`): this package doesn't.

### 15.5 Tests

`tests/content/test_linked_places.py`, over the 24 inputs of `cr014-nc` and the 21 of `core-ts-bound-kinds`, now
`tests/fixtures/binding-cr014-nc/` and `binding-kinds/` with the text of Word's saves. In `word` mode every file reads, and is saved, as
Word's own save reads, but for the two of 15.4. **The policy's rule 6 is a test**: for all 101 measured files and each mode, the text
before a fill is the text after it. Section 13's and 14's tests are changed where the policy changes them.

5,600 generated documents of controls, tables and links, three deep, were run by hand in each mode: none raised, the text before a fill was the text
after it (15.2's and 15.4's apart), and a file saved after a repair needed no other. Three defects of the first draft were found so.

250 of the new and changed tests fail on the code before. **The whole suite:** 15,887 passed, 8 skipped, 6 xfailed, 1 failed, the known
`test_office_js_subset.py`. Regeneration is byte identical.

### 15.6 The Word check, round `cr049-e`: passed

Approved by the user and run 2026-12-30 (Word 365, through the bridge, each file twice, both runs alike, the control set as before).
`out/cr049-e/build.py`, 70 files. **All 51 of this package's own saves opened silently, and Word's save of each reads as
`out/cr049-e/expected.tsv` says**, in both runs: what `word`, `all` and a fill save for the shapes above, `all`'s among them, where a control no
longer bound holds bound ones, round a cell, a row or a table.

**The 19 shapes nobody had run,** unrepaired:

| What is round what | Word opens the file | What is left |
|---|---|---|
| a date, a list or a check box round a row; a date round a table; a date or a list round another control | after a repair | one place holding the value as displayed (`29 December 2026`, the item's text, a ticked box); the rest is deleted |
| a row whose first cell holds the value, a picture beside it (`same-picture`); one whose first cell shows the prompt over an empty value, a label beside it (`same-label`) | after a repair | everything, picture and label included: 15.1 item 3's condition is right |
| an untyped `w15:dataBinding` to plain text, round a row, several cells or a table | **silently** | the value alone; **the rest is deleted, and what follows is joined to it**, the next row's first cell (`NEWVALUELASTA`) or the next paragraph (`NEWVALUEAfter.`) |
| the same, round a cell holding a table (`w15r-nested`), or round another control only (`w15r-block`) | **silently** | the outer value; the nested table or the inner control is gone |
| the same, over an empty node (`w15r-empty`, `w15r-empty-plc`) | silently | five spaces under the placeholder flag, the old text and the old prompt gone |
| a bookmark round all of a plain-text control's text (`mark-inside`) | after a repair | the bookmark, its start now before the control and its end after the control's paragraph |
| a bookmark on part of the text (`mark-round`), a comment on part of it (`mark-comment`) | after a repair | neither: the comment goes too |
| a bookmark that starts in the control and ends after it (`mark-out`) | silently | the bookmark, its start now before the control |

### 15.7 What the round showed was still wrong here: built 2026-12-30

The user, the same day: "yes, keep the check and build the repair changes" (the check is 15.1 item 7's, `e66d53b`). `model/customxml/repairs.py`:

1. **`repair="all"` takes an untyped `w15:dataBinding` off too**, round a row, several cells, a table, a cell holding a table or another control, where its node holds plain text. It was left as
   Word's own rich-text binding, but it is that only where the node holds a document, and Word deleted the rest without a prompt. Such a control no longer follows the data. One round a single paragraph
   or cell keeps its link, and so does one whose node holds a document. **One whose node isn't there is left**, since nothing says what it would hold.
2. **`repair="word"` gives `w15r-block` the outer value**, the outer control kept, as Word does. A `w:dataBinding`'s outer control is still taken away (`block-none`).
3. **`repair="word"` acts on the other shapes of 15.6's table**: an untyped `w15:dataBinding`, a date, a list and a check box round any of them are given the value as it is displayed, in one place. A date round several cells or a nested
   table, a list or a check box round a table, and any of them round another control and nothing else weren't in the round; they follow `w:text`, as every shape that was in it does. Word joins what follows to an untyped
   `w15:dataBinding`'s value, which is damage, and isn't followed: `w15r-row`, `w15r-cells` and `w15r-tbl` read here as Word's repair of the same shape by `w:dataBinding` does.
4. **Two paragraphs by `w15:dataBinding`** become one holding the value, in both modes, as by `w:dataBinding` (`block-two-w15`, `block-same-w15`). One whose OpenDoPE tag says it holds XHTML or a Word document isn't cut.
5. **The default** is as it was: each is read as stored, flagged, and saved as it was found.

`_may_hold_one` asks what an untyped `w15:dataBinding` selects before the part is read, so that a file with a linked document, several paragraphs or tables of it, is still saved byte for byte.
The messages say "as Word does", since Word cuts some of these with no repair.

**Tests:** the 19 inputs are `tests/fixtures/binding-cr049-e/`. In `word` mode each reads and is saved as Word's own save reads, but for the joined text and the spaces Word writes over an empty node. 27 of the new
and changed tests fail on the code before. 2,800 generated documents in each mode: none raised, and the text before a fill was the text after it. The whole suite:
15,980 passed, 8 skipped, 6 xfailed, 1 failed, the known `test_office_js_subset.py`.

**Word-checked 2026-12-30: round `cr049-f`, passed** (on the user's "yes"; Word 16.0.20326.20440, through the bridge; `out/cr049-f/`, 22 files, each run twice and alike, and the control set). Only what was new to Word was run.
What `cr049-e` had opened silently in the same shape wasn't run again.

- **Our saves, 10, all opened silently with the text saved.** `word` mode's date, list, check box and untyped `w15:dataBinding` round a row, cut to one cell, and round a table of one cell; `all` mode's `w15r-block` and `same-label`. In its
  own save Word puts the control round a table of one cell inside the cell, and brings `w15r-block`'s inner control up to date.
- **Twelve unrepaired inputs**: a date, a list and a check box round the places point 3 had follow `w:text` unmeasured. **Word repaired all 12, as it does the `w:text` ones**: the value as displayed, in one place, and round another control and
  nothing else, the inner control with its own value. `repair="word"` reads each as Word's save does, so nothing changed here. They are `tests/fixtures/binding-cr049-f/`, held by `test_linked_places.py`.

**Seen and left:** a control bound by `w:dataBinding` whose tag says it holds XHTML has its paragraphs cut to one with the raw markup in it, by `all` as by `word`. Word does so. `all` might rather keep them.
