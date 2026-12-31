# CR-052: The original view reads the formatting Reject All leaves, joined text takes the style it joins, list labels are on by default, and struck text is marked (WD 0.111 and 0.112; docx4j `0a0b8e703`)

**Status:** Proposed 2026-12-29, on the user's "yes" to "Shall I write that CR, covering the three fixes and the decided
text-model changes". **Q1 to Q4 decided 2026-12-29 as recommended** (the user: "I agree with your recommendations on all
four CR-052 questions; build CR-052 Phase A"). **Phases A (section 10) and B (section 11) done 2026-12-29; C (section 12)
done 2027-01-01.** Phase D is proposed, and waits for docx4j's 17.3.10 tag. It changes no behaviour, so 0.3.0 need
not wait for it (recommended 2027-01-01; Q3 had put it in 0.3.0).

**Depends on:**
- **docx4j `0a0b8e703`** (`origin/VERSION_17_3_10`, 2026-12-29; its CR-046 section 12), the reference for all three phases:
  `ResolvedView.paragraphPropertiesOf` and `runPropertiesOf`, `Props.restoredPPr` and `restoredMark`,
  `Extractor.isFontBullet`, `TextOptions.Struck`, `TextRun.isStruck`, `PlainText.struck`, `WmlToMarkdown`'s `InlineSink`;
  `OriginalFormattingTest`, `ListLabelsAndStruckTest`, `ViewAgreementTest` and the recut goldens.
- **The WD** (`../docx4j-portfolio/docs/text_extraction_specification_wd.md`):
  - 0.111, committed at portfolio `f55bde0`: REQ-510, REQ-712, REQ-703. The user approved its wording on 2026-12-29.
  - 0.112, committed at portfolio `f090573` on the user's approval, 2026-12-29: REQ-408 (new), REQ-510's rule for the
    original view, REQ-710 beside REQ-712. Phase A was built to its draft, whose wording for REQ-408 and REQ-510 it keeps.
- **This repository:** CR-010's `model/revisions/props.py`, CR-011's `model/text/`. CR-029 is related, not required (Q4).

## 0. Summary

**Phase A: three faults, in 0.2.0 and today** (0.1.0 has no text model).
1. The `original` view reads a paragraph's current list, style and indent, where Reject All puts back what `w:pPrChange`
   recorded.
2. It reads a run's current formatting, where Reject All puts back what `w:rPrChange` recorded. Text hidden with tracking on
   is **missing** from it.
3. In the `accepted` view, **the default**, and the `original` one, text whose paragraph mark is gone keeps its old
   paragraph style, where it takes that of the paragraph it joins. A style that hides then drops or shows the wrong text.

**Phase B:** list labels are in the text by default, and a bullet that is one only in its font is `•`.

**Phase C:** struck text is between `~~` in plain text, and Markdown's `~~` follows the same rules.

**Phase D:** the conformance suite re-pinned, and the records.

No phase changes a saved file, so none needs a Word check.

## 1. What this package does today (measured 2026-12-29 at `e28fb69`)

The probes are in `out/wd-0111/`. Each compares a view with the same document after `accept_all` or `reject_all`.

### 1.1 The original view

**Paragraphs** (`original_view_labels.py`): of seven, the six from the first `w:pPrChange` on differ.

| Paragraph | Original view | After Reject All |
|---|---|---|
| numbering added | `3.` | none |
| numbering removed | none | `3.` |
| level 0 changed to 1 | `a.` | `4.` |
| list item made Heading 1 | Heading 1, no label | `5.` |
| indent changed | `4.` | `6.` |
| the next item, unchanged | `5.` | `7.` |

**Runs** (`original_view_runs.py`): of 16 cases, 10 differ.
- Hidden, in plain text and Markdown: a word hidden with tracking on is missing (`x  y` for `x word y`), and a word unhidden
  is shown.
- Strike, bold, italic and code, in Markdown: each is read as it stands now.
- Caps, superscript and subscript agree only because nothing writes them yet (CR-029).

**The content API's `get_text(view="original")`** (`get_text_original.py`) has the hidden-text fault too, for a run's
`w:rPrChange` and for a paragraph moved into a style that hides.

### 1.2 Joined text

`joined_paragraphs.py`: a paragraph whose mark is gone, over a style that strikes, hides or bolds, on either side. Of 12
cases, the four with the hiding style differ, in both views:

| Case | View | Resolved |
|---|---|---|
| text in a hiding style joins a Normal paragraph | its text missing | shown |
| Normal text joins a paragraph in a hiding style | shown | hidden |

The strike cases agree only because a paragraph style's strike isn't read at all yet.

### 1.3 Why no test showed it

`tests/text/test_agreement.py` holds the views to the resolved copy (REQ-406), but in plain text and with labels off.
The same comparison over its 165 files (`agreement_labels.py`), two scopes each:

| The original view | Files that differ |
|---|---|
| plain text, labels off (what the test compares) | 0 |
| plain text, labels on | 65 |
| Markdown, labels off or on | 78 |

The `accepted` view differs in none of them. No fixture has a joined paragraph in a style that hides.

### 1.4 Labels and struck text (`today.py`)

- `list_labels` is off by default, so plain text has no numbers, and Markdown's numbered headings have none. Turned on, a
  Symbol bullet is written as U+F0B7, which nothing outside the font draws.
- A struck `1.316` beside `1.335` reads `1.3161.335` in plain text.
- Markdown marks run by run: `a~~ one ~~~~**two**~~`, which [GFM] doesn't read as struck, and `a~~  ~~b` for white space.
  Text struck by `w:dstrike`, by a paragraph style, or in a code span isn't marked.

### 1.5 The released version

The first three probes give the same answers on 0.2.0's code (`v0.2.0`, run from a `git archive`).

## 2. What docx4j did

The same faults, found when labels went on by default: its agreement test then showed 134 differences. It fixed them with
the two changes of 0.111, in one commit. Its inspector's part (`text.formatting_join` under plain text) has no
counterpart, since the inspector isn't ported.

## 3. Phase A: the views read the right formatting

### 3.1 The original view (REQ-408; REQ-510's last sentence)

- **`props.py` gives the restored properties without putting them in place.** `restore_p_pr` and `restore_mark_properties`
  each split into a function that returns new properties and the caller that sets them, as docx4j's `restoredPPr` and
  `restoredMark` do. So the view applies the same two list rules (CR-010, check 25) as the resolver, from the same code.
- **A read must change nothing.** `restore_p_pr` hands the mark's own `w:rPr` and the `w:sectPr` to the new properties and
  sets their parent. The view's copy must not touch the document's objects or their parent pointers. A test holds it: the
  part is not marked changed, and every parent pointer is as before.
- **`ResolvedView.paragraph_properties_of`** answers with the recorded properties for a paragraph with a `w:pPrChange`, or
  whose mark has a `w:rPrChange`, once per paragraph. Everything that reads `_p_pr_of` follows: style, heading level,
  indent, numbering, the count, whether the mark is hidden.
- **`ResolvedView.run_properties_of`** answers with a run's recorded formatting, and every place `_run` reads `r.r_pr` asks
  it, the run's character style included.
- **A piece read with no package** (`extract(element, view="original")`, as for a table in no document) has no plan. It reads the
  recorded properties too.

### 3.2 Joined text (REQ-408's second half)

A run takes its paragraph style's formatting from the block's style, which is already the last joined paragraph's, not from
its own `w:p`. This is for both views.

### 3.3 The content API

`get_text(view="original")` takes 3.1's rule for hidden text (Q1). `text`, `search` and every Office JS reader stay as they
are: they read the document as it stands, and what Word's API gives for a joined paragraph in a hiding style is unmeasured.

### 3.4 Evidence that this is enough

`out/wd-0111/prototype.py` applies 3.1 and 3.2 from outside the package. Under it all three probes agree, and of the 165
files plain text agrees in every one, labels on or off, and Markdown in all but one. That one is `cr043-tracked.docx`'s
table C23: Reject All merges the grid columns no cell needs, as Word does (CR-010), so the two tables have a different
number of Markdown columns and the same text. The test names it.

## 4. Phase B: list labels by default (REQ-510)

- **`list_labels` is true by default**, in plain text and before a numbered heading in Markdown (`## 4.2 Payment`).
  `list_labels: false` gives today's text.
- **A font bullet is U+2022.** docx4j's `isFontBullet`: a private-use character; any character in Symbol, Webdings or
  Wingdings (1 to 3); the letter `o` in Courier New; a picture bullet. A bullet that is ordinary text (`–`, `☐`) is kept,
  as the user decided. Under `symbols: unicode` the mapped character is used where there is one.
- **A level with no text and no picture has no label**, and no suffix either.
- **`TextBlock.text` never holds the label**, which stays in `list_label`. What finds, replaces or addresses text is
  unaffected.
- **The `markup` view** has the label outside every mark, as today.
- **Its count was to change** (REQ-510, since WD 0.64): a numbered paragraph whose mark is tracked as deleted would not advance
  the count. **Replaced 2026-12-29** by two counts, after docx4j compared Word's printed labels (section 11.2).
- **`to_markdown`** follows, with a parameter to turn labels off (Q2).

## 5. Phase C: struck text (REQ-712, REQ-703)

- **`TextRun.struck`**: the effective `w:strike` or `w:dstrike`, whichever layer sets it, a paragraph style's included.
  `strike` stays what the run adds to its style.
- **Plain text** writes `~~` round struck text, in every view:
  - neighbouring struck runs share one pair, and a pair never crosses a line;
  - white space at either end stands outside it, and white space alone has none;
  - a pair stands inside a revision's marks and never holds a label, an equation or text this package adds.
- **The option `struck`**: `mark`, the default, or `asis`. `profile: word-text` sets `asis`.
- **Markdown** writes one `~~` pair by the same rules, a code span inside it too.
- **`w:dstrike`** comes with this, which is all of CR-029's Phase D (Q4).
- *Built:* section 12.
- **With CR-029's Phase C**, where superscript or subscript is the whole of a struck text its tag goes outside
  (`C<sub>~~x~~</sub>`), and otherwise inside the one pair (`~~C<sub>x</sub>~~`; REQ-710, 0.112). Whichever is built second
  brings that rule.

## 6. Tests and phases

- **A:**
  - `test_agreement.py` also compares with labels on and in Markdown, C23 named;
  - the probes' cases as tests, with a mark's own `w:rPrChange` and a `w:rPrChange` that recorded a character style;
  - docx4j's `OriginalFormattingTest`; a read that changes nothing; `get_text`.
- **B and C:** docx4j's `ListLabelsAndStruckTest` over its `text-labels-and-struck.docx`; each kind of bullet; the cases of
  section 1.4; the Markdown read back with a [GFM] parser, as docx4j's was with cmark-gfm.
- **D:** the suite's copy re-pinned. docx4j's goldens moved in the plain text of both probes, one `dpp/` file and the
  broken-part rows; no Markdown golden moved.

Each new test is run against the old code first, to show that it fails there.

| Phase | What | Depends on |
|---|---|---|
| A | the original view and joined text (section 3), done | nothing here |
| B | list labels by default (section 4), done | A, or the original view's labels are wrong by default |
| C | struck text (section 5), done | A |
| D | the suite re-pinned, the readme, the changelog, the records | B, C, and docx4j's 17.3.10 tag |

A's oracle is this package's own Reject All, which is held to Word's.

## 7. Questions (decided 2026-12-29, each as recommended)

- **Q1. Should `get_text(view="original")` take the same fix?** Recommended: yes, in Phase A. It is this package's own
  addition, not Office JS's, and it leaves out text that Reject All brings back.
- **Q2. Should `to_markdown` have the numbers in numbered headings by default?** docx4j's does. The catch is a round trip:
  Markdown exported with `## 4.2 Payment` and imported again gives a heading that is numbered by its style and holds "4.2" as
  text. Recommended: yes, as docx4j, with a `list_labels=False` parameter for a caller that will import it again, said in
  its documentation.
- **Q3. Which release?** Recommended: all of it in 0.3.0. Phases B and C change the default text, which the changelog says at
  the top, with the two settings that give 0.2.0's text back.
- **Q4. May Phase C take over CR-029's Phase D?** It is the same line of code. Recommended: yes, with CR-029's Phases A to C
  left as they are.

## 8. Risks

- **The default text changes** for every caller of `extract`, `plain_text` and `to_markdown`, an MCP server over this package
  (CR-006) among them.
- **Comparing two extractions line by line** shows more changes once labels are in, since one inserted clause renumbers the
  rest. The documentation says to compare `TextBlock.text`, or set `list_labels: false`.
- **A `~~` in the document itself** can't be told from a mark in plain text. The block model says which runs are struck.

## 9. Sources

- docx4j `0a0b8e703`; its CR-046 section 12; the docx4j-ce session's note of 2026-12-29.
- The WD, 0.111 (portfolio `f55bde0`) and 0.112 (`f090573`), read 2026-12-29; the portfolio session's notes of the same day.
- `out/wd-0111/` (git-ignored): the probes named above, and `agreement_labels.txt` and `agreement_prototype.txt`, their output.

## 10. Phase A: implementation notes (2026-12-29)

**What a view reads is made by the code that resolves.** `model/revisions/props.py` now has `restored_p_pr` and
`restored_mark`, which return new properties and leave the document's as they are. The resolver's `restore_p_pr` and
`restore_mark_properties` put those in place. `rejected_p_pr` and `rejected_r_pr` answer what Reject All would leave of a
paragraph's or a run's properties.

- **The text model:** `ResolvedView.paragraph_properties_of` answers with them, and the new `run_properties_of`. The walk
  reads a run's through `Extractor._r_pr_of`. An element in no document has no plan, and asks `props.py` itself.
- **Joined text:** a run is read in its block's style, which is the last joined paragraph's. That also covers text joined
  into a table's first cell.
- **The content API (Q1):** `hidden_runs_of` and `Paragraph.hidden_runs` take a `view`, which `segments(view=)` passes on.
  So a run's `office_offset` still points into the same `get_text(view=)`. Office JS's own readers take the default.

**Not changed:** `text` and `get_text()` still leave out text of a hiding style that joins a Normal paragraph (section 3.3).

**Tests.** `tests/text/test_original_formatting.py`, 43, each case held to the document after `reject_all` or `accept_all`.
`tests/text/test_agreement.py` also compares with labels on, and every scope in Markdown, C23 named: 108 cases over the
files here and 882 over docx4j's. On the old code 50 of the 153 fast ones fail.

**A read that changes nothing** has a test over a part already read, comparing its XML and every parent pointer. Its first
form missed a fault planted on purpose, since a paragraph whose mark is gone isn't asked for its own properties. It now
catches three: the kept objects relinked, the mark's revisions relinked, and the paragraph resolved in place.

**The section 1.3 comparison again:** plain text agrees in all 165 files, labels on or off, and Markdown in all but C23's.

**The whole suite:** 14,561 passed, 8 skipped, 6 xfailed, 41 failed, none of them by this change. One is the known
`test_office_js_subset.py`. The other 40 are golden tests (34 of `test_properties_goldens.py`, 6 of `test_fonts_goldens.py`)
that passed until docx4j-core-ts recut the shared goldens from docx4j 17.3.9 the same afternoon (its `e3c2e99`). They fail
with and without this change.

## 11. Phase B: implementation notes (2026-12-29)

### 11.1 What a label is

- **On by default:** `TextOptions.list_labels` is true. `list_labels=False` gives 0.2.0's text back.
- **A font bullet is `•`** (`_is_font_bullet` in `model/text/extractor.py`, docx4j's `isFontBullet`). `symbols: unicode` is
  refused here, so the mapped character REQ-510 gives for it doesn't arise.
- **The level is the list's own.** The bullet's font and what follows the label (`w:suff`) come from the `w:num`'s
  `w:lvlOverride` where it has one, as docx4j since `ff218c2e7`. They came from the abstract definition.
- **`block.text` never holds the label**, and `get_text()` has none in any view: it is the text a caller finds and replaces by.

### 11.2 The count where changes are shown

**The `markup` view keeps two counts, as Word prints them** (REQ-510 as WD 0.113 has it, portfolio `dcc85cb`; docx4j
`b07c6ff2e`; built here on the user's "yes to all", 2026-12-29). A paragraph whose mark is tracked as deleted, or is a move's
source, has its number in the original. Any other has the number it will have once the changes are accepted. Three items with
the second deleted give 1, 2, 2.
- **`Emulator.shown_number`** is docx4j's `getShownNumber`, and `NumberingState.original` holds the original's count, made at a
  story's first tracked change.
- **The original's count** takes a paragraph's list from what its `w:pPrChange` recorded, and leaves out inserted ones. A deleted
  paragraph with no number there shows none, unless it was given a bullet since. One inserted and then deleted is in neither
  count, which isn't measured.
- **Held to Word's printed page:** docx4j's round `delcount-w1`, four files of 86 numbered paragraphs, 83 of them the same. The
  other three (Q2, Q3, S3) are deleted items in a list with a `w:startOverride`, which Word prints 1, 1, 1. That isn't followed,
  as in docx4j.
- **Word also prints the old number,** struck, beside a live one that changed. This view doesn't.

*Before this* REQ-510 (WD 0.64 to 0.112) had a deleted paragraph shown at the number its list stands at. `4aa10fd` built that and
`9f6933a` took it out, after docx4j compared Word's prints of 135 redlines.

**Office JS's list items don't count such a paragraph**: `list_item.list_string` and `sibling_index` give it its level's first
number, wherever its list stands (`Emulator.uncounted_number`, `is_mark_deleted`: a deleted mark, or a move's source), and the
paragraphs after it the numbers they will have once the change is accepted.
- **Measured** by docx4j-core-ts's Office JS round `core-ts-delcount-labels` (Word 16.0.20326, all markup shown, 2026-12-29).
  `listString`, `level` and `siblingIndex` here are Word's for all 114 paragraphs of its four documents, 35 of them deleted.
- **First built otherwise,** and pushed at `b4ce0d4`: the number the list stands at. That rested on one case, T2 of docx4j's
  clause-numbers probe, whose `1.` fits both rules. It gave 16 of the 114 another number. No release has it.
- `list_string` also equals Word's `ListFormat.ListString` in all 79 paragraphs of the clause-numbers probe, its Symbol bullet as
  `•`.
- **Not measured:** a deleted item of a level that doesn't start at 1.

So `list_string` and the `markup` view differ on purpose after a deleted item, each to its own oracle: Office JS, and what Word
prints. In the clause-numbers probe the view's labels are `ListString`'s, cells included, all but T2's (`2.`, its number in the original).

### 11.3 Markdown

- **A numbered heading** has its number: `## 4.2 Payment`. Every exporter takes `list_labels=False` (Q2): `to_markdown` on a
  package, body, paragraph, table and trial, and `markdown_budget`. Its documentation says when to use it, for Markdown that
  will be imported again.
- **A numbered paragraph in a table** has its label as text, `|3. cell|`, and a cell with only a number is that number. REQ-510
  asks for it, a cell having no list items. docx4j left it out (`WmlToMarkdown.cellContent`), so a column that Word numbers was
  empty in its Markdown, though not in its plain text. Told on 2026-12-29, docx4j writes it the same way since
  `c76369b03`.

### 11.4 Tests

`tests/text/test_list_labels.py`, 31: docx4j's `ListLabelsAndStruckTest` as far as it is Phase B's, over its document; Word's
79 numbers; a deleted mark and a move in `list_string`; a deleted item's number counting nothing; Office JS's `listItem` of 114 paragraphs; the numbers Word
prints in the same four documents, with docx4j's `TrackedNumberTest`; every exporter; `get_text`. On the old code 14 of the first 16 fail; the
other two hold what `list_labels=False` and `get_text` already gave.

**The conformance suite here is docx4j 17.3.5's**, whose labels are off by default. Its adapter sets `list_labels: false` for a
scenario that names neither that option nor a profile, until Phase D re-pins it. `conformance.tsv` doesn't change. Against
docx4j's goldens at `ff218c2e7`, which have labels, the plain text of the three `extraction-probe` files is the same in every
view. The one `dpp` golden waits on Phase C and CR-029.

**The whole suite:** 14,635 passed, 8 skipped, 6 xfailed, 2 failed. One is the known `test_office_js_subset.py`. The other is
`test_performance.py`'s ten-percent timing check, which passed twice when run on its own.

**No Word check is needed:** a reading writes no file.

## 12. Phase C: implementation notes (2027-01-01)

The user's "yes" of 2027-01-01, to building this and CR-050 for 0.3.0.

- **`TextRun.struck`** is the effective `w:strike` or `w:dstrike`, whichever layer sets it; `strike` is what the run adds to its paragraph's
  style, and now takes `w:dstrike` too. That is CR-029's Phase D whole (Q4). Both are in `to_dict()`.
- **Plain text** (`_Writer.runs` in `plain.py`, docx4j's `PlainText.runs`) marks it by section 5's rules. `TextOptions.struck` is `mark` or
  `asis`; `profile: word-text` sets `asis`, so the preset has 25 values here.
- **Markdown** (`_InlineSink`, docx4j's `InlineSink` as at `ff218c2e7`) writes one pair for neighbouring struck runs, a code span inside it. A
  code span of white space alone isn't marked. The option doesn't reach Markdown, as in docx4j.
- **`get_text()` has no marks in any view**, `markup` among them, as it has no labels: it is the text a caller finds and replaces by. A block's
  `text` has none either.
- **White space** is Java's, so U+00A0 stands outside a pair and U+0085 doesn't.
- **CR-029's Phase C** is still to come, and brings the rule for tags outside a pair (docx4j's `tagsOutside`).

**Checked.** docx4j's `ListLabelsAndStruckTest` over its document. Its goldens as they are now, labels and marks on, but for what CR-029 and CR-011's Q7
leave (`dpp`'s drop cap and capitals, an embedded workbook). 5,344 real documents and fixtures in three views: 303 views have marks, and take the marks out
and every text and all the Markdown are as before. 1,500 random documents struck in every way, with tracked strikes and joins: each view equals its resolved copy, and
their Markdown, read by a parser of GFM's strikethrough, strikes the same characters. With bold, italic and code mixed in, REQ-712's known case remains: a pair
that ends in punctuation (a `**` or a code span's tick) beside a letter isn't read as struck. Of the new tests, 41 of 47 fail on the old code; the other six hold text
or white space that isn't marked, and `get_text`.

**Found, not changed:** two code spans side by side (`w3` bold and `w4` not) are written ``` `w3``w4` ```, which GFM reads as one span holding the two
ticks. 9 of those documents' views have one. docx4j writes the same.

**The suite here is still docx4j 17.3.5's**, so its adapter sets `struck: asis` beside `list_labels: false` until Phase D.

**No Word check is needed:** a reading writes no file.
