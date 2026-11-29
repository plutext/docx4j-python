# A cell's and a table's margins given as `w:start` and `w:end`, as Word 365 reads them (CR-044)

## `cr089-w2/`: docx4j's round of start and end cell margins

docx4j's Word round `cr089-w2` (docx4j CR-089 section 8 U8, `5a2d20619`), staged for docx4j and run
through the Word bridge in Word 16.0.20326.20318 on 2026-11-29: 11 cases, each run twice (`-a`, `-b`),
and the round's two controls (`cr089-w2-mu-control-a`, `-b`). All 24 jobs opened silently: every
`result.json` says `"opened": "silent"`, with no dialog and no problem, `"complete": true`, and each of
its two opens (the docx save and the PDF) `"silent"`.

Copied unedited on 2026-11-29, from the **a** runs only (the jobs are listed in the bridge's
`staging/cr089-w2.order.txt`):

- each input from `staging/cr089-w2/cr089-w2-<stem>-a/<stem>.docx`: the same bytes as its b run's input,
  as the copy in `portfolio/cr089-w2-<stem>-a/`, and as the SHA-256 `staging/cr089-w2.sha256` names;
- Word's save from `portfolio/cr089-w2-<stem>-a/<stem>.word.docx`, the bytes its `result.json`'s SHA-256
  names.

`SHA1SUMS` holds each file's digest as copied. Apache-2.0, as docx4j's.

| File | What it is |
|---|---|
| `cr089-w2/<stem>.docx` | the input: a main part only, a labelling paragraph, then one bordered one-cell table, its two paragraphs `LEFTLINE text` (left) and `text RIGHTLINE` (right) |
| `cr089-w2/<stem>.word.docx` | Word 365's save of it |

The margins tried are left 280, start 560, right 420 and end 840, each `w:type="dxa"` (CR-044 section 2):

| Case | Input | Word's save |
|---|---|---|
| `c00-control` | `w:tblCellMar` left 280, right 420 | left 280, right 420 |
| `c01-tbl-left-then-start` | `w:tblCellMar` left 280, then start 560 | left 560 |
| `c02-tbl-start-then-left` | `w:tblCellMar` start 560, then left 280 | left 560 |
| `c03-tbl-right-then-end` | `w:tblCellMar` right 420, then end 840 | right 840 |
| `c04-tbl-end-then-right` | `w:tblCellMar` end 840, then right 420 | right 840 |
| `c05-tbl-start-end-bidi` | `w:tblCellMar` start 560 and end 840, `w:bidiVisual` | left 560, right 840 |
| `c06-tbl-all-four-bidi` | `w:tblCellMar` start, left, end and right, `w:bidiVisual` | left 560, right 840 |
| `c07-tc-start-only` | the cell's `w:tcMar` start 560 | `w:tcMar` left 560 |
| `c08-tc-left-then-start` | `w:tcMar` left 280, then start 560 | left 560 |
| `c09-tc-start-then-left` | `w:tcMar` start 560, then left 280 | left 560 |
| `c10-tc-end-only` | `w:tcMar` end 840 | `w:tcMar` right 840 |

So `w:start` wins over `w:left`, and `w:end` over `w:right`, in either order, in `w:tblCellMar` and
`w:tcMar` alike, and Word's save writes the winner as `w:left` or `w:right`. No order is refused. c02,
c04, c06 and c09 give `w:start` before `w:left` and `w:end` before `w:right`, which is ECMA-376's order;
c01, c03 and c08 give this copy's schema order (docx4j's), `w:start` after `w:left` and `w:end` after
`w:right`.

**Word's saves add what is not the reading.** Where the input gives the table no left or right margin,
Word's save writes its own default, 10 (the right in c01 and c02, the left in c03 and c04, both in c07 to
c10). Every save gains a `w:tblInd` equal to the first cell's left margin as Word reads it (280 in c00, 560
in c01, c02, c05 to c09, 10 in c03, c04 and c10) and a row's `w:tblPrEx/w:tblCellMar` with `w:top` and
`w:bottom` 0. So a test compares only the measured sides with Word's save.

Not copied: each job's `result.json`, `job.json`, `taken.json`, `bridge.log` and PDF, the b runs and the
controls, which stay on the share; the facts above are read from them.

`tests/content/test_cell_margins.py` holds the inputs, Word's saves, the load, the saves and the merge
(CR-044 Phase A).
