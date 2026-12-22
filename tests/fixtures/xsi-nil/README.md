# `xsi:nil` on an element, as Word 365 reads it (CR-046)

Word ignores `xsi:nil`, whatever its value, on every element tried: the element and everything it holds are read,
drawn and saved as though the attribute weren't there, and Word's save writes no `xsi:nil`. These are the measurements
behind docx4j CR-089 section 8's U19 (a `w:t` of `xsi:nil`) and U20 (`xsi:nil` anywhere), and behind WD REQ-324. Three
rounds, run through the Word bridge on 30 November 2026, each case twice (`-a`, `-b`). Every job copied here opened
silently: its `result.json` says `"opened": "silent"`, with no dialog and no problem, `"complete": true`, and each of
its two opens (the docx save and the PDF) `"silent"`. Each job's `result.json` gives its Word as
`"word": "16.0.20326.20318"` (Windows).

The probes are purpose-built for the rounds, in made-up words (each case's own markers, such as `N04_TBLTEXT`); no
corpus document is here. The inputs carry no document properties parts. Word's saves carry `lastModifiedBy` "Author A",
the bridge's neutral name, and the comment in `cr089-nil1` is by "Probe".

## `cr089-nil1/`: docx4j's round of `xsi:nil` on nine elements

docx4j's Word round `cr089-nil1` (docx4j CR-089 section 8, U20). Each input is one document of 17 paragraphs, eight of
them in three tables, one in a block content control, one in the style `NilStyle` and one commented, with a styles
part, a comments part and a default header. Every case but the control puts `xsi:nil="true"` on one element that still
holds its content, a marker in that content:

| Case | Where the `xsi:nil="true"` is | Word's save |
|---|---|---|
| `n00-control` | nowhere (the control) | every marker |
| `n01-p` | a body `w:p` (`N01_PTEXT`) | every marker, no `xsi:nil` |
| `n02-r` | a `w:r` (`N02_RTEXT`) | the same |
| `n03-sdt` | a block `w:sdt` (`N03_SDTTEXT`) | the same |
| `n04-tbl` | a `w:tbl` (`N04_TBLTEXT`, `N04_CELL12`) | the same |
| `n05-tr` | a table's second `w:tr` (`N05_TRTEXT`, `N05_ROW2B`) | the same |
| `n06-tc` | a `w:tc` (`N06_TCTEXT`) | the same |
| `n07-style` | the paragraph style `w:style` `NilStyle` in `styles.xml` (bold, red, 20 pt) | the same, the style kept and `N07_STYLETEXT` in it |
| `n08-comment` | the `w:comment` in `comments.xml` (`N08_COMMENTTEXT`) | the same, the comment kept |
| `n09-hdr` | the `w:hdr` root of `header1.xml` (`N09_HEADERTEXT`) | the same, the header kept |

## `xsinil-w1/`: the portfolio's round of a `w:t`'s values

The portfolio's Word round `xsinil-w1` (docx4j CR-089 section 8, U20). Three paragraphs; in each case but the control
a bold red run's `w:t` holds text and carries `xsi:nil`, mid-paragraph (`_NILMID`) and at a paragraph's end
(`_NILEND`):

| Case | The `w:t` | Word's save |
|---|---|---|
| `xn0-control` | `<w:t/>`, empty, no `xsi:nil` | the empty runs dropped |
| `xn2-nil-text` | `xsi:nil="true"` | the text kept, no `xsi:nil` |
| `xn3-nil1-text` | `xsi:nil="1"` | the same |
| `xn4-nilfalse-text` | `xsi:nil="false"` | the same |

## `cr089-p9/`: Apache POI's empty `w:t`

docx4j's Word round `cr089-p9` (docx4j CR-089 section 8, U19), its case `r01-nil`: `<w:t xsi:nil="true"/>`, as Apache
POI writes a text set to null, in a bold red run mid-paragraph and at a paragraph's end. Word reads it as `<w:t/>`, an
empty text; its save drops the empty runs, as for `xn0-control`.

## The files

Copied unedited on 23 December 2026, from the **a** runs only, from the bridge share's `portfolio/<round>-<case>-a/`:
the input `<case>.docx`, the same bytes as the b run's input, and Word's save `<case>.word.docx`, the bytes its
`result.json` names (the SHA-256 below). docx4j-76 gave leave for docx4j's rounds (`cr089-nil1`, `cr089-p9`), and
docx4j-portfolio-9e for the portfolio's (`xsinil-w1`). Not copied: each job's `result.json`, `job.json`, `taken.json`,
`bridge.log` and PDF, the b runs and the rounds' controls (`mu-control`), which stay on the share; the facts above are
read from them. The PDFs embed subsets of Word's fonts, and this repository commits none under `tests/fixtures/`.
`SHA1SUMS` holds each file's digest as copied.

| Word's save | SHA-256, as its `result.json` gives it |
|---|---|
| `cr089-nil1/n00-control.word.docx` | `2fb1ebacd8f275d3bf19fd60bd7f594d0f9b472ddfba62a37aef1aaf8fe12009` |
| `cr089-nil1/n01-p.word.docx` | `98478d4417fc344761e4a1f58136377c46fa8cbfb468f47e238f2ff67c945e1e` |
| `cr089-nil1/n02-r.word.docx` | `649f69849d05597f29d298bfcf195d87c860c3aa02efc8ef87eec6ddd2d52aac` |
| `cr089-nil1/n03-sdt.word.docx` | `a58a1256eebeb0791d1d767369c09709e59eb9d964e75e2eef27c963d4527d3a` |
| `cr089-nil1/n04-tbl.word.docx` | `7611eb4968874eeef4b5d6c5aa7264f4abd4d55ef0ad3fb35a90dd18a8fa9ffa` |
| `cr089-nil1/n05-tr.word.docx` | `1430524b94bf1dce91de7774fc8b4cbd70362528e2be640400291e9cbe6ad14e` |
| `cr089-nil1/n06-tc.word.docx` | `9cc698fa40229a7237e50c7538031caff4bb79e531785405789e1c6d0e74bdd9` |
| `cr089-nil1/n07-style.word.docx` | `e6504544fdbdd2a3502ef20896a0f309c070078fa31d58cfc0765962cb97191b` |
| `cr089-nil1/n08-comment.word.docx` | `d9b5ad31671d3e2860e3b5bfc6140cf4c675430ae618b8ac91b3416e567ab593` |
| `cr089-nil1/n09-hdr.word.docx` | `34b923d7d94d98abf965c00bdc88530011a627056a6a287c5b6f518ed66121e7` |
| `xsinil-w1/xn0-control.word.docx` | `b94d90a793bfe7e10035bd949322a7a4e464dda9d24e8f4db6307c07acedb01f` |
| `xsinil-w1/xn2-nil-text.word.docx` | `da1db290c23e2e8a892ce0f1c369ecec0344075f07ddd57b68f7efb36ccc2e69` |
| `xsinil-w1/xn3-nil1-text.word.docx` | `dfa55eb13467150b1c12a3b402ab5057392b0f69fd1e7447734ec9447543af19` |
| `xsinil-w1/xn4-nilfalse-text.word.docx` | `749c7594409d0a1b75d3e4d77bf4425f31fb7bb9d1b9ac57dc5f7f814d929663` |
| `cr089-p9/r01-nil.word.docx` | `1ea8bb9dd6ef9209d0b4858ff6533bab00471525c5d9261fa2b5522deb0d2d91` |

**Not measured:** the values `"0"`, `" true "` and a value that's no boolean, and elements outside these nine (the main
part's `w:document` root, DrawingML, the document properties parts). REQ-324 covers them by its rule, not by
measurement; `tests/openpackaging/test_xsi_nil.py` builds them and marks them so.

`tests/openpackaging/test_xsi_nil.py` holds the inputs, Word's saves, the load, the reading and the saves (CR-046
Phase A).
