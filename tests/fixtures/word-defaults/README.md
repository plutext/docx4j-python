# Word's defaults where a package states none, and three style rules (CR-047)

docx4j's probes for its CR-085: what Word 365 draws where a package states no document defaults (no styles part, a
styles part with no `w:docDefaults`, or a `w:docDefaults` with no `w:rPrDefault` or no `w:pPrDefault`), and three of
Word's style rules measured beside them. 59 purpose-built documents, in made-up words; no corpus document is here. Each
is one A4 page: a first paragraph naming the probe and what it holds, then "A short paragraph.", a long one that
wraps and the paragraph after it, and a bordered one-row table of two cells. The `wdd` and `wnd` probes add an empty
paragraph and the one after it, and a reference line in Courier New 10 pt with no spacing. Every paragraph has no
properties of its own, but in the `wps` probes, where each names the probe's `w:pStyle`. No probe
has a document properties part: each holds `[Content_Types].xml`, the two relationships parts and `word/document.xml`,
and, as its form asks, `word/styles.xml` (47 of them), `word/settings.xml` (57), `word/theme/theme1.xml` (50) and a
header and a footer (15).

## The rounds

Word's numbers for each probe are the constants of docx4j's `DocumentDefaultsTest` and `StyleFallbacksTest`
(`docx4j-core-tests`, `org.docx4j.model.styles`), which `tests/content/test_document_defaults.py` holds this package
to. docx4j CR-085 section 1 records each round.

| Probes | Round | Word | What varies |
|---|---|---|---|
| `wdd01` to `wdd16` | `word-defaults` (2026-11-15) | Word 365 for Windows | no styles part; a styles part with no `w:docDefaults`; an empty `w:styles`; an empty `w:docDefaults`; empty `w:rPr` and `w:pPr`; a bare Normal style; under the 2023, the 2013 or no theme, at mode 15 or 12, with or without a settings part; two controls stating Word 365's defaults (`wdd15`) and the standard's (`wdd16`) |
| `wdd17` to `wdd21` | `word-defaults-modes` (2026-12-13) | Word for Mac and for Windows | no theme part at compatibility modes 11, 12, 14 and 15; the 2013 theme at mode 12 |
| `wdd22` to `wdd36` | `word-defaults-2` (2026-12-13) | Word for Windows and for Mac, within 0.03 pt | one of `w:rPrDefault` and `w:pPrDefault` absent; each present but childless; an `w:rPrDefault` stating only `w:lang`; a Normal style stating a size or spacing; theme references with no theme part; a header and a footer; a default table style named Normal Table, stating nothing (`wdd35`) or 108 (`wdd36`) |
| `wnd01` to `wnd10` | `normal-default` (2026-12-13) | Word for Windows and for Mac, within 0.03 pt | the default paragraph style: a style named Normal not marked `w:default`, custom or not, with no `w:docDefaults`, with another style first, marked `w:default="0"`, at mode 12; the id Normal under another name; the name Normal under another id; a marked default |
| `wcs01` to `wcs08` | `style-fallbacks` (2026-12-13) | Word for Mac and for Windows, within 0.02 pt | a table style named "Normal Table", custom or not (`w:customStyle` absent, `"1"`, `"0"`), the default or named by the table, stating cell margins of 0 or 300; "Table Normal"; no table style |
| `wps01` to `wps05` | `style-fallbacks` (2026-12-13) | the same | a `w:pStyle` naming a character style, one linked to a paragraph style, a missing style, a table style, and the linked paragraph style itself |

## The files

Copied unedited on 23 December 2026 from docx4j's `docx4j-core-tests/src/test/resources/word-defaults/` at
`34b1c918b` (CR-085 phase 1b), each file's bytes taken from that commit with `git archive`, not from a working tree.
The 36 `wdd` probes came into docx4j with its phase 1 (`605cf60dd`; their bytes are the same at both commits); the
`wnd`, `wcs` and `wps` probes with phase 1b (`34b1c918b`). docx4j-76 gave leave to copy them. They are docx4j test
resources, Apache-2.0 as docx4j's tests are.

The generators are docx4j's `docx4j-layout-fidelity/tools/word_defaults_probes.py` (the sets `word-defaults`,
`word-defaults-modes`, `word-defaults-2` and `normal-default`) and `word_style_probes.py` (`style-fallbacks`). Not
copied: Word's saves and PDFs, which stay with docx4j's rounds; the facts above are read from docx4j CR-085.

`SHA1SUMS` holds each file's digest as copied; each was checked against the blob at `34b1c918b`.

`tests/content/test_document_defaults.py` reads them (CR-047 Phase A).
