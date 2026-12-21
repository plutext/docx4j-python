# docx4j's round `reparts-w1`: a property given twice, plainly and in a branch, in every part

CR-042's oracle for section 4.7 and Q7 (`tests/openpackaging/test_mc_run_properties.py`).

**The round.** `reparts-w1`, docx4j's (docx4j CR-091 section 10.2, phase 3, docx4j-76's own probes), 20 December 2026,
on Word 365 16.0.20326.20440 (Windows), bridge `958f35f`, between the control set `rp-mu-control` a (07:16:59 AEDT) and
b (07:20:27). Every job opened silently with no dialog.

**The probes** are purpose-built: no corpus document is here. A property is given twice, plainly (S1, S3, D1, H1, H3, F1,
F3, L1, T1, T3, T5, T6) and in an `mc:AlternateContent`'s branch (S2, S4, D2, H2, F2, L2, T2, T4): two `w:rFonts`
(`w:ascii` and `w:hAnsi` Courier New, then `w:eastAsia` MS Mincho), two `w:color` (red, then green), two `w:spacing`,
two `w:ind`. Word merges the `w:rFonts`, `w:spacing` and `w:ind`, and the later `w:color` wins, in every one.

| File | Where |
|---|---|
| `rp1-styles` | A character and a paragraph style (S1 to S4) |
| `rp2-defaults-plain`, `rp3-defaults-branch` | `w:docDefaults` (D1, D2) |
| `rp4-header` | A header's run and paragraph (H1 to H3) |
| `rp5-footnote` | A footnote's run and paragraph (F1 to F3) |
| `rp6-numbering` | A numbering level (L1, L2) |
| `rp7-tracked` | A run's and a mark's tracked original (T1 to T4), a tracked original's paragraph properties (T5), a mark's own `w:rPr` (T6) |

| Files | From |
|---|---|
| `*.docx`, `*.word.docx`, `*.utf8.txt`, `*.result.json`, `manifest.json` | docx4j-core-ts's `test/mc-rpr/reparts-w1/` at `dfce2cb`: the input, Word's save, its UTF-8 text, the job's result (core-ts's copy, cut to the fields CR-034 reads) and core-ts's manifest, whose source note says where each came from |

Copied unedited on 2026-12-22, with docx4j-76's leave. Word's PDFs stay in core-ts and the bridge archive: they embed
subsets of Word's fonts, and this repository commits none under `tests/fixtures/`. `SHA1SUMS` holds every file here.
