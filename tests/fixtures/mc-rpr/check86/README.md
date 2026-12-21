# core-ts's check 86: an `mc:AlternateContent` in run properties nested in a branch, and a property a branch gives twice

CR-042's oracle for section 4.7 (`tests/openpackaging/test_mc_run_properties.py`).

**The round.** The bridge round `core-ts-mc-rpr-nested-repeated`, 20 December 2026, 06:42:17 to 06:45:35 AEDT, on Word
365 16.0.20326.20440 (Windows), bridge `958f35f`. All six jobs opened silently and completed, between the portfolio's two
controls, which were silent too. core-ts CR-034 section 2.1 lists the probes and cases, and section 2.2 holds Word's
case-by-case results.

**The probes** are purpose-built: no corpus document is here. Each case is a labelled paragraph whose middle run carries
it; the element declares `mc`, `w14` and `zz` (`urn:zz`) on itself, `w14` understood and `zz` not. The colours name the
branch: red a plain property or an outer Choice, green an inner Choice, blue an inner Fallback, purple an outer Fallback,
orange a third level's Fallback.

| File | Cases |
|---|---|
| `86a-nested-select` | N1 to N6: which branch a nested element gives; N5 selects nothing, and the outer Fallback is not taken |
| `86b-nested-combine` | N7 to N11: a nested element beside other properties |
| `86c-nested-positions` | P1 to P3, M1: a paragraph style, a character style, a tracked original; a mark |
| `86d-repeated` | R1 to R7: a property twice in one branch (a colour, two `w:rFonts`, a toggle, a size, an underline) |
| `86e-two-elements` | T1 to T3: two elements in one `w:rPr` |
| `86f-repeated-positions` | P4 to P6, M2: R1 and R3's shapes in two styles and a tracked original (P5: Word merges the `w:rFonts`; P6: one `w:color`, the later, green); a mark |

| Files | From |
|---|---|
| `*.docx` (the six inputs) | built by core-ts's `test/mc-rpr/build.mjs`, which writes them byte for byte; core-ts built them for this copy, and each matches `manifest.json`'s `inputFiles` SHA-1 |
| `*.word.docx`, `*.utf8.txt`, `*.result.json`, `manifest.json` | docx4j-core-ts's `test/mc-rpr/check86/` at `dfce2cb`: Word's save, its UTF-8 text, the job's result (core-ts's copy, cut to the fields CR-034 reads) and core-ts's manifest |

Copied unedited on 2026-12-22, with core-ts's leave. Word's PDFs stay in core-ts and the bridge archive: they embed
subsets of Word's fonts, and this repository commits none under `tests/fixtures/`. `SHA1SUMS` holds every file here.
