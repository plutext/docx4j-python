# List labels as text (CR-052 Phase B, WD REQ-510)

- **`text-labels-and-struck.docx`** is docx4j's, copied unedited on 2026-12-29 from `docx4j-core-tests/src/test/resources/`
  at `0a0b8e703`. A list for each kind of bullet, a numbered heading, and text struck through. docx4j's
  `ListLabelsAndStruckTest` reads it.
- **`cn-1-labels.docx`** is docx4j's clause-numbers probe (CR-074 phase 0), copied unedited from `clause-numbers/` there at
  `af8c991ba`. 79 numbered paragraphs in many kinds of list, each starting with its name. In list T, T2's mark is tracked as
  deleted and T3 is tracked as inserted.
- **`cn-1-word-labels.tsv`** is taken from that folder's `clause-numbers-log.txt`: each paragraph's `ListFormat.ListString` in
  Word 16.0.20326 with all markup shown, the user's run of 2026-11-03. With no markup shown the log has the same 78, T2 not
  being there. With the original shown Word gives T2 `2.` and T4 `1.`, which the WD reads as not recomputed.

`SHA1SUMS` holds the two documents' digests as copied. Apache-2.0, as docx4j's.
