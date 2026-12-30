# Text and formatting a table style gives a cell, as Word shows it (CR-008)

Copied unedited on 2026-12-30; `SHA1SUMS` lists every file. All are purpose-built probes.

- `toggle-w1/`: from docx4j (`docx4j-core-tests/src/test/resources/styles/toggle-w1/`, Apache-2.0), whose `ToggleWordTest` reads them; its `README.txt` has
  Word's reading of each case (Word 16.0.20326.20318). docx4j-core-ts has the same bytes.
- `check82/`: from docx4j-core-ts (`test/check82/`, its CR-012 sections 32.1 and 32.2, Apache-2.0). `82-table-vanish.docx`, and what Office JS answered for it (`82c-`) and
  for the two of `toggle-w1/` (`82a-`, `82b-`): every paragraph's `text`, the body's, each table's `values`, and each token's search hits.
- `cr008-w1/`: this repository's Word round of 2026-12-30 (CR-008 section 6.3; Word 16.0.20326.20440), 19 of its 27 files: the other eight differ only in a view setting,
  which Word didn't follow. One table of four rows. Its style puts one conditional format in capitals (`first-`, `last-`, `band-` and `mid-`, `col-`, `two-`) or hides it (`van-`).
  `-live`: nothing tracked. `-del`, `-ins`: a row, or a column's cells, tracked as deleted or inserted. `-gone`: the row or the column not there at all.
  `word-drew.tsv` has the table's words as Word's PDF has them, with the markup showing: a deleted row's too, and none that is hidden.
