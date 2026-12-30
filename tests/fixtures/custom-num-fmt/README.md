# A list's custom number format (CR-033 section 17)

Three documents of docx4j's, copied unedited on 2026-12-31 from
`docx4j-core-tests/src/test/resources/customNumFmt/` at `6ccfaaa53` (docx4j CR-088 part 3). Each is a probe docx4j built
from scratch, not a real document.

- `custom-w14.docx`: `w:numFmt w:val="custom"` with its `w:format` as Word writes it, in an `mc:AlternateContent` in
  each `w:lvl` (a Choice `Requires="w14"`, a Fallback holding `decimal`): the zero-padded formats.
- `custom-bare.docx`: the same with no `mc:AlternateContent`.
- `custom-unknown-w14.docx`: nine formats Word doesn't know and one it does, over a Fallback of `upperRoman`.

`word-labels.tsv` holds what Word drew: 705 labels in 20 formats, the format, the count, the label and the round. They
were read from Word's own text and PDFs of docx4j's rounds `cr088-w1` to `w4`
(`~/claude-scratch-archive/docx4j/cr088-w*-results/`), never from this package's output.

`SHA1SUMS` holds the digests as copied and written. Apache-2.0, as docx4j's.
