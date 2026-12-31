# A field's `\* FirstCap` and `\* Caps`, as Word 365 computes them (CR-033 section 17.4)

`nw6-caps.docx` is an input of docx4j-core-ts's Word round `core-ts-numfmt-2` (1 January 2027), purpose-built and copied
unedited: 231 numbered `QUOTE`, `REF` and `=` fields whose stored results are stale. `nw6-caps.word.docx` is Word
16.0.20326.20440's save of it with its fields updated, opened silently, run twice and alike.

This package computes `\* FirstCap` as Word does. Its `\* Caps` is docx4j's, which differs from Word's on a word all in
capitals.

`SHA1SUMS` holds the digests. Apache-2.0.
