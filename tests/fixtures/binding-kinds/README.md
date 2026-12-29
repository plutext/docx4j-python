# A list, a date, a check box and a `w15:dataBinding` round one paragraph or two (CR-049)

The 21 `.docx` are docx4j-core-ts's, `test/bound-cells/kinds/` at its `00020fc`, copied unedited: the inputs of its Word round
`core-ts-bound-kinds` (2026-12-30). A control bound to custom XML round one paragraph, two, or two where the first shows the value already
(`one`, `two`, `same`), at block level or round a table cell (`block`, `tc`), by kind.

`word.tsv` is what Word 16.0.20326 did, run twice and alike: whether it opened the file silently or repaired it, and the text of its save,
as `docx4j_py.model.text.extract(..., bindings="surface")` reads it. Word's saves are in docx4j-core-ts, and not here. In
`block-two-w15` and `block-same-w15` Word runs the next paragraph into the control's.

`SHA1SUMS` holds the inputs' digests. Apache-2.0.
