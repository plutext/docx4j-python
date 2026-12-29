# A table of one cell with a paragraph beside it, and `w15:dataBinding` round rows and cells (CR-049)

The 5 `.docx` are inputs of Word round `cr049-d` (2026-12-30, its `new-` files), as they were given to Word. Each control is a `w:text`
whose node holds `NEWVALUE`; `OLD` text is what its cells and paragraphs held. In the `w15-` files it is bound by `w15:dataBinding`.

`word.tsv` is what Word 16.0.20326 did, run twice and alike, in the columns of `../binding-cr049-w2/word.tsv`. Word's saves aren't here.

`SHA1SUMS` holds the inputs' digests. Built by `out/cr049-d/build.py` around docx4j-core-ts's `56d-untyped-table.docx`, whose
styles, settings and theme they keep. Apache-2.0.
