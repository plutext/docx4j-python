# Content controls round a table, a row or several cells, with text in every cell (CR-049)

The 12 `.docx` are the inputs of Word round `cr049-w2` (2026-12-29), as they were given to Word. A bound control's node holds
`NEWVALUE`; `NEWVALUE` in a cell is a cell that showed it already, and `KEEP` or `OLD` text is what the other cells held. The
`unbound-` files have no binding: `w:text`, or `w:richText` in `unbound-tbl-rich`.

`word.tsv` is what Word 16.0.20326 did, run twice and alike: whether the file opened silently or needed repair, how many cells and
paragraphs the control's table, row or cells had in Word's own save, and all the text there (`|` between paragraphs). Word's saves
aren't here.

`SHA1SUMS` holds the inputs' digests. Built by `out/cr049-w2/build.py` around docx4j-core-ts's `56d-untyped-table.docx`, whose
styles, settings and theme they keep. Apache-2.0.
