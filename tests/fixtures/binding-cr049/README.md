# Bound content controls round a cell, a row and several cells (CR-049)

The 30 `.docx` are the inputs of Word round `cr049-w0` (2026-12-29) whose control stands round a cell, a row or several cells, as
they were given to Word. A control is bound to a node of `NEWVALUE` (or a date, `true`, two lines or nothing, by the name). Every
paragraph in it holds old text and an alignment of its own; a cell has a fill of its own. `same-` files already show the value,
and `d4j-tr-pair` is the row docx4j's binder writes.

`word.tsv` is what Word 16.0.20326 did: whether the file opened silently or needed repair, and in Word's own save the cells and
paragraphs in the control and their text (`|` between paragraphs, `/` for a break). It is empty where the save has no control.
Word's saves aren't here: CR-049 section 7.1 describes them.

`block-one.docx` is the round's block control of one paragraph, for comparing an edit in a cell with one in a block.

`SHA1SUMS` holds the inputs' digests. Built by `out/cr049-w0/build.py` around docx4j-core-ts's `56d-untyped-table.docx`, whose
styles, settings and theme they keep. Apache-2.0.
