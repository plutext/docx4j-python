# Shapes nobody had run in Word before: other kinds, and `w15:dataBinding` to plain text, round more than one value (CR-049)

The 19 `.docx` are this package's own, `out/cr049-e/build.py`'s `new-` files, copied unedited: the inputs of its Word round `cr049-e`
(2026-12-30). A control linked to a value in custom XML:

- `date-`, `list-`, `check-`: a date, a list or a check box, by `w:dataBinding`, round a table row, a table of four cells (`tbl`), or a paragraph with
  another linked control in it (`para`).
- `w15r-`: a control of no type linked by `w15:dataBinding` to plain text, round a row, several cells, a table, a cell holding a table (`nested`), or another
  control and nothing else (`block`); and over an empty node (`empty`, and `empty-plc`, which shows its prompt).
- `same-`: a row whose first cell holds the value already, with a picture beside it, or shows its prompt, with a label beside it.
- `mark-`: a paragraph holding an old value and a bookmark or a comment.

`word.tsv` is what Word 16.0.20326 did, run twice and alike: whether it opened the file silently or repaired it, and the text of its save, as
`docx4j_py.model.text.extract(..., bindings="surface")` reads it. In `w15r-row`, `w15r-cells` and `w15r-tbl` Word joins what follows the control
to the value. CR-049 section 15.6 says what it did with the marks.

`SHA1SUMS` holds the inputs' digests. Apache-2.0.
