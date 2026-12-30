# A date, a list or a check box linked round more than one value: the places round `cr049-e` didn't have (CR-049)

The 12 `.docx` are this package's own, `out/cr049-f/build.py`'s `new-` files, copied unedited: inputs of its Word round `cr049-f` (2026-12-30).
A control linked by `w:dataBinding` to a value in custom XML, `date-`, `list-` or `check-`, round:

- `cells`, two cells of a row; `tbl`, a table of four cells; `nested`, a cell holding a table;
- `block`, another linked control and nothing else; `para`, a paragraph with another linked control in it.

`word.tsv` is what Word 16.0.20326.20440 did, run twice and alike: it repaired all 12, and the text of its save, as
`docx4j_py.model.text.extract(..., bindings="surface")` reads it. Each is as Word repairs the same shape by a `w:text` control: the value as it is
displayed, in one place, and round another control and nothing else, the inner control.

`SHA1SUMS` holds the inputs' digests. Apache-2.0.
