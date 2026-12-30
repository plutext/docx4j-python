# Complex fields with no end, and stray field characters (CR-011 section 20)

The 16 `.docx` are docx4j-core-ts's own, the inputs of its Word round `core-ts-field-no-end` (2026-12-30), copied unedited on
2026-12-31 from its `test/fields/no-end/` at `f3481d8`. Each holds one shape, then `AFTER1` and `sum { = 2+2 } AFTER2`, a whole
field.

- 01 to 11, 14 and 15: a field whose story holds no `end` for it, in a cell in the last two. In 10 and 11 one field is inside
  another and there is one `end` between them, which is the inner one's.
- 12 and 13: an `end` and a `separate` with no `begin`. 16: a whole field over two paragraphs.

`<name>-word365.txt` is Word 16.0.20326.20440's text save of it, UTF-8, run twice and alike. Word opened all 16 silently. It drops
the field characters of a field with no end and shows all the rest as text, its code included. Word's text has a line for each cell
where the text model has one for each row.

`SHA1SUMS` holds the digests. Apache-2.0.
