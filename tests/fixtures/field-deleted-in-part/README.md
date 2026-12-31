# Complex fields deleted in part (CR-010 section 15; WD REQ-409)

11 purpose-built documents, each holding one field with some of it tracked, copied unedited on 2026-12-31 from two Word rounds
of that day, Word 16.0.20326.20440:

- `tc1` to `tc5`, a field in one paragraph: docx4j's inputs, the portfolio's round `wd116`.
- `mp1` to `mp6`, a field over two or three: docx4j's round `cr043-mp1`.

`word365.json` holds, for each, the input; the changes Word lists (Office JS's type and text); and what its Accept All and its
Reject All saved, each paragraph as `tests/revisions/word_shapes.py` writes it. Word's own saves stay in the scratch archive. Word
opened every file silently.

Where the field's begin or end is deleted, Word lists one deletion over the whole field and accepts it whole, the text either side
joined in one paragraph. Elsewhere (`tc4`, `tc5`) the field stays or goes as any other text does.

`SHA1SUMS` holds the digests. Apache-2.0.
