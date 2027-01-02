# A field's `\*` switches as Word 365 applies them (CR-053)

Word's answers from docx4j-core-ts's rounds, each document run twice with the same text and opened with no prompt but the one
for updating fields (Word 16.0.20326.20440, 1 and 2 January 2027).

- **`answers.tsv`**, **`answers-2.tsv`** and the eight documents are copied unedited from docx4j-core-ts `73b94e5`,
  `test/language/names/`, whose README describes them: a file, a case, its kind, its language, its content, and what Word wrote.
  The rounds are `core-ts-names` and `core-ts-names-2`. Their rows for dates (`o1-`, `e1-`) are for month and day names, which
  this package has from another source and doesn't hold to them.
- **`sums.tsv`**: 89 `QUOTE` fields whose text holds several numbers, from the round `core-ts-japanese-2` (`q1-fields`): the
  case, the field, and what Word wrote, the same in both runs. Read from Word's two saves for this fixture.
- **`picture-texts.tsv`**: 37 texts in a `QUOTE` field under `\# "0.0"`, each with what Word wrote, the same in both runs. From docx4j's
  round `hash-w1` (2 January 2027, 599 cases), read from Word's saves for this fixture.

`tests/text/test_field_switches.py` reads them. It names each place this package differs from Word on purpose.

`SHA1SUMS` holds the digests. Apache-2.0.
