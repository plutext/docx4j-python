# A field's `\*` switches as Word 365 applies them (CR-053)

Word's answers from docx4j-core-ts's rounds, each document run twice with the same text and opened with no prompt but the one
for updating fields (Word 16.0.20326.20440, 1 and 2 January 2027).

- **`answers.tsv`**, **`answers-2.tsv`** and the eight documents are copied unedited from docx4j-core-ts `73b94e5`,
  `test/language/names/`, whose README describes them: a file, a case, its kind, its language, its content, and what Word wrote.
  The rounds are `core-ts-names` and `core-ts-names-2`. Their rows for dates (`o1-`, `e1-`) are for month and day names, which
  this package has from another source and doesn't hold to them.
- **`sums.tsv`**: 89 `QUOTE` fields whose text holds several numbers, from the round `core-ts-japanese-2` (`q1-fields`): the
  case, the field, and what Word wrote, the same in both runs. Read from Word's two saves for this fixture.
- **`hash-w1.docx`**, **`hash-w1.tsv`**: docx4j's round `hash-w1` (2 January 2027, the same build): 599 fields, a `\#` picture on 37 texts in
  `QUOTE`, `REF` and `DOCPROPERTY`, and on four custom properties that are a number or a yes or no. The document is docx4j's, unedited; the table
  is the case, the field, its code, the text and what Word wrote, the same in both runs, read from Word's two saves for this fixture.
- **`property-dates/`**: three documents of `DOCPROPERTY` fields whose property is a date, and what Word wrote (`answers-2.tsv`), copied unedited from
  docx4j-core-ts `6df76b8`, `test/language/japanese/`: the round `core-ts-japanese-2`. Word ran in Sydney, on an Australian Windows.

`tests/text/test_field_switches.py` reads them. It names each place this package differs from Word on purpose.

`SHA1SUMS` holds the digests. Apache-2.0.
