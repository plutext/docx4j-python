# A field's `\*` switches as Word 365 applies them (CR-053)

Word's answers from docx4j-core-ts's rounds, each document run twice with the same text and opened with no prompt but the one
for updating fields (Word 16.0.20326.20440, 1 and 2 January 2027).

- **`answers.tsv`**, **`answers-2.tsv`** and the eight documents are copied unedited from docx4j-core-ts `73b94e5`,
  `test/language/names/`, whose README describes them: a file, a case, its kind, its language, its content, and what Word wrote.
  The rounds are `core-ts-names` and `core-ts-names-2`. The documents of their rows for dates (`o1-`, `e1-`) are in `dates/`.
- **`sums.tsv`**: 89 `QUOTE` fields whose text holds several numbers, from the round `core-ts-japanese-2` (`q1-fields`): the
  case, the field, and what Word wrote, the same in both runs. Read from Word's two saves for this fixture.
- **`hash-w1.docx`**, **`hash-w1.tsv`**: docx4j's round `hash-w1` (2 January 2027, the same build): 599 fields, a `\#` picture on 37 texts in
  `QUOTE`, `REF` and `DOCPROPERTY`, and on four custom properties that are a number or a yes or no. The document is docx4j's, unedited; the table
  is the case, the field, its code, the text and what Word wrote, the same in both runs, read from Word's two saves for this fixture.
- **`property-dates/`**: three documents of `DOCPROPERTY` fields whose property is a date, and what Word wrote (`answers-2.tsv`), copied unedited from
  docx4j-core-ts `6df76b8`, `test/language/japanese/`: the round `core-ts-japanese-2`. Word ran in Sydney, on an Australian Windows.
- **`dates/`**: copied unedited from docx4j-core-ts `ce04fb5`. From `test/language/names/`, `names.tsv` and `names-2.tsv` (the month and day names Word wrote in 649 languages and
  regions, for twelve dates in six pictures), `o1-pictures-fields.docx`, `e1-first-fields.docx` and the same pictures in linked date controls, `o1-pictures-controls.docx` and
  `e1-first-controls.docx`. From `test/language/`, `w3-fields.docx` and `w2-controls.docx` with Word's text of each, the round `core-ts-language`.
  `cr053-c.tsv` is this package's own round (2 January 2027, the same build): 215 date controls in five documents it made and filled, each run twice, both alike. A document, a case, the
  language, the picture, the date, this package's text, Word's text, and the language, the picture and the `w:fullDate` in Word's save.

`tests/text/test_field_dates.py` and `test_field_switches.py` read them. They name each place this package differs from Word on purpose.

`SHA1SUMS` holds the digests. Apache-2.0.
