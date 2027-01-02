# CR-053: A field's `\*` switches as Word 365 applies them: words in capitals, letters by a language, numbers, and their order

**Status:** Done 2027-01-02, on the branch `field-switches`, for the release after 0.3.0. No Word check: nothing written to a file changes.
Approved by the user the same day: "yes" to fixing the number fault and porting the `\* Caps` rule with docx4j-core-ts's language and switch
handling, as local commits after 0.3.0, and "yes" to starting before that on a separate branch.

**Depends on:** nothing. docx4j-core-ts's CR-042 sections 13 and 14 (`73b94e5`) are the reference, and Word's answers in its rounds
`core-ts-names`, `core-ts-names-2` and `core-ts-japanese-2` the evidence.

## 0. Summary

Under `fields: update` the text model computes a field and applies its switches. Word's rounds of 1 and 2 January 2027 showed five things
wrong with the switches.

| | 0.3.0 | Word, and now here |
|---|---|---|
| `\* ARABIC` or `\* Roman` on anything but a whole number | `1`, for 2.5, 12.75, `1,234` and `hello` alike | `3`, `13`, `1234`, `hello` |
| `\* Caps` on a word in capitals beside an apostrophe or a digit | `The Nasa's`, `The 1990s` | `The NASA's`, `The 1990S` |
| `\* Upper` and its like in Turkish, Azeri, Greek and German | English's letters | the language's: `İSTANBUL` |
| Number formats but those three (`CardText`, `OrdText`, `Ordinal`, `DollarText`, `Hex`, `Alphabetic`, `ArabicDash`) | the digits, as they were | `one hundred twenty-one` |
| A `\#` or `\@` picture after a `\*` | applied | Word's error |

The first is a fault in 0.2.0 and 0.3.0, and was docx4j's too (fixed there in `e50b3c88e`). `cached`, the default, is unchanged: it shows the
result Word stored. So are files: no field is written back by this package.

## 1. Where it is

- `docx4j_py/model/fields/formatting.py`: the switches. `worth_of`, `NumberSymbols` and `apply_switches_to_date` are new.
- `docx4j_py/model/letter_case.py`: capital and small letters by a language, core-ts's `letterCase.mts`.
- `model/text/extractor.py` and `field_values.py`: the language of the field's own runs.
- `tests/text/test_field_switches.py`, and Word's answers in `tests/fixtures/field-switches/`.

## 2. The order

- Every `\*` applies in turn to what the one before it gave: `\* CardText \* Caps` is `One Hundred Twenty-One`.
- But a number format writes the field's own number, whatever came before: `\* roman \* Arabic` is `121`, and so is `\# "0.00" \* Arabic`.
- A `\#` or `\@` after any `\*`, `\* MERGEFORMAT` among them, is `Error! Picture switch must be first formatting switch.`. The `\*`
  switches after the picture are applied to that text.
- `INFO` no longer has its switches applied twice, once as itself and once as the field it names.

## 3. What each does

### 3.1 `\* Caps`

Each word's first letter is a capital and its others small. But in a text with a small letter somewhere, Word leaves some words in capitals
alone: those where no letter before the first apostrophe is small, and a capital after the first letter is followed by something that is no
letter.

- `the DON'T` and `the NASA's` stay so wherever they are.
- `the USA end` is `The USA End`, and `in the USA.` is `In The USA.`; but `the USA` is `The Usa`, the text's last word having nothing after it.
  **The user decided on 2 January 2027 to keep this as Word has it**, in all three engines. It had been a departure for some hours.
- A word with digits has more to it: `the 1990S` and `the A12B` stay, `the 1A2` is `The 1a2`, `the 12Abc` stays.

It is Word's answer in all 267 texts of five rounds. docx4j's `93a28354a` gives 259, and 0.3.0 gave 231.

### 3.2 `\* FirstCap`

As before, but a fraction or a raised digit is passed over (`½Usa`), and a loose accent stops it.

### 3.3 Numbers

- **Every format but `DollarText` rounds to a whole number**, a half away from zero.
- **Past its limits** a format gives `Error! Number cannot be represented in specified format.`: `CardText` and `OrdText` from 0 to 999,999,
  `Roman` to 32,767, `Alphabetic` to 780, `Hex` to 65,535, the others to 2,147,483,647 either side of zero. Zero is a space in `Roman` and
  `Alphabetic`.
- **A text is worked out as a formula** (`worth_of`). Numbers with words, commas or colons between them are added, so `1 February 2027` is 2028
  and `10:30` is 40. `+ - * / ^ %` and brackets act. Brackets round a number alone make it negative, so `5 - (2)` is 7. A formula that can't be
  worked out (`5 -`, `1/0`, `12 * 1,5`) leaves the text as it is, and so do a sign after a currency sign (`$-5`, though `-$5` is -5) and a
  power of ten (`1e3`). All 89 cases of the round `core-ts-japanese-2` are Word's. Neither core-ts's
  nor docx4j's rule gave all of them when this was built.
- **A `\#` picture on a text** reads it the same way, and a text with no number stays as it is, where both gave `!Syntax Error`. So
  `REF Total \# "0.00"` reads `1,234.50`. All 37 texts of docx4j's round `hash-w1` are Word's under `\# "0.0"`, in `QUOTE` and in `REF`. A `DOCPROPERTY`
  still takes the first number in its text, as docx4j's did at the port (section 6).
- **The symbols are the document's**, `w:decimalSymbol` and the group separator that goes with it.
- **Words are English's.** In any other language a field with `CardText`, `OrdText`, `Ordinal` or `DollarText` keeps the result Word stored.

### 3.4 Dates

`CREATEDATE`, `SAVEDATE` and the other date fields apply their `\*` switches, which they ignored. With no picture a number format changes
nothing. With one it writes the numbers of the date as shown: `\@ "HH:mm" \* Arabic` of 13:05 is 18.

Month and day names are English still, as CR-025 D7 has it. Word's own names in every language are in core-ts's `names.tsv` and
`names-2.tsv`; using them is a separate piece of work, not approved.

## 4. Letters

One letter for one letter always, by the language in effect on the run the field begins in, or the first run of a `w:fldSimple`: its own
`w:lang`, its styles' or the document's. None is US English.

- **Turkish and Azeri:** `i` is `İ`, and `I` is `ı`.
- **Greek:** a small letter's capital loses its accent, `ΑΝΟΙΞΗ`. A word's last sigma is `ς`.
- **German:** `ß` is `SS` after a letter, but not in Austria's.
- **Many older letters stay as they are.** Of Unicode's 1,450 small letters Word changes 605.

`FieldContext.language`, which nothing read before, is the language these go by for a caller of `evaluate`.

## 5. What isn't copied from Word

By the policy the user set on 2 January 2027 for all three engines: follow Word's choices, but don't copy a plain mistake of Word's, or a choice
that loses what the reader can't get back (the portfolio's `docs/words_mistakes_across_ports.md`). The tests name each and hold Word's answer
beside it.

| | Word | Here |
|---|---|---|
| A number from 0.5 up to 1 in a format of whole numbers | an error | 1 |
| `DollarText` of 14.999 | `fourteen and 00/100` | `fifteen and 00/100` |
| `DollarText` of -0.5 | `zero and 50/100` | Word's own error for an amount below zero |
| The accents of Latin letters in France's French and Greece's Greek | `ECOLE` | `ÉCOLE` |
| A last sigma at the very end of a text | `σ` | `ς` |
| Letters in a region Word doesn't know (`tr-CY`, `el-CY`), and in the bare tag `el` | no language's rules | the language's |

## 6. Left

- **`=` fields** aren't computed (CR-026), so the 28 of them in docx4j's round `caps-w1` keep their stored results. The other 224 of its 252 are
  Word's, where 213 were. The switches are ready for them: from the values of
  the 839 fields in `n1-words` and `n2-numerals` they write Word's text, but for section 5's 55.
- **The rest of `\#`**, docx4j's round `hash-w1` (2 January 2027): of its 599 cases 251 still differ from Word, where 440 did. Not approved, and
  not begun:
  - what a picture writes: a space for each `#` with no digit (`  14.55`), pictures in sections (`0;(0);zero`), which are refused, and `0%` of 1,234.5,
    which rounds a half to the even digit;
  - what a `DOCPROPERTY` reads: Word works its text out as it does any other's, so `3 and 4` is 7, where this takes the 3;
  - a property that is a number or a yes or no in the file (`vt:r8`, `vt:i4`, `vt:bool`), which isn't computed at all: its
    field keeps its stored result, with a picture or without. Word gives `14.5`, `7` and `Y`.
- **`w:caps` in the text model** is CR-029's. `upper_case` is ready for it.
- **Not asked of Word:** a bracket with no other (`1) 5`), words between a bracket and its number (`(page 5)`), and a leading `*` or `/`. The first two
  are read as if the odd bracket or the words weren't there, and the last leaves the text alone.
- **The warnings of WD 0.117's REQ-529**, `field.error_result` and `field.differs_from_word`, are not built.

## 7. Checked

- **`tests/text/test_field_switches.py`** holds all of it to Word's answers, each difference counted by its cause: 663 and 198 texts of letters,
  196 in 24 languages, 1,298 by language tag, 154 of `\* Caps` and `\* FirstCap`, 839 numbers, 89 sums, 37 texts under a picture, and 123 of switch
  order, of which one is a picture in sections, refused (section 6).
- **The letters are the same on Python 3.12, 3.13 and 3.14**, every character of Unicode compared. Python 3.14's tables have capitals for `ƛ` and `ɤ`, new in Unicode
  16.0, which would have differed; both are left as they are.
- **The full suite:** 16,963 passed. The one failure, `test_the_script_would_write_what_is_committed`, was there before: it compares with
  docx4j-core-ts's newest commit and doesn't fail in CI. `ƛ` and `ɤ` were settled while it ran, and the field tests were run again after.
- **After the first commit** (`4075033`) docx4j's round `hash-w1` showed three readings wrong, `$-5`, `1e3` and a text with no number under a picture. They were put
  right the same day, and every test of the text model, the tracked changes and the number readers run again.
- **Tests that changed with the behaviour:** `test_integer_readers.py`'s list of number conversions alone. Every earlier test of a switch passes as it was.
