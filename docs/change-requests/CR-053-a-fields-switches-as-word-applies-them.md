# CR-053: A field's `\*` switches as Word 365 applies them: words in capitals, letters by a language, numbers, and their order

**Status:** Done 2027-01-02, for 0.3.0 (the user, the same day: it was built on the branch `field-switches` for the release after, while 0.3.0 waited to be tagged). Sections 1 to 7 change nothing written to a file. Section 3.8 does,
and its Word check, the round `cr053-c`, passed the same day.
Approved by the user the same day: "yes" to fixing the number fault and porting the `\* Caps` rule with docx4j-core-ts's language and switch
handling, as local commits after 0.3.0, "yes" to starting before that on a separate branch, "yes" to fixing the remaining `\#` number
pictures and document property values on the same branch (section 3.5), "yes" to showing date properties as Word shows them and leaving a
text that is wholly a date as it is (section 3.6), and "yes" to Word's month and day names in every language, and the document's language's own short
date where a field has no picture, with the same few differences from Word as they approved for docx4j-core-ts (section 3.7), and "yes" to the same names in linked date
controls, with a Word check, which they approved running (section 3.8).

**Depends on:** nothing. docx4j-core-ts's CR-042 sections 13 and 14 (`73b94e5`) are the reference, and Word's answers in its rounds
`core-ts-names`, `core-ts-names-2` and `core-ts-japanese-2` the evidence.

## 0. Summary

Under `fields: update` the text model computes a field and applies its switches. Word's rounds of 1 and 2 January 2027 showed nine things
wrong with the switches.

| | Before (`0baefbc`) | Word, and now here |
|---|---|---|
| `\* ARABIC` or `\* Roman` on anything but a whole number | `1`, for 2.5, 12.75, `1,234` and `hello` alike | `3`, `13`, `1234`, `hello` |
| `\* Caps` on a word in capitals beside an apostrophe or a digit | `The Nasa's`, `The 1990s` | `The NASA's`, `The 1990S` |
| `\* Upper` and its like in Turkish, Azeri, Greek and German | English's letters | the language's: `İSTANBUL` |
| Number formats but those three (`CardText`, `OrdText`, `Ordinal`, `DollarText`, `Hex`, `Alphabetic`, `ArabicDash`) | the digits, as they were | `one hundred twenty-one` |
| A `\#` or `\@` picture after a `\*` | applied | Word's error |
| `\# "$#,##0.00;($#,##0.00)"` of -5 | `-5`, the picture ignored | `($   5.00)` |
| `DOCPROPERTY` of a number or a yes or no property | the stored result | `14.5`, `Y` |
| `DOCPROPERTY` of a date property, with a `\@` picture | `2027-12-08T02:05:06Z` | `8 December 2027` |
| Any date field in a German document, with a picture and without | `8. December 2027`, `12/8/2027 4:04:00 PM` | `8. Dezember 2027`, `08.12.2027 16:04:00` |

The first is a fault in 0.2.0, and was docx4j's too (fixed there in `e50b3c88e`). `cached`, the default, is unchanged: it shows the
result Word stored. So are files, but for date controls linked to a date (section 3.8): no field is written back by this package.

## 1. Where it is

- `docx4j_py/model/fields/formatting.py`: the switches. `worth_of`, `NumberSymbols` and `apply_switches_to_date` are new.
- `docx4j_py/model/fields/word_dates.py`: a date in a language, over two tables in `docx4j_py/resources/` (section 3.7).
- `docx4j_py/model/letter_case.py`: capital and small letters by a language, core-ts's `letterCase.mts`.
- `model/text/extractor.py` and `field_values.py`: the language of the field's own runs.
- `tests/text/test_field_switches.py` and `test_field_dates.py`, and Word's answers in `tests/fixtures/field-switches/`.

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

It is Word's answer in all 267 texts of five rounds. docx4j's `93a28354a` gives 259, and this package gave 231 before.

### 3.2 `\* FirstCap`

As before, but a fraction or a raised digit is passed over (`½Usa`), and a loose accent stops it.

### 3.3 Numbers

- **Every format but `DollarText` rounds to a whole number**, a half away from zero.
- **Past its limits** a format gives `Error! Number cannot be represented in specified format.`: `CardText` and `OrdText` from 0 to 999,999,
  `Roman` to 32,767, `Alphabetic` to 780, `Hex` to 65,535, the others to 2,147,483,647 either side of zero. Zero is a space in `Roman` and
  `Alphabetic`.
- **A text is worked out as a formula** (`worth_of`). Numbers with words, commas or colons between them are added, so `3 and 4` is 7
  and `10:30` is 40. `+ - * / ^ %` and brackets act. Brackets round a number alone make it negative, so `5 - (2)` is 7. A formula that can't be
  worked out (`5 -`, `1/0`, `12 * 1,5`) leaves the text as it is, and so do a sign after a currency sign (`$-5`, though `-$5` is -5) and a
  power of ten (`1e3`). Digits right after a letter on its own don't count, `T20`, but those of
  `USD14.55` do. All 89 cases of the round `core-ts-japanese-2` are Word's but the four of a text that is a date (section 3.6). Neither core-ts's
  nor docx4j's rule gave all of them when this was built.
- **A `\#` picture on a text** reads it the same way, and a text with no number stays as it is, where both gave `!Syntax Error`. So
  `REF Total \# "0.00"` reads `1,234.50`, and a `DOCPROPERTY` holding `3 and 4` is 7, where it took the 3 (section 3.5).
- **The symbols are the document's**, `w:decimalSymbol` and the group separator that goes with it.
- **Words are English's.** In any other language a field with `CardText`, `OrdText`, `Ordinal` or `DollarText` keeps the result Word stored.

### 3.4 Dates

`CREATEDATE`, `SAVEDATE` and the other date fields apply their `\*` switches, which they ignored. With no picture a number format changes
nothing. With one it writes the numbers of the date as shown: `\@ "HH:mm" \* Arabic` of 13:05 is 18.

Month and day names are in section 3.7.

### 3.5 Number pictures, and property values

The picture is now docx4j's own writer (17.3.8 and `5bb246c52`), where it was Java's `DecimalFormat`. All 599 fields of docx4j's round `hash-w1` are
Word's; 159 were before. But the 12 of them on `2027-12-08` were left as they are afterwards (section 3.6). Another 18 pictures from its rounds `cr089-at2` to `at4` are too.

- **Each `#` with no digit is a space:** `#,##0.00` of 14.55 is `  14.55`. After the point it is one only before another digit.
- **Sections, `positive;negative;zero`:** the second is for a number below zero and writes it without a sign, the third for zero. `;` was refused.
- **The sign** is the picture's own `-` or `+`, else goes before the first place, spaces and all: `-   5.00`, `$-1,234.50`.
- **A half is rounded away from zero:** `0%` of 14.5 is `15%`. It went to the even digit.
- **Any other character keeps its place**, counted from the point: `#,##0/00` of 1234568 is `1,234,5/68`. It was refused.
- **The symbols are the document's**, in the picture and in what it writes. An odd number of `'` is Word's "Error! Picture string contains unmatched quotes."
- **An `x` before the point** drops the digits to its left, as Microsoft describes it: `x##` of 222492 is `492`. docx4j still refuses one. Word was asked only about
  `x0.0` of 14.55, `14.6`.
- **A custom property that is a number or a yes or no** (`vt:r8`, `vt:i4`, `vt:bool`) has a value, `14.5`, `7` and `Y`, with a picture or without. `N` is by
  analogy. The point is the document's decimal symbol.
- **A plain number with a point** in a document whose decimal symbol is a comma is that number, `12.5`, as docx4j has it. To Word it may be two. Not asked.

### 3.6 Dates in properties and in texts

**A text that is wholly a date is left as it is** by every number format and every `\#` picture, where Word adds its numbers up: it makes 2007 of `2027-12-08` and 2028 of
`1 February 2027`. The user decided this on 2 January 2027, for docx4j first ("obviously a date, so it shouldn't be adding up numbers in that case!") and then for this package.

- The rule is docx4j's `TextWorth.isDate` (`510ad47ef`, `7f76463f4`), here `model/fields/date_texts.py`. The year has four digits, first or last, with `-`, `/` or `.`; or there is a day, a month's name
  and a year, in any language; or the Chinese, Japanese or Korean form. A time and a zone may follow.
- `8/12/27`, `10:30` and a date among other words are worked out as before, as Word does.
- The months' names come from `resources/month-names.txt`, 3,598 of them, which `scripts/generate_word_dates.py` writes. They are only for knowing a date, never for writing one.
- It holds for what a date field's own picture writes too: `CREATEDATE \@ "d MMMM yyyy" \* CardText` is the date.

**A property that is a date** is shown as Word shows it (docx4j-core-ts's round `core-ts-japanese-2`; its CR-042 section 14.7):

- **One the author added**, such as `Signed`, is a day with no time. The day is the one it falls on in the package's zone, `pkg.date_time_zone`: 13:00 UTC on 8 December is 9 December in Sydney.
  With a `\@` picture it is written in it, `8 December 2027`, any hours as 00. With none it is `12/8/2027`, or the document's language's own form (section 3.7).
- **`CreateTime`, `LastSavedTime` and `LastPrinted`** with no picture are `12/8/2027 4:04 PM`. Until now they were the file's own text. With one they were right already (CR-034 section 11.4).
- **Word writes a date with no picture in its computer's own format**, which a file doesn't say. This package goes by the document's language, as docx4j (`7f76463f4`)
  and core-ts do.
- **The stored result stays** where a picture can't be written here: one with Japanese, Chinese or Korean parts (`ggge`, `aaa`), an unquoted word, or in another script with no part of a date at all.
  185 of the round's 303 fields are of this kind, nearly all of them asked about East Asian dates.
- **A text ending in `Z`** with a `\@` picture is its own clock, no zone: `2027-12-08T20:05:06Z` is `8 December 2027 20:05:06`. The picture was ignored.

### 3.7 A date in every language

**With a `\@` picture, a date has Word's own month and day names** for the language of the field's own runs. They were English in every language.

- **The names are docx4j-core-ts's table**: what Word 365 wrote in 649 languages and regions in its rounds `core-ts-names` to `-3`, and Windows' own names where Word has none for the region. It is in
  `resources/word-date-names.tsv`, 112 KB, 630 languages and regions in 289 sets, and read when a field first asks.
- **A region that isn't in it** has the names of its nearest relative in the same script: `de-XX` has `de`'s. A language with none is written in English, as Kashmiri in Devanagari is.
- **A month after its day** has the form Word gives it there: Polish `1 lutego 2027`, but `luty 1`. In Lithuanian it has that form on either side.
- **French has `1er février`**, for one space and the long name alone: `1 févr.`, `1/février`.
- **AM and PM are Windows' own** for the language: `odp.` in Czech, and nothing at all in German.
- **The comma is `،`** in Arabic, Persian, Urdu and their like, and a hyphen is `–` in Hebrew and Yiddish.
- It holds for the built-in date fields, `DOCPROPERTY`, `DATE` and `TIME`, and a text that is a date (`QUOTE "2027-12-08" \@ "dddd"`).

**With no picture, a date is in a language's own short form**, from Windows' table as docx4j has it (`resources/windows-date-time-formats.tsv`, 574 cultures).

- **`CREATEDATE`, `SAVEDATE` and `PRINTDATE`** go by the document's default language, whatever their own text's is: `08.12.2027 16:04:00` in a German document, `8/12/2027 4:04:00 PM` in an
  Australian one. They were always in the US form. So a document in British or Australian English changes too.
- **A date property** is the same with its time to the minute, or with none (section 3.6).
- **`DATE` and `TIME`** go by their own text's language, else the document's: `01.01.2027` and `7:14 `, `1/1/2027` and `7:14 AM`. They were Java's `1/1/27`. Only `evaluate` computes them, never the text model.

**Two faults found in the picture reader**, both in 0.2.0:

- **A letter on both sides of a quoted text was lost the second time.** `dddd', den 'd. MMMM yyyy`, as German letters have it, gave `Montag, den . Februar 2027`. It gives `den 1. Februar` now, in a bound
  date control too. docx4j's `convertDatePattern` has the fault at `7f76463f4`.
- **An East Asian letter was read as one of Java's:** `E` gave a weekday and `aaa` AM or PM, where Word writes the year and the weekday. Such a field keeps its stored result.

`FieldContext.language` is the document's default language where the caller gives none, as docx4j's is; it was None. `FieldContext.document_language` is new.

### 3.8 Date controls

**A date control linked to a date has the same names** (`format_word_date`), when `apply_bindings()` fills it and when text is read. It had them in English, German, French and Turkish only, CLDR's, and
any other language was in English with a note (CR-014 Q10).

- **A Spanish control is `22 octubre 2026`**, a Polish one `czwartek, 22 października 2026`. German's short September is `Sep`, Word's, where it was `Sept`.
- **A control in Japanese, Korean, Chinese or Yi is in English**, as Word has it, though a field isn't.
- **A picture that writes nothing in its language** shows the value as stored: `am/pm` alone in German.
- **The note `binding.date_language_missing`** is now only for a language that neither Word nor Windows has names for.
- `w:fullDate` is as it was.

Word's answers are in its rounds `core-ts-language` and `core-ts-names`, in documents whose controls it filled itself: 838 controls, all as here but for section 5's. Each was filled by this package and read before
it was filled, with the same text.

`model/fields/date_names.py`, `resources/date-names.json` and `scripts/generate_date_names.py` are gone. `month-names.txt` is written by `scripts/generate_word_dates.py`.

**The Word check, the round `cr053-c`, passed on 2 January 2027** (Word 16.0.20326.20440, through the bridge, the user: "yes"). Five new documents with 215 controls that this package made and filled, each
opened and saved twice, both runs alike. All opened silently. Word's answers are in `tests/fixtures/field-switches/dates/cr053-c.tsv`.

| | Controls | Word's text |
|---|---|---|
| 43 languages in three pictures | 129 | the same in all |
| 24 pictures, and controls round a paragraph and in a cell | 30 | the same in 28; the other two are Thai, which Word has in English |
| Languages where section 5 differs on purpose | 22 | Word's own in 16, its misspellings among them |
| No `w:lid`, in a German document | 4 | English, by its computer's region, where this has the document's German; the numbers alone the same |
| The 30 with their links taken off | 30 | the same in all: Word doesn't rewrite an unlinked one |

- **Word writes a linked control again each time it opens the file**, so a reader may see its text in place of this package's in the second, third and fourth rows.
- **`w:fullDate` stays** in 183 of the 185 linked controls. It went from two, a Hebrew and a Persian date with the weekday. The link still has the date. Of the 30 unlinked, nine lost it, all with a
  weekday or in Thai, and two had it changed: an English one lost its time of day, and a Japanese one with its weekday (`2027年2月1日 Monday`) got 2 January 2027 for 1 February.
- **Why: Word swaps the day and the month.** The round `cr053-d` (the same day and build; 135 unlinked controls, seven languages, five dates, two runs alike, all silent) has other dates than that of the run.
  With a weekday in the picture, Word's save swaps every date that can be swapped in Japanese, Chinese and US numbers (4 March 2027 becomes 3 April), drops the Korean ones and the German February and
  March, and elsewhere keeps the day and loses the time. All 55 with no weekday are kept whole. No text changed. It fits Word reading the text again by its computer's region, Australia here, which no
  other region has been tried to confirm. It is WD-023 in the portfolio's `docs/word_defects.md`. So in a file Word has saved, trust an unlinked control's text over its `w:fullDate`.
- **Word puts the language's comma or hyphen into `w:dateFormat` itself**, `dddd، d MMMM yyyy` and `d–M–yyyy`. Read again here, they give the same text.
- **Word takes a region it doesn't know out of the file**: `de-BE`, `fr-BF`, `el-CY` and `tr-CY` come back as `<w:lid/>` with no language.

## 4. Letters

One letter for one letter always, by the language in effect on the run the field begins in, or the first run of a `w:fldSimple`: its own
`w:lang`, its styles' or the document's. None is US English.

- **Turkish and Azeri:** `i` is `İ`, and `I` is `ı`.
- **Greek:** a small letter's capital loses its accent, `ΑΝΟΙΞΗ`. A word's last sigma is `ς`.
- **German:** `ß` is `SS` after a letter, but not in Austria's.
- **Many older letters stay as they are.** Of Unicode's 1,450 small letters Word changes 605.

`FieldContext.language` is the language these go by for a caller of `evaluate`.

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
| A text that is wholly a date, in a number format (section 3.6) | its numbers added up, 2007 | the date |
| A property that is a date, in a number format | 0 | the date |
| A date property before 1900, with a picture | the picture ignored | the date in the picture, as the user decided for docx4j-core-ts |
| A property stored as a `vt:date`, which Word doesn't write | `Error! Unknown document property name.` | its date, as in core-ts |
| A date in a region Word doesn't know (233 of them, such as `de-BE`, `fr-BF`, `el-CY`), and in Thailand's Thai | the names of the language Word's own user edits in | the region's own, or its language's |
| Croatian months | `veljače 2027`, or `2 veljača` in `hr-BA` and `hr` | `veljača 2027`, `2 veljače` |
| Four Belarusian months after a day, June and July in Turkmen, and January in Azeri's Cyrillic | misspelt | spelt right, by Windows' own table and CLDR |
| The months of Pashto in Afghanistan | another calendar's | the Gregorian ones |
| Letters in a region Word doesn't know (`tr-CY`, `el-CY`), and in the bare tag `el` | no language's rules | the language's |

## 6. Left

- **`tt` in a date control** is AM or PM here, .NET's reading, kept from before CR-014. Word writes the two letters as they are, `4:04 tt` (docx4j-core-ts's round `core-ts-japanese-2`). Not changed: nobody has been asked.
- **Japanese, Chinese and Korean parts of a picture**, `ggge年M月d日` and the like, keep the field's stored result, and a linked date control shows its value as stored, with a note. docx4j-core-ts writes them (its CR-042 section 14.6).
- **Twelve languages** that neither Word nor Windows has names for, but CLDR has (Abkhaz, Venetian, Silesian and others), are in English here. docx4j and docx4j-core-ts have CLDR's.
- **`=` fields** aren't computed (CR-026), so the 28 of them in docx4j's round `caps-w1` keep their stored results. The other 224 of its 252 are
  Word's, where 213 were. The switches are ready for them: from the values of
  the 839 fields in `n1-words` and `n2-numerals` they write Word's text, but for section 5's 55.
- **Digits after a letter** were asked of Word only as `T20`, in two texts. Here, as in docx4j-core-ts, it is one letter of A to Z on its own, as in a cell's name.
- **Not asked of Word about a `\#` picture:** what `+` and `-` write for a number that isn't negative (nothing here, as in docx4j; Microsoft's own
  description says a plus sign for `+`, and a space for `-`); spaces at the end of a number, which aren't written; and an `x` before the point that the number doesn't reach, which is refused.
- **A number property past 1E15 or under 1E-4**, and a custom property of any type but text, a date, `vt:r8`, `vt:i4` and `vt:bool`, keep the field's stored
  result. Word itself makes no others from its properties dialog.
- **`w:caps` in the text model** is CR-029's. `upper_case` is ready for it.
- **Not asked of Word:** a bracket with no other (`1) 5`), words between a bracket and its number (`(page 5)`), and a leading `*` or `/`. The first two
  are read as if the odd bracket or the words weren't there, and the last leaves the text alone.
- **The warnings of WD 0.117's REQ-529**, `field.error_result` and `field.differs_from_word`, are not built.

## 7. Checked

- **`tests/text/test_field_switches.py`** holds all of it to Word's answers, each difference counted by its cause: 663 and 198 texts of letters,
  196 in 24 languages, 1,298 by language tag, 154 of `\* Caps` and `\* FirstCap`, 839 numbers, 89 sums, 123 of switch
  order, 617 number pictures and 303 property fields.
- **`tests/text/test_field_dates.py`** holds 46,728 names in 649 languages and regions to Word's, 1,078 fields in its pictures and 90 in fifteen languages, each difference counted by its cause. It holds as many names, and 838 controls, for section 3.8.
- **Against docx4j-core-ts's own code** (`ce04fb5`), 60,000 made-up dates in every language of the two tables: the three short forms are the same in all, and the pictures but for
  section 6's languages and made-up tags and letters.
- **The letters are the same on Python 3.12, 3.13 and 3.14**, every character of Unicode compared. Python 3.14's tables have capitals for `ƛ` and `ɤ`, new in Unicode
  16.0, which would have differed; both are left as they are.
- **The full suite, at the first commit:** 16,963 passed. The one failure, `test_the_script_would_write_what_is_committed`, was there before: it compares with
  docx4j-core-ts's newest commit and doesn't fail in CI. `ƛ` and `ɤ` were settled while it ran, and the field tests were run again after.
- **After the first commit** (`4075033`) docx4j's round `hash-w1` showed three readings wrong, `$-5`, `1e3` and a text with no number under a picture. They were put
  right the same day, and every test of the text model, the tracked changes and the number readers run again.
- **The full suite, with section 3.5:** 17,003 passed. Two failed: the same test as before, and a timing test of the parse, `test_the_list_check_leaves_the_parse_within_ten_percent`,
  on a busy machine. Run by turns six times each, it missed its limit three times on the branch and four on `main`, which has none of this.
- **The full suite, with section 3.6:** 17,050 passed, and the one known failure.
- **The full suite, with section 3.7:** 17,101 passed, and the one known failure. One new test expected two-digit minutes of Yoruba, whose own pattern has one; it was put right during the run, and
  every test of the text model passes since.
- **The full suite, with section 3.8:** 17,116 passed. Two failed: the known one, and the timing test again, on a busy machine; run alone it passed four times of four.
- **The pictures (section 3.5)** were also compared with docx4j-core-ts's writer, a port of docx4j's 17.3.8, on 60,000 made-up pictures: they differ in the sign's place,
  the rounding of a half and an `x` before the point, and nothing else.
- **Tests that changed with the behaviour:** `test_integer_readers.py`'s list of number conversions; and in `test_fields.py` docx4j's table of numeric cases, 13 of them
  now as docx4j's own test has them at `5bb246c52`, and its two with an `x` before the point, which it refuses. For section 3.6, the four tests
  that held a built-in date with no picture, or a text with a `Z`, to the file's own text. For section 3.7, docx4j's French
  date, which was held to English, and the US forms of `DATE` and an empty picture. Every other earlier test of a switch passes as it was.
