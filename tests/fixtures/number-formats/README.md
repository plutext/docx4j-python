# List numbers in many formats, in English words, and in legal style (CR-033 section 17.4)

Eight inputs of Word rounds of 1 January 2027, docx4j-core-ts's and docx4j's, purpose-built, copied unedited the same day.

- `nf7-control.docx` (round `core-ts-number-formats`): a list in each of `decimal`, `lowerLetter`, `japaneseCounting`,
  `chineseCounting`, `hebrew1` and `thaiLetters`, 230 values each from 0 to 32766, every item ending in its value.
- `nf1-counting-a.docx`, `nf2-counting-b.docx` (the same round): fourteen more counting formats, 347 values each.
  `ideographDigital`, `ideographLegalTraditional` and `taiwaneseCountingThousand` have a formatter here.
- `nw1-letters.docx`, `nw2-counted.docx`, `nw3-words.docx` (core-ts's second round, `core-ts-numfmt-2`): `upperLetter`,
  `russianLower`, `russianUpper`, `arabicAlpha` and `chicago`, 673 values each; `decimalEnclosedCircle`,
  `decimalEnclosedCircleChinese`, `decimalZero`, `numberInDash`, `hex`, `ordinal`, `chineseCountingThousand`,
  `chineseLegalSimplified`, `lowerRoman`, `upperRoman`, `cardinalText` and `ordinalText`, 356 each; from 0 to 32766.
- `w5-en-us.docx` (round `core-ts-language`): 42 values from 0 to 32766 as `cardinalText`, `ordinalText` and `ordinal`
  labels in an en-US document. It also holds fields with number switches, which this package doesn't compute.
- `lg-own-formats.docx` (docx4j's round `cr043-tw1`): two-level lists whose second level has `w:isLgl`, in many formats.

`<name>-word365.txt` is Word 16.0.20326.20440's text save of each, UTF-8, run twice and alike. Word opened them all silently.
Word's labels in en-GB and en-AU documents are the same as in en-US ones.

`SHA1SUMS` holds the digests. Apache-2.0.
