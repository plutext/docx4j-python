# List numbers in seven formats and in English words (CR-033 section 17.4)

Two inputs of docx4j-core-ts's Word rounds of 1 January 2027, purpose-built, copied unedited the same day.

- `nf7-control.docx` (round `core-ts-number-formats`): a list in each of `decimal`, `lowerLetter`, `japaneseCounting`,
  `chineseCounting`, `hebrew1` and `thaiLetters`, 230 values each from 0 to 32766, every item ending in its value.
- `w5-en-us.docx` (round `core-ts-language`): 42 values from 0 to 32766 as `cardinalText`, `ordinalText` and `ordinal`
  labels in an en-US document. It also holds fields with number switches, which this package doesn't compute.

`<name>-word365.txt` is Word 16.0.20326.20440's text save of each, UTF-8, run twice and alike. Word opened both silently.
Word's labels in en-GB and en-AU documents are the same as in en-US ones.

`SHA1SUMS` holds the digests. Apache-2.0.
