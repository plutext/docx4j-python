# A count of 0, legal-style numbers and a start of -1 (CR-033 section 17.3)

Three inputs of the docx4j-portfolio Word round `wd116` (2026-12-31), purpose-built, copied unedited the same day.

- `zero-formats.docx`: 59 lists, one for each number format, every one starting at 0 with three items, the last two in custom formats.
- `zero-inherited.docx`: lists of two levels, the first from 0 in six formats, with `w:isLgl` on the second level and without.
- `st4-minus.docx`: a level whose `w:start` is -1, after a list that is sound.

`<name>-word365.txt` is Word 16.0.20326.20440's text save of each, UTF-8, run twice and alike. Word opened all three silently.

`SHA1SUMS` holds the digests. Apache-2.0.
