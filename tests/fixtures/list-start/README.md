# A list level with no `w:start` (CR-033 section 17.2)

`ask-start.docx` is this package's own, `out/cr033-l/build.py`'s, copied unedited: the input of its Word round `cr033-l`
(2026-12-31). 40 lists, each after a caption saying what it is: a level with no `w:start`, and with one of 0, 1 and 2, in decimal, a
custom format, letters and Roman numerals; the same at a second level, and at both, with an item of the first before it and with none;
and none under a `w:startOverride` and in an overriding `w:lvl`.

`ask-start-word365.txt` is Word 16.0.20326.20440's text save of it, UTF-8, run twice and alike: 152 lines, each item with its label.
Word opened it silently, and its PDF has the same labels.

`SHA1SUMS` holds the digests. Apache-2.0.
