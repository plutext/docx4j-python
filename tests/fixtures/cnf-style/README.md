# `w:cnfStyle` in ISO's form, the twelve attributes with no `w:val` (CR-033 section 16)

`attributes-only.docx` is docx4j's, copied unedited on 2026-12-29 from
`docx4j-core-tests/src/test/resources/cnfStyle/` at `56c8370a4` (docx4j CR-088 part 2). It is the
input of probe p03 of docx4j's Word round `cr088-w1`, the same bytes. It holds three captioned tables: the twelve
attributes alone and right, alone and wrong (naming the wrong row and column), and no `w:cnfStyle`. Word opened it
silently and drew all three alike, by position.
docx4j's `attributes-strict.docx`, the same in a Strict document, isn't here: this package doesn't read Strict ones.

`SHA1SUMS` holds its digest as copied. Apache-2.0, as docx4j's.
