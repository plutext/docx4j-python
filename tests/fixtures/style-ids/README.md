# Style ids of Word's other languages

Eight inputs of the Word round `styleids-w1` (2026-12-29, Word 16.0.20326.20440), built from scratch by the docx4j session's
`build.py` and copied here unedited. No corpus document is involved. The base has German Word's ids: Normal is `Standard`
(Courier New 14 pt, green, over document defaults of Arial 10 pt), heading 2 is `berschrift2`, Normal Table is
`NormaleTabelle`. All opened silently. What Word does with each is in CR-051 section 3.1.

| File | Holds |
|---|---|
| `b0-german` | the base: body text, a heading 2 and a table with no style |
| `p1-case` | styles named "Heading 2" and "Caption", in that case |
| `p2-lowercase-normal` | styles named "normal" and "normal table" |
| `p3-comma-and-aliases` | "heading 2,h2", and "heading 3" with a `w:aliases` |
| `p4-another-type` | a character style named "heading 2" |
| `q1-dangling-base` | a List Bullet based on `Normal`, which nothing defines: Word draws it in Arial 10 pt |
| `q2-base-mapped` | a List Bullet based on `Standard`: Word draws it in Courier New 14 pt |
| `g2-list-copied` | round `styleids-w3`'s, copied the same way: List Bullet under two ids, `Aufzhlungszeichen` and `ListBullet`, the list's level naming the first. Word bullets both |
| `q4-id-taken` | a custom style "My Heading" of id `Heading2`, and heading 2 under `Heading21` |
