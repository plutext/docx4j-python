# The portfolio's `symex1` round: Word's emoji, `w16se:symEx`, and how Word reads it as text

The oracle for WD REQ-601's `w16se:symEx` clause (since WD 0.104) in this repository's text model and content API
(`tests/text/test_symex.py`, `tests/content/test_emoji_items.py`).

**The round.** `symex1`, run on the portfolio's Word bridge (bridge `958f35f`) on Word 365 16.0.20326.20318 (Windows),
28 November 2026, 09:01:50 to 09:03:01 AEDT. All 5 jobs, the controls `symex1-mu-control-a` and `-b` included, opened
silently and completed with no repair (the VM's message 452).

**The probes** are purpose-built for docx4j's session, in made-up text; no corpus document is here. Each was built by
docx4j 17.3.7 (the comment in each `document.xml` says so), and their core and extended properties parts are empty (no
author, no dates). Word's saves carry `lastModifiedBy` "Author A", the VM's neutral name. The first paragraph of each is
`symex1 <file name>`; each case after it is `<label>[` + a run + `]`.

| File | What it is |
|---|---|
| `s01-resave-plain.docx` | Emoji as plain text in `w:t`, no font: U+1F600, U+263A, U+2764 U+FE0F, a skin tone, a ZWJ family, a flag, a keycap, two in one run |
| `s02-resave-emojifont.docx` | The same, each run in Segoe UI Emoji |
| `s03-read-choice.docx` | Word's own form: each run an `mc:AlternateContent` whose `Choice Requires="w16se"` holds a `w16se:symEx` and whose `Fallback` holds other text (`fbA` to `fbF`), so the text says which branch Word read. `char` "1F600", "1f600", "0001F600", "2764", two in one `Choice` ("1F44D" then "1F3FD"), and Wingdings "F04A" |
| `*.word.docx` | Word's save of each. s03's writes every `char` in upper case with no leading zeros ("1F600"), each `Fallback` as the character itself, the two in one `Choice` as two runs, and each run's `w:rFonts` inside an `mc:AlternateContent` (`Requires="w16se"`) in its `w:rPr` (CR-042's case). s01's and s02's hold no `w16se:symEx`: the emoji stay plain text, their runs re-split at U+FE0F, U+200D and U+20E3 |
| `*.utf8.txt` | Word's UTF-8 text save of each: a byte order mark, CRLF line ends, the header line first. s03's gives the `Choice` every time, never the `Fallback` |

Copied unedited from the bridge share, `bridge/portfolio/<name>/`, on 2026-12-22, with the leave of docx4j-76 (the round
was staged for docx4j), relayed by the coordinating session. The inputs' SHA-256 match `bridge/staging/symex1.sha256`, and each Word output's matches its
job's `result.json`. The `result.json` files are not copied; they are on the share, sha1 `18113376…` (s01), `354b79f9…`
(s02) and `f3459c6a…` (s03), each `"opened": "silent"` with no dialogs and no problems. s03's PDF stays on the share: it
embeds subsets of Word's fonts, and this repository commits none under `tests/fixtures/`. `SHA1SUMS` holds the nine
files copied.
