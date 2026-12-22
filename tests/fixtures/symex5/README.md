# The portfolio's `symex5` round: Word's form of an emoji in a tracked change

The oracle for a deleted emoji's text in this repository's content API and revisions engine: Word writes an emoji's
`mc:Fallback` as `w:delText` in a deletion and as `w:t` everywhere else (`tests/content/test_emoji_deletion.py`,
`tests/revisions/test_emoji_resolution.py`; CR-042 section 10.6, the fix made outside a CR).

**The round.** `symex5`, run for docx4j on the portfolio's Word bridge (bridge `958f35f`) on Word 365
16.0.20326.20440 (Windows), 22 December 2026, 13:48:38 to 13:51:47 AEDT: the controls `symex5-control-a` and `-b`
either side of the one job, `symex5-1-deleted-emoji`. The job ran the golden script (sha256
`7d70062a5d3663548a84bd522eeab836f6802118eee09af12ed837da306e34c4`) with `ShowMarkup` inline and `UpdateFields`
false, so Word showed every revision inline, updated no field, saved the document back as `.docx` and exported a PDF.
It exited 0 with no dialogs, no problems and no repair (its `result.json`: `"dialogs": []`, `"problems": []`,
`"complete": true`), and Word changed no revision: it re-saved each one in its own form.

**The probe** is purpose-built for docx4j's session, in made-up text; no corpus document is here. It was built by
docx4j's `build.py` (in the scratch archive, `~/claude-scratch-archive/docx4j/symex5-src/build.py`, whose docstring
lists the cases), as a zip of six parts with no properties parts: no author but the revisions' own, "Probe A" for each
deletion and move and "Probe B" for each insertion, every `w:date` `2026-12-22T00:00:00Z`. Word's save carries
`lastModifiedBy` "Author A", the VM's neutral name. Each emoji run is Word's own form from `symex1` (s03's save): the
`w:rPr` holds its `w:rFonts` (Segoe UI Emoji) inside an `mc:AlternateContent` (`Requires="w16se"`), and the content an
`mc:AlternateContent` whose `Choice Requires="w16se"` holds `<w16se:symEx w16se:font="Segoe UI Emoji"
w16se:char="1F600"/>` and whose `Fallback` holds U+1F600 as text. The first paragraph is `symex5: an emoji in a tracked
change`; each case after it is `<label> [` + the case + `]`.

| Case | The input | Word's save |
|---|---|---|
| E0 | an emoji, untracked (the control) | Fallback `w:t`, unchanged |
| E1 | an emoji in a `w:ins` | Fallback `w:t`, unchanged |
| E2 | an emoji in a `w:del`, its Fallback `w:t` (what docx4j and this package wrote) | **Fallback `w:delText`** |
| E3 | an emoji in a `w:del`, its Fallback `w:delText` | unchanged |
| E4 | an emoji in a `w:del`, its Fallback `w:t` holding `#` | **`w:delText` of the emoji**: Word rewrites the Fallback from the Choice |
| E5 | an emoji moved: a `w:moveFrom` and a `w:moveTo`, with their ranges, each Fallback `w:t` | both keep `w:t`: a move's halves are not renamed |
| E6 | an emoji as plain text deleted, `w:delText` with no `w16se:symEx` | unchanged; no `w16se:symEx` added |
| E7 | a `w:ins` (Probe B) around a `w:del` (Probe A) around an emoji, its Fallback `w:t` | **Fallback `w:delText`** |

In every case Word kept the `mc:Choice` and the `w:rPr`'s `mc:AlternateContent` as they were. It renumbered the
revisions' ids from 0 and added nothing else to a run.

| File | What it is |
|---|---|
| `symex5-deleted-emoji.docx` | the input, as staged: the job folder's `symex5-deleted-emoji.docx`, sha256 `32ed767182c77aecf1c8a7fa805447da4475aa2173a841d4a6c9a362304bd5b6`, matching the round's `symex5.sha256` |
| `symex5-deleted-emoji.word.docx` | Word's save of it, the job's `golden/resaved__symex5-deleted-emoji.docx`, sha256 `b54585b3a39cc1ebb5c3ffb52425cf217e40367813104a6ea0939cf0b5e19294`, matching the job's `result.json` |

Copied unedited from the round's results in the scratch archive
(`~/claude-scratch-archive/docx4j/symex5-results/symex5-1-deleted-emoji/`) on 2026-12-22, with the leave of docx4j-76:
"These are purpose-built inputs, so the files can be fixtures on the same terms as symex1's". The `result.json` is not
copied; it is in the scratch archive, sha1 `3829e4f80c183b8aee4048403f530ca7bbf5a971`. The PDF stays there too: it
embeds subsets of Word's fonts, and this repository commits none under `tests/fixtures/`. `SHA1SUMS` holds the two
files copied.

docx4j made the same fix from the same round in `d9ed3e000` (`Resolver.deleteText` and `restoreText`, and
docx4j-diffx's `Differencer.markRuns`: each branch of a run's `mc:AlternateContent` renamed, a move's halves not).
