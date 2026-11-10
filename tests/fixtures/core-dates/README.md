# The core-dates round: the date and revision fields over a missing core properties part

CR-034 section 10's Word measurement (the user, 2026-11-10: "CR-034 Q3 perform the Word measurement"), the oracle of
CR-034 Phase A's `tests/text/test_absent_or_unreadable_parts.py` for the core part cut (`cd-02`) and named by no
relationship (`cd-04`), and for `cd-00`'s `\@` lines (section 11.4, Q9).

Six packages built by `out/core-dates-word-check/build.py` (git-ignored, not copied), each with the same 15 fields
(TITLE, CREATEDATE, SAVEDATE, PRINTDATE, each date with and without `\@ "yyyy-MM-dd HH:mm:ss"`, REVNUM, DOCPROPERTY
CreateTime with and without the picture, LastSavedTime, LastPrinted, RevisionNumber, Company and Custom1), every field a
`w:fldSimple` marked `w:dirty` with a cached result `<NAME>_STALE`, one paragraph each, `name: result |`.

| File | The core properties part |
|---|---|
| `cd-00-control.docx` | Whole: `dcterms:created` 2001-02-03T04:05:06Z, `modified` 2002-03-04T05:06:07Z, `cp:lastPrinted` 2003-04-05T06:07:08Z, `cp:revision` 42, a title; app and custom parts |
| `cd-01-core-absent.docx` | Absent: no part, relationship or `Override` |
| `cd-02-core-cut.docx` | Cut early, as docx4j's `broken-part-core.docx` cuts it (Word repairs it; every other file opened silently) |
| `cd-03-core-no-dates.docx` | Present, with a title and no dates or revision |
| `cd-04-core-orphan.docx` | Present with its `Override`, and no relationship naming it |
| `cd-05-no-properties.docx` | No core, app or custom part at all |

Beside each input, Word's saves of it from the round's first run (`-a`; the `-b` run agreed but for the time of
opening):

- `<name>-word365.docx`: Word's `.docx` save (the bridge's `<name>.word.docx`). Word writes a new core part, its dates
  the time of the save, so it is not the oracle for these fields.
- `<name>-word365.txt`: Word's text save (the bridge's `<name>.txt`), **in Windows-1252**, with CRLF line ends (every
  byte of these six is ASCII).

Word 16.0.20326.20232, through the bridge at `ed94a27`, on 2026-11-10; the VM in UTC+11 with its locale en-AU, so
Word's default dates are day first (`3/02/2001 3:05 PM`) and its time of opening `10/11/2026 2:02 PM`. "Update
fields?" answered Yes. The inputs are the bytes the round sent (each compared with the bridge's copy of its job's
input); the outputs are copied unedited from the share's `cd-*-a/` folders.

`SHA1SUMS` lists the 18 files (`sha1sum -c SHA1SUMS`); this README is not among them.
