# docx4j's absent-properties round: a property field with no value

CR-034 Phase A's oracle (`tests/text/test_absent_or_unreadable_parts.py`, the port of docx4j's
`AbsentPropertyFieldsTest`): six packages holding the same 36 property fields, each `w:dirty` with a stale cached
result of its own, and Word 365's saves of them with "update fields?" answered Yes. Word goes by the property, not the
part: a part present with nothing in it reads in every field as the part gone (the WD's NOTE of 7 November 2026 to
0.72 (4); CR-034 section 11).

**Copied unedited** from `../docx4j/docx4j-core-tests/src/test/resources/fields/cr067-absent-properties/` at
`6e6483a0f` (docx4j CR-067 section 16, D36, on `VERSION_17_3_6`; Apache-2.0), the folder's only commit, by
`git archive 6e6483a0f <dir> | tar -x` into a scratch directory, then into place (CR-034 Phase A, 2026-11-10).
docx4j's README is `docx4j-README.md` here, unedited; it says what each file is. The builder,
`build_absent_properties.py`, and the bridge reader, `read_absent_properties.py`, are copied with the rest and not run.

- `fp-00-control.docx` to `fp-05-properties-missing.docx`: the inputs (core, application and custom parts; one gone;
  all three gone; all three there and empty).
- `<name>-word365.docx` and `<name>-word365.txt`: Word 16.0.20326.20232's saves, through the bridge, round
  `absent-properties`; the `.txt` is UTF-8 with CRLF line ends, as docx4j reads it.

`SHA1SUMS` lists the 21 files copied (`sha1sum -c SHA1SUMS`); this README is not among them. Each file's git blob id
(`git hash-object`) is the one `git ls-tree 6e6483a0f` gives for it in docx4j (`docx4j-README.md`'s is `README.md`'s),
checked when copied.
