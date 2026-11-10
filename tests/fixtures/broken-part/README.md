# docx4j's broken-part family: one document, and the same with one part broken in one way

CR-033 Phase D's oracle (`tests/openpackaging/test_relationships_cut.py`): `broken-part-document-rels.docx` and
`broken-part-package-rels.docx`, a relationships part not well formed, read as far as its error under
`LoadOptions(repair="word")`, against Word 365's saves of them (`-word365.docx`, `-word365-utf8.txt`) and rows 119 and
120 of `expected-tokens.tsv` and `expected-findings.tsv`. **CR-034 reads the same copy** (its section 5.1): Phase A
the properties files (rows 115 to 117), Phase B the numbering files against Word's text saves (rows 103, 104 and 107
to 109), in `tests/text/test_absent_or_unreadable_parts.py`; CR-029 will read the caps runs. The whole family is copied
so that each reads it from here.

**Copied unedited** from `../docx4j/docx4j-core-tests/src/test/resources/text-extraction/broken-part/` at `6e6483a0f`,
docx4j's latest commit touching the folder on 2026-11-10 (CR-067 section 16, on `VERSION_17_3_6`;
Apache-2.0), by `git archive 6e6483a0f <dir> | tar -x` into a scratch directory, then into place (CR-033 Phase D,
2026-11-10). docx4j's README is `docx4j-README.md` here, unedited; it says what each file is, what Word read of each
and what the two TSVs hold. The builder, `build_broken_part.py`, is copied with the rest and not run.

`SHA1SUMS` lists the 63 files copied (`sha1sum -c SHA1SUMS`); this README is not among them. Each file's git blob id
(`git hash-object`) is the one `git ls-tree 6e6483a0f` gives for it in docx4j (`docx4j-README.md`'s is `README.md`'s),
checked when copied.
