# A content control bound to one value round other content controls (CR-049)

The 24 `.docx` are the inputs of Word round `cr014-nc` (2026-12-30), as they were given to Word. The outer control's node holds
`OUTERNEW` and the inner one's `INNERNEW` (`SECONDNEW` where there are two); what they stored is `OUTPRE`, `INNEROLD` and `OUTPOST`. The first part
of a name is what the outer control is round (`run`, `para`, `paras`, `block`, `cell`, `row`, `tbl`), the second its type. In `parent-para` the outer
one is bound to the element holding the inner one's node, in `same-para` the text is the value already, and in the `w15-` files it is
bound by `w15:dataBinding`.

`word.tsv` is what Word 16.0.20326 did, run twice and alike: whether it opened the file silently or repaired it, and the text of its save,
as `docx4j_py.model.text.extract(..., bindings="surface")` reads it. Word's saves aren't here.

`SHA1SUMS` holds the inputs' digests. Built by `out/cr014-nc/build.py` around docx4j-core-ts's `56d-untyped-table.docx`, whose
styles, settings and theme they keep. Apache-2.0.
