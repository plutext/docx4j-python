# Bound content controls in the branches of an mc:AlternateContent and in text boxes (CR-049)

The 8 `.docx` are inputs of Word round `cr049-w1` (2026-12-29), as they were given to Word. Each control is bound to a node of
`NEWVALUE` and shows old text: `OLDC` in the `mc:Choice`, or where there is no choice, and `OLDF` in the `mc:Fallback`.

- `mc-block`, `mc-cell`, `mc-run`: a control in each branch of an element between blocks, among a row's cells and among a
  paragraph's runs.
- `box-pair`, `box-pair-run`: Word's pair, a DrawingML text box and its VML copy, the control round a paragraph or in one.
- `box-pair-two`: the same, the control holding two paragraphs.
- `box-dml`, `box-vml`: one text box, DrawingML or VML.

`word.tsv` is what Word 16.0.20326 did, run twice and the same but for its random shape ids: whether the file opened silently or
needed repair, and the text of each control in Word's own save, `|` between controls. Word's saves aren't here.

`SHA1SUMS` holds the inputs' digests. Built by `out/cr049-w1/build.py` around docx4j-core-ts's `56d-untyped-table.docx`, whose
styles, settings and theme they keep. Apache-2.0.
