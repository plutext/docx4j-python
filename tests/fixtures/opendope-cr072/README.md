# Bound content controls and what Word shows for them (docx4j CR-072)

CR-014 phase 1d's oracle (`tests/text/test_bound_controls.py`), with the five files of `../opendope-cr058/`.

**Copied unedited** from `../docx4j/docx4j-core-tests/src/test/resources/OpenDoPE/` on branch `VERSION_17_3_10` (Apache-2.0;
docx4j's commits are the ones that last touched each file). Each but `typed-controls.docx` is one of docx4j-portfolio's
`bind-fun` probes under another name:

| File | docx4j commit | The probe |
|---|---|---|
| `typed-controls.docx` | `24642aa59` | none: docx4j's own form of `bind-typed`, which declares its prefix |
| `typed-controls-p-prefix.docx` | `64ebb9ae9` | `bind-typed`: a date, a drop-down list, a combo box and a check box |
| `bind-rich-explicit.docx` | `ff218c2e7` | itself: `w:richText` in a line and round a block, no type, and two combo boxes |
| `bind-rich-flatopc.docx` | `ff218c2e7` | itself: an untyped control bound by `w:dataBinding` to flat OPC, which Word shows as characters |
| `w15-repeating-section-three-items.docx` | `f62314d3b` | `bind-repeating-ns0`: one stored item, three nodes |
| `w15-repeating-section-zero-items.docx` | `f62314d3b` | `bind-repeating-zero`: one stored item, no node |

**From the portfolio's probes themselves**, made by its builder and holding made-up values: `bind-repeating.docx` (the same
section under a prefix Word rewrites), `bind-props.docx` (the document properties and the cover page's) and
`opendope-template.docx`.

**From docx4j's Word round `delcount-w2`** (2026-12-29), its inputs as given to Word: `sm1-more-items-than-nodes.docx` (three
stored items, two nodes) and `sm2-w15-rich-binding.docx` (a rich-text control bound by `w15:dataBinding`).

`word.json` is the text of Word 365's own save of each, and of the five in `../opendope-cr058/`, as this package reads it with
`bindings="surface"`: a list of lines by fixture. Word ran the probes on 22 October to 2 November 2026 on a machine at UTC+11.
Word's saves aren't here. The test names the lines that differ, and why.

`SHA1SUMS` lists the inputs.
