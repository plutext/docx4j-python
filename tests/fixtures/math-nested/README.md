# A deletion inside an insertion in an equation, as Word 365 writes it (CR-050)

Word's own saves, unedited, from two of docx4j's Word rounds, copied with docx4j's leave of 22 December 2026. The
probes are purpose-built (authors "Probe A" and "Probe B"; Word's `lastModifiedBy` is the bridge's neutral "Author A").
Each job's `result.json` gives its Word as `16.0.20326.20440` (Windows) and says `"complete": true`.

| File | Round | Nested in a run | Nested in a structure's `m:ctrlPr` |
|---|---|---|---|
| `resaved__mathrev-wrappers.docx` | `mathrev-w1`, 20 December 2026 | 1 | 0 |
| `resaved__mathrev2-nested.docx` | `mathrev-w2`, 22 December 2026 | 3 | 3 |
| `resaved__mathrev2-outer.docx` | `mathrev-w2`, 22 December 2026 | 5 | 3 |

- **In a run**, maths one author inserted and another deleted is `<m:r><w:ins B><w:del A>…</w:del></w:ins></m:r>`.
- **In a structure**, its `m:ctrlPr` holds `<w:ins B><w:del A><w:rPr/></w:del></w:ins>`: ECMA-376's `CT_MathCtrlIns`.

Word draws both as deleted. What Word leaves after Accept All and Reject All is not in these rounds.

`SHA1SUMS` lists the three files. The tests are `tests/revisions/test_math_nested.py`.
