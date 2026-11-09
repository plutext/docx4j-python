# core-ts's Word check 76: an element Word doesn't know inside a `w:t`, and Word 365's saves

CR-030 section 11's oracle (`tests/openpackaging/test_br_outside_run.py`), and CR-037's (`tests/openpackaging/test_read_through.py`).

**Copied unedited** on 2026-11-05 from docx4j-core-ts's check 76 (its CR-026 section 4, CR-021 section 11; `33bae48`).
The sources are `test/fixtures/check76/build.mjs`'s, from the share's `__tmp/76/`; Word's saves are core-ts's
`test/check76/`, each matching its `manifest.json`.

| File | What is inside the middle paragraph's `w:t` | Word 365 reads, with no message |
|---|---|---|
| `76m-ignorable-in-t.docx` | an empty `ext:opaque`, `ext` in `mc:Ignorable` | `TARGET TEXT` |
| `76n-ignorable-with-text-in-t.docx` | `ext:opaque` holding `HIDDEN WORDS`, ignorable | `TARGET TEXT`, the words gone |
| `76u-madeup-with-text-in-t.docx` | `w:madeUp` holding `HIDDEN WORDS` | `TARGET TEXT`, the words gone |
| `76w-ignorable-holding-a-break-in-t.docx` | `ext:opaque` holding a `w:br`, ignorable | `TARGET TEXT`, no break |
| `76z-tab-in-t.docx` | a `w:tab` | `TARGETTEXT`, no tab |
| `*-word365.docx` | Word 365's save of each (Jason's runs, 2026-11-05) | |

Word could not repair `76v`, `76x` or `76y`, so they have no save here, and the tests hold those rows in inline XML.

## Round 1's tier-1 saves: what Word's own save leaves out (CR-033 Phase B)

Word 365's saves of `76-control` and `76a` to `76l` but `76e`, copied unedited on 2026-11-09 from core-ts's
`test/check76/` (committed there at `30e84d8`), each matching its `manifest.json` sha1. core-ts keeps no source for them, so
`tests/openpackaging/test_save_gate.py` builds each from `test/fixtures/check76/build.mjs`'s definition, inline: the
`ext` namespace `urn:docx4j:check76`, `ext:opaque ext:note="check 76"` and `w:madeUp w:val="1"`. Each save holds
nothing in that namespace, and no `w:madeUp`: Word opened each with no message and left the item out, which is the
gate's oracle for what Word's own save drops. Word couldn't repair `76e` or `76o`, so they have no save, and the gate
refuses to lose them.

| File | The item, and where | `ext` ignorable |
|---|---|---|
| `76a-ignorable-in-sdtPr-word365.docx` | `ext:opaque` in a `w:sdtPr` | yes |
| `76b-ignorable-in-p-word365.docx` | `ext:opaque` in a `w:p` | yes |
| `76c-ignorable-in-r-word365.docx` | `ext:opaque` in a `w:r` | yes |
| `76d-ignorable-in-tc-word365.docx` | `ext:opaque` in a `w:tc` | yes |
| `76f-madeup-in-p-word365.docx` | `w:madeUp` in a `w:p` | yes |
| `76g-madeup-in-pPr-word365.docx` | `w:madeUp` in a `w:pPr` | yes |
| `76h-ignorable-attribute-word365.docx` | `ext:note` on a `w:p` | yes |
| `76i-not-ignorable-attribute-word365.docx` | `ext:note` on a `w:p` | no |
| `76j-madeup-attribute-word365.docx` | `w:madeUp` on a `w:p` | yes |
| `76k-ignorable-holding-a-run-word365.docx` | `ext:opaque` holding a run, in a `w:p` | yes |
| `76l-ignorable-in-b-word365.docx` | `ext:opaque` in a `w:b` | yes |
| `76-control-word365.docx` | nothing unknown | yes |

## The `76t` files: an unknown `w:` element outside a `w:t`

**Copied unedited** on 2026-11-06 for CR-037. `76t` to `76t28`, at docx4j-core-ts `1ffb120`: the 29 sources from the share's
`__tmp/76/`, each entry of each the same as `node test/fixtures/check76/build.mjs`'s output, and the 28 saves from core-ts's
`test/check76/`. `76t29` to `76t71`, rounds 7 to 11: the 43 sources from `build.mjs`, each the same as the input the Word bridge
ran, and the 34 saves from `test/check76/`. All 67 saves here match its `manifest.json`. What each file holds and what Word read
is its CR-026 sections 4.4 to 4.8.

| Files | `w:madeUp` | Word 365 |
|---|---|---|
| `76t`, `76t1` to `76t4`, `76t7` to `76t17`, `76t19` to `76t25`, `76t29` to `76t33`, `76t35`, `76t36`, `76t51` | holding what its host admits, in one of twenty content hosts, nested in some | reads what it held, the tags gone |
| `76t5`, `76t6` | holding a property, in a `w:pPr` or a `w:rPr` | drops it |
| `76t18`, `76t26`, `76t34`, `76t52`, `76t60` | none: controls, every host with the words standing bare | as the files above |
| `76t27`, `76t37` to `76t40`, `76t50` | holding a run, in a `w:pPr`, the `w:pPr` under a `w:pPrChange` or a paragraph's `w:sectPr` | reads it at the head of the paragraph; a `w:sectPr` goes |
| `76t41`, `76t42`, `76t61` to `76t67` | text, a `w:br`, in a host | the text gone, the break read, a run beside the text read |
| `76t43`, `76t56`, `76t58`, `76t68` to `76t70` | a `w:p`, last in a `w:p` with a run before it | it ends the host, which takes its properties if it has any; a further one a paragraph of its own; an empty `w:p` after, with the host's |
| `76t71` | a `w:p`, last in a `w:hyperlink` | the words kept, the link a complex field across two paragraphs. Beyond REQ-316, and not read so here |
| `76t44`, `76t45` | a run, directly in the `mc:Choice` or `mc:Fallback` taken | reads it |
| `76t28`, `76t46` to `76t49` | a run, in a `w:rPr`, a block `w:sdtPr`, `w:trPr`, `w:tcPr`, `w:tblPr` | refuses the file, so there's no save |
| `76t53` to `76t55`, `76t57`, `76t59` | a `w:p` in a `w:p`, any other shape | refuses the file, so there's no save |

Saves from round 6 on are Word bridge runs' (Word 16.0.20326.20232), so compare their stories and not the whole file: the manifest says
how a bridge save differs from a hand save.

`SHA1SUMS` lists the 144 files; this README is not among them.
