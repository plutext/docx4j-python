# Universal measures in twips and half-point attributes, as Word 365 reads them (CR-043)

docx4j's Word round `cr089-j1` (docx4j CR-089 section 8 U8, class J; docx4j `8005a5dda`,
2026-11-29): 13 save jobs, staged for docx4j, run through the Word bridge in Word
16.0.20326.20318 on 2026-11-29. Every job's `result.json` says `"opened": "silent"`, with no
dialog and no problem, and `"complete": true`. Copied unedited on 2026-11-29: the inputs from
the bridge's `staging/cr089-j1/<job>/<job>.docx`, each the same bytes as the copy in
`portfolio/<job>/` (`cmp`); Word's saves from `portfolio/<job>/<job>.word.docx`, one run each,
each the bytes `result.json`'s SHA-256 names. `SHA1SUMS` holds each file's digest as copied.

| File | What it is |
|---|---|
| `cr089-j1/<job>.docx` | the input: a main part only, two paragraphs, the second labelled `MEASURED LINE` |
| `cr089-j1/<job>.word.docx` | Word 365's save of it |

| Job | Input | Word's save |
|---|---|---|
| `j00-twips` | `w:pgMar` top, right, bottom, left `567` (the control) | 567 |
| `j01-mm` | the four margins `10mm` | 567 |
| `j02-cm` | `1cm` | 567 |
| `j03-in` | `0.5in` | 720 |
| `j04-pt` | `36pt` | 720 |
| `j05-pc` | `3pc` | 720 |
| `j06-pi` | `3pi` | 720 |
| `j07-mm-decimal` | `12.7mm` | 720 |
| `j08-pgsz-mm` | `w:pgSz w:w="148mm" w:h="210mm"` | 8391 by 11907 |
| `j09-ind-cm` | the second paragraph's `w:ind w:left="2cm"` | 1134 |
| `j10-ind-neg` | its `w:ind w:left="-0.5cm"` | 283: the minus sign dropped (WD-005; docx4j read Word's PDF as laid out to the right) |
| `j11-spacing-pt` | its `w:spacing w:before="36pt"` | 720 |
| `j12-sz-pt` | its run's `w:sz w:val="24pt"` | 48 |

So a millimetre is 56.7 twips (not 1440/25.4, which would give 8390 and 11905 for j08),
truncated; a centimetre 567, an inch 1,440, a point 20, a pica 240 (`pc`, and `pi` as `pc`); a
half-point measure a tenth of the twips. Word's saves add the parts Word always writes (styles,
settings, theme, font table, properties), so the effective font size of a run that states none
is Word's Normal (12 pt) in the save and 10 pt in the input.

Not copied: each job's `result.json`, `job.json`, `taken.json`, `bridge.log` and PDF, which
stay on the share; the facts above are read from them.

`tests/content/test_universal_measures.py` holds `values.universal_measure`, the load pass, the
readers and the saves to Word's values (CR-043 Phase A).
