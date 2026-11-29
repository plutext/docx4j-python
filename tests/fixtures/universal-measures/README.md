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

## `cr043-d1/`: table widths (CR-043 Phase D)

This package's Word round `cr043-d1` (CR-043 section 13.5): 14 probes of `CT_TblWidth/@w:w`, each run
twice (`-a`, `-b`), with two controls, staged as to-vm 540 and run as go 491 through the Word bridge in
Word 16.0.20326.20318 on 2026-11-29. All 28 probe jobs (and both controls) opened silently: every
`result.json` says `"opened": "silent"`, with no dialog and no problem, and `"complete": true`. The a
and b runs had the same input bytes, and their saves the same widths and types on every
`CT_TblWidth` element (the saves' bytes differ, as two of Word's saves do). Copied unedited on
2026-11-29, from the **a** runs only: the inputs from the bridge's
`staging/cr043-d1/cr043-d1-<stem>-a/<stem>.docx`, each the same bytes as the copy in
`portfolio/cr043-d1-<stem>-a/` (`cmp`); Word's saves from
`portfolio/cr043-d1-<stem>-a/<stem>.word.docx`, each the bytes its `result.json`'s SHA-256 names.

| File | What it is |
|---|---|
| `cr043-d1/<stem>.docx` | the input: a main part only, a labelling paragraph, then one bordered table holding the probe |
| `cr043-d1/<stem>.word.docx` | Word 365's save of it |

| Probe | Input | Word's save |
|---|---|---|
| `d01-tblw-5cm` | `w:tblW w:w="5cm" w:type="dxa"` | 2835 `dxa` |
| `d02-tcw-3cm` | the first cell's `w:tcW` `3cm` `dxa` | 1701 `dxa` |
| `d03-tblind-1cm` | `w:tblInd` `1cm` `dxa` | 567 |
| `d04-tblind-neg` | `w:tblInd` `-1cm` `dxa` | -567: the sign kept |
| `d05-tblcellmar-5mm` | `w:tblCellMar/w:left` `5mm` `dxa` | 283 |
| `d06-tcmar-5mm` | `w:tcMar/w:left` `5mm` `dxa` | 283 |
| `d07-cellspacing-2mm` | `w:tblPr/w:tblCellSpacing` `2mm` `dxa` | 113 (113.4 truncated) |
| `d08-wbefore-2cm` | the second row's `w:wBefore` `2cm` `dxa`, under `w:gridBefore` 1 | 1134 |
| `d09-tblw-50pct` | `w:tblW` `50%` `pct` | 2500 `pct`: fiftieths of a percent |
| `d10-tblw-5cm-pct` | `w:tblW` `5cm` `pct` | 2835 `dxa`: the type becomes `dxa` |
| `d11-tblw-5cm-auto` | `w:tblW` `5cm` `auto` | 2835 `dxa` |
| `d12-tblw-5cm-notype` | `w:tblW` `5cm`, no `w:type` | 2835 `dxa` |
| `d13-tcw-50pct` | the first cell's `w:tcW` `50%` `pct` | 2500 `pct` |
| `d14-tblw-neg` | `w:tblW` `-5cm` `dxa` | -2835 `dxa`: the sign kept |

**Word's saves add what is not the reading.** Every save gains a `w:tblInd w:w="10"` and a
`w:tblCellMar` (`w:left` and `w:right` 10, `w:top` and `w:bottom` 0), Word's defaults with no table
style; where a cell margin or the spacing is given, `w:tblInd` is rewritten too (283 in d05 and d06,
246 in d07); d07's save also writes the spacing on its row's `w:trPr`; and Word fits `w:gridCol` to
the widths. So a test compares only the measured attribute, and its `w:type`, with Word's save.

Not copied: each job's `result.json`, `job.json`, `taken.json`, `bridge.log` and PDF, the b runs and
the controls, which stay on the share; the facts above are read from them.

## `cr089-w1/`: docx4j's round of percentage widths (CR-043 Q8 as amended)

docx4j's Word round `cr089-w1` (docx4j CR-089), staged for docx4j and run through the Word bridge in Word
16.0.20326.20318 on 2026-11-29. Every one of its 32 jobs opened silently, and each a and b pair holds the
same input. Copied unedited from the a runs: each input from `staging/cr089-w1/`, and Word's save from
`portfolio/cr089-w1-<stem>-a/`. Each save is the bytes its `result.json`'s SHA-256 names. Apache-2.0, as
docx4j's.

| Case | Input | Word's save |
|---|---|---|
| `w01` to `w04` | `w:tblW` `50%` under `dxa`, `auto`, no type, `nil` | 2500 `pct`: the type becomes `pct` |
| `w05`, `w06` | `33.3%`, `33.339%` `pct` | 1650: a whole percent, truncated, times 50 |
| `w07` | `-50%` `pct` | -2500 |
| `w08` | `100.0%` `pct` | 5000 |
| `w09` | `+50%` `pct` | 2500 |
| `w10` | `.5%` `pct` | 0 |
| `w11` | `5.%` `pct` | 250 |
| `w12` | `5cm` `nil` | 2835 `dxa` |
| `w13` | `w:tblInd` `10%` `pct` | ignored: Word's own default indent, 10 `dxa` |
| `w14` | `w:wBefore` `10%` `pct` | 500 `pct` |
| `w15` | `w:tblCellMar/w:start` `5.40pt` | 108, Word's default, left out of the save |
| `w16` | `w:tblCellMar/w:start` `14pt` | 280, written as `w:left` |

Word's saves add the same defaults as `cr043-d1`'s (above); a test compares only the measured attribute.
Not copied: the PDFs, `result.json` and the rest, the b runs and the controls.

