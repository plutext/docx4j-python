# The portfolio's `mcvanish1` round: `w:vanish`, `w:caps` and `w:smallCaps` from an `mc:AlternateContent` in run properties

CR-042's shared fixture (`tests/openpackaging/test_mc_run_properties.py`): section 2's rows, and the WD 0.105 NOTE under
REQ-302.

**The round.** `mcvanish1`, run on the portfolio's Word bridge on Word 365 16.0.20326.20318 (Windows), 28 November 2026,
10:23:41 to 10:24:38 AEDT. All 4 of 4 jobs opened silently and completed with no repair, run between the controls
`mcvanish1-mu-control-a` and `-b`.

**The probes** are purpose-built, in made-up words; no corpus document is here. Each case is `<label>[` + a run + `]`,
the element in a run's `w:rPr` (`mv01`), or a paragraph mark's or a style's (`mv02`), with `Choice Requires="w14"`
(understood) or `"zz"` (not); the other branch holds `w:noProof`.

**The builder** is docx4j-portfolio's `scripts/probes/mcvanish_build.py`, sha256 `cd6e7b946ca6d217…`, **uncommitted** there
when these were copied (2026-12-22). Its commit is to be named here when it has one.

| File | From | What it is |
|---|---|---|
| `mv01-runs.docx`, `mv02-marks-styles.docx` | docx4j's `docx4j-core-tests/src/test/resources/mc-rpr/`, committed in `350e25971` | The inputs, byte for byte what the bridge ran |
| `*.word.docx` | docx4j-core-ts's `test/mc-rpr/mcvanish1/` at `dfce2cb` | Word's save of each, byte for byte the share's |
| `*.utf8.txt` | the same | Word's UTF-8 text save. Word's text save writes hidden text, so the hidden rows' oracle is the PDF, as section 2 reads it |
| `*.result.json` | the same | **core-ts's trimmed copies** ("cut to the fields CR-034 reads"), not the bridge's own. The unedited ones are on the bridge share: `portfolio/mv01-runs/result.json` (sha1 `367fe046…`) and `portfolio/mv02-marks-styles/result.json` (sha1 `60ca8977…`) |

Copied unedited on 2026-12-22, with the leave of the portfolio, which owns the round. Word's PDFs stay in core-ts and on
the bridge share: they embed subsets of Word's fonts, and this repository commits none under `tests/fixtures/`.
`SHA1SUMS` holds every file here.
