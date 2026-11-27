# CR-042: An `mc:AlternateContent` in run properties, resolved on load as Word reads it (docx4j CR-091; WD REQ-302)

**Status:** Proposed 2026-11-28, on the user's ruling for the text-extraction paper's §7.18, relayed by the portfolio:
"§7.18 option (a), like docx4j". The element is resolved at the default load by REQ-302, as docx4j's CR-091 does. Q1 to
Q6 (section 7) are the user's.

**Depends on:** nothing, to build. docx4j's CR-091 is the reference: accepted 2026-11-28, Phase 1 built and reviewed,
uncommitted when this was written (`docx4j/CR-091`). Its two unmeasured choices, a branch nested in a branch and a
property repeated in a branch, come here as its Phase 2 hand-off (`docx4j/CR-091.2`), and Q6 follows them. The caps
rows of the shared fixture need **CR-029 Phase A** (`w:caps` and `small_caps` in the text model), which is unbuilt;
until then they're pending, not failing.

**Counterpart:** docx4j CR-091; core-ts has the same question from the portfolio. The WD records Word's reading as a
NOTE under REQ-302 (WD 0.105, held by the user): `w:vanish` (REQ-507), `w:caps` and `w:smallCaps` (REQ-607) come from
the branch REQ-302 selects.

## 1. Why

Word writes an `mc:AlternateContent` inside `w:rPr` on **every run that holds an emoji**: the run's `w:rFonts` twice, in
a `Choice` requiring `w16se` and in a `Fallback`. docx4j's load survey counted `w16se` branches 11,816 times. This
package's model has no slot for the element there, so the fork's parse skips it. What follows from that:

- **The default load loses the formatting.** Only the plain properties beside the element count. Where the branches set
  `w:vanish`, `w:caps`, `w:b` or a font, python reads something Word doesn't show.
- **The skip is recorded, but the text model says nothing.** `part.skipped` lists each element and the load logs it, but
  `extract` raises no warning.
- **`strict=True` refuses the document.**
- **An edited save raises `SaveLossError`** (`save.content_lost`), since the gate can't tell the loss is Word's own reading.

So a document with an emoji in it can't be edited and saved by default. `LoadOptions(mce_preprocess=True)` already takes
Word's branch (section 2), but it rewrites every `mc:AlternateContent` in the part, content-level ones included, which
the default's lossless rule (CR-012) keeps.

## 2. What happens today (measured 2026-11-28 at `43fc908`)

**The portfolio's `mcvanish1` round** (two files built by `docx4j-portfolio/scripts/probes/mcvanish_build.py`). Each case
is `<label>[` + a run + `]`, with the element in a run's `w:rPr`, a paragraph mark's or a style's. `Choice Requires="w14"`
(understood) or `"zz"` (not); the other branch holds `w:noProof`. Word 16.0.20326.20318 opened all four jobs silently;
the expected rows are from its PDF.

| Case | Where, which branch sets it | Word | Default load | `mce_preprocess=True` |
|---|---|---|---|---|
| V0 | plain `w:vanish` (control) | hidden | hidden | hidden |
| V1 | run, w14 Choice hides | hidden | **shown** | hidden |
| V2 | run, w14 Fallback hides | shown | shown | shown |
| V3 | run, zz Choice hides | shown | shown | shown |
| V4 | run, zz Fallback hides | hidden | **shown** | hidden |
| V5 | plain `w:vanish`, then a w14 Choice `w:vanish w:val="0"` | shown | **hidden** | shown |
| V6 | a w14 Choice `w:vanish w:val="0"`, then plain `w:vanish` | hidden | hidden | hidden |
| M0 | mark and run plainly hidden (control) | no line | no line | no line |
| M1 | mark hidden by a w14 Choice | no line | **an empty line** | no line |
| M2 | mark hidden by a zz Choice | an empty line | an empty line | an empty line |
| M3 | mark shown (control) | an empty line | an empty line | an empty line |
| S1 | character style, w14 Choice hides | hidden | **shown** | hidden |
| S2 | character style, zz Choice hides | shown | shown | shown |
| S3 | paragraph style, w14 Choice hides | no line | **shown** | no line |
| C0, C1, C4 | plain / w14 Choice / zz Fallback `w:caps` | capitals | as stored | as stored |
| K0, K1 | plain / w14 Choice `w:smallCaps` | small caps | as stored | as stored |
| C2, C3, K2, S4, N1 | the rest | as their rows | as stored | as stored |

- **Hidden text.** The default load differs from Word on V1, V4, V5, M1, S1 and S3. `mce_preprocess=True` matches Word
  on every row. Under it, V5's and V6's two `w:vanish` in one `w:rPr` are read by CR-039's rule (the later wins),
  reported as `ReadAsWord(children=2)` with two `TakenAsWord` entries.
- **Caps.** The text model applies no `w:caps` or `w:smallCaps` in any mode: that's CR-029, unbuilt. C0, C1 and C4 miss
  for that reason, not because of the branch. At the default `small_caps: asis`, K0 to K2 as stored is the expected
  output.
- **What the skipped report names.** `{mc}AlternateContent` with parent `CT_RPr` (class `RPr`: a run's, a style's) or
  `CT_ParaRPr` (`ParaRPr`: a mark's). mv01 has 13 in `document.xml` and 4 in `styles.xml`; mv02 has 2 and 4.
- **The content API.** `Body.text` hides the same runs as `extract` in each mode, and keeps a line for a hidden paragraph,
  as it does for one hidden plainly.
- **No `mce.branches_differ`** in either mode: the reader never sees the element.

**Word's own emoji run** (built here: 5,000 paragraphs, one in fifty with Word's emoji run, its `w:rPr` pair and its
`w16se:symEx` content):

| Load | Main part parse (best of 3) | `part.skipped` | `strict=True` | Edit and save |
|---|---|---|---|---|
| Default | 105 ms | 100 | refused | `SaveLossError` |
| `mce_preprocess=True` | 96 ms | 0 | loads | saves |

## 3. What Word does (docx4j CR-091 section 2; the bridge sets symex1 to symex4, 28 November 2026)

Word reads the element in all four run-properties containers, for any property, by REQ-302: the first `Choice` whose
namespaces Word understands, else the `Fallback`. It reads as if the element were replaced, where it stands, by the
selected branch's children:

- **Positions.** A run's `w:rPr`; a paragraph mark's (a numbered paragraph's label takes it); paragraph and character
  styles'; `w:docDefaults`'; and a tracked change's original, `w:rPrChange/w:rPr`, on a run, a mark and a style.
- **A property given both ways** (symex4): the later in document order wins. Plain then the element gives the branch;
  the element then plain gives the plain one.
- **Word's save** writes the selected branch as plain properties and never the element, except its own emoji pair, which
  it keeps on an emoji run.

## 4. Design

### 4.1 Where (Q1, Q2)

The element is resolved in the part's existing repair pass, where CR-030, CR-037 and CR-039 already read a part as Word
does. A part pays for it only where the fork's skipped report names an `mc:AlternateContent` whose parent is one of the
run-properties types:

- **The trigger:** `CT_RPr` and `CT_ParaRPr` (seen); the two tracked-original types, `CT_RPrChange`'s inner `w:rPr` and
  `CT_ParaRPrOriginal`, listed in Phase A from a probe.
- **The pass:** each such element, all four have the tag `w:rPr`, is replaced in place by the children of the branch
  `mce.choose_branch` selects over the understood set. That is the selection `mce_preprocess` already makes, so REQ-302
  has one implementation here.
- **The fork** parses the result, as it does after the other passes. One repair and one reparse serve every pass.

docx4j instead admits the element in its schema (`EG_RPrBase`) and resolves it in its unmarshal listener. The typed
model here keeps fields, not document order, and symex4 needs the order. So the schema copy here stays as it is. When
the copy is refreshed past docx4j's change, a marked patch takes the element back out of `EG_RPrBase`
(`schemas/PATCHES.md`, Q2), or the trigger would stop firing.

### 4.2 A property given twice (Q4)

After the replacement, the `w:rPr` that held the element is read by REQ-322's rule, `repeated._read_as_one_in`: each
copy applied in order to one object, the later winning, a `w:rFonts` merged attribute by attribute. This runs in
**every** part, but only on the run properties that held an element. CR-039's pass runs on the main part alone, and the
fork keeps the *first* copy of a repeated child elsewhere, so without this a style's later plain property would lose to
the branch's earlier one.

### 4.3 What a load says (Q3)

Silent, as docx4j's and Word's are:

- the elements resolved go on the part's existing `resolved_alternate_content` list, which `mc_load_mode="word"` fills
  for block-level ones;
- nothing goes on `part.skipped`, so `strict=True` loads, and nothing is said on `package.warnings`;
- the text model reads the resolved properties, so it needs no change.

A `w:rPr` the merge of section 4.2 changes is CR-039's case, and reported as CR-039 reports it.

### 4.4 Saving

A part read through the pass is saved in its repaired shape, as Word's save writes it: the selected branch as plain
properties, under `normalise=False` too. The one thing lost is the emoji pair Word keeps; its branches are identical in
Word's output. `canon.compare(..., repaired=True)` runs the source through the same pass and counts it as `mc-resolved`,
so every other category must still be zero (`scripts/roundtrip.py` does both). A part never read is written byte for
byte, as ever.

### 4.5 The fragment routes (Q5)

`insert_ooxml`'s fragment route already runs CR-030's repair, and resolves the element the same way (docx4j's review
item 1, `XmlUtils.unmarshal`). `wml(...)` stays strict and refuses it, as it refuses any skipped content. There is no
way to build the element in the model, since the model has no slot for it: a departure from docx4j's D4, which Word
never needs, since its own save resolves it.

### 4.6 Unchanged

- The element in content: CR-012's rules by mode.
- `mc_load_mode="word"`, which acts at block, row and cell level only.
- `mce_preprocess=True`, which already does all of this and more.
- The element in `w:pPr`, `w:tblPr`, `w:trPr`, `w:tcPr` and `w:sectPr`: not measured, skipped as today (docx4j CR-091
  section 8).

## 5. Tests and oracles

- **The shared fixture:** the two `mcvanish1` files and Word's rows (section 2), copied with their builder's commit into
  `tests/fixtures/mc-rpr/` (docx4j keeps them in `docx4j-core-tests/src/test/resources/mc-rpr/`; copied from docx4j once
  it commits them, else from the portfolio, with a SHA1SUMS).
  - Every hidden-text row as Word's, by `extract` and `Body.text`, at the default load.
  - The caps rows pending CR-029 Phase A, by name.
- **Each position of section 3**, built in a test, `w14` and `zz`: the resolved properties through
  `PropertyResolver`; `part.resolved_alternate_content`; an empty `part.skipped`.
- **symex4's rows** (the later wins), in the main part and in a style.
- **Word's emoji run:** strict loads; an edited save writes the plain `w:rFonts` with no `SaveLossError`; the timing
  of section 2 again, recorded.
- **The round trip** over `samples/` and the fixtures, unchanged where nothing held the element, `mc-resolved` where
  something did.
- **`insert_ooxml`** of a fragment holding the element; `wml(...)` refusing it.

## 6. Phases

- **Phase A, the pass** (½ day): the trigger, the replacement and merge, the record, `canon`'s category, the tests
  of section 5 but the fragment route's, the fixture.
- **Phase B, the fragment route and the records** (¼ day): `insert_ooxml`; `schemas/PATCHES.md`'s note for the next
  refresh; CHANGELOG, CLAUDE.md, `tests/README.md`, the index.
- **Phase C, the Word check** (¼ day, on the user's word): python's edited saves of the `mcvanish1` files and of an
  emoji document, through the bridge. Each opens silently and shows what Word's own showed.

## 7. Questions (for the user)

| # | Question | Recommendation |
|---|---|---|
| Q1 | Where is the element resolved? (a) In the part's repair pass, keyed on the fork's skipped report, as CR-030, CR-037 and CR-039 are. (b) Admitted in the schema, as docx4j does, and resolved over the typed tree. | **(a).** Document order, which symex4 needs, survives only in the XML. A part pays a second parse only where it holds the element: measured in Phase A on the emoji document of section 2. |
| Q2 | When the schema copy is refreshed past docx4j's `EG_RPrBase` change? (a) A marked patch keeps the element out. (b) Admit it. | **(a)**, with Q1 (a): admitted, the fork would type it into a field and the trigger would never fire. The departure is docx4j's D4 (building the element in code), which nothing here needs. |
| Q3 | What does a load say? (a) Nothing: the elements on `part.resolved_alternate_content`, `strict=True` loads, as docx4j and Word. (b) CR-039's form: a warning a part with a count, and a branch not selected that differs listed as `TakenAsWord` (strict then refuses that file). | **(a).** Word's own output carries the element on every emoji run, so (b) would warn on most documents with an emoji. The branch not taken is formatting for another consumer, not the document's content. |
| Q4 | A property given both ways outside the main part? (a) Merged in every part by REQ-322's rule, on the run properties that held an element. (b) As CR-039 today, main part only. | **(a).** symex4 measured the later winning; outside the main part the fork keeps the first copy. |
| Q5 | The fragment routes? (a) `insert_ooxml` resolves as a load does; `wml(...)` refuses. (b) Both refuse. | **(a)**, as docx4j's review found for `XmlUtils.unmarshal`. A fragment copied from a Word document will hold Word's emoji pair. |
| Q6 | A branch nested in a branch, and a property a branch repeats? | **As docx4j settles them in CR-091.2.** Today's `mce.resolve_alternate_content` resolves innermost first, and section 4.2's merge reads a repeated property, which is what docx4j's review fixed its code to do. |

## 8. Risks

- **The cost:** a second parse of each part holding the element. On Word's output that is every part with an emoji;
  Phase A measures it. If it matters, a byte test before the first parse could send such a part straight to the pass.
- **The trigger depends on the fork skipping the element.** A fork or schema change that admits it would turn the
  resolution off silently. A test pins the skipped report's names (Q2).
- **The save writes Word's form, not the source's.** A tool round-tripping another producer's element loses the branch
  not taken, as Word's save does.

## 9. Sources

- docx4j CR-091 (`docs/developer/change-requests/CR-091-mc-alternate-content-in-run-properties.md`, its working tree,
  2026-11-28): Word's rounds symex1 to symex4, its design, its review.
- The portfolio's `mcvanish1` round (`bridge/staging/mcvanish1/`, `bridge/portfolio/mv0*`), Word's answers from its PDF,
  and the text-extraction paper's §7.18 (uncommitted), which records this package's results of section 2.
- CR-012 (block-level `mc:AlternateContent`, `resolved_alternate_content`), CR-030, CR-037 and CR-039 (the repair
  pass), CR-033 (the save gate), CR-029 (caps).
