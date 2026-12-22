# CR-042: An `mc:AlternateContent` in run properties, resolved on load as Word reads it (docx4j CR-091; WD REQ-302)

**Status:** Proposed 2026-11-28, on the user's ruling for the text-extraction paper's §7.18, relayed by the portfolio:
"§7.18 option (a), like docx4j". The element is resolved at the default load by REQ-302, as docx4j's CR-091 does. Q1 to
Q7 (section 7) were the user's. Amended 2026-12-20 for docx4j CR-091 phase 3 (section 4.7, Q6 settled, Q7 added).
Amended 2026-12-21: the pass runs before the parse behind a byte gate, and a parse listener is considered and not
recommended (section 4.1, Q1 (c)). **Decided 2026-12-22** (the user: "CR-042: Q1–Q7 as recommended"; section 7): the
pass before the parse behind a byte gate (Q1 (a)), a marked patch at the next refresh (Q2 (a)), a silent load (Q3
(a)), the merge in every part (Q4 (a)), `insert_ooxml` resolving and `wml(...)` refusing (Q5 (a)), Q6 as section 4.2
builds it, and the pass taking a plain repeat outside the main part (Q7 (a)). **Phases A and B done 2026-12-22**, on
the user's "do CR-042" (sections 10 and 11; `6250084`, `70cf98d`): the pass, its narrowed gate, the merge in every
part, Q7's, `canon`'s `mc-resolved`, the three rounds' fixtures, `insert_ooxml`'s fragment route and the records.
**Phase C done 2026-12-22** (section 12; the user: "CR-042 Phase C: run the Word check"): round `cr042-c`, 34
jobs and the control, all silent, Word reading each of this package's saves as it reads the original input. **Complete.**
The caps rows of `mcvanish1` wait on CR-029 Phase A.

**Depends on:** nothing, to build. docx4j's CR-091 is the reference: accepted 2026-11-28, Phase 1 built and reviewed,
uncommitted when this was written (`docx4j/CR-091`). Its two unmeasured choices, a branch nested in a branch and a
property repeated in a branch, came here as its Phase 2 hand-off (`docx4j/CR-091.2`). Both were measured on
2026-12-20 (core-ts's check 86 and docx4j's round `reparts-w1`), and docx4j changed where Word differed: its phase 3,
`8dc4f5b03` on `VERSION_17_3_10` (`docx4j/CR-091.3`, CR-091 section 10.2). Section 4.7 holds the results. The caps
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
- **A branch nested in a branch, and a property a branch gives twice** (check 86 and `reparts-w1`, 2026-12-20; section
  4.7): resolved level by level; given twice, the later wins and two `w:rFonts` merge, in every part and in the tracked
  originals.
- **Word's save** writes the selected branch as plain properties and never the element, except its own emoji pair, which
  it keeps on an emoji run.

## 4. Design

### 4.1 Where (Q1, Q2)

The element is resolved on the part's bytes, **before** the fork's parse (amended 2026-12-21; the first draft repaired
after the parse and parsed again). It's an XML-to-XML pass, like those of CR-030, CR-037 and CR-039, so one
implementation serves the load, `insert_ooxml`'s fragment route and `canon.compare(..., repaired=True)`.

- **The gate:** the part's bytes contain `AlternateContent`. It's one substring test, as `mc_load_mode="word"`'s
  `splice_word` already makes in `XmlPart._parse`, and CR-046 makes for the XML Schema instance namespace.
- **The pass:** lxml parses the bytes and finds each `mc:AlternateContent` whose parent is a `w:rPr`: a run's, a
  mark's, a style's, the defaults', or a tracked original's (`CT_RPrChange`'s inner `w:rPr`, `CT_ParaRPrOriginal`).
  Each is replaced in place by the children of the branch `mce.choose_branch` selects over the understood set. That's
  the selection `mce_preprocess` already makes, so REQ-302 has one implementation here. Section 4.2's merge runs on
  each `w:rPr` that held one.
- **The parse:** the fork parses once. It gets the result where the pass resolved something, and the source bytes
  where it found none (the lxml tree is then discarded).
- **The backstop:** the fork still skips and reports any such element the pass didn't take, so nothing is lost
  silently (section 8). A property given twice outside any element (Q7) has no byte signal. It keeps the report-keyed
  repair and reparse that CR-030 to CR-039 use.

**The cost**, measured 2026-12-21 over the main parts of `samples/`: an lxml parse, a walk of every `w:rPr` and a
serialisation take 8.8% of the fork's typed parse (`Symbols.docx`: 19 ms against 203 ms). So a gated part pays under a
tenth of a parse. The first draft paid a whole second parse for every part holding the element: on Word's output, every
part with an emoji. A part whose `mc:AlternateContent` is only content-level (a drawing's) pays the tenth for nothing.
Phase A measures that on a drawing-heavy part, and narrows the gate (a `w:rPr` holding the element, by a regular
expression over the bytes) if it matters.

**Why not a parse listener, as docx4j has (Q1 (c)).** docx4j's typed run properties keep fields, as these do; only its
two tracked-original types are lists in document order. It gets symex4's order from the parse's timing:
- JAXB sets a `w:rPr`'s fields as each child arrives;
- so when the element's own unmarshal ends, the listener's `afterUnmarshal` sees exactly the properties read before it,
  applies the branch over them, and JAXB then sets the later ones over the branch's (`McRunProperties`, CR-091).

None of that carries over to the fork:
- **The fork binds bottom up.** Its per-object hook, `on_bind` (fork stage 16, which wires the parent pointers here
  since CR-002 section 12.14), sees the element before the `w:rPr` exists, and the finished `w:rPr` after the order is
  gone.
- **The fork never builds what this needs.** An element with no slot, and a property's second copy, are skipped in
  `ElementNode.child`, so no hook sees an object. Two new fork hooks and a docx4j-xsdata release would be needed: one to
  build a skipped child after all, one to see a node's children in order before the bind.
- **The rule would then live twice.** `canon.compare(..., repaired=True)` needs Word's reading of the source as XML,
  not as this package's own parse, which would compare a save against itself. A reader that parses a part's bytes
  itself (`XmlPart.read_xml()`) and a part kept as an lxml tree have no typed parse either. docx4j shows the cost of
  that: it has a listener and an XSLT preprocessor path, and its CR-091 phase 3 had to check that both give the same
  answers.
- **core-ts resolves it in a DOM pass** before its objects are made (core-ts CR-034). This pass is the same design.

A listener would save only the tenth of a parse the gate costs. That's worth revisiting only if a profile of real
documents shows these passes dominating a load, or a Word rule appears that needs the typed objects during the parse.

**The schema copy** stays as it is. When it's refreshed past docx4j's change, a marked patch takes the element back out
of `EG_RPrBase` (`schemas/PATCHES.md`, Q2). Admitted, the element would be typed into a field that no reader here looks
inside. Kept out, anything that reaches the fork without the pass is skipped and reported.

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

### 4.7 A branch's repeats, measured (docx4j CR-091 phase 3; Q6, Q7)

**What Word does.**
- **core-ts's check 86** (six files, Word 16.0.20326.20440, 20 December 2026):
  - a nested element resolves level by level;
  - a property a branch gives twice in a run of `document.xml`: the later wins and `w:rFonts` merge.

  docx4j already read both of those as Word does. It differed on two cases:
  - **P5**, a character style whose branch gives `w:rFonts` twice: Word merges them; docx4j kept the later.
  - **P6**, a `w:rPrChange` original whose branch gives `w:color` twice: Word's save writes one, the later; docx4j kept
    both.
- **docx4j's round `reparts-w1`** (7 files, all silent, results in `~/claude-scratch-archive/docx4j/reparts-w1-results/`)
  gives a property twice, plainly and in a branch, in many places:
  - a character and a paragraph style;
  - the defaults;
  - a header and a footnote;
  - a numbering level;
  - a run's and a mark's tracked original, and a tracked original's paragraph properties;
  - a mark's own `w:rPr`.

  Word reads every one as it reads a run in the main part: two `w:rFonts`, `w:ind` or `w:spacing` merge, and the later
  `w:color` wins.

**What docx4j does now (`8dc4f5b03`).**
- A branch's repeat is read the same way in every part: the later wins and `w:rFonts` merge. That holds in a run's run
  properties and in a mark's.
- A branch's `w:rFonts` merges over a plain one read before the element, in every part. Outside the main part's runs
  this is inferred, not measured.
- In the tracked-original lists, a property the branch gives twice appears once, at the later's place. The list's own
  items outside the element are left as they were.
- A plain repeat outside any element, outside the main part, stays under docx4j's CR-079: only the later is kept.
  Whether that changes is the user's call there.

**What this CR does.** Section 4.2 already gives Word's reading of a branch's repeats:
- the pass resolves innermost first, which gives the same result as level by level;
- the merge then runs over the whole `w:rPr` that held the element, in every part and in the two tracked-original
  types.

So P5 and P6 come out as Word reads them, as do `reparts-w1`'s branch cases (S2, S4, D2, H2, F2, L2, T2, T4).

**One departure from docx4j.** In a tracked original that held the element, section 4.2 also merges the original's own
items outside the element. `reparts-w1` measured Word doing that for plain repeats there (T1, T3). docx4j leaves them
as they were (CR-079's case). This is recorded in CR-002 section 12.3 when Phase A lands, and told to docx4j.

**A gap in this package, outside the element (Q7).** A plain property given twice, in a part other than the main part,
is read from its first copy. The fork keeps the first copy and lists the second in `part.skipped` as a `SkippedNode`,
so `strict=True` refuses the part. CR-039's merge runs on the main part only.

Measured 2026-12-20 at `0afa77a`. A character style's `w:rPr` holds `w:rFonts w:ascii="Arial"`, `w:color FF0000`,
`w:rFonts w:hAnsi="Courier New"`, `w:color 0000FF`:
- a run in that style reads `#FF0000` and Arial alone;
- Word reads `#0000FF` with both fonts (`reparts-w1` S1, S3, D1, H1, H3, F1, F3, L1, T1, T3, T5, T6);
- the same `w:rPr` on a run of the main part already reads as Word does.

This is worse than docx4j, which keeps the later copy. Q7 asks whether CR-042's pass also takes it.

## 5. Tests and oracles

- **The shared fixture:** the two `mcvanish1` files and Word's rows (section 2), copied with their builder's commit into
  `tests/fixtures/mc-rpr/` (docx4j keeps them in `docx4j-core-tests/src/test/resources/mc-rpr/`; copied from docx4j once
  it commits them, else from the portfolio, with a SHA1SUMS).
  - Every hidden-text row as Word's, by `extract` and `Body.text`, at the default load.
  - The caps rows pending CR-029 Phase A, by name.
- **Each position of section 3**, built in a test, `w14` and `zz`: the resolved properties through
  `PropertyResolver`; `part.resolved_alternate_content`; an empty `part.skipped`.
- **symex4's rows** (the later wins), in the main part and in a style.
- **Section 4.7's cases:**
  - check 86's P5 and P6;
  - `reparts-w1`'s branch cases (S2, S4, D2, H2, F2, L2, T2, T4);
  - with Q7 (a), its plain cases (S1, S3, D1, H1, H3, F1, F3, L1, T1, T3, T5, T6).

  They're read through `PropertyResolver` and held to Word's saves. The seven input files and Word's saves are copied
  with a SHA1SUMS into `tests/fixtures/mc-rpr/reparts-w1/`: from docx4j's test resources if it commits them, else from
  the bridge archive. docx4j's `McRunPropertiesTest` `branchRepeatsInEveryPart` and `branchRepeatsInTrackedOriginals`
  are ported by name.
- **Word's emoji run:** strict loads; an edited save writes the plain `w:rFonts` with no `SaveLossError`; the timing
  of section 2 again, recorded.
- **The round trip** over `samples/` and the fixtures, unchanged where nothing held the element, `mc-resolved` where
  something did.
- **`insert_ooxml`** of a fragment holding the element; `wml(...)` refusing it.

## 6. Phases

- **Phase A, the pass** (½ day, ¾ with Q7 (a)): the gate, the replacement and merge before the parse, the cost on an
  emoji and a drawing-heavy part, the record, `canon`'s category, the tests of section 5 but the fragment route's, the
  fixtures.
- **Phase B, the fragment route and the records** (¼ day): `insert_ooxml`; `schemas/PATCHES.md`'s note for the next
  refresh; CHANGELOG, CLAUDE.md, `tests/README.md`, the index.
- **Phase C, the Word check** (¼ day, on the user's word): python's edited saves of the `mcvanish1` files and of an
  emoji document, through the bridge. Each opens silently and shows what Word's own showed.

## 7. Questions (decided 2026-12-22, as recommended)

The user, 2026-12-22: "CR-042: Q1–Q7 as recommended". Each question below is decided as its recommendation.

| # | Question | Recommendation |
|---|---|---|
| Q1 | Where is the element resolved? (a) An XML pass on the part's bytes before the fork's parse, behind a byte gate (section 4.1, amended 2026-12-21). (b) Admitted in the schema, as docx4j does, and resolved over the typed tree. (c) In the parse, through new fork hooks standing in for docx4j's unmarshal listener. | **(a).** Document order, which symex4 needs, survives only in the XML, and the same XML pass serves the load, the fragment route and `canon`. It costs under a tenth of a parse on a gated part (8.8% measured), against a whole second parse for the first draft's repair after the parse. (b) loses the order. (c) needs two fork hooks and a release, keeps the XML pass anyway for `canon` and the byte readers, and saves only that tenth (section 4.1). |
| Q2 | When the schema copy is refreshed past docx4j's `EG_RPrBase` change? (a) A marked patch keeps the element out. (b) Admit it. | **(a)**, with Q1 (a). Admitted, the element would be typed into a field no reader here looks inside. Kept out, anything that reaches the fork without the pass is skipped and reported. The departure is docx4j's D4 (building the element in code), which nothing here needs. |
| Q3 | What does a load say? (a) Nothing: the elements on `part.resolved_alternate_content`, `strict=True` loads, as docx4j and Word. (b) CR-039's form: a warning a part with a count, and a branch not selected that differs listed as `TakenAsWord` (strict then refuses that file). | **(a).** Word's own output carries the element on every emoji run, so (b) would warn on most documents with an emoji. The branch not taken is formatting for another consumer, not the document's content. |
| Q4 | A property given both ways outside the main part? (a) Merged in every part by REQ-322's rule, on the run properties that held an element. (b) As CR-039 today, main part only. | **(a).** symex4 measured the later winning; outside the main part the fork keeps the first copy. |
| Q5 | The fragment routes? (a) `insert_ooxml` resolves as a load does; `wml(...)` refuses. (b) Both refuse. | **(a)**, as docx4j's review found for `XmlUtils.unmarshal`. A fragment copied from a Word document will hold Word's emoji pair. |
| Q6 | A branch nested in a branch, and a property a branch repeats? | **Settled by Word (section 4.7): as section 4.2 builds it.** Check 86 and `reparts-w1` measured level-by-level resolution, with the later winning and `w:rFonts` merged in every part and in the tracked originals. That's section 4.2's result, and docx4j's since `8dc4f5b03`. The one departure: a tracked original's own items outside the element are merged too, as Word does (T1, T3) and docx4j doesn't. |
| Q7 | A plain property given twice outside the main part, with no element (section 4.7's gap)? (a) CR-042's pass takes it: `repeated._read_as_one_in` runs on any `w:rPr` or `w:pPr` the skipped report names a repeated child in, in every part, as CR-039 does in the main part. (b) Left as today, the first copy read and the rest skipped, until docx4j decides its CR-079. | **(a).** Word's reading is measured in every part `reparts-w1` tried. The pass and the merge are the ones section 4.2 already runs, and today's reading is the first copy, which neither Word nor docx4j reads. It's a departure from docx4j's CR-079 (the later kept, not merged) until the user rules there; docx4j-76 is told. |

## 8. Risks

- **The cost:** an lxml pass on each part whose bytes hold `AlternateContent`, under a tenth of the fork's parse
  (section 4.1). That includes parts whose only element is a drawing's, unless Phase A narrows the gate.
- **The backstop depends on the fork skipping the element.** The gate is a byte test and doesn't depend on the fork.
  But a fork or schema change that admitted the element would type anything the pass missed into a field, where today
  it's reported. A test pins the skipped report's names (Q2).
- **The save writes Word's form, not the source's.** A tool round-tripping another producer's element loses the branch
  not taken, as Word's save does.

## 9. Sources

- docx4j CR-091 (`docs/developer/change-requests/CR-091-mc-alternate-content-in-run-properties.md`, its working tree,
  2026-11-28): Word's rounds symex1 to symex4, its design, its review.
- The portfolio's `mcvanish1` round (`bridge/staging/mcvanish1/`, `bridge/portfolio/mv0*`), Word's answers from its PDF,
  and the text-extraction paper's §7.18 (uncommitted), which records this package's results of section 2.
- CR-012 (block-level `mc:AlternateContent`, `resolved_alternate_content`), CR-030, CR-037 and CR-039 (the repair
  pass), CR-033 (the save gate), CR-029 (caps).
- docx4j CR-091 section 10.2 (phase 3, `8dc4f5b03` on `VERSION_17_3_10`, 20 December 2026), with core-ts's check 86
  (core-ts CR-034 section 2.2) and docx4j's round `reparts-w1` (Word 16.0.20326.20440, bridge `958f35f`), handed off by
  docx4j-76 on 2026-12-20.

## 10. Phase A: implementation notes (2026-12-22)

Built on the user's "do CR-042" (2026-12-22), to section 7's decisions: `6250084`.

### 10.1 What was built

- **`openpackaging/mc_run_properties.py`** (new; `openpackaging/` is in `codegen/clean.py`'s `KEEP` whole):
  - `gate(data)`, section 4.1's byte gate, narrowed (section 10.3);
  - `resolve(root, dropped)`: each `mc:AlternateContent` whose nearest ancestor outside the `mc` elements is a `w:rPr`,
    replaced in place by the children of the branch `mce.choose_branch` selects over the understood set, **innermost
    first**, then each `w:rPr` that held one read as one (section 4.2);
  - `resolve_bytes(data, dropped)`: the gate, an lxml parse, `resolve`, a serialisation, or `data` itself where nothing
    was found;
  - `ResolvedInRunProperties`, the record (section 10.2).
- **`XmlPart._parse`:** the pass runs on the bytes after `mc_load_mode="word"`'s splice, where `mce_preprocess` is off
  (it already resolves every element). Its records follow the splice's on `part.resolved_alternate_content`; its merge's
  count joins CR-039's in the part's one `ReadAsWord`; the values the merge replaced go on the report, after the
  report-keyed repair's. `read_unchanged()` and `source_tree()` parse through `_parse`, so the save's gate and check
  read the source as the load did.
- **`XmlPart.read_xml()`** resolves the element too, so that a reader of the bytes (the numbering emulator, the
  describers) reads a numbering level's or a style's run properties as Word does; section 4.1 names it.
- **`repeated.py`:** `read_as_one_in_all(parent, dropped)`, section 4.2's merge; and `repair(root)` on a root that isn't
  `w:document` now reads each `w:pPr` and `w:rPr` by `_read_as_one_in` (Q7 (a)), inside the existing report-keyed repair
  and reparse. A paragraph's own `w:pPr` given twice outside the main part is left, CR-039 section 10's (unbuilt).
- **The text model:** `extractor._resolved_lists` passes by a record whose `level` isn't `block`, `row` or `cell`.
- **`scripts/canon.py`:** `mc-resolved` in `DiffReport.BENIGN`; `compare(..., repaired=True)` resolves the source first
  (`resolve_bytes`), each element counted `mc-resolved` and the merge `read-as-word`, and puts the children of every
  `w:rPr`, `w:pPr`, `w:sectPr` and `w:tblPr` in one order on both sides, since a branch's children stand where the
  element stood and a save writes the schema's order.
- **`scripts/roundtrip.py`:** the pass before the parse, as `XmlPart` runs it; `mc_resolved` per part, in `diff.txt`,
  each part's line and the verdict; `compare(..., repaired=True)` where it resolved anything.
- **Tests:** `tests/openpackaging/test_mc_run_properties.py`, 81 cases (85 with Phase B's; section 10.4). In
  `test_repeated.py`, the one test that pinned the old reading outside the main part
  (`test_a_property_in_a_part_not_the_main_one_is_left_as_it_is`) now holds Q7's.
- **Fixtures:** `tests/fixtures/mc-rpr/` with the three rounds, each with a `README.md` and a `SHA1SUMS` (section
  10.5).

### 10.2 What the build settled beyond the design

- **The merge reads every child of the `w:rPr` given twice, not only REQ-322's table.** Section 3 states symex4's rule
  for any property ("the later in document order wins"), and docx4j's listener sets every property the branch gives. So
  in a `w:rPr` that held an element, each repeated child is the later copy, whole, but `w:rFonts`, `w:sz` and `w:u`,
  which are merged attribute by attribute as CR-039 merges them (`repeated._state`). check 86's R6 needs it:
  `w:szCs` given twice, which REQ-322's table doesn't name. Q7's merge of a plain repeat with no element keeps CR-039's
  table.
- **A value the merge replaces is reported as CR-039 reports one**, as section 4.3 says: a `TakenAsWord` in
  `part.skipped` and the part's `ReadAsWord`. So `strict=True` refuses `mv01-runs` (V5 and V6 give `w:vanish` both
  ways), as it refuses any value CR-039 replaces, while Word's emoji documents and `mv02-marks-styles` load. An edited save
  writes the part without the value replaced, on `last_save.dropped`.
- **The record is a class of its own.** `ResolvedInRunProperties` stands beside CR-012's `ResolvedAlternateContent` on
  the same list with the same attributes (`element`, `branch`, `container_name` `"w:rPr"`, `level` `"run-properties"`,
  `address`, `index`, `promoted`), so a reader of the list reads both. Its typed `element` is parsed from the kept
  bytes on first use: a typed parse costs 0.08 ms a record, 8 ms for the emoji part's 100 (section 10.3), which every
  load would pay and none reads. Its `address` names the `w:rPr`: each content element by its index among its parent's
  content, as CR-012's, and each property element (`w:rPr`, `w:pPr`, `w:rPrChange`, `w:rPrDefault`, `w:docDefaults`)
  by its name alone, for example `w:document/w:body[0]/w:p[0]/w:r[1]/w:rPr` and `w:styles/w:docDefaults/w:rPrDefault/w:rPr`.
  A parent's content indexes are counted once a pass: counting them once a record cost 75 ms on the emoji part.
- **A nested element is its outer one's record,** and one in a branch not taken is resolved and goes with it.
- **The element is resolved wherever its `w:rPr` stands,** in a run inside a kept content-level branch too, which
  CR-012's rules otherwise keep whole.
- **A nested element's `Requires` is read where it was written.** Innermost first, each is decided before the outer one
  moves it, so a prefix declared on the outer element alone (check 86's probes write them so) stays in scope. core-ts
  found that defect in its own pass (its CR-034 section 2.2); a test holds it here.
- **XML not well formed under the gate** is refused by the pass's parse, as by any `mc` pass (CR-031 D2). In
  `read_xml()` the pass gives way and the reader's own parse refuses it, as before.

### 10.3 The numbers

Measured on this machine, best of five, the fork's typed parse of a `w:document` against `resolve_bytes` (the gate, an
lxml parse, the pass, a serialisation), on parts built from Word's own markup (the probe script was the session's
scratch, not committed):

| Part | Size | Typed parse | The pass | Share |
|---|---:|---:|---:|---:|
| 5,000 paragraphs, one in 50 Word's emoji run (its `w:rPr` pair and its `w16se:symEx` content), 100 elements | 1,490 KB | 398 ms | 22 ms | 5.6% |
| 5,000 paragraphs, one in 50 a `wps` shape run (`samples/DrawingML_GraphicData_wps.docx`'s), no element in run properties | 2,570 KB | 547 ms | 0.9 ms (gate: no) | 0.2% |
| 500 paragraphs, each a `wps` shape run | 5,711 KB | 773 ms | 2.8 ms (gate: no) | 0.4% |

- **The emoji part:** the pass and the parse of its result take 409 ms against 398 ms for the parse of the source, which
  skipped the 100 elements: 2.7% more. The first build, which counted a parent's content for each record's address,
  took 75 ms (18.7%).
- **The drawing parts, and the narrowed gate.** Behind section 4.1's plain substring test the pass took 18.6 ms (3.4%)
  and 34.6 ms (4.4%) on the two drawing parts, finding nothing. That is the case section 4.1 asked Phase A to measure,
  so the gate is narrowed: from each `mc:AlternateContent` start tag it reads back over whitespace, empty elements,
  comments and processing instructions to the tag before. It answers no only where that is plainly not a `w:rPr`: the
  start tag of another parent (a drawing's `w:r`) or the end of a sibling `w:rPr` (the drawing run's own properties).
  Anything else, text, an end tag of another name, a `>` in a value, answers yes and costs a pass that finds nothing,
  since a no where the parent is a `w:rPr` would leave the element to the fork. `samples/`' three drawing parts pass it
  with no parse.
- **Section 2's table again**, through `XmlPart` (the main part's `contents`, best of three), on section 2's document
  (5,000 short paragraphs, one in fifty Word's emoji run, 476 KB), before the pass (`b341602`, in a scratch worktree)
  and with it:

  | Load | Main part parse | `part.skipped` | Records | `strict=True` | Edit and save |
  |---|---|---|---|---|---|
  | Default, before | 115 ms | 100 | 0 | refused | `SaveLossError` |
  | Default, with the pass | 115 ms | 0 | 100 | loads | saves |
  | `mce_preprocess=True` | 106 to 108 ms | 0 | 0 | loads | saves |

  The pass costs what the parse no longer spends skipping 100 elements. `mce_preprocess` is still faster since it
  also takes the 100 content-level elements out, which the default keeps whole (CR-012).

### 10.4 Verified

- **The rounds, held to Word's saves:** every story's text and run properties through `PropertyResolver`, each relative
  to the document's defaults since Word's save of a file with no styles part writes its own, every tracked original,
  the styles', the defaults' and the numbering levels' properties, read back from a save of every part: `mcvanish1`'s
  two files, check 86's six and `reparts-w1`'s seven all as Word's. That includes every caps row's property; only the
  text model's capitals wait (CR-029).
- **`mcvanish1`'s hidden-text rows** by `extract` and `Body.text`, all as section 2's Word column: hidden V0, V1, V4,
  V6, S1; shown V2, V3, V5, S2; no line for M0, M1, S3 and an empty line for M2, M3 (`Body.text` keeps a line for a
  hidden paragraph, as for one hidden plainly). C0, C1, C4 and S4's capitals, and K0 and K1 under `small_caps: upper`,
  are `xfail(strict=True)` by name, pending CR-029 Phase A.
- **The positions of section 3**, `w14` and `zz`, built, with an empty `part.skipped` and a record each; symex4's ten
  rows in a run and in a style; docx4j `McRunPropertiesTest`'s cases, `branchRepeatsInEveryPart` and
  `branchRepeatsInTrackedOriginals` by name.
- **Word's emoji run:** `strict=True` loads, the record says where, an edited save writes the plain `w:rFonts` and keeps
  the content-level `w16se:symEx` element, and a part never read, or read only by the text model, is saved byte for
  byte.
- **`canon.compare(..., repaired=True)`** on `mv02-marks-styles` saved: identical, normalising and not, with 2 and 4
  `mc-resolved`; not identical without `repaired`.
- **The backstop pinned:** a parse without the pass still skips the element in a `w:rPr` (Q2, section 8), and one in a
  `w:pPr`, `w:tblPr` or `w:sectPr` is skipped and reported as before.
- **Five mutants**, each caught by `test_mc_run_properties.py`: the merge off; the elements resolved outermost first
  (a nested `Requires` then read out of scope); the gate always no; Q7's merge off (`rp6-numbering`); the merge held to
  REQ-322's table (`rp7-tracked`, and check 86's R6 `w:szCs`).
- **The gates:** section 11.3, run once over both phases.

### 10.5 The fixtures

Copied unedited on 2026-12-22 under the owners' leave, relayed by the coordinating session, each file checked against
its manifest; no PDF, since Word's embed subsets of its fonts (they stay in core-ts and on the bridge share):
- **`mcvanish1/`:** the inputs from docx4j `350e25971`; Word's saves and texts and core-ts's trimmed `result.json` from
  docx4j-core-ts `dfce2cb`. The builder, the portfolio's `scripts/probes/mcvanish_build.py`, is uncommitted there.
- **`check86/`:** Word's saves, texts, results and the manifest from docx4j-core-ts `dfce2cb`; the six inputs, which
  core-ts doesn't keep, built for this copy by its `test/mc-rpr/build.mjs`, each matching the manifest's `inputFiles`.
- **`reparts-w1/`:** the inputs, Word's saves, texts, results and the manifest from docx4j-core-ts `dfce2cb`.
- symex1 to symex4's files are covered by no leave, so their cases are built in the tests. symex1's were copied later
  the same day, under docx4j-76's leave, for the emoji fix (`tests/fixtures/symex1/`, section 10.6).

### 10.6 Departures and open points

- **From docx4j, recorded in CR-002 section 12.3 item 13:** a tracked original that held an element has its own items
  merged too (section 4.7, `reparts-w1` T1 and T3); a plain repeat outside the main part is merged (Q7), where docx4j's
  CR-079 keeps the later copy; and the element is resolved on the bytes, never typed (Q1, Q2). docx4j records nothing on
  `getResolvedAlternateContent()` for run properties; this package records each element (Q3).
- **Resolved 2026-12-22, outside a CR: the text model reads `w16se:symEx`** (`af97529`; the user: "do the emoji fix
  (no need for a CR)"). Word's emoji run is `w:rPr`'s pair and, in content, an `mc:AlternateContent` whose Choice
  (`w16se`, understood) holds `w16se:symEx` and whose Fallback holds the emoji's `w:t`. The text model took the Choice,
  as REQ-302 says, and read no character from `w16se:symEx`, so the emoji wasn't in `extract`'s text. That predated this
  CR and wasn't in its scope. It now reads the character `w16se:char` names, by WD REQ-601 (since 0.104) and docx4j's
  `e84af0b92` (`Extractor.symExText`): hex in either case with leading zeros, nothing where the value names no character,
  a private-use code point as it is, the font never consulted (`symbols: unicode` stays refused, as docx4j refuses it).
  `traversal.symex_character`, `symex_text` and `emoji_text` are the readers, and every reader of text goes through them:
  `extract`, `plain_text` and `markdown` in every view, REQ-307's branch comparison (a Fallback holding other text now
  raises `mce.branches_differ`, as docx4j's does), `text_of`, and `rtrees.item_text`, so a tracked change's text holds
  the emoji (docx4j's `Trees.itemText` reads neither). **The content API** reads it too. Where the branch Word reads holds
  `w16se:symEx` and nothing else, the element is one item of its run, as a `w:sym` is. So `Paragraph.text`, `Body.text`
  and search held the emoji, and an insertion beside it, a deletion or replacement over it and a font write take a
  `w:sym`'s paths, a deletion removing the whole element. Since the decision below, those Office JS readers give Office
  JS's `12` for it, not the character, and search reads it so. Any other kept element keeps CR-011 Phase F's read-only rule.
  Tracked, a deletion took the run into the `w:del` whole, the element as it stood with its Fallback's `w:t`. Neither
  `w:t` renamer read into a run-level branch, and Word's own form of a deleted emoji was unmeasured (resolved since,
  in the next bullet). Under
  `mce_preprocess=True` the bare `w16se:symEx` is the item. symex1's three inputs and Word's saves of them are in
  `tests/fixtures/symex1/`, and every reading of each gives Word's own text save of it. No conformance row moved. Held by
  `tests/text/test_symex.py` (docx4j's `MarkupCompatibilityTest.symExGivesItsCharacter` by name) and
  `tests/content/test_emoji_items.py`; `test_words_emoji_run` now reads the emoji.
- **Resolved 2026-12-22, outside a CR: a deleted emoji's Fallback is `w:delText`, as Word writes it** (the user: "do
  it"; `fa9f805`). The portfolio's round `symex5`, run for docx4j-76 on 2026-12-22 (13:48:38 to 13:51:47 AEDT, Word
  16.0.20326.20440, bridge `958f35f`), measured it. It ran the golden script with `ShowMarkup` inline and `UpdateFields`
  false, between the controls `symex5-control-a` and `-b`, with no dialogs, problems or repairs. Word's save of an
  emoji in a `w:del` has its Fallback as `w:delText` (E2, and E7, a `w:del` in a `w:ins`). One whose Fallback held `#`
  came back as `w:delText` of the emoji, rewritten from the Choice (E4). An untracked or inserted emoji keeps `w:t` (E0,
  E1), and so do both halves of a move (E5). A Fallback already `w:delText` (E3) and an emoji as plain text in
  `w:delText` (E6, no `w16se:symEx` added) are unchanged. In every case Word kept the Choice and the `w:rPr`'s element
  as they were. docx4j made the fix from the same round in `d9ed3e000`: `Resolver.deleteText` and `restoreText`, and
  docx4j-diffx's `Differencer.markRuns`, rename in each branch of a run's `mc:AlternateContent`, and leave a move's
  halves alone. Its `2238db2f2` (`Trees.itemText` reads a run-level element's branch and a `w16se:symEx`, so two
  insertions either side of an untracked emoji are listed apart) was behaviour this package already had since
  `af97529`, through `rtrees.item_text`; its case is ported by name.
  - **The reject direction, measured since.** symex5 measured Word's save of a deleted emoji, not a rejected one.
    core-ts's Office JS round `core-ts-emoji` (2026-12-22, Word 16.0.20326.20440, 12 jobs, all silent; results in
    `~/claude-scratch-archive/core-ts/emoji-results/`, cited only) measured both. Word's own tracked range delete of an
    emoji writes its Fallback as `w:delText`, and Reject All writes it back as `w:t`: the forms the two renamers now
    write. The same round measured Office JS's characters for an emoji, which this fix doesn't touch (decided since,
    the bullet after this one).
  - **Built.** `rtrees.rename_text_in_branches` renames by `DELETED_TEXT_NAMES` or `RESTORED_TEXT_NAMES` in every
    `mc:Choice` and the `mc:Fallback` of an element in a run, and in an element nested in a branch. The content API's
    `tracking.to_deleted_text` and `to_restored_text` call it for each such element among a run's items, and so do
    the revisions engine's `resolver.delete_text` and `restore_text`. So it covers a tracked deletion, a rejected
    deletion and a broken move's `w:moveFrom` made a plain `w:del` (check 20's rule). A move resolved keeps `w:t`
    (`restore_deleted` restores nothing in a `w:moveFrom` that holds no `w:delText`). It matches by qualified name, so
    an `m:t`, which a branch keeps as a wildcard, is never renamed. That keeps the math exclusion of
    `resolver._deleted_text`, which still applies to a run's own items. A renamed item is what the parser makes of
    its new name in a run's branch. A typed `w:t` or `w:delText` becomes `RT` or `DelText` (CR-012 Phase B), with
    `xml:space` kept and its parent the branch. A wildcard keeps its form under the new name, its text, attributes and
    children kept: docx4j's first renamer missed a branch's `w:t`, which docx4j holds another way there. A
    `w:instrText` or `w:delInstrText` is a wildcard in a branch (`runtime.wildcard_names`), so a typed one, which only
    code puts there, becomes a wildcard too. The `el` classes for those two names have no element name outside a
    run's `content`, so a typed one would be written `mc:RDelInstrText`.
  - **Fixtures.** The round's input and Word's save of it are in `tests/fixtures/symex5/`, copied unedited under
    docx4j-76's leave ("These are purpose-built inputs, so the files can be fixtures on the same terms as symex1's"),
    with a `README.md` and `SHA1SUMS`. The `result.json` and the PDF stay in the scratch archive. Held by
    `tests/content/test_emoji_deletion.py` and `tests/revisions/test_emoji_resolution.py`, 18 of whose 33 tests fail
    without the fix. A tracked deletion of the emoji, of a span across three runs or of the paragraph gives Word's E2
    run, canonically (ids, dates, authors and rsids aside), and its rejection gives back Word's E0 run. Reject All of
    Word's save brings E2 to E4 back as E0's run, and Accept All is as before. `test_emoji_items.py`'s tracked-deletion
    test now expects `w:delText`.
  - **Not ours: core-ts's span-writer gap.** Our span writers see the emoji (the bullet above). An untracked deletion
    removes the element, and a tracked one puts its run in a `w:del`, now in Word's form.
  - **Kept: the content API's refusal for any other kept element** (`address.read_only`, CR-011 Phase F). The
    renamers, as docx4j's, rename in any run-level element, so the revisions engine renames both branches of one
    holding no emoji (a Choice `w14` and a Fallback, each `w:delText`, rejected). But the content API still refuses a
    tracked edit through one, since Word's tracked form of such an element is unmeasured.
- **Decided 2026-12-22: Office JS's characters for an emoji, core-ts's CR-040 D1.** Until then `office_item_text` gave
  a `w16se:symEx` the character `w16se:char` names (the first bullet: unmeasured then). core-ts's round `core-ts-emoji`
  (above; its CR-040 sections 4.1 and 5) measured Office JS. `Paragraph.text`, `Body.text` and a range read each
  `w16se:symEx` as the two characters `12` (U+0031 U+0032), whatever the Fallback holds, as they read any `w:sym` as `(`.
  So `[😀]` in Word's form reads `[12]`, two in one Choice `[1212]`, `a😀b😀c` `a12b12c`, a Fallback holding `#` `[12]`
  (`e01`), and a bare `w16se:symEx` as a run's own child `[12]` (`e02`). An emoji as plain `w:t` reads as itself.
  `search("😀")` finds only a plain one, and a wildcard `\[?\]` doesn't match `[12]`. Word deletes and formats the run
  whole (`e04`, `e05`, `e12`), and `insertText("😀")` writes a plain `w:t` in a run of its own (`e10`), as this package
  does. The user decided it: "follow core-ts's CR-040 D1, which keeps the real character in text extraction and tracked
  changes". Asked how to go on while core-ts's D7 round (what `search("1")`, `"2"` or `"12"` find over an emoji) was
  unrun, the user chose "Build now, emoji a stop (Recommended)", the answer saying that the stop would be D7's option
  (c), "provisional and pinned by a test, and changed when the round reports". The round reported before the build was
  committed, so the build is the measured rule, not (c) (below).
  - **Built.** `text_model.OFFICE_SYMEX`, `12`, is `OFFICE_CHARACTERS`' entry for `w16se:symEx`, so `office_item_text`
    gives it whatever the element names, as core-ts's `SYMEX_OFFICE_TEXT` (a value naming no character is unmeasured,
    and core-ts gives it `12` too). Word's element is one segment of `12` for each `w16se:symEx` its branch holds, so
    two codes in one Choice are one item of four units; `Segment.emoji` marks it, and a bare `w16se:symEx` under
    `mce_preprocess=True`. Every Office JS reader follows: `Paragraph.text`, `get_text` in the accepted and original
    views, `Body.text`, `Range.text`, a cell's value, a table's values, a control's text, and every offset and address
    computed from Office JS's characters (a search hit, a tracked change's range, a comment's anchor, `find`'s
    `SearchHit`). The text model's runs keep their `office_offset` where the lengths agree (CR-013 Q11's map,
    `office_as_model`), and an emoji's character, a code point, is never as long as its `12`, so the emoji's run takes
    no offset and stands alone, the runs either side keeping theirs. core-ts does the same for a BMP emoji, its units
    UTF-16, where an emoji outside the BMP is two units and joins its neighbours.
  - **The character kept** (D1 (a)): the text model (`extract`, `plain_text`, `markdown`, every view, `get_text(view=
    "markup")`), `text_of`, the revisions engine (`rtrees.item_text`, its change lists, Accept and Reject), so
    `TrackedChange.text`, which reads the change's `text`, and `item_text`, docx4j's characters, which a bound block
    control writes back into its node (`characters="docx4j"`). **The departure:** `TrackedChange.text` of `e05`'s
    deletion is `[😀]` here, where Office JS's reads `[12]`, as core-ts's section 3.5 has it. The python-docx facade's
    `run_text` reads only a run's own `w:t`, `w:sym` and the constant items, as python-docx does, so it reads neither
    form of the emoji, before this change and after it.
  - **One item to the writers** (D2 (a)). A span holding either unit takes the whole emoji: `Range.delete` and
    `insert_text(..., "Replace")` widen the range over an emoji at either end it cuts (`Range._take_emoji_whole`), and so
    does `Paragraph.splice` for any caller (`text_model.take_emoji_whole`); `split_at` snaps an edge inside an emoji to
    its start or its end, as it snaps a grapheme cluster, so a font write, a comment's markers, a hyperlink and a
    control over such a span take its run whole. A range made by address can end between the `1` and the `2`, which
    Office JS can't make; Word's answer there is unmeasured. An insertion point strictly inside an emoji, between its
    `1` and `2` or between two codes, is refused before anything changes: `SpanError` `range.cuts_emoji`, a new code in
    the style of `range.cuts_equation`, from `refuse_emoji_point`, which `refuse_equation` and `refuse_branch_text`
    call, the two guards every insertion route asks first (text, a paragraph break, a paragraph, a comment, a control,
    OOXML, tracked or not).
  - **Search: the measured rule, replacing (c)** (core-ts's D7 round `core-ts-emoji-search`, 2026-12-22, 16:37 to 16:40
    AEDT, Word 16.0.20326.20440, 3 jobs between the controls, 5 of 5 silent, on phase 0's `em-read.docx` byte for byte;
    core-ts's `test/emoji/results-search/` at `5458739` (its `manifest.json` lists each file's SHA-1), and the scratch archive's
    `~/claude-scratch-archive/core-ts/emoji-search-results/`, cited only; the portfolio's WD 0.110 REQ-202 NOTE,
    uncommitted). `search("12")` finds four hits, each in Segoe UI Emoji: paragraph 1's `[12]`, paragraph 3's (the `#`
    Fallback) and both in `a12b12c`, and none in `[1212]`, the one Choice holding two `w16se:symEx`. `"1"`, `"2"` and
    `"21"` find nothing anywhere. Deleting paragraph 1's `12` hit with tracking off (`s01`) leaves `[]`, Word's save
    having the emoji's run gone whole, its `w:rPr` element with it, and `"12"` then finds the other three. So to a
    search an emoji is atomic: a hit may take all of an element's units, and never starts or ends strictly inside them.
    `office_matches` and `wildcard_matches_across` drop such a hit (`cuts_emoji`), the hits found first and filtered
    after, as the grapheme rule's are, so every route holds it: a plain query, wildcards, `^p` across paragraphs, a
    wildcard search across marks, `Range.search`, `find`, and `replace_text`, which follows the same hits
    (`replace_text("1", ...)` replaces nothing). This package has no regular-expression search. Predicted by the rule
    and unmeasured: `"1212"` matches the two-code emoji, `"[12]"` and `a12b` match, a wildcard `\[??\]` matches
    `[12]`, and `replace_text("12", ...)` takes each single-code emoji whole. Under `mce_preprocess=True` a two-code
    Choice is two bare `w16se:symEx` in the run, each its own `12`, so `"12"` finds two hits in `[1212]` there, as
    core-ts's resolving load does; Word's own save writes two codes as two elements too (symex1), and whether Word's
    search then finds two is unmeasured.
  - Held by `tests/content/test_emoji_office_js.py` (the two rounds' cases built in code, the job ids cited, the
    predicted cases named as predicted) and `test_emoji_items.py`, with `test_emoji_deletion.py`,
    `tests/revisions/test_emoji_resolution.py` and `tests/text/test_symex.py` reading Office JS's `12` where they read
    `Paragraph.text`. No conformance row moved: `phase0/` and `dpp/` hold no `w16se:symEx`, and their ratchet
    (`test_the_run_is_the_committed_report`) passes unchanged. No Word round.
- **Decided 2026-12-22: aligned with core-ts's CR-040 §6.2** (the user: "align all three with core-ts"; `9fcf61e`).
  core-ts adopted this package's two rules for a range made from offsets (an edge inside an emoji widens, an insertion
  point inside one is refused) in its CR-040 section 6.2, on the user's yes there, as core-ts-2f reported it. That
  section is committed there as `1c298b4`. It listed three differences left, from this package's probe of `c30d1d6` on
  em-read's paragraph 1, `[😀]`, which reads `[12]`. Each is now core-ts's:
  - **When a range widens.** `Range`'s constructor widens a range with width, or one across paragraphs. A start
    strictly inside an emoji's `12` (`1212` for two codes in one Choice kept whole) moves to the emoji's start, and an
    end strictly inside one to its end, each in its own paragraph, as core-ts's constructor does (`Paragraph.emoji_at`
    and `take_emoji_whole`, over `text_model.emoji_around`, core-ts's `emojiAround`). It used to widen only at a write,
    so its reads cut. `Range(p, 2, 3)` was `[2, 3)` and read `2`, and is now `[1, 3)`, `12`. `Range(p, 1, 2)` was `1`
    and is the same `[1, 3)`. `Range(p, 2, 4)` was `2]` and is `[1, 4)`, `12]`. On `[1212]`, `Range(p, 2, 3)` was `2`
    and is `[1, 5)`, `1212`. Under `mce_preprocess=True` the two codes are two bare items, so the same range is
    `[1, 3)`. A collapsed range inside one is left as it is, and offsets at an item's edge are untouched. The writes
    are as they were: `Replace` with `X` gives `[X]`, a delete `[]`, and `Range(p, 2, 4).delete()` `[`. A range with
    width never has an edge inside an emoji now, so `Range(p, 0, 2).insert_text("x", "After")` and
    `Range(p, 2, 3).insert_text("x", "Before")` go beside the emoji (`[12x]`, `[x12]`), where their edge used to stay
    inside and they were refused. A delete and a replacement still widen at the write (`Range._widen_over_emoji`, which
    replaces `_take_emoji_whole`), for offsets set after the range is made. The paragraph primitives keep their
    widening (`take_emoji_whole` in `_splice_text` and `_landing`, `split_at`'s snap).
  - **The cost.** A paragraph holding no `w16se:symEx` is answered without its segments (`text_model.holds_emoji`,
    core-ts's `holdsSymEx`). That is a walk of the run-level lists that reads no text and resolves no property, and it
    errs only towards the segments (a paragraph-level `mc:AlternateContent` or a wildcard says yes). It costs 0.46 to
    0.55 µs a paragraph over `tables.docx` and `sample-docx.docx`, and 5.2 µs over `Symbols.docx` (24 runs a
    paragraph), a tenth to a seventeenth of `segments()`. Search hits are made without asking, since D7's filter keeps
    every hit whole, and so are the pieces of a range across paragraphs, whose own edges were asked (`Range._uncut`).
    `body.search` medians, before and after:
    - `tables.docx` `"e"` (58 hits): 1.88 and 1.92 ms;
    - `sample-docx.docx` `"e"` (130 hits): 0.88 and 0.91 ms;
    - `Symbols.docx` `"e"` (23 hits): 15.06 and 15.03 ms;
    - a 2,000-paragraph document of eight runs each, `"seven eager"` (365 hits): 82 and 82 to 86 ms;
    - the same document, `"the"` (12,176 hits): 87 to 90 and 90 to 94 ms;
    - the same document, `"e"` (95,740 hits): 133 and 154 ms. The last is the price of making each hit through one
      more call, and it was 310 ms while the hits still asked.

    A range made directly costs about 0.45 µs more for a paragraph of a few runs, and 5.4 µs for one of `Symbols.docx`'s.
  - **An empty insertion at a point inside an emoji changes nothing**, and returns the collapsed range, `(2, 2, "")`, as
    at any other point. It used to be refused (`range.cuts_emoji`). core-ts's code decides the other empty writes.
    `insertText` asks `assertOutsideEmoji` only for a text with length, and `Paragraph.insertText` only at a collapsed
    span with text, so `text = ""` (`insertText('', 'Replace')`), a delete of a collapsed range and
    `splice(at, at, "")` reach the primitive with nothing to write and change nothing. Here each was refused and now
    changes nothing, tracked or not. `insertParagraph`, `insertOoxml`, `insertComment` and `insertContentControl` ask
    whatever they are given, so `insert_paragraph("")` stays refused. `insertItemsAt` returns before asking when given
    no items, as `insert_items_at([])` always did here. A text of characters XML 1.0 excludes alone (`"\x02"`) is
    refused at a range, as core-ts tests the length before dropping them.
  - **A font write on a collapsed range inside an emoji changes nothing**, the paragraph byte for byte, as on any other
    collapsed range, an emoji's edges included. It used to be refused. Bold, italic, the name, the colour, the size,
    the underline, the highlight, both strikes, superscript and subscript are held, tracked and untracked.
  - **Built.** `refuse_emoji_point` is no longer asked by `refuse_branch_text` and `refuse_equation`, the two guards
    every route asked. Each insertion writer asks it, where core-ts asks `assertOutsideEmoji`, and before anything
    changes:
    - at a collapsed range, `Range.insert_text` with text, `insert_paragraph`, `insert_ooxml`, `insert_comment` and
      `insert_content_control` (`Range._refuse_emoji_point`, `Paragraph.refuse_emoji_point`);
    - `Paragraph._splice_text` with text, `refuse_paragraph_breaks` and `insert_items_at`;
    - `split.refuse_split`, and the content control's point (`_insert_at_point`).

    The message names the operation. `range.cuts_emoji` keeps no `word_error` and no Office JS error name: Word has no
    answer here. It pairs with core-ts's `InvalidArgument` as `range.cuts_equation` pairs with `NotSupportedError`.
  - **Beyond the three, from the same move, as core-ts's code does.** A style written through a collapsed range inside
    an emoji (`style`, `style_id`, `style_built_in`) now sets the paragraph's style, where `refuse_branch_text` used to
    refuse it. A `hyperlink` written there is refused as on any empty range (`range.empty`), as it was.
  - **Unchanged.** Every non-empty insertion at a point inside an emoji is refused, by every route, tracked or not. A
    search hit never cuts one. An equation keeps its own rule: an edge cutting one is refused (`range.cuts_equation`),
    never widened. `Paragraph.split_at`, a primitive taking an offset, still snaps an offset inside an emoji to its
    start or its end, as it snaps a grapheme cluster. core-ts's `splitAt` refuses one, the one difference left between
    the two, and not one of the three. Since this package's probe of `c30d1d6`, core-ts's `Paragraph.splice` and
    `splitRunsAround` widen a span that cuts an emoji, as `_splice_text`'s `take_emoji_whole` does here:
    `splice(2, 3, 'X')` on `[12]` now gives `[X]`, and `splice(2, 4, 'X')` gives `[X`, each returning `[1, 2)`, which
    reads `X`.
  - **Word settles none of it.** Office JS can make no such range: its search is atomic (D7), and it makes no range from
    offsets. No Word round.
  - Found and left, and fixed since in `a684100` (CR-013 section 14.14, the user: "yes, fix it"): untracked, text put
    at a point between two items of one run that hold no `w:t` went after the run. That covered two bare
    `w16se:symEx` under `mce_preprocess`, and two `w:sym` with a tab between them alike. The range returned named the
    point asked for, not where the text went. This was older than the emoji (`cb559d8`'s `[(\t(]` at 2 gave
    `[(\t(x]`, the range reading `\t`), and the tracked route cut the run there instead. Every writer now cuts the run
    there, so `[1212]` under `mce_preprocess` at 3 gives `[12x12]`, its range reading `x`, tracked or not.
  - Held by `tests/content/test_emoji_office_js.py` (section 6.2's cases), with `test_measurement_writes.py` listing
    `_uncut`'s `out.end`. The emoji files pass, 191 tests in `tests/content` and 17 in `tests/revisions`, and so does
    `tests/content` (5,203 passed, 2 skipped). The fast suite has 11,387 passed, 8 skipped and 6 xfailed. Its one
    failure is `test_office_js_subset.py::test_the_script_would_write_what_is_committed`, core-ts's section 67, which
    is the user's call and not this change's.
- **Decided 2026-12-22: `strict=True` keeps refusing `mv01-runs`** (section 10.2; the user: "(a) for the first"). A
  value the merge replaces is reported as CR-039 reports one, in every part, so `strict=True` still means that nothing
  the source said was set aside. Word never writes the shape: its emoji pair gives the same `w:rFonts` in both branches
  with nothing plain beside it. The alternative, a repeat made by resolving an element left silent, was one argument
  to `read_as_one_in_all`, and isn't taken.

## 11. Phase B: implementation notes (2026-12-22)

The fragment route, `70cf98d`; the records, the commit after it.

### 11.1 What was built

- **`insert_ooxml`'s fragment route** (Q5 (a)): `fragments._repair_breaks` runs `mc_run_properties.resolve` over the
  wrapped fragment first, then CR-037's and CR-030's passes, on one tree before the parse. So a fragment copied from a
  Word document, Word's emoji pair in it, is inserted with the branch Word reads as plain properties (docx4j's review
  item 1, `XmlUtils.unmarshal`). A flat OPC package goes through `load()`, so through `XmlPart._parse`.
- **`wml(...)` refuses the element**, as it refuses any skipped content: the model has no place for it, and code's own
  fragments are strict. `lenient=True` takes the loss, the element skipped. That is docx4j's D4 not followed: docx4j
  builds the element in code, which Word never needs, since its own save resolves it.
- **The records:** `schemas/PATCHES.md`'s note for the next refresh (Q2); `CHANGELOG.md` (Fixed); `tests/README.md`'s
  map of the test file and the three fixture folders; `CLAUDE.md`'s status list, engine, MCE and round-trip paragraphs;
  CR-002 section 12.3 item 13; this CR's status and the index's row.

### 11.2 What the build settled beyond the design

- **A value the merge replaces in a fragment is refused unless `lenient`.** The fragment route refuses what its passes
  take out (CR-030 Q4, CR-037 Q2), and a strict load refuses the same value (section 10.2), so `insert_ooxml` of a
  fragment giving `w:vanish` both plainly and in the branch is refused, the `FragmentError` naming the `w:vanish`
  replaced, as CR-030's and CR-037's refusals do. Word's pair, which the merge doesn't touch, is inserted.

### 11.3 Gates

Run once over both phases, each on its own, at `70cf98d`:
- **The fast suite** (`-m "not slow"`): 11,127 passed, 8 skipped, 6 xfailed (the caps rows), 1 failed.
- **The whole suite:** 13,247 passed, 8 skipped, 6 xfailed, 1 failed. `tests/test_performance.py` on its own: 7
  passed.
- **The one failure in both** is `test_office_js_subset.py::test_the_script_would_write_what_is_committed`, which
  predates this CR: core-ts's `HEAD` now lists `shadingColor` (its CR-002 section 67) three times, and the committed
  `tests/office_js_subset.json` doesn't. Updating it is the user's call.
- **`scripts/roundtrip.py`** over `samples/`: clean, 50 of 50 parts canonically identical, 0 differences, 0 skipped
  (34 boolean respellings), no part resolved, since no sample holds the element. Over the three fixture folders
  (`--samples tests/fixtures/mc-rpr/<round>`): every part canonically identical with 0 differences, `mc-resolved`
  23, 32 and 7 and `read-as-word` 2, 19 and 38 (`mcvanish1`, `check86`, `reparts-w1`). The script then reports "not
  clean" on 2, 17 and 14 skipped nodes: each is a value a merge replaced (`w:color`, `w:b`, `w:sz`, `w:szCs`, `w:u`,
  `w:vanish`), CR-039's `TakenAsWord`, which its skipped gate counts as it counts CR-039's own.
- **Phase C**, the Word check: section 12.

## 12. Phase C: the Word check (2026-12-22)

On the user's "CR-042 Phase C: run the Word check".

### 12.1 The round

- **Built** by `out/cr042-c/build.py` over `ed2f4e6`, and staged as `bridge/staging/cr042-c` with `cr042-c-control`
  (`cr044-b-control`'s two `mu-00-control` jobs, renamed).
- **Verified** by the portfolio session: pins `5ffacb3a126eab46` and `2ff26676c74c9e33`, and none of the inputs
  flagged.
- **Run** on the VM's go 941, 2026-12-22, 10:35:58 to 10:50:49: Word 16.0.20326.20440, bridge `958f35f`.
- **Results** are in `~/claude-scratch-archive/python/cr042-c-results/` and the share's `portfolio/<job>/`.
- **Each job** asked Word for its save, a PDF and UTF-8 text, and ran twice.

The 17 inputs:
- **this package's edited saves of the 15 inputs of the three rounds** (`mcvanish1` ×2, check 86 ×6, `reparts-w1` ×7).
  Each was loaded by default, every XML part was read, a paragraph `cr042-c` was appended, and it was saved by default.
  None lost or introduced anything. No save holds an `mc:AlternateContent` in a `w:rPr`, and each reloads with nothing
  skipped;
- **a purpose-built emoji package**, three paragraphs holding five of Word's emoji runs (the `w:rFonts` pair in
  `w:rPr`, `w16se:symEx` in content):
  - as built (`e00-emoji-source`);
  - as this package saves it (`e01-emoji-saved`: the pairs written as plain `w:rFonts`, the `w16se:symEx` elements
    kept).

### 12.2 The results: passed

- **All 36 runs were silent**, with no dialog. Both controls gave `30b6a7d21bea9de7`, and each a/b pair agreed.
- **Word reads every one of this package's saves as it read the original input.** `out/cr042-c/read_results.py`
  compares Word's save and text of each `s-` job with Word's save and text of that round's input (the `.word.docx`
  and `.utf8.txt` in `tests/fixtures/mc-rpr/`). The appended line is set aside, and rsids are ignored. It compares:
  - every character of every story part, with its run's `w:rPr`, canonical;
  - each style's and each numbering level's `w:rPr` and `w:pPr`, and the document defaults;
  - the text, line for line.

  All 15 are the same.
- **What that covers.** The properties this package resolves and merges are read by Word exactly as Word read the
  branches and repeats in the source, in every position the three rounds hold:
  - runs and marks;
  - both style kinds and the defaults;
  - a header, a footnote and a numbering level;
  - the tracked originals;
  - the nested elements of check 86.
- **`e01` reads as `e00`.**
- **The comparison catches a difference.** Run against a wrong reference (`86d` against `86f`'s save), it finds three.
- **Word puts the emoji pair back.** Word's save of `e01` writes each emoji run's `w:rFonts` pair back inside an
  `mc:AlternateContent` in its `w:rPr`, as its save of `e00` does. Both saves hold 5 `w16se:symEx` and 10
  `mc:AlternateContent` (the portfolio's count). Word rebuilds its own emoji form from the `w16se:symEx`, so the plain
  `w:rFonts` this package writes loses nothing (section 4.4).
- **Not compared:** the PDFs. They're with the results.
