# CR-042: An `mc:AlternateContent` in run properties, resolved on load as Word reads it (docx4j CR-091; WD REQ-302)

**Status:** Proposed 2026-11-28, on the user's ruling for the text-extraction paper's §7.18, relayed by the portfolio:
"§7.18 option (a), like docx4j". The element is resolved at the default load by REQ-302, as docx4j's CR-091 does. Q1 to
Q7 (section 7) were the user's. Amended 2026-12-20 for docx4j CR-091 phase 3 (section 4.7, Q6 settled, Q7 added).
Amended 2026-12-21: the pass runs before the parse behind a byte gate, and a parse listener is considered and not
recommended (section 4.1, Q1 (c)). **Decided 2026-12-22** (the user: "CR-042: Q1–Q7 as recommended"; section 7): the
pass before the parse behind a byte gate (Q1 (a)), a marked patch at the next refresh (Q2 (a)), a silent load (Q3
(a)), the merge in every part (Q4 (a)), `insert_ooxml` resolving and `wml(...)` refusing (Q5 (a)), Q6 as section 4.2
builds it, and the pass taking a plain repeat outside the main part (Q7 (a)). Phase A is ¾ day. Nothing is built; the
phases wait on the user's go.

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
