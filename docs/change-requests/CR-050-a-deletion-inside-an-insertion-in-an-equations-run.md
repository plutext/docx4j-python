# CR-050: A deletion inside an insertion in an equation, kept and resolved: in a run and in a structure (docx4j `28b5a4e91` and `c8c09a13d`, rounds `mathrev-w1` and `mathrev-w2`)

**Status:** Decided 2027-01-01 (Q1 to Q3 as recommended, each (a)). **Phase A done 2027-01-01** (section 10), for 0.3.0.
**Phase B, the Word check, passed the same day** (round `cr050-b`, section 10.5): complete. Proposed 2026-12-22, on the user's
"write CR-050 for the math deletion". It follows docx4j-76's hand-off of
docx4j `28b5a4e91` (2026-12-20). Q1 to Q3 (section 7) are the user's. Amended the same day for docx4j `c8c09a13d`
(round `mathrev-w2`): a structure one author inserted and another deleted, the same gap in an equation structure's
`m:ctrlPr` (section 4.5; Q1 and Q2 restated).

**Depends on:**
- **Building:** nothing. docx4j `28b5a4e91` (`origin/VERSION_17_3_10`) is the reference: its schema change, its
  revisions engine and `MathNestedRevisionTest`.
- **The fork:** docx4j-xsdata-e5 confirmed that the fork's generator copes with both shapes. It confirmed the math
  run's recursive shape on 2026-12-20 (section 4.1), and `CT_RPrChange`'s optional `w:del` on 2026-12-22 (section 4.5),
  on a minimal schema with this repository's output options. Tell it if the regeneration finds otherwise.
- **The fixture:** docx4j-76 gave its leave on 2026-12-22 to copy Word's save from round `mathrev-w1`, unedited, citing
  the round. The file is `mathrev-w1-2-wrappers/golden/resaved__mathrev-wrappers.docx`, SHA-256 `de3e2260c317…`. It is
  a purpose-built probe (authors "Probe A/B/C", built by `mathrev-w1-src/build.py`), not a corpus document. core-ts was
  given the same file.
- **The structure's form:** docx4j `c8c09a13d` (`origin/VERSION_17_3_10`), its `wml.xsd` change, its revisions engine
  and `MathStructureNestedRevisionTest`. docx4j-76 gave its leave on 2026-12-22 to copy Word's two re-saves from round
  `mathrev-w2`, unedited: `mathrev-w2-1-nested/golden/resaved__mathrev2-nested.docx` and
  `mathrev-w2-2-outer/golden/resaved__mathrev2-outer.docx`. They are purpose-built (`mathrev-w2-src/build.py`).
- **The Word check (Phase B):** the user's go.

## 0. Summary

When one author deletes math another author inserted, Word writes the run as
`<m:r><w:ins B><w:del A>…</w:del></w:ins></m:r>`: a `w:del` nested in the run's `w:ins`. Word draws it struck
through, as deleted (round `mathrev-w1`).

This package's schema copy has no place for that `w:del`. It is the same as docx4j's before `28b5a4e91`. So the load
skips the `w:del` and its text, which has these effects:
- it is listed in `part.skipped`, and `strict=True` refuses the part;
- `tracked_changes` lists the insertion alone;
- an edited save raises `SaveLossError`, as do `accept_all` and `reject_all` followed by a save.

The text is right only by accident. The deleted text is in neither view, so losing it changes nothing a reader sees.

The change:
- re-copy `shared/shared-math-2ed.xsd` from docx4j `28b5a4e91` and regenerate;
- list the nested deletion as its own change, and resolve each change by its own kind, as docx4j's revisions engine
  does;
- make the text model's fallback for equations read a nested wrapper by its own kind;
- do the same for an equation structure: a `w:del` inside its `m:ctrlPr`'s `w:ins`, Word's form for a structure one
  author inserted and another deleted (round `mathrev-w2`). That takes a marked patch of `wml.xsd`'s `CT_RPrChange`,
  as docx4j's `c8c09a13d` changed it (section 4.5).

Phase B checks this package's saves in Word.

## 1. What Word does (round `mathrev-w1`)

docx4j-76's round, 20 December 2026: Word 16.0.20326.20440, purpose-built probes, golden, both controls matched. The
files are in `~/claude-scratch-archive/docx4j/mathrev-w1-results/`.
- **Word writes this form itself.** Word's save of `mathrev-wrappers.docx` (`resaved__mathrev-wrappers.docx`) rewrites
  an outer `w:ins` around a run holding its own `w:del` into `<m:r><w:ins …><w:del …>…</w:del></w:ins></m:r>`. Its PDF
  draws the run struck through, as deleted: in a deletion inside an insertion, the deletion wins.
- **Word moves outer revisions into the runs.** Word's save rewrites any outer `w:ins` or `w:del` around math into its
  own form: a `w:ins` or `w:del` inside each `m:r`, and the structure's `m:ctrlPr` (docx4j's review of PR #713, from
  the same round).

## 2. What docx4j does (`28b5a4e91`)

- **The schema.** `xsd/shared/shared-math-2ed.xsd`: `EG_MathRunTrackChangeContent`'s repeating choice takes
  `EG_MathRunTrackChanges`, as a math `CT_R`'s does. It's three lines, commented in place.
- **The revisions engine:**
  - **Listing:** the lister lists a nested wrapper as its own change, after the one around it and apart from it, as a
    run's is.
  - **Resolving:** `MathRunT` records the list its wrapper was listed in, and the resolver keeps or removes the wrapper
    there. It drops an `m:r` left with no text, looking into its wrappers, after a kept wrapper too.
  - **Reading:** `Texts` and `Trees` read a math run's content recursively, each wrapper by its own kind.
- **The text model.** The fallback for an equation outside the LaTeX converter applies the view's rule to what is
  nested.
- **The semantics** (`MathNestedRevisionTest`, 5):
  - neither view has the nested text: not the accepted one (it was deleted), nor the original (it was inserted);
  - Accept All and Reject All both remove it, and leave no wrapper and no empty `m:r`;
  - the deletion is listed apart, with its own author and its text;
  - each change resolved alone:

    | Change | Resolved | The text |
    |---|---|---|
    | the deletion | accepted | goes with its run |
    | the deletion | rejected | is back as B's insertion |
    | the insertion | accepted | stays, with the deletion left in the run |
    | the insertion | rejected | goes with its run |
- **Not changed by `28b5a4e91`.** A structure's `m:ctrlPr` typed its `w:ins` and `w:del` as `CT_RPrChange`, where
  ECMA-376's `CT_MathCtrlIns` takes a `w:del` inside a `w:ins`, so a structure inserted and then deleted by another
  author lost the deletion the same way. docx4j measured Word and changed that two days later, in `c8c09a13d`
  (section 4.5).

## 3. What this package does today (measured 2026-12-22, main `ad59fe2`)

`schemas/shared/shared-math-2ed.xsd` is docx4j's at `28b5a4e91~1` byte for byte. `28b5a4e91` is the only docx4j commit
to touch the file since the copy (`git log 2853b7280..HEAD -- xsd/shared/shared-math-2ed.xsd`).

The probe (the scratchpad's `math_nested.py`) is docx4j's shape: `x`, `+`, then `y` inserted by B and deleted by A in
Word's form, then `=z`.

| | Today | docx4j at `28b5a4e91` |
|---|---|---|
| the load | the `w:del` skipped: `part.skipped` holds a `SkippedNode` (`w:del` in `Ins1`), logged | kept |
| `strict=True` | refuses the part | (no such mode; the element is kept) |
| `tracked_changes` | B's insertion alone, its text `''` | both, the deletion A's with text `y` |
| the accepted, original and markup views | `$x+=z$` each | no `y` in any view |
| an untouched save | the bytes | the same form |
| `accept_all` or `reject_all`, then a save | `SaveLossError` (the gate, CR-033 Phase B) | `x+=z`, no wrapper, no empty `m:r` |

Word's own save from the round behaves the same. `resaved__mathrev-wrappers.docx` holds one such run, and its load
here logs the same skip, so `tracked_changes` can't list that deletion.

## 4. Design

### 4.1 The schema and the regeneration

- **The copy.** `shared/shared-math-2ed.xsd` is copied from docx4j `28b5a4e91` verbatim, with docx4j's comment. That's
  the precedent of CR-001 section 14.11, where this file was copied on top of a refresh. `schemas/PATCHES.md`'s opening
  paragraph names the file's commit, as it names chartex's. It carries no patch of this repository's (Q1).
- **The patch.** `wml/wml.xsd`'s `CT_RPrChange` gains an optional `w:del` of its own type after its `w:rPr`, as
  docx4j's `c8c09a13d` has it, with docx4j's comment and a `docx4j-python` marker: the next patch in `schemas/PATCHES.md`,
  retired at the next refresh of `wml.xsd`, as patch 8 is (section 4.5, Q1). A copy of `wml.xsd` would bring docx4j's
  other changes since `46c727bf8` with it, among them CR-091's admission of `mc:AlternateContent` into `EG_RPrBase`,
  which CR-042 Q2 keeps out.
- **The regeneration.** `codegen/generate.sh`, then `--check`.
- **The expected diff.** The math run's change wrappers (`Ins1` and `Del1`, both `CTMathRunTrackChange`) gain `w:ins`
  and `w:del` in their content. docx4j-xsdata-e5 has said:
  - it is one compound field of `m:t`, `Ins` and `Del`, and needs `DeferredImports`, which the configuration already
    sets;
  - `Ins1`'s field stays `content`.

  Phase A reviews the generated diff and `codegen/el_tables/`. A rename of `Ins1` or `Del1` would reach
  `model/revisions/trees.py`, `tests/test_el.py` and `tests/test_misplaced.py`, which name them.

### 4.2 The revisions engine (`model/revisions/`)

docx4j's change, ported part for part:
- **`lister._math`:** a math run's wrapper holding a wrapper lists the inner one as its own `MathRunT`, after the outer,
  with the list it stands in.
- **`change.MathRunT`:** gains that list (`holder`: the run's content, or the outer wrapper's).
- **`resolver.math_run`:** keeps or removes the wrapper in its own list. A run's text test looks into its wrappers,
  recursively, so an `m:r` left with nothing goes, after a kept wrapper too.
- **`texts` and `trees`:** read a math run's content recursively, each wrapper by its own kind, so the deletion's text
  is `y`.

The content API's `TrackedChange` views come from the lister and resolve through the resolver, so they follow.

### 4.3 The text model

- **`extractor._math_text`,** the fallback for an equation outside the LaTeX converter, applies the view's rule at each
  level of a run's wrappers. Today it reads one level.
- **`OmmlToLatex._collect`** already recurses under the view's rule. Phase A checks that the regenerated nested class
  is read by kind (`rtrees.name`) as the outer one is.

### 4.4 Not in this CR

- **docx4j `5f1bf4945`** (2026-12-22): a bookmark, range, permission or proofing mark in an equation makes this
  package's LaTeX converter fail too. It was offered to the user separately on 2026-12-22, as a plain fix with no
  schema change. **Amended 2026-12-23:** fixed, with no CR (CR-011 section 13.2's amendment of that date); the
  revision wrappers around math are still refused, as at docx4j's `5f1bf4945`, and nothing in this CR changes.

### 4.5 A structure inserted and then deleted (amended 2026-12-22; docx4j `c8c09a13d`, round `mathrev-w2`)

**What Word does.** Round `mathrev-w2` was docx4j-76's: 22 December 2026, Word 16.0.20326.20440, golden, markup
inline, controls matched, purpose-built probes. Its files are in `~/claude-scratch-archive/docx4j/mathrev-w2-results/`.
- **Word reads ECMA-376's form silently,** and its save keeps it. In that form the structure's `m:ctrlPr` holds a
  `w:ins` with a `w:del` inside, in place of the `w:ins`'s `w:rPr` (`CT_MathCtrlIns`).
- **Word writes the form itself** for an outer `w:ins` around an equation whose structure is deleted, and for a `w:del`
  around the structure.
- **Word draws such a structure as deleted,** in the deleter's colour. A fraction whose runs are plain shows only its
  bar so.

**What docx4j does (`c8c09a13d`).**
- **The schema:** `wml.xsd`'s `CT_RPrChange` takes an optional `w:del` after its `w:rPr`. The change is additive, so
  `CTCtrlPr`'s accessors keep their types. A `w:rPrChange` never holds one.
- **Listing:** the nested `w:del` is listed as its own structure change, kept apart from the insertion
  (`MathStructT.nestedIn`).
- **Resolving,** each change on its own:

  | Change | Resolved | The structure |
  |---|---|---|
  | the deletion | accepted | goes |
  | the deletion | rejected | the insertion stays, its run properties the deletion's |
  | the insertion | accepted | the deletion stays as the structure's own |
  | the insertion | rejected | goes |

  Accept All and Reject All both remove the structure.
- **The text model's markup** finds a structure's own `w:ins` or `w:del` among an equation's revisions, nested ones
  included. It writes the Reject All form deleted and the Accept All form inserted, as for revisions in runs. Before,
  a structure's own change went unmarked in markup.
- **The views:** the structure is in neither view.
- **The tests:** `MathStructureNestedRevisionTest` (5), on Word's re-saved forms (S1, the fraction and its runs; S2,
  the fraction alone).

**What this package does today** (measured 2026-12-22 at `07db4e7`; the scratchpad's `mathrev2_load.py` and
`math_struct_markup.py`):

| File | Nested forms | The load |
|---|---|---|
| `mathrev2-nested.docx` (the input) | 3 in an `m:ctrlPr` | 6 `w:del` skipped, 3 in `Ins2` (an `m:ctrlPr`'s `w:ins`) and 3 in `Ins1` (a run's) |
| `resaved__mathrev2-nested.docx` (Word's) | 3 | the same 6 skipped |
| `resaved__mathrev2-outer.docx` (Word's) | 3 | 8 skipped, 3 in `Ins2` and 5 in `Ins1`; `tracked_changes` lists 4 insertions and no deletion |

The consequences are section 3's: `strict=True` refuses, and an edited save raises `SaveLossError`.

There's a second gap, outside the nesting. A fraction whose `m:ctrlPr` alone holds a plain `w:del` or `w:ins`, with
plain runs, reads `$x=\frac{a}{b}$` in the markup view, unmarked. The accepted and original views are right: `$x=$`
and `$x=\frac{a}{b}$` for a deletion. This is the markup gap docx4j's commit closed.

**The design:**
- **The schema:** the patch of section 4.1.
- **The engine:** `lister._math`'s `m:ctrlPr` branch lists a nested `w:del` as its own `MathStructT`, recording the
  insertion it is nested in, and `resolver.math_structure` resolves each by the table above.
- **The text model:** the markup view writes a structure's own change, nested or not, as it writes a run's: the two
  forms, `{--…--}{++…++}`.
- **The checks after regenerating:** `Ins2` and `Del2` (an `m:ctrlPr`'s) keep their names. Every `CT_RPrChange` gains
  the field `del_value`, since `del` is a Python keyword (docx4j-xsdata-e5, 2026-12-22). It is always `None` on a
  `w:rPrChange`, which no Word file fills. `codegen/names/` and the hand-written code must expect that name.

## 5. Tests

- **`MathNestedRevisionTest`'s five, ported** (`tests/revisions/test_math_nested.py`), on its paragraph
  (`Case: x=+1`, `y` inserted by Probe B and deleted by Probe A):
  - the load and a save keep the form;
  - `accept_all` and `reject_all` each leave `x=+1`, no wrapper, two `m:r`;
  - the deletion is listed apart, with author and text;
  - each change resolved alone, the four sequences of section 2;
  - no view, nor the LaTeX, has `y`.
- **`MathStructureNestedRevisionTest`'s five, ported** (`tests/revisions/test_math_structure_nested.py`), on Word's
  S1 and S2: load and save keep it; Accept All and Reject All remove it; the two changes listed apart; each resolved
  alone (section 4.5's table); in neither view, and marked in markup.
- **The markup of a structure's own plain change**, a `w:del` and a `w:ins`, each with plain runs.
- **Word's save as a fixture** (`tests/fixtures/math-nested/`, unedited, `SHA1SUMS`, a `README.md` citing round
  `mathrev-w1`, 20 December 2026, Word 16.0.20326.20440), with docx4j-76's leave: `resaved__mathrev-wrappers.docx`.
  The tests:
  - `part.skipped` is empty, and `strict=True` reads the part;
  - `tracked_changes` lists the nested deletion;
  - an edited save keeps it;
  - `canon.compare` of the source and an untouched save is identical.
- **Word's two `mathrev-w2` re-saves** as fixtures beside it (`resaved__mathrev2-nested.docx`,
  `resaved__mathrev2-outer.docx`; the README citing round `mathrev-w2`, 22 December 2026), with the same four tests.
- **The gates:**
  - `codegen/generate.sh --check`;
  - the fast and slow suites, one at a time;
  - `scripts/roundtrip.py`, unchanged;
  - `tests/README.md`'s map;
  - CHANGELOG ("a deletion inside an insertion in an equation's run is kept; the load dropped it").

## 6. Phases

- **A** (1½ days): sections 4.1 to 4.3, 4.5 and section 5.
- **B, the Word check** (¼ day; the user's go). Round `cr050-b`, with the control set: this package's saves of
  `resaved__mathrev-wrappers.docx`:
  - an edited save, with the nested form kept;
  - `accept_all`;
  - `reject_all`;
  - each of section 2's four single resolutions;
  - and the same for `resaved__mathrev2-nested.docx`, with section 4.5's four.

  Each should open silently, and its PDF should draw the run as Word's own save draws it, or without it once resolved.

## 7. Questions for the user

**Decided 2027-01-01**, each as recommended, by the user's "yes" to "Shall I build CR-052 phase C and CR-050 (with option
(a) for its three questions) as local commits, ready for 0.3.0?"

- **Q1. The schema** (restated 2026-12-22).
  - (a) Re-copy `shared-math-2ed.xsd` verbatim, and patch `wml.xsd`'s `CT_RPrChange` (the next patch, section 4.1).
  - (b) Patch both files.

  **Recommended: (a).** The math file differs from docx4j's by that change alone, so a copy brings nothing else and
  leaves nothing to retire. `wml.xsd` has to be patched, as CR-044's patch 8 was, because a copy of it would bring
  docx4j's other changes, CR-091's among them.
- **Q2. A structure inserted and then deleted** (restated 2026-12-22, after round `mathrev-w2`).
  - (a) Port `c8c09a13d` in this CR (section 4.5).
  - (b) A CR of its own, later.
  - (c) Leave it.

  **Recommended: (a).** Word reads and writes the form, measured, and today's load skips it in Word's own save. It's
  the same gap one level up, the same engine, and one regeneration and one Word check serve both. Phase A grows by
  half a day. The markup fix (section 4.5) comes with it.
- **Q3. The Word check.**
  - (a) Phase B.
  - (b) None, the saves writing Word's own form.

  **Recommended: (a).** The generated model changes, and the resolved saves are new output. CLAUDE.md asks for a Word
  check when saved output changes.

## 8. Risks

- **The regeneration reaches further than the group.** `generate.sh --check` and the generated diff's review hold it;
  docx4j-xsdata-e5 is told of anything the generator gets wrong.
- **Resolving order.** Accepting the insertion after its deletion was accepted must leave nothing (docx4j's "after a
  kept wrapper too"). Section 5's four sequences hold it.
- **Other nested forms.** A `w:ins` inside a `w:del`, or deeper nesting, is admitted by the schema once copied.
  Word's form is the one measured. The engine reads every level by its own kind, so another form resolves by the same
  rules.

## 9. Sources

- **docx4j `28b5a4e91`:**
  - `xsd/shared/shared-math-2ed.xsd`;
  - `docx4j-core/src/main/java/org/docx4j/model/revisions/` (`Lister`, `Resolver`, `Texts`, `Trees`,
    `TrackedChange`, `DocumentDescription`);
  - `model/text/Extractor.java`;
  - `docx4j-core-tests` `MathNestedRevisionTest`.
- **docx4j `c8c09a13d`:** `xsd/wml/wml.xsd` (`CT_RPrChange`); the revisions engine (`Lister`, `Resolver`,
  `TrackedChange`); `OmmlToMathML`; `model/text/Extractor.java`; `MathStructureNestedRevisionTest`.
- **Round `mathrev-w2`:** `~/claude-scratch-archive/docx4j/mathrev-w2-results/` (`run.log`), its builder
  `mathrev-w2-src/build.py`.
- **Round `mathrev-w1`:** `~/claude-scratch-archive/docx4j/mathrev-w1-results/`, with `run.log`, and its sources and
  docx4j's review of PR #713 in `mathrev-w1-src/`.
- **docx4j-xsdata-e5's note on the generator** (2026-12-20).
- **This package:**
  - `schemas/shared/shared-math-2ed.xsd`, `schemas/PATCHES.md`;
  - `model/revisions/` (`lister.py`, `change.py`, `resolver.py`, `trees.py`, `texts.py`);
  - `model/text/extractor.py` (`_latex`, `_math_text`);
  - `model/math/omml_to_latex.py` (`_collect`);
  - CR-001 section 14.11, CR-033 Phase B, CR-044.

## 10. Phase A: implementation notes (2027-01-01)

### 10.1 The schema and the bindings

- `shared/shared-math-2ed.xsd` is docx4j's at `28b5a4e91`, blob for blob, and `wml/wml.xsd` has patch 12 (`schemas/PATCHES.md`).
- **The regeneration renamed classes, so two names are set by hand.** Left alone, the generator called the nested `w:ins` and
  `w:del` `Ins1` and `Del1`, and moved those names' holders on to `Ins2` and `Del2`, and theirs to `Ins3` and `Del3`: a class would have
  changed its meaning under callers. `codegen/names/wml_overrides.json` names the nested ones `CtMathRunTrackChangeIns` and
  `CtMathRunTrackChangeDel`, as that field's other classes are named, and every existing class and `el` factory keeps its name.
- **A departure from docx4j's `CT_RPrChange`.** docx4j types the new `w:del` `CT_RPrChange` itself. Here it is a type of its own extending it
  (`CtRprChangeDel`), so that `CTRPrChange` still stands for `w:rPrChange` alone. Section 4.5 expected the field's name, `del_value`.
- Three classes and three scoped factories are added. `generate.sh --check` is byte identical.

### 10.2 The revisions engine

Sections 4.2 and 4.5, as docx4j's. A `MathRunT` has the list it stands in (`holder`), and a `MathStructT` the insertion round it
(`nested_in`). Changes resolve last first and a single change listed before another was resolved is refused, so a nested deletion is always
resolved before the insertion round it.

An insertion accepted leaves the nested deletion in the run, re-typed for its new list, or as the structure's own. A wrapper's `m:rPr` and `w:rPr`
go to what holds it, as before.

**An unknown element in the nested deletion** (CR-037) is left skipped, as one in the insertion alone is, since no file measures either. The pass went by the
parent's name, and a `w:del` in a `w:ins` is a run's content in a paragraph and not in an equation, so it now goes by the outermost of the two
(`read_through._is_host`). Its test of the schemas also missed a declaration with a type of its own; it sees them now.

### 10.3 The readers

- **The accepted view was wrong too**, which section 0 didn't say. With the nested `w:del` skipped, a fraction inserted by one author and deleted by
  another read as inserted: `$q=\frac{a}{b}$`, or `$q=\frac{}{}$` where its runs were deleted as well. It is now in neither view. `Paragraph.text` the same.
- **The markup view** marks a structure's own change (section 4.5's second gap). Maths inserted and then deleted is the same in both views, so
  it has no marker, as in docx4j; Word draws it as deleted.
- **A script's base, a matrix in brackets and an arrow are counted as the view keeps them** (`OmmlToLatex._there`). A tracked one-character base read
  `{c}^{2}` in a view and `c^{2}` in its resolved copy. docx4j's `9e138d13f` had corrected that and it wasn't ported. A neighbour the view hides was
  counted too, which docx4j still does: there `c` with a deleted `d` beside it is `{c}^{2}` in the accepted view. The maths is the same either way.

### 10.4 Checked

- **66 tests** (`tests/revisions/test_math_nested.py`, one file for both forms): docx4j's ten, Word's three saves, one author's changes and then the
  other's in each order, and the markup and base cases. All but the fixtures' checksum test fail on the old code.
- **1,800 random documents** with 19,343 changes, 3,714 of them nested, in runs, fractions, scripts, roots and brackets, a structure inside another among them. In each,
  Accept All, Reject All and a random choice for each change, taken one at a time in random order, left what an independent reading of the source XML says; and each
  view's text, Markdown and `get_text()` equalled its resolved copy's.
- **1,816 real documents and fixtures**, before and after: only the three new fixtures changed. 16 hold equations and 7 of those tracked changes, the three
  among them, so real documents say little here.
- `scripts/roundtrip.py` clean over 50 parts; the 17 acceptance documents canonically identical; the whole suite.

**Found, not changed.** In a part where CR-030's pass runs, a `w:br` in the `w:ins` or `w:del` of an equation's run is wrapped in a `w:r`, which has no place
there and is listed as skipped. It was so before, one level down or two.

### 10.5 Phase B, the Word check (2027-01-01): passed

Round `cr050-b`, run at the user's "yes": 42 jobs and its two controls, Word 16.0.20326.20440, every one opened silently. The results are in
`~/claude-scratch-archive/python/cr050-b-results/`.
- **18 of this package's saves**, each opened and saved twice: `resaved__mathrev-wrappers.docx` and `resaved__mathrev2-nested.docx` edited, accepted, rejected, and
  with one author's changes accepted or rejected; then the first's nested deletion and its insertion, each accepted and rejected alone. Word's save of each has the
  text and the number of changes ours has. Its PDFs draw a nested deletion as deleted, and a fraction alone deleted with only its bar struck.
- **Word's own Accept All and Reject All of the three fixtures** leave the equations and the text this package leaves, all six. They are fixtures now
  (`tests/fixtures/math-nested/word/`), so section 2's and section 4.5's tables no longer rest on a reading of the markup.

**Two readings differ, and stay:**
- **Word's list of the changes** (`getTrackedChanges()`) has one change where ours has several. A structure inserted and then deleted whole is one `Deleted`. An
  equation inserted whole with a deletion inside it is one `Added`, and the deletion isn't listed. Ours lists each apart, as docx4j does, so that each can be resolved alone.
- **`Paragraph.text` before the changes are resolved** has the deleted maths in Word, as it has any deleted text in that view (All Markup; CR-013's check 48). Ours leaves
  deleted text out. Once resolved the two are equal, all six times.
