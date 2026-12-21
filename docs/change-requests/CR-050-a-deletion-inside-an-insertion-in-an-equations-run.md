# CR-050: A deletion inside an insertion in an equation's run, kept and resolved (docx4j `28b5a4e91`, round `mathrev-w1`)

**Status:** Proposed 2026-12-22, on the user's "write CR-050 for the math deletion". It follows docx4j-76's hand-off of
docx4j `28b5a4e91` (2026-12-20). Q1 to Q3 (section 7) are the user's.

**Depends on:**
- **Building:** nothing. docx4j `28b5a4e91` (`origin/VERSION_17_3_10`) is the reference: its schema change, its
  revisions engine and `MathNestedRevisionTest`.
- **The fork:** docx4j-xsdata-e5 confirmed on 2026-12-20 that the fork's generator copes with the recursive shape
  (section 4.1). Tell it if the regeneration finds otherwise.
- **The fixture:** docx4j-76 gave its leave on 2026-12-22 to copy Word's save from round `mathrev-w1`, unedited, citing
  the round. The file is `mathrev-w1-2-wrappers/golden/resaved__mathrev-wrappers.docx`, SHA-256 `de3e2260c317…`. It is
  a purpose-built probe (authors "Probe A/B/C", built by `mathrev-w1-src/build.py`), not a corpus document. core-ts was
  given the same file.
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
- make the text model's fallback for equations read a nested wrapper by its own kind.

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
- **Not changed.** A structure's `m:ctrlPr` types its `w:ins` and `w:del` as `CT_RPrChange`, where ECMA-376's
  `CT_MathCtrlIns` takes a `w:del` inside a `w:ins`. So a structure inserted and then deleted by another author would
  lose the deletion the same way. It is unmeasured whether Word writes that.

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

- **A structure's `m:ctrlPr`,** as docx4j leaves it (section 2; Q2).
- **docx4j `5f1bf4945`** (2026-12-22): a bookmark, range, permission or proofing mark in an equation makes this
  package's LaTeX converter fail too. It was offered to the user separately on 2026-12-22, as a plain fix with no
  schema change.

## 5. Tests

- **`MathNestedRevisionTest`'s five, ported** (`tests/revisions/test_math_nested.py`), on its paragraph
  (`Case: x=+1`, `y` inserted by Probe B and deleted by Probe A):
  - the load and a save keep the form;
  - `accept_all` and `reject_all` each leave `x=+1`, no wrapper, two `m:r`;
  - the deletion is listed apart, with author and text;
  - each change resolved alone, the four sequences of section 2;
  - no view, nor the LaTeX, has `y`.
- **Word's save as a fixture** (`tests/fixtures/math-nested/`, unedited, `SHA1SUMS`, a `README.md` citing round
  `mathrev-w1`, 20 December 2026, Word 16.0.20326.20440), with docx4j-76's leave: `resaved__mathrev-wrappers.docx`.
  The tests:
  - `part.skipped` is empty, and `strict=True` reads the part;
  - `tracked_changes` lists the nested deletion;
  - an edited save keeps it;
  - `canon.compare` of the source and an untouched save is identical.
- **The gates:**
  - `codegen/generate.sh --check`;
  - the fast and slow suites, one at a time;
  - `scripts/roundtrip.py`, unchanged;
  - `tests/README.md`'s map;
  - CHANGELOG ("a deletion inside an insertion in an equation's run is kept; the load dropped it").

## 6. Phases

- **A** (1 day): section 4.1 to 4.3 and section 5.
- **B, the Word check** (¼ day; the user's go). Round `cr050-b`, with the control set: this package's saves of
  `resaved__mathrev-wrappers.docx`:
  - an edited save, with the nested form kept;
  - `accept_all`;
  - `reject_all`;
  - each of section 2's four single resolutions.

  Each should open silently, and its PDF should draw the run as Word's own save draws it, or without it once resolved.

## 7. Questions for the user

- **Q1. The schema.**
  - (a) Re-copy docx4j's file verbatim.
  - (b) Our own marked patch (`docx4j-python`, patch 9), retired at the next refresh, as CR-044's patch 8 is.

  **Recommended: (a).** The file differs from docx4j's by that change alone, so a copy brings nothing else and leaves
  nothing to retire. CR-044 patched `wml.xsd` because a copy of that file would have brought other changes with it.
- **Q2. A structure's `m:ctrlPr`.**
  - (a) Leave it, as docx4j does.
  - (b) Measure whether Word writes a `w:del` inside an `m:ctrlPr`'s `w:ins`, and follow it here.

  **Recommended: (a).** It's unmeasured, docx4j leaves it, and changing it changes `CTCtrlPr`'s generated types. A
  round that finds Word writing it would be docx4j's first.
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
- **Round `mathrev-w1`:** `~/claude-scratch-archive/docx4j/mathrev-w1-results/`, with `run.log`, and its sources and
  docx4j's review of PR #713 in `mathrev-w1-src/`.
- **docx4j-xsdata-e5's note on the generator** (2026-12-20).
- **This package:**
  - `schemas/shared/shared-math-2ed.xsd`, `schemas/PATCHES.md`;
  - `model/revisions/` (`lister.py`, `change.py`, `resolver.py`, `trees.py`, `texts.py`);
  - `model/text/extractor.py` (`_latex`, `_math_text`);
  - `model/math/omml_to_latex.py` (`_collect`);
  - CR-001 section 14.11, CR-033 Phase B, CR-044.
