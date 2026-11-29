# CR-043: A universal measure (`10mm`, `0.5in`, `36pt`) in a twips or half-point attribute, read as Word reads it (docx4j CR-089 class J, `8005a5dda`)

**Status:** Proposed 2026-11-29, on the user's "write the CR", after docx4j's hand-off (docx4j-76, 2026-11-29).
**Decided 2026-11-29: Q1 to Q6 as recommended** (the user: "CR-043's six questions decided as recommended"; section 7).
**Phase A done 2026-11-29** (the user: "start phase A"; `2d78e00`, `b5d7c05`, `96573d2`; section 10), verified by hand:
- each of the 13 cases reads Word's value through the facade and the content API;
- the default save writes Word's integer, and `normalise=False` keeps the text;
- the fast suite: 10,853 passed, 1 failed (the Office JS subset's, which was already failing);
- the performance tests pass alone.

**Phase B done 2026-11-29** (the user: "do phases B and C"): the records. That covers `CHANGELOG.md`'s Fixed entry,
`CLAUDE.md` (the CR-021 bullet, the resources list) and CR-021 section 4.1's pointer. `tests/README.md`'s two rows came
with Phase A.

**Phase C done 2026-11-29** (section 11): rounds `cr043-c` and `cr043-c2`.
- **The Word check of the 13 saves passed.** Both runs open silently, and Word's save and PDF of each match its own
  `cr089-j1` results.
- **The probes changed Q3.** Word keeps the minus sign on a half-point measure, so the user ruled "keep the minus
  sign on half-point measurements as Word does" (section 4.5, built).
- **They also found table widths (Q7, section 12)**, outside this CR's scope.

**Q7 decided 2026-11-29** (the user: "do a Phase D"). **Phase D (section 13)** is the probe round `cr043-d1` first,
then the build. The round is read (section 13.5), and **Q8 and Q9 are decided as recommended** (section 13.6).
**The build is done 2026-11-29** (`7a8a039`, `fbf0edd`, `160a2ee`; section 14) and verified by hand:
- every measured width in this package's default save of the 14 inputs equals Word's own save, value and type;
- `normalise=False` writes each source exactly;
- the fast suite: 10,946 passed, 1 failed (the Office JS subset's, which was already failing);
- the slow suite: 2,120 passed;
- the round trip: 50/50 clean.

**Phase D's Word check passed 2026-11-29** (round `cr043-d2`, section 15). **Reopened the same day for Q8's
amendment** (section 17: a percentage as Word reads it, after docx4j's round `cr089-w1`; built in `3d6b4b9`).
Its save round `cr043-d3` passed on 15 of 16 cases; the percentage indent was then dropped whole (`b697401`), and
`cr043-d4` passed (section 18). **CR-043 is complete, 2026-11-29.** Things found along the way that predate this
CR:
- a fragment's kept values inserted into a part that kept nothing are saved as written (section 10.9 item 1).
  **Decided 2026-11-29: left as it is** (the user: "a fragment inserted into a part - that's ok"). Each such value
  reads as Word reads it, and Word reads each form as written.
- ~~the python-docx facade's `_Cell.width` reads `w:tcW` whatever its type~~. **Done 2026-11-29** (the user: "route our
  facade through values.table_width"; section 16).
Section 10.9 item 1, a fragment's kept values saved as written, predates this CR and waits for the user.

**Depends on:** nothing, to build. docx4j's `8005a5dda` (CR-089 phase 4, class J, committed 2026-11-29) is the
reference: `LenientInteger.universal` and its callers, with `LenientIntegerTest`'s two new tests. Word's round
`cr089-j1` is the oracle, read here from Word's own saves (section 3). It amends CR-021's rule (an integer attribute
holding letters is refused) for the attributes section 4.2 lists.

**Counterpart:** docx4j CR-089 section 8 U8; core-ts gets the same hand-off from docx4j. The portfolio's
`word_defects.md` records the dropped minus sign as WD-005 (portfolio `995b865`). Its amendment, that the sign belongs to the type (kept in half-points and table widths, section 13.6), is drafted there, uncommitted.

## 1. Why

From its second edition, ECMA-376 allows a **universal measure** (a decimal and a unit: `mm`, `cm`, `in`, `pt`, `pc`,
`pi`) in `ST_TwipsMeasure`, `ST_SignedTwipsMeasure` and the half-point measures. Word 365 opens one silently and reads it
(section 3). docx4j's round 2 of CR-089 found ten documents in 10,000 whose page margins are written `w:left="10mm"` and
the like.

This package reads such a value as unset and drops it on save. That is CR-021's rule: letters in an integer attribute
are a form Word refuses. So:
- a page set in millimetres reads no size or margins;
- an indent in centimetres reads 0;
- a font size in points reads the style's size, not the run's;
- **the default save deletes each value.** It leaves `<w:pgMar>` without the margins it was given (they're required
  attributes), `<w:sz/>` with no `w:val`, and a bare `<w:pgSz/>`, `<w:ind/>` or `<w:spacing/>`. So the file Word
  showed at A5 comes back at Word's default page size, with default margins.

## 2. What happens today (measured 2026-11-29 at `9dfc715`, on the round's own inputs)

The parse keeps each value as its text: `int` is exact since CR-021 phase 0, so the field holds the `str` and
`part.kept` lists it with `reason='invalid'`. The fork warns once per value (`ConverterWarning`: "`10mm` is not a valid
`int`"). `values.integer` reads `None`. Nothing is skipped, so `strict=True` loads.

| Case (input) | facade (`docx`) | content API | default save | `normalise=False` |
|---|---|---|---|---|
| j01 `w:pgMar` top/right/bottom/left `10mm` | margins `None` | | the four attributes dropped | `10mm` kept |
| j08 `w:pgSz` `148mm` x `210mm` | page width and height `None` | | `<w:pgSz/>` | kept |
| j09 `w:ind w:left="2cm"` | `left_indent` `None` | `left_indent` 0.0 | `<w:ind/>` | kept |
| j10 `w:ind w:left="-0.5cm"` | `None` | 0.0 | `<w:ind/>` | kept |
| j11 `w:spacing w:before="36pt"` | `space_before` `None` | `space_before` 0.0 | `<w:spacing/>` | kept |
| j12 `w:sz w:val="24pt"` | run size `None` | `font.size` 10.0 (the default) | `<w:sz/>` | kept |

Each drop is recorded in `last_save.normalised` (`after=None`). No fixture or sample in this repository holds a
universal measure in a `w:` attribute (all tracked WordprocessingML packages scanned, 0 files), so no test sees it.

## 3. What Word does (round `cr089-j1`, Word 16.0.20326.20318, 29 November 2026)

The round was docx4j's (staged for docx4j, 13 save jobs with PDFs). I read each input and Word's save
(`<job>.word.docx`) here. Every job opened silently, and every save writes the value back as an integer:

| Job | Input | Word's save |
|---|---|---|
| j00 | `w:pgMar` 567 (the control) | 567 |
| j01 | `10mm` | 567 |
| j02 | `1cm` | 567 |
| j03 | `0.5in` | 720 |
| j04 | `36pt` | 720 |
| j05 | `3pc` | 720 |
| j06 | `3pi` | 720 |
| j07 | `12.7mm` | 720 |
| j08 | `w:pgSz w:w="148mm" w:h="210mm"` | 8391 x 11907 |
| j09 | `w:ind w:left="2cm"` | 1134 |
| j10 | `w:ind w:left="-0.5cm"` | **283** |
| j11 | `w:spacing w:before="36pt"` | 720 |
| j12 | `w:sz w:val="24pt"` | 48 |

docx4j's commit message lists twelve of these; j11 is the thirteenth, and agrees.

**The rule, as docx4j states it from these saves:**
- **Millimetres** convert at 56.7 twips each, truncated. The exact 1440/25.4 would give 8390 and 11905 for j08, and
  56.7 rounded would give 8392.
- **A centimetre** is 567, **an inch** 1,440, **a point** 20, and **a pica** 240 (`pc`, and `pi` read as `pc`).
- **A half-point measure** is a tenth of the twips value, truncated: 24pt is 48.
- **The minus sign is dropped.** `-0.5cm` is +283, and the PDF lays the paragraph out to the right: Word defect WD-005.

**docx4j since `8005a5dda`:**
- `LenientInteger.parseMeasure` tries `universal` where the text ends in a letter, and else `parse` as before.
- It runs from `parseTwips`, `parseSignedTwips`, `parseHps` and `parseSignedHps` only. Those are the bindings of the
  three simple types and of `CT_HpsMeasure/@w:val` in `xsd/bindings.xjb`.
- Its pattern is `([+-]?)([0-9]+(?:\.[0-9]*)?|\.[0-9]+)(mm|cm|in|pt|pc|pi)`, matched whole. The arithmetic is
  `BigDecimal`, and the sign group is matched but not applied.
- A form that isn't one is dropped as before: `10px`, `10 mm`, `10MM`, a unit on an `ST_DecimalNumber`, a border's
  eighth-points.
- Each read is counted in the per-part report (`getUniversal()`).

**Not measured** (docx4j's list):
- a negative hanging, first-line or right indent;
- a negative half-point measure;
- table widths;
- `.5in`;
- exponents;
- upper-case units.

## 4. Design

### 4.1 The reading (D1)

`values.universal_measure(text, unit) -> int | None` is docx4j's `universal`:
- **The pattern** is docx4j's, matched with `re.fullmatch`. Digits are ASCII `[0-9]`, units are lower case, and no
  whitespace is allowed.
- **The arithmetic is `decimal.Decimal`, never `float`.** The factors are mm 56.7, cm 567, in 1440, pt 20, pc 240 and
  pi 240. The product is truncated toward zero.
- **For `unit="half-points"`,** the tenth is taken before the one truncation, as docx4j does: `1mm` is 5.67, so 5.
- **The sign is matched and not applied** (D5).
- `None` where the text isn't a universal measure.

### 4.2 Which attributes (D2, Q2)

The set is docx4j's binding set, read off this schema copy, which is docx4j's tree. It covers every `w:` attribute typed
`ST_TwipsMeasure`, `ST_SignedTwipsMeasure` or `ST_SignedHpsMeasure`, plus `CT_HpsMeasure/@w:val`. docx4j's copy types
that last one `xsd:unsignedLong`, with `ST_HpsMeasure` commented out, and its binding names it by path.

Counted here from `schemas/wml/wml.xsd`, that is **62 element/attribute pairs: 54 in twips and 8 in half-points.**
- **Page:** `w:pgSz`, `w:pgMar`, `w:cols`, `w:col`, `w:lnNumType`.
- **Paragraph:** `w:ind`, `w:spacing` (the paragraph's `before`, `after`, `line`; the run's `val`), `w:tab`,
  `w:framePr`.
- **Table:** `w:tblpPr`, `w:gridCol`, `w:trHeight`.
- **Run:** `w:sz`, `w:szCs`, `w:kern`, `w:position`, `w:fitText`.
- **Ruby:** `w:hps`, `w:hpsRaise`, `w:hpsBaseText`.
- **Settings:** `w:defaultTabStop`, `w:hyphenationZone`, the four drawing-grid settings.
- **Others:** `w:legacy`, `w:object`'s `dxaOrig` and `dyaOrig`, the frameset's `w:marTop` and the rest, `w:w`,
  `w:size`.

**Not in the set:**
- `ST_DecimalNumber` (`w:numId`, and in this copy `w:tblW`'s and `w:tcW`'s `w:w`);
- `ST_EighthPointMeasure` and `ST_PointMeasure` (borders);
- `ST_TextScale` and `ST_PixelsMeasure`;
- every other namespace.

Math's `CT_TwipsMeasure` (`m:lMargin` and the rest) is already a union holding the text, outside CR-021's namespaces.
It's unchanged.

**The table** is `docx4j_py/resources/universal-measures.json`, written by `scripts/generate_universal_measures.py` from
the schema copy and resolved through the model's `XmlContext`. Each row is keyed two ways:
- by holder class and field name, as `KeptValue` names them (`parent_class`, `field_name`), for the typed pass;
- by element and attribute, with a holder where one name binds two classes (as `integer-limits.json` does), for the lxml
  side.

It's never hand-edited. A test runs the script and compares (Q2). `resources/` is in `codegen/clean.py`'s `KEEP` whole.

### 4.3 Where it is read (D3, Q1)

**The text stays in the tree, as CR-021 keeps a decimal, and knows its reading.**
- **The pass.** After a part's parse (and after the repair pass's reparse), a pass keyed on `part.kept` runs if any kept
  value's (`parent_class`, `field_name`) is in the table and its text ends in a letter.
- **One walk.** It walks the part once and replaces each such field's `str` with a `MeasureText`: a `str` subclass in
  `model/values.py` holding the text and Word's reading.
- **The reading.** `values.integer` returns the reading for a `MeasureText`, and is otherwise unchanged.

What follows from that:
- **Every reader that goes through `values.integer` reads Word's value without a change.** CR-021 section 4.2's census
  holds that list: the facade, the content API, the resolver, the numbering emulator, the revision engine's width sums,
  and the validator's range report (CR-020 Phase B, CR-022).
- **The serialiser writes the `str`,** so `normalise=False` keeps the source's spelling.
- **A clean part pays only for looking at its kept list,** which is empty in the norm.
- **A plain `str` reads as today.** That covers a value set in code, and an attribute outside the table: `10mm` on
  `w:numId` stays `None`.
- **The lxml readers pass the unit:** `values.integer(text, measure="twips")`. They are `describe.py`'s page setup over a
  main part not yet read, and the normaliser's lxml table.

**The alternatives** (Q1):
- **(b) Convert to `int` in the tree, as docx4j's model holds a `BigInteger`.** No reader changes, but `normalise=False`
  can no longer keep the source's spelling, and the canon needs a new tolerated category for it.
- **(c) A unit at each call site.** That's about 25 typed readers of a measure attribute. One missed reads `None`
  silently, which is today's bug, and no census catches it.

### 4.4 Saving (D4)

- **The default save writes Word's integer.** The normaliser's integer row (CR-021 section 4.3) already writes
  `values.integer`'s reading of a kept text. So a `MeasureText` is written `567` and recorded in `last_save.normalised`
  (`before="10mm"`, `after="567"`).
- **The canon's lxml mirror gains the unit,** so `canon.compare(normalise=True)` writes the same integer into the source,
  and every category stays zero.
- **`w:sz@w:val` needs care.** It's one of the three pairs CR-021 section 4.3 leaves to the typed path, being `int` or
  `str` by holder, and j12 exercises it. The table's holder key decides it, and Phase A records how.
- **`normalise=False` writes `10mm`,** held to `boolean-spelling` as before.
- **A part never read is written byte for byte,** as always.

### 4.5 The minus sign (D5, Q3)

Dropped, as Word drops it (WD-005), on every attribute in the table. docx4j does the same, on the user's ruling there:
"follow Word's dropped sign". A negative integer (`-283`) keeps its sign, since only the universal form loses it. It was
measured on `w:ind/@w:left` alone, and Phase C measures the rest.

**Amended 2026-11-29, after Phase C's round `cr043-c`.**
- **Twips drop the sign, as before.** Word drops it on `w:ind`'s `firstLine`, `hanging` and `right` too (p01 to p03,
  each saved as 283).
- **Half-points keep it.** Word keeps it on `w:position`: `-3pt` is saved as -6 and the text is lowered about 3 pt
  (p04, both runs; the portfolio read the PDF too).
- **The user ruled:** "keep the minus sign on half-point measurements as Word does". So `universal_measure` applies the
  sign where the unit is half-points (`-3pt` is -6, `-1mm` is -5, toward zero) and drops it in twips.
- **This departs from docx4j `8005a5dda`,** which drops the sign in both units. docx4j has the finding through the
  portfolio, marked provisional.
- **The negative `w:sz` probe** (p14, an unsigned half-point measure) is in round `cr043-c2`, not yet run. The ruling
  covers it ahead of its result.

### 4.6 What a load says (D6, Q4)

Nothing new. The value is read, not repaired or lost:
- `part.kept` lists it, since its field holds its text;
- `last_save.normalised` records the integer the save wrote.

docx4j counts it in its per-part report, and this package's counterpart is `part.kept`. The fork's `ConverterWarning`
stays, as it does today for `720.5` (Q4).

### 4.7 Fragments and code (D7)

- **`wml(...)` and `insert_ooxml`** read a fragment's universal measure the same way, since the pass runs on their parse
  too.
- **The content API's setters** write integers, as before.
- **A deep copy keeps the `MeasureText`** (a test).

### 4.8 Unchanged

- **A form that isn't a universal measure** is dropped as CR-021 drops it: `10px`, `10 mm`, `10MM`, an exponent,
  surrounding whitespace.
- **Table widths, border eighth-points, DrawingML** are out of scope.
- **The range:** a converted value outside CR-022's rows is reported as any other is (`value.out_of_range`), never
  clamped. The 16-bit wrap isn't emulated (CR-021 Q7).
- **CR-021 section 4.1 gets a pointer here.** Its line "anything else reads `None`, because Word refuses it" has this
  exception.

## 5. Tests and oracles

- **The reading:**
  - `universal_measure` gives each of section 3's values;
  - docx4j's `assertNull` cases are `None`;
  - the arithmetic is exact: 210mm is 11907, not 11905, and 148mm is 8391, not 8392;
  - a half-point is a tenth: `1mm` on `w:sz` is 5;
  - the sign is dropped in twips: `-0.5cm` is 283, while `-283` is -283. Since section 4.5's amendment it's kept in
    half-points: `-3pt` is -6.
- **The fixtures:** `tests/fixtures/universal-measures/cr089-j1/` holds the 13 inputs (from the staging folder) and
  Word's 13 saves, unedited. It gets a `SHA1SUMS` and a `tests/README.md` row: docx4j's round, Word 16.0.20326.20318,
  2026-11-29. For each case:
  - the facade and the content API read Word's value (j01's margins 567 twips, 360,045 EMU; j12's `font.size` 24.0, Word's 48 half-points);
  - the default save writes Word's integer on each measured attribute, compared with Word's save there;
  - `normalise=False` writes the input's text;
  - the canon is at zero both ways.
- **The table:** the script's output equals the committed file, with 62 rows, and every row's class and field exist in
  the model.
- **Cost:** a part with no kept measure starts no walk (counted).
- **Fragments and copies:** `wml('<w:ind w:left="1cm"/>')` reads 567, and `deep_copy` keeps the reading.
- **The corpus:** `samples/` and the round trip are unchanged, since none of them holds a universal measure.

## 6. Phases

- **A** (D1 to D7, ½ day): the reader, the table and its script, the pass, the lxml rows, the fixtures and the tests.
- **B** (¼ day): the records (`CHANGELOG.md`, `CLAUDE.md`, `tests/README.md`, CR-021 section 4.1's pointer) and the
  registry.
- **C** (the Word check, ¼ day plus the bridge):
  1. the default save of each of the 13 inputs opens silently and lays out as Word's own save does, PDFs compared;
  2. a probe round of the unmeasured forms: a negative `firstLine`, `hanging` and `right`; a negative `w:position`;
     `.5in`, `10.mm`, `+1cm`; `12pt` on `w:spacing/@w:line` under `lineRule="auto"` and `"exact"`; a unit on an
     `ST_DecimalNumber` (`w:tblW w:w="5cm"` under `dxa`); `10MM`.

  Both ports follow what Word does. Each bridge check is the user's to accept.

## 7. Questions (decided 2026-11-29, every one as recommended)

The user, 2026-11-29: "CR-043's six questions decided as recommended". So each is (a):
- **Q1:** a `MeasureText` in the tree.
- **Q2:** the table generated from the schema copy.
- **Q3:** the sign dropped. Amended 2026-11-29 by the user after p04 ("keep the minus sign on half-point measurements
  as Word does"): dropped in twips, kept in half-points (section 4.5).
- **Q4:** the warning unchanged.
- **Q5:** docx4j's pattern.
- **Q6:** one probe round shared through the portfolio.

The options as they were put follow.

- **Q1, where the measure is read.** (a) The text stays in the tree as a `MeasureText`, which `values.integer` reads
  (section 4.3). (b) Converted to `int` in the tree. (c) A unit at each call site. **Recommended: (a).** It's CR-021's
  model, readers don't change, and `normalise=False` keeps the source.
- **Q2, the attribute table.** (a) Generated from the schema copy, committed, and checked by a test. (b) Hand-written,
  like `integer-limits.json`. (c) A fork change putting the simple type's name into field metadata. **Recommended:
  (a).** It's docx4j's binding rule read off the same schemas, with no fork release.
- **Q3, the minus sign.** (a) Dropped, as Word and docx4j do. (b) Applied, as the standard says. **Recommended: (a),
  for parity.** Saves then read as Word shows them.
- **Q4, the fork's warning.** (a) Unchanged, as for a decimal today. (b) Silenced for a value the engine reads, which is
  a fork change. **Recommended: (a) now.** (b) can go with the fork's next stage.
- **Q5, the unmeasured forms.** (a) docx4j's pattern until Phase C measures them, so `.5in` and `10.mm` are read and
  `10MM` is dropped. (b) Only the shapes Word was measured on. **Recommended: (a), for parity.**
- **Q6, Phase C's probe round.** (a) One round shared with docx4j and core-ts, through the portfolio. (b) This
  repository's own. **Recommended: (a).** docx4j's unmeasured list is the same.

## 8. Risks

- **`MeasureText` is a `str` subclass.** A `type(v) is str` test would miss it, while equality with `"10mm"` holds.
  Phase A's census finds any exact-type test over model fields.
- **`w:spacing/@w:line` under `lineRule="auto"` counts 240ths of a line,** though it's typed twips. Reading `12pt` there
  as 240 twips may not be Word's reading (Phase C).
- **A value CR-021 still drops leaves a required attribute missing.** Today's `<w:sz/>` and a `<w:pgMar>` short of its
  margins are what the save writes for a refused form. That stays for `10px`, and whether Word opens `<w:sz/>`
  silently is unmeasured here.
- **The walk** runs only on a part whose kept list names a measure, so its cost falls on files that have one.

## 9. Sources

- docx4j `8005a5dda`:
  - `docx4j-generated-objects/src/main/java/org/docx4j/wml/LenientInteger.java` (`parseMeasure`, `universal`,
    `getUniversal`);
  - `docx4j-core-tests/.../jaxb/LenientIntegerTest.java` (`aUniversalMeasureIsReadAsWordReadsIt`,
    `pageMarginsInMillimetresAreRead`);
  - `docs/developer/change-requests/CR-089-pdf-output-not-lost.md` section 8 U8;
  - `xsd/bindings.xjb` (the binding set).
- The round: the bridge's `staging/cr089-j1/` (inputs) and `portfolio/j00-twips/` to `portfolio/j12-sz-pt/` (Word's
  saves, PDFs, `result.json`).
- The portfolio's `docs/word_defects.md` WD-005.
- This package: CR-021 (sections 4.1 to 4.5), CR-022, `docx4j_py/model/values.py` (`integer`),
  `docx4j_py/openpackaging/normalise.py` (`integer_attributes`, `_integer_tables`), `docx4j_py/validator.py`
  (`_range`), `docx4j_py/model/content/describe.py` (the lxml page setup).

## 10. Phase A implementation notes (2026-11-29)

Phase A as built, on the user's "start phase A", with Q1 to Q6 as decided (section 7). Phases B (the records) and C
(the Word check) are not started. docx4j's `8005a5dda` (`LenientInteger.universal`, `LenientIntegerTest`) was read for
its semantics; Word's round `cr089-j1` is the oracle.

**Commits.**
- `2d78e00`: the fixtures, `tests/fixtures/universal-measures/` (10.2).
- `b5d7c05`: Phase A: the reader, the table and its script, the pass, the lxml readers, the tests.
- the commit after `b5d7c05`: this section.

### 10.1 What landed

| piece | where | what |
|---|---|---|
| the reading (D1) | `docx4j_py/model/values.py` | `universal_measure(text, unit)`, `MEASURE_UNITS`; `integer(value, measure=None)` |
| the text in the tree (D3, Q1) | `docx4j_py/model/values.py` | `MeasureText`, a `str` with `reading` and `unit` |
| the table (D2, Q2) | `docx4j_py/resources/universal-measures.json`, `scripts/generate_universal_measures.py` | 62 element/attribute pairs and 55 (class, field) rows (10.3); `values.universal_measures()` reads it once, as `UniversalMeasures` |
| the pass (D3) | `docx4j_py/openpackaging/universal_measures.py`, `docx4j_py/runtime.py` | `read(root, kept)`, `triggers(kept)`, `measured_fields()`; run from `UncheckedXmlParser.parse` (10.6 item 1) |
| the lxml readers | `describe.py`, `normalise.py`, `listnumbering/definitions.py`, `listnumbering/emulator.py` | `integer(text, measure="twips")` in `describe()`'s page over an unread main part; the unit by element, else by holder, in `normalise_tree` (the canon's mirror); the numbering emulator's `w:ind` readers (10.6 item 2) |
| the records | `normalise.py`, `validator.py` | a `Normalised` row's `before` and a `ValueOutOfRange`'s `value` are the plain text, never a `MeasureText` |
| the tests | `tests/content/test_universal_measures.py`; `tests/content/test_integer_readers.py` | 104 tests (10.5); the census's two new `int(` calls (10.7) |

### 10.2 The fixtures

`tests/fixtures/universal-measures/cr089-j1/`: the 13 inputs from the bridge's `staging/cr089-j1/<job>/` and Word's 13
saves from `portfolio/<job>/<job>.word.docx`, copied unedited on 2026-11-29. Each input is the same bytes as its copy in
`portfolio/<job>/` (`cmp`), and each save is the bytes its `result.json`'s SHA-256 names. Every `result.json` gives Word
16.0.20326.20318, `"opened": "silent"`, no dialog, no problem, `"complete": true`. `README.md` has the provenance and
section 3's table; `SHA1SUMS` lists the 26 files. The `result.json`, `job.json`, `taken.json`, `bridge.log` and PDFs
stay on the share. `tests/README.md` has the fixture row and the test file's row.

### 10.3 The table

The script reads `schemas/wml/wml.xsd` with lxml and finds **46 attribute declarations**: every attribute typed
`ST_TwipsMeasure`, `ST_SignedTwipsMeasure` or `ST_SignedHpsMeasure`, and `CT_HpsMeasure`'s `w:val`. They sit in 19
complex types: 26 declarations in 14 named types, and 20 in five anonymous ones (`w:spacing`, `w:ind`, `w:pgSz`,
`w:pgMar` and `w:legacy`). None is in an attribute group. The script raises if a later copy puts one
anywhere else. No other schema of the copy declares a `w:` attribute of these types.

It resolves each declaring type to the model's classes through the `XmlContext`:
- **a named type** is the `docx4j_py.wml` class whose own `Meta.name` is the type's, with its subclasses (none today);
- **an anonymous type** is the class the model binds that element to, in each class of the type or group that declares
  it. So `w:pgMar` and `w:pgSz`, in `EG_SectPrContents`, are two classes each (`CtSectPrPgMar` and
  `CtSectPrBasePgMar`), while `w:ind` and `w:spacing`, in `CT_PPrBase`, are one each (`PPr` inherits `PPrBase`'s
  field).

Each field is checked to be typed `int`. The element names are the model's, from `normalise._bound()`, the canon's own
rule (CR-021 Q5: only a class that declares the attribute counts).

**The counts, which agree with section 4.2's census:**
- **62 element/attribute pairs:** 54 in twips (36 `ST_TwipsMeasure`, 18 `ST_SignedTwipsMeasure`) and 8 in half-points
  (7 `CT_HpsMeasure/@w:val`, 1 `ST_SignedHpsMeasure`). 60 are keyed by element alone.
- **Two pairs need a holder,** because the element name also binds a class whose attribute of that name is not a
  measure:
  - `w:rPr/w:sz/@w:val`: a frame's and a frameset's `w:sz` are `CT_String`;
  - `w:framesetSplitbar/w:w/@w:val`: a run's `w:w` is `CT_TextScale`. This is section 4.2's "`w:w`".
- **55 (class, field) rows over 21 classes.** There are fewer rows than pairs because one class binds several element
  names: `CTTwipsMeasure` 7, `CTSignedTwipsMeasure` 5 and `HpsMeasure` 7. There are more classes than declaring types
  for `w:pgMar` and `w:pgSz` (14 and 4 rows), where one anonymous type is two classes. By schema type, the 55 rows are
  37 `ST_TwipsMeasure`, 16 `ST_SignedTwipsMeasure`, 1 `ST_SignedHpsMeasure` and 1 `CT_HpsMeasure/@w:val`.

**The file's form.**
- It has a head (`about`, `source`, `units`, `counts`) and then one row per line under `attributes` (`w:pgMar/@w:top`,
  with its unit and schema type) and `fields` (class, module, field, attribute, unit, schema type).
- The path spelling with a holder is `integer-limits.json`'s.
- The script takes 1.3 s; `--check` compares, and `test_the_script_would_write_what_is_committed` runs it.

### 10.4 The rules as built

1. **`universal_measure(text, unit)`** uses docx4j's pattern, `([+-]?)([0-9]+(?:\.[0-9]*)?|\.[0-9]+)(mm|cm|in|pt|pc|pi)`,
   with `re.fullmatch`. It is case-sensitive, ASCII digits only, with no whitespace or exponent.
   - The arithmetic is `Decimal(number) * factor` in a local context of `len(number) + 8` digits, so the product is
     exact at any length. For `"half-points"` it divides by 10 before the one `int()`, which truncates toward zero.
   - The sign group is matched and never applied (WD-005, with docx4j's comment).
   - It returns `None` where the text is no universal measure, and raises `ValueError` for a unit other than `"twips"`
     or `"half-points"`.
2. **`MeasureText(text, reading, unit)`** is a `str` subclass. A `str` subclass can't have `__slots__`, so `reading`
   and `unit` live in its `__dict__`.
   - It equals and hashes as its text, and `str(m)` is a plain `str`.
   - `copy` and `deepcopy` return the object itself, and a pickle keeps the reading.
   - Its `repr` is `MeasureText('10mm', reading=567, unit='twips')`.
3. **`integer(value, measure=None)`** reads a `MeasureText` as its `reading`, whatever `measure` says.
   - Given `measure`, a `str` ending in a letter is tried as a universal measure first, then read by CR-021's rule.
     This is docx4j's `parseMeasure`: `"720.5"` with a unit is still 720.
   - Without `measure`, a plain `str` reads exactly as before, so `"10mm"` is `None`.
4. **The pass** runs after every parse of `runtime.parser()`'s parser.
   - It does nothing unless the parse's `skipped.kept` holds a `KeptValue` whose (`parent_class`, `field_name`) is in
     the table and whose text ends in a letter (`str.isalpha` on the last character, docx4j's
     `Character.isLetter`).
   - It then walks the tree once (`iter_nodes(..., mce="all")`, wildcards skipped). Each table field holding exactly a
     `str` that `universal_measure` reads in the field's unit becomes a `MeasureText`.
   - The walk matches classes, not names. `KeptValue.parent_class` is a bare name, and one name of the table is shared:
     math's `CTTwipsMeasure`, a union that holds the text and is never kept. So a shared name could cost a walk but
     never change a reading (`test_math_s_twips_measure_is_its_own`).
5. **The save** goes through CR-021's typed integer row (`_changes`), unchanged. `integer(MeasureText)` is the reading,
   so the field is set to the `int` for the render and the `MeasureText` is put back after it (`_Change.before` holds
   the object). The record is `Normalised(..., before="10mm", after="567")`.
6. **The canon's mirror** (`normalise_tree`) handles an integer attribute of kind `"word"` whose text ends in a letter.
   It looks up the unit by (element, attribute), else by (holder, element, attribute), and passes it to `integer`. A
   pair outside the table reads as before.

### 10.5 The results, per fixture

Each reading over the input equals the same reading over Word's save, in the facade and in the content API
(`test_the_facade_and_the_content_api_read_word_s_value`). The one exception is the content API's effective
`font.size` where no run states one: Word's save adds a styles part (Normal at 12 pt) that the input lacks (10 pt).
The measured paragraph is the second (`MEASURED LINE`, `paragraphs[1]`).

"Default save" is the measured attributes in this package's save after the main part was read, compared with Word's
save, and the rows it recorded. "Canon" is `compare(normalise=True)` against the default save, then `compare()` against
`normalise=False`'s save, each `identical` with `word-normal-form` counting the rows.

| Job | input | Word's save | facade | content API | default save (rows) | `normalise=False` | canon |
|---|---|---|---|---|---|---|---|
| j00 | `w:pgMar` ×4 `567` | 567 | margins 360,045 EMU | | 567 (0) | 567 | 0 / 0 |
| j01 | `10mm` | 567 | 360,045 EMU | | 567 (4) | `10mm` | 0 (4) / 0 |
| j02 | `1cm` | 567 | 360,045 EMU | | 567 (4) | `1cm` | 0 (4) / 0 |
| j03 | `0.5in` | 720 | 457,200 EMU | | 720 (4) | `0.5in` | 0 (4) / 0 |
| j04 | `36pt` | 720 | 457,200 EMU | | 720 (4) | `36pt` | 0 (4) / 0 |
| j05 | `3pc` | 720 | 457,200 EMU | | 720 (4) | `3pc` | 0 (4) / 0 |
| j06 | `3pi` | 720 | 457,200 EMU | | 720 (4) | `3pi` | 0 (4) / 0 |
| j07 | `12.7mm` | 720 | 457,200 EMU | | 720 (4) | `12.7mm` | 0 (4) / 0 |
| j08 | `w:pgSz` `148mm` × `210mm` | 8391 × 11907 | page 5,328,285 × 7,560,945 EMU | `describe()` 419.55 × 595.35 pt, over the part unread | 8391 × 11907 (2) | `148mm` × `210mm` | 0 (2) / 0 |
| j09 | `w:ind/@w:left` `2cm` | 1134 | `left_indent` 720,090 EMU | `left_indent` 56.7 | 1134 (1) | `2cm` | 0 (1) / 0 |
| j10 | `w:ind/@w:left` `-0.5cm` | 283 | 179,705 EMU | 14.15 | 283 (1) | `-0.5cm` | 0 (1) / 0 |
| j11 | `w:spacing/@w:before` `36pt` | 720 | `space_before` 457,200 EMU | `space_before` 36.0 | 720 (1) | `36pt` | 0 (1) / 0 |
| j12 | `w:rPr/w:sz/@w:val` `24pt` | 48 | run size 304,800 EMU (24 pt) | `font.size` 24.0 | 48 (1) | `24pt` | 0 (1) / 0 |

`part.kept` lists each value as before (`reason="invalid"`), and the fork warns once per value (Q4). `describe()`'s
page reads the same over j01's main part unread (lxml) and read (typed). A save that never reads the main part writes it
byte for byte, with no rows. After a save, the field is the `MeasureText` again, and a
second save writes the same bytes.

**Beyond the round** (`test_universal_measures.py`, 104 tests):
- **The readings:**
  - section 3's values; `210mm` 11,907 and `148mm` 8,391;
  - `0.7in` 1,008 and `0.35in` 504, where a float gives 1,007 and 503;
  - a half-point a tenth truncated once (`1mm` 5, `1cm` 56, `0.4pt` 0);
  - `-0.5cm` 283 and `-24pt` 48 against `-283` -283; `.5in` 720 and `10.mm` 567;
  - 21 forms that are none (docx4j's `10px`, `10 mm`, `10MM`, and others: an exponent, whitespace, a trailing
    newline, Arabic-Indic and fullwidth digits).
- **The forms that are none, dropped as CR-021 drops them,** over one document:
  - a unit on `w:numId` and on `w:tblW`'s `w:w` (`ST_DecimalNumber`);
  - a border's `w:sz="4pt"`;
  - `w:spacing`'s `10px`, `10 mm` and `10MM`.

  That's eight rows: six drops, and two reads beside them (`w:ind`'s `1cm` 567, `w:gridCol`'s `1in` 1,440).
  `compare(normalise=True)` is identical, with 8 `word-normal-form`.
- **Range:** `100cm` on `w:ind/@w:left` (56,700 twips) is reported `value.out_of_range`, `word_reads` -8,836, and not
  clamped. The content API reads 2,835 pt.
- **Holders:** `w:rPr`'s `w:sz` 48, `w:szCs` 56 and a run's `w:w="10mm"` dropped (text scale); a frameset's `w:sz`
  left; its splitbar's `w:w` 567.
- **Readers beyond the parts:**
  - the numbering emulator's lxml `w:ind` (`1cm` 567, `0.25in` 360, `12pt` 240, a `w:leftChars="2cm"` not read);
  - a block-level `mc:AlternateContent` kept whole, both branches' `w:ind` read and saved;
  - `wml('<w:ind w:left="1cm"/>')` 567, `deep_copy` and `copy.deepcopy` keeping the reading;
  - `insert_ooxml` reading 56.7 pt;
  - a Reject restoring a `w:sectPrChange`'s `w:pgMar` of `10mm` read back as 567.
- **The cost,** counted:
  - `Symbols.docx`, `sample-docx.docx` and j00 never call the pass;
  - three parts that keep a value the pass needn't read (a decimal `w:ind`, a misspelt `w:jc`, `w:numId="1mm"`) call
    it and start no walk;
  - j01 starts one walk, and a `10px` in `w:ind` one, which reads nothing.

### 10.6 Departures and choices, with why

1. **The pass runs in `runtime.UncheckedXmlParser.parse`, after every parse of the package's parser,** rather than in
   `XmlPart._parse` and `fragments._parse_one` alone.
   - That covers what the CR names: a part's parse, the repair pass's reparse (each parse's own tree against its own
     kept list), `wml(...)` and `insert_ooxml`.
   - It also covers two routes that read a typed tree back from XML and that the CR doesn't name:
     - **`revisions/props.convert`.** A Reject of a `w:sectPrChange` writes the recorded properties as XML and reads
       them back as `SectPr`. Without the pass the restored `w:pgMar` held a plain `"10mm"`, which reads `None`, and
       the save dropped it.
     - **`revisions/islands.Island`.** A text box kept as a wildcard is made typed this way (no test here reaches
       it with a measure).
   - `tests/test_misplaced.py` already holds every parser of the package to `runtime.parser()`, so no later route is
     missed. A parse that kept nothing pays one `getattr` and an empty-list test.
2. **More lxml readers than section 4.3 names.** The numbering emulator reads `numbering.xml` and `styles.xml` with lxml
   and read `w:ind`'s six twips attributes through `integer` with no unit. Those are `definitions.Indent.of`,
   `emulator._read_styles` and `emulator._ind_model`. Each module gains `_twips`, `integer(text, measure="twips")`,
   for those six. The `*Chars` six are `ST_DecimalNumber` and stay without a unit.
   - A search for literal `.get(` reads of the table's 34 attribute names found no other reader of a measure.
   - Two finds were not changed: `repeated._join_tabs`'s `w:tab/@w:pos` (10.9 item 2) and `removals.py`'s ids.
3. **The exact-type census.** No `type(x) is str`, `type(x) == str`, `__class__ is str` or `str.__eq__` test over a
   model field's value was found under `docx4j_py/`. The hits compare node classes or kinds: `customxml/kinds.py:84`,
   `style_util.py:466`, `revisions/trees.py:526` and `529`. The fork's serialiser finds a converter by the MRO, so it
   writes a `MeasureText` as a `str`. The pass itself tests `type(value) is not str` on purpose, so that a
   `MeasureText` is not read twice.
4. **The records carry plain text.** A `Normalised` row's `before` is `str(...)`, and so is a `ValueOutOfRange`'s
   `value` where it is text. A report then holds no `MeasureText`, and its equality and `to_dict()` are unchanged.
   The tree keeps the `MeasureText`.
5. **The brief's `paragraphs[0]`:** the round's measured paragraph is the second (`MEASURED LINE`), so the tests read
   `paragraphs[1]`.
6. **`integer(..., measure=...)` raises `ValueError` for an unknown unit,** as `universal_measure` does, rather than
   reading nothing: a reader naming a unit wrongly is a mistake in the reader.
7. **The table records each row's schema type and the class's module,** beyond the brief's two keys. The module is how
   the pass finds the class; the schema type is for review.

**The `w:sz` decision (section 4.4).** `w:sz@w:val` is one of the three pairs CR-021 section 4.3 leaves to the typed
path, since the element name binds `HpsMeasure` (`int`) and a frame's `CT_String`. Both paths now decide it through the
table:
- **The typed path, by the field key `HpsMeasure.val`.** A run's `w:sz` binds `HpsMeasure` and a frame's binds
  `CtFrameSz`, a class of its own, so the field key reaches the run's alone. The load pass gives j12's `"24pt"` its
  reading (48 half-points), and CR-021's typed row writes 48.
- **The lxml path, by the holder key `w:rPr/w:sz/@w:val`.** `_integer_tables`' holder table already gives the pair the
  kind `"word"` under `w:rPr` (CR-021 section 10.7 item 4), and the measures' holder table gives it the unit, so
  `normalise_tree` writes 48 too.

A frame's or a frameset's `w:sz` is in neither: it is text, and left as read. The canon is at zero on j12 both ways, and
`test_the_sz_pair_is_settled_by_its_holder_both_ways` holds the lxml half, with the frameset.

### 10.7 Pre-existing tests whose expectation changed

- **`tests/content/test_integer_readers.py`, the CR-021 census.** It lists two new `int(` calls in `values.py`:
  - `universal_measure::int(twips)`, the product truncated;
  - `MeasureText.__new__::int(reading)`.

  Both have a new reason, `UNIVERSAL`. `test_every_listed_call_has_a_reason`'s set of reasons gains it, and the module
  docstring names the two `_twips`.
- **Nothing else:** no golden, no ratchet, no Word-save comparison and no acceptance artefact moved.

### 10.8 The gates (at `b5d7c05`)

| gate | result |
|---|---|
| the fast suite (`-m "not slow"`) | 10,853 passed, 8 skipped, 2,120 deselected, 1 failed (5 min 19 s): the 104 new tests among the passed; the one failure the Office JS subset's, below |
| the full suite | 12,972 passed, 8 skipped, 2 failed (10 min 30 s): the 104 new tests among the passed; the two failures below |
| `scripts/roundtrip.py --models-module docx4j_py.wml --runtime docx4j_xsdata` | 50 of 50 canonically identical, 0 differences, 34 `boolean-spelling`, 0 skipped, 0 kept, 0 normalised: as before (CR-021 section 10.10's numbers), since no sample holds a universal measure |
| `scripts/generate_universal_measures.py --check` | as generated: 62 attributes (54 twips, 8 half-points), 55 fields |
| the thread and import checks | in the suite, passed (`tests/openpackaging/test_threads_and_import.py`; the new module imports no model class at module level) |

**The two failures.**
- **`tests/content/test_office_js_subset.py::test_the_script_would_write_what_is_committed`** fails before this phase
  and apart from it: `tests/office_js_subset.json` is out of date against core-ts's checkout, which has added members.
- **`tests/test_performance.py::test_the_list_check_leaves_the_parse_within_ten_percent`** failed in the full run, best
  244.9 ms against its limit of 211.2 ms, and again when its file ran alone (6 of its 7 tests passed). The machine was at a load
  average of 14.5, with six Java processes of another session at about 100% CPU each. An interleaved comparison, 15
  parses of `Symbols.docx`'s main part each, measured both bodies of `UncheckedXmlParser.parse`: without the hook, best
  218.5 ms and median 231.8 ms; with it, best 222.1 ms and median 231.9 ms. So the parse before this phase misses the
  same limit under this load, and the hook, one `getattr` and an empty-list test where nothing is kept, costs nothing
  measurable. At a load average of 9, later, it passed alone (208.1 ms) and failed with its file (215.0 ms): it sits on
  its limit on this machine today, and wants a re-run on a quiet one.

### 10.9 Found, and not done

1. **A fragment's kept value, inserted into a part whose own parse kept nothing, is written as read.** The save's typed
   rows run over a part only where `part.kept` (or `_empty_value`) is set, and `insert_ooxml`'s fragment adds nothing
   to it.
   - So `insert_ooxml('<w:p><w:pPr><w:ind w:left="2cm" w:right="720.5"/>...')` into j00 saves `w:left="2cm"` and
     `w:right="720.5"`, with no row.
   - It reads correctly (56.7 pt), and Word reads both forms. It isn't new: CR-021's decimals and CR-018's on/off values
     from a fragment behave the same.
   - A fix (a fragment's kept values added to its part's) would change those rows too, so it's left for a decision.
   - **Decided 2026-11-29: left as it is** (the user: "a fragment inserted into a part - that's ok").
2. **`repeated._join_tabs` (CR-039) keys a repeated `w:tabs`' stops by the text of `w:pos`,** so a `1cm` and a `567`
   are two positions there, as `720.5` and `720` already are. Word's reading of that merge is unmeasured.
3. **`w:spacing/@w:line` under `lineRule="auto"`** reads `12pt` as 240 (section 8's risk). This is Phase C's probe.
4. **The fork's `ConverterWarning`** stays, once per value (Q4).
5. **Phases B and C** are not started: the CHANGELOG, CLAUDE.md, CR-021 section 4.1's pointer and the registry; the
   Word check and the probe round of the unmeasured forms.

## 11. Phase C: the Word check and the probe round (2026-11-29)

The user: "do phases B and C". The round was `cr043-c`, built by `out/cr043-c/build.py` and staged for the VM as
to-vm 534 (go 485; the user told the VM "Run it, and later ones").
- **Jobs:** 27 documents, each run twice (`-a`, `-b`), each saved to docx and PDF.
- **The interruption:** it stopped at 44 of 56 jobs, when low memory on the Linux machine ended the portfolio's
  runner. Nothing failed on the bridge.
- **The rest:** the other 12 ran as `cr043-c2` (go 488), the same bytes, re-pinned.
- **Word:** 16.0.20326.20318.
- **Controls:** all four were silent.
- **Reading:** the a and b runs agree on every value and every PDF. The portfolio read the round separately and agrees.
- **Results:** `portfolio/cr043-c-*` and `portfolio/cr043-c2-*` on the bridge. `out/cr043-c/read_results.py` reads them.

### 11.1 Part 1, the Word check of this package's saves: passed

Each input is this package's default save of a `cr089-j1` input, with its main part read, so each value is written as
Word's integer.
- **All 26 jobs** (`s00` to `s12`, a and b) open silently.
- **Word's save** of each equals Word's own `cr089-j1` save of the original on every measured attribute.
- **Each PDF** equals `cr089-j1`'s in page size and word positions. For example: the `2cm` indent's word at x 85.0 pt,
  the `-0.5cm` one's at 70.8, the `148mm` x `210mm` page 419.52 x 595.44 pt, the `36pt` space before at y 81.4.

### 11.2 Part 2, the probes of the unmeasured forms

| Probe | Input | Word | This package (as amended, 11.3) |
|---|---|---|---|
| p01 | `w:ind w:firstLine="-0.5cm"` | silent, saves 283, the first line 14.15 pt right | 283 |
| p02 | `w:hanging="-0.5cm"` | silent, 283, the first line hangs | 283 |
| p03 | `w:right="-0.5cm"` | silent, 283 | 283 |
| p04 | `w:position w:val="-3pt"` | silent, **-6**, the text lowered about 3 pt | -6 (was +6) |
| p05 | `w:pgMar` `.5in` | silent, 720 | 720 |
| p06 | `10.mm` | silent, 567 | 567 |
| p07 | `+1cm` | silent, 567 | 567 |
| p08 | `w:spacing w:line="12pt"` under `auto` | silent, 240, read as 240ths (single spacing) | 240 |
| p09 | the same under `exact` | silent, 240, lines 12 pt apart | 240 |
| p10 | `w:tblW w:w="5cm" w:type="dxa"` | silent, **2835** (and the grid fitted to it) | **dropped**: `<w:tblW w:type="dxa"/>` (11.4) |
| p11 | `w:pgMar` `10MM` | **refused**: "Word experienced an error trying to open the file" | dropped, as CR-021 drops a refused form |
| p12 | `w:ind w:left="1e1mm"` | **refused** | dropped |
| p13 | `w:sz w:val="11.3pt"` | silent, 22 (22.6 truncated) | 22 |
| p14 | `w:sz w:val="-12pt"` | silent, **65512**: -24 wrapped to 16 bits, drawn at Word's largest size (1638.48 pt) | -24, reported `value.out_of_range` (CR-021 Q7: the wrap isn't emulated) |

Q5's pattern is confirmed: `.5in`, `10.mm` and `+1cm` are read, and `10MM` and an exponent are refused. Q3 is not
(11.3).

### 11.3 The sign: amended

- **What the round shows:**
  - **twips** drop the sign, on every attribute tried (j10, p01 to p03);
  - **half-points** keep it, signed (`w:position`, p04) or unsigned (`w:sz`, p14). An unsigned one is then wrapped to
    16 bits.
- **What docx4j does:** `8005a5dda` drops the sign in both units, as did Phase A.
- **The ruling.** The user, after p04: "keep the minus sign on half-point measurements as Word does".
  `universal_measure` now applies the sign where the unit is half-points (`-3pt` is -6, `-1mm` is -5, toward zero).
- **Where it's recorded:** section 4.5's amendment, Q3's, `CHANGELOG.md` and `CLAUDE.md`.
- **Tests:** `test_the_sign_is_kept_in_half_points` and `test_a_lowered_run_reads_and_saves_lowered` (the load pass,
  and a default save writing `-6`). `test_the_sign_is_dropped_in_twips` replaces the old sign test.
- **Suite:** the fast suite is 10,855 passed, 1 failed (the Office JS subset's, which was already failing).
- **Who knows:** the portfolio holds the finding for docx4j and the WD-005 draft, which says "a twips measure".

### 11.4 Found, and not done

1. **A table width takes a universal measure in Word (p10).** `CT_TblWidth/@w:w` is `ST_DecimalNumber` in docx4j's
   schema, `ST_MeasurementOrPercent` in the second edition. Word reads `5cm` under `dxa` as 2835 and fits the grid to
   it. Neither docx4j's binding set nor this table holds it, so the default save drops the width. That's outside this
   CR's scope (section 4.8), and it's the user's call (Q7).
   - Only `w:tblW` under `dxa` was measured. Unmeasured:
     - `w:tcW`, `w:tblInd`, `w:tblCellSpacing`, the cell margins and `w:wBefore`/`w:wAfter`;
     - the `pct` and `auto` types;
     - a percentage (`50%`).
2. **p14's wrap.** Word stores `-24` in 16 bits as 65512, and draws its largest size. This package reads -24, writes
   `-24` and reports it out of range, CR-021 Q7's choice for every integer. Nothing changes here.
3. **p11 and p12, which Word refuses, are dropped by a save,** as CR-021 drops every refused form. So a document Word
   won't open comes out openable. That's CR-021's standing behaviour, not new.

## 12. Q7 (for the user): table widths

Should a universal measure in `CT_TblWidth/@w:w` be read as Word reads it (p10)? It would come as a Phase D, after a
probe of the unmeasured forms of 11.4 item 1. **Recommended: yes,** through a probe round first and then docx4j. It's
the same kind of loss as class J, though docx4j hasn't met it in a document.

**Q7 decided 2026-11-29.** The user: "do a Phase D". Phase D is section 13.

## 13. Phase D: a table width (`CT_TblWidth/@w:w`) read as Word reads it

### 13.1 Why

Word reads `w:tblW w:w="5cm" w:type="dxa"` as 2835 and fits the grid to it (section 11.2, p10). This package drops the
width on save, as docx4j does, so the table loses its width: the same loss as class J, in another type.
- **In docx4j's schema** (first edition), `CT_TblWidth/@w:w` is `ST_DecimalNumber`.
- **In the second edition** it's `ST_MeasurementOrPercent`: an integer, a percentage (`50%`), or a universal measure.

### 13.2 Where

`CT_TblWidth/@w:w` is on 17 elements (19 since CR-044 gave `w:tcMar` its `w:start` and `w:end`; corrected 2026-11-29,
CR-044 section 7.6 item 4): `w:tblW`, `w:tblInd` and `w:tblCellSpacing` (in `w:tblPr`, the tracked
original's too), `w:tcW`, `w:wBefore`, `w:wAfter` and `w:tblCellSpacing` (in `w:trPr`), and the cell margins. The
cell margins are `w:tblCellMar`'s `w:top`, `w:left`, `w:start`, `w:bottom`, `w:right` and `w:end`, and `w:tcMar`'s
`w:top`, `w:left`, `w:bottom` and `w:right`. Its sibling `w:type` is `dxa`, `pct`, `auto` or `nil`.

### 13.3 First, the probe round `cr043-d1`

Only `w:tblW` under `dxa` has been measured, so the rule comes from a round first. Each probe is a small table with
borders and text, so the PDF shows the widths. The cases:
- **every holder under `dxa`:**
  - d01 `w:tblW` `5cm` (p10 again);
  - d02 `w:tcW` `3cm`;
  - d03 `w:tblInd` `1cm`;
  - d05 `w:tblCellMar/w:left` `5mm`;
  - d06 `w:tcMar/w:left` `5mm`;
  - d07 `w:tblCellSpacing` `2mm`;
  - d08 `w:wBefore` `2cm` under `w:gridBefore`.
- **the sign:**
  - d04 `w:tblInd` `-1cm`, where a negative indent means something;
  - d14 `w:tblW` `-5cm`.
- **the types:**
  - d09 `w:tblW` `50%` under `pct`;
  - d10 `5cm` under `pct`;
  - d11 `5cm` under `auto`;
  - d12 `5cm` with no `w:type`;
  - d13 `w:tcW` `50%` under `pct`.

Two of those are a percentage rather than a universal measure (d09, d13). CR-021 drops one today, and docx4j drops one
too. They're measured here, since they're the same attribute, but reading one is a choice beyond this CR's title. If
Word reads them, that choice goes to the user.

### 13.4 Then the build (after the round)

A sketch, to be fixed by the round's results:
- `CT_TblWidth/@w:w` joins the universal measures table in twips, generated as the rest are.
- Its unit or reading may depend on `w:type`. The load pass has the node, so it can read the sibling, and the table
  would record the condition.
- The sign follows what d04 and d14 show.
- Tests come from the round's inputs and Word's saves, as `cr089-j1`'s did. A save round (`cr043-d2`) then checks this
  package's saves in Word, as Part 1 of `cr043-c` did.
- docx4j gets the finding and the round through the portfolio.

### 13.5 The round `cr043-d1` (2026-11-29, Word 16.0.20326.20318)

The round was to-vm 540, go 491, under the user's "Run it, and later ones".
- **Runs:** 28 jobs and 2 controls. Every one opened silently, the percentages included.
- **Agreement:** the a and b runs agree on every saved value and every PDF.
- **Word's own additions:** every save also adds a `w:tblInd` and a `w:tblCellMar/w:left` of its own, 10 twips (283
  under a 5 mm cell margin). Those are Word's, not the reading.

| Probe | Input | Word's save | Layout (PDF) |
|---|---|---|---|
| d01 | `w:tblW` `5cm` `dxa` | 2835 `dxa`, the grid fitted to it | |
| d02 | `w:tcW` `3cm` `dxa` | 1701 `dxa`, the grid column 1701 | |
| d03 | `w:tblInd` `1cm` `dxa` | 567 | the text 28.35 pt right of d01's |
| d04 | `w:tblInd` `-1cm` `dxa` | **-567**: the sign kept | the text 28.35 pt **left** of the margin's |
| d05 | `w:tblCellMar/w:left` `5mm` | 283 | the text 14.15 pt right |
| d06 | `w:tcMar/w:left` `5mm` | 283 | the same |
| d07 | `w:tblCellSpacing` `2mm` | 113 (113.4 truncated) | |
| d08 | `w:wBefore` `2cm` | 1134 | |
| d09 | `w:tblW` `50%` `pct` | **2500 `pct`**: fiftieths of a percent | |
| d10 | `w:tblW` `5cm` `pct` | **2835 `dxa`**: the type becomes `dxa` | as d01 |
| d11 | `w:tblW` `5cm` `auto` | **2835 `dxa`** | as d01 |
| d12 | `w:tblW` `5cm`, no `w:type` | **2835 `dxa`** | as d01 |
| d13 | `w:tcW` `50%` `pct` | **2500 `pct`** | |
| d14 | `w:tblW` `-5cm` `dxa` | **-2835 `dxa`**: the sign kept | laid out fitted to its content, 91.23 pt wide: the negative width is saved and ignored for layout (the portfolio's reading) |

### 13.6 Word's rule for `CT_TblWidth/@w:w`, and what it asks

**A universal measure is a width in twips.**
- **The conversion** is the twips one: a millimetre 56.7, truncated (d01 to d08).
- **The sign is kept** (d04, d14), unlike `ST_TwipsMeasure` and `ST_SignedTwipsMeasure` (WD-005). So the sign is the
  type's, not the unit's: kept in a half-point measure and a table width, dropped in the two twips types.
- **The type becomes `dxa`,** whatever `w:type` says: `pct`, `auto` or none (d10 to d12).

**A percentage, `N%`,** is N fiftieths of a percent times 50, under `pct`: `50%` is 2500 (d09, d13). That's the second
edition's `ST_Percentage`, not a universal measure.

**Unmeasured:**
- a percentage under `dxa`, `auto` or no type;
- a decimal percentage (`33.3%`);
- a negative one.

**Questions for the user** (Q8 and Q9). **Decided 2026-11-29, both as recommended** (the user: "Q8 and Q9 as
recommended, please start"): Q8 (a), Q9 (a). The build is section 14.
- **Q8, a percentage.** (a) Read `N%` under `pct` as Word does, N x 50, truncated, in the same pass; leave it unread
  under any other type until measured. (b) Leave percentages as CR-021 leaves them: unread, and dropped by a save.
  **Recommended: (a).** It's the same loss in the same attribute: a table at half the page loses its width.
- **Q9, the type.**
  - (a) A width read from a universal measure is `dxa` to every reader, whatever its `w:type` says. The default save
    writes Word's form, `w:w="2835" w:type="dxa"`. `normalise=False` keeps the source's `w:w` and `w:type`, which Word
    reads the same.
  - (b) Keep the stated type, so `5cm` under `pct` reads 2835 fiftieths.

  **Recommended: (a), as Word reads it and saves it.** It's the first normal-form row that writes a sibling attribute,
  and Phase D records it in `last_save.normalised` like the others.

The sign needs no question. It's kept, as Word keeps it, which is the user's rule ("as Word does") applied to a new type.

**The build, once Q8 and Q9 are decided:**
- `CT_TblWidth/@w:w` on its 15 holders joins the table, with a new unit: a width in twips with its sign kept;
- the type rule from Q9;
- the percentage reading from Q8;
- the round's 14 inputs and Word's 14 saves as fixtures (`tests/fixtures/universal-measures/cr043-d1/`);
- then the save round `cr043-d2`, the Word check of this package's saves.

## 14. Phase D implementation notes (2026-11-29)

Phase D's build, on the user's "Q8 and Q9 as recommended, please start", with Q8 (a) and Q9 (a) as decided (section
13.6). Word's round `cr043-d1` (section 13.5) is the oracle. The save round `cr043-d2` (the Word check of this
package's saves, section 13.4) is not staged.

**Commits.**
- `7a8a039`: the fixtures, `tests/fixtures/universal-measures/cr043-d1/` (14.2).
- `fbf0edd`: Phase D: the table, the reading, the pass, the readers, the save, the tests.
- the commit after `fbf0edd`: this section.

### 14.1 What landed

| piece | where | what |
|---|---|---|
| the unit | `docx4j_py/model/values.py` | `MEASURE_UNITS` gains `"width"`; `universal_measure(text, "width")` is the twips with the sign applied (`_SIGNED_UNITS`: half-points and width) |
| the percentage (Q8) | `docx4j_py/model/values.py` | `percentage(text) -> int \| None`: `ST_Percentage`'s pattern, `(-?)([0-9]+(?:\.[0-9]+)?)%` matched whole, N x 50 in `Decimal`, truncated toward zero, the sign applied |
| the text in the tree | `docx4j_py/model/values.py` | `MeasureText(text, reading, unit, kind="measure")`: `kind` is `"measure"` or `"percent"` (`MEASURE_KINDS`), a percentage in a `"width"` only |
| the pair (Q9) | `docx4j_py/model/values.py` | `table_width(node) -> (int \| None, str \| None)`, the typed reader; `table_width_text(w, type_)`, its lxml form; `width_type(value)`, `w:type` read exactly through `in_enumeration`; `WIDTH_TYPE_FIELD` (`"type_value"`) and `MEASURE_WIDTH_TYPE` (`"dxa"`) |
| the table | `scripts/generate_universal_measures.py`, `docx4j_py/resources/universal-measures.json` | `CT_TblWidth/@w:w` by name (`WORD_BY_PATH`, beside docx4j's `DOCX4J_BY_PATH`), unit `"width"`; 74 pairs and 59 fields (14.3); `UniversalMeasures.widths` |
| the pass | `docx4j_py/openpackaging/universal_measures.py` | `triggers` also on a width's text ending in `%`; `_walk` reads a width's universal measure, and its percentage where the node's own `w:type` is `pct` |
| the readers | `model/content/table.py`, `model/revisions/tables.py`, `validator.py` | onto `table_width` (14.5) |
| the save (Q9) | `docx4j_py/openpackaging/normalise.py` | `_width_changes` (typed) and `_width_rows` (the canon's lxml mirror): `w:w` as `table_width` reads it, and for a universal measure a `w:type="dxa"` row of its own; `Normalised.before` is `str \| None` |
| the tests | `tests/content/test_universal_measures.py`, `tests/content/test_integer_readers.py` | 91 new tests, 14 of them with the fixtures (14.6), and the census's one new `int(` (14.9) |

### 14.2 The fixtures

`tests/fixtures/universal-measures/cr043-d1/`: the 14 inputs from the bridge's
`staging/cr043-d1/cr043-d1-<stem>-a/<stem>.docx` and Word's 14 saves from
`portfolio/cr043-d1-<stem>-a/<stem>.word.docx`, the a runs only, copied unedited on 2026-11-29.
- Each input is the same bytes as its copy in `portfolio/cr043-d1-<stem>-a/` and as the b run's input (`cmp`).
- Each save is the bytes its `result.json`'s SHA-256 names.
- Every `result.json`, a and b and both controls, gives Word 16.0.20326.20318, `"opened": "silent"`, no dialog, no
  problem, `"complete": true`.
- The a and b saves differ in bytes, as two of Word's saves do, and agree on every `CT_TblWidth` element's `w:w` and
  `w:type`.

`README.md` has the provenance (round `cr043-d1`, to-vm 540, go 491), section 13.5's table and what Word's saves add that
is not the reading. `SHA1SUMS` lists the 28 files beside `cr089-j1`'s 26. `tests/README.md` has the fixture row, and the
test file's row gains Phase D. The `result.json`, `job.json`, `taken.json`, `bridge.log`, PDFs, b runs and controls stay
on the share.

### 14.3 The table

The script adds `CT_TblWidth`'s `w:w` by name, as docx4j's binding adds `CT_HpsMeasure/@w:val`, but in a constant of its
own (`WORD_BY_PATH`): it is not docx4j's binding. It is `ST_DecimalNumber` in this copy and
`ST_MeasurementOrPercent` in the second edition, and the rule is the round's. The type resolves to `TblWidth` and its
three subclasses (`TblCellSpacing`, `WAfter`, `WBefore`, the `w:trPr` holders), each field checked to be `int`.

**The counts:**
- **74 element/attribute pairs** (was 62): 54 in twips, 8 in half-points, **12 widths**. 72 are keyed by element alone;
  the same two need a holder (`w:rPr/w:sz`, `w:framesetSplitbar/w:w`).
- **The 12 widths** are the 15 holders of section 13.2 under their 12 element names: `w:tblW`, `w:tcW`, `w:tblInd`,
  `w:tblCellSpacing` (`w:tblPr`'s and `w:trPr`'s), `w:wBefore`, `w:wAfter`, and the margins `w:top`, `w:left`,
  `w:start`, `w:bottom`, `w:right`, `w:end` (`w:tblCellMar`'s six; `w:tcMar`'s four share the names). None needs a
  holder: no other class those names bind declares a `w:w` (a border edge's `w:left` has none), CR-021 Q5's rule.
- **59 (class, field) rows** (was 55): the 4 width classes.
- **`units`** gains `"CT_TblWidth/@w:w": "width"`, and **`counts`** gains `"width": 12`.

### 14.4 The rules as built

1. **`universal_measure(text, "width")`** is the twips one, docx4j's pattern and factors, **the sign applied** (d04
   `-1cm` -567, d14 `-5cm` -2835). `integer(text, measure="width")` reads it for an lxml reader, and reads no
   percentage, since a percentage needs its type.
2. **`percentage(text)`**: `50%` is 2500, `33.3%` 1665, `-50%` -2500, `-0.01%` 0; `+50%`, `.5%`, `5.%`, whitespace,
   `%%`, an exponent and other scripts' digits are none.
3. **`MeasureText`** gains `kind`. `"percent"` is refused outside a `"width"`. `copy` and `deepcopy` return the object,
   a pickle keeps `reading`, `unit` and `kind`, and `repr` adds `kind='percent'` only where it isn't the default, so
   Phase A's repr is unchanged.
4. **The pass.** A width field's plain `str` that is a universal measure becomes a `MeasureText` of kind `"measure"`.
   One that is a percentage, where the same node's `w:type` reads `pct` (`width_type`, exact), becomes one of kind
   `"percent"`. Anything else stays a `str`. `triggers` fires on a kept text ending in a letter in any table field, as
   before, or ending in `%` in a width field only (`UniversalMeasures.widths`), so a `%` elsewhere (`w:ind
   w:left="50%"`) starts no walk.
5. **`table_width(node)`**:
   - a measure `MeasureText` is (reading, `"dxa"`), whatever `w:type` says;
   - a percent one is (reading, `"pct"`) while the stated type is `pct`, else (None, the stated type);
   - anything else is (`integer(w)`, `width_type(type_value)`), so a stated type outside the enumeration is None.

   `table_width_text(w, type_)` is the same over the texts.
6. **The save (typed, `_width_changes`).** For a width `MeasureText`, `w:w` is written as `table_width` reads it, and,
   for kind `"measure"` where `width_type` of the stated type isn't `dxa`, `type_value` is set to `CtTblWidthType.DXA`
   for the render and put back after it, recorded as its own row. A percentage under `pct` is written as its
   fiftieths, the type left.
7. **The canon's mirror (`_width_rows`).** A width attribute whose text ends in a letter or `%` is read with
   `table_width_text`, and a universal measure's `w:type` is set to `dxa` where it reads otherwise, with the same rows.
8. **The records.** `_shown` gives a row's `before` as the plain text, an enumeration's value (`"pct"`), or None where
   the type was absent.

### 14.5 The reader census

Every reader of a `CT_TblWidth` node's `w` under `docx4j_py/model`, `docx4j_py/docx`, the revision engine and the
validator, found by the fields that hold one (`tbl_w`, `tc_w`, `tbl_ind`, `tbl_cell_spacing`, `w_before`, `w_after`,
`tbl_cell_mar`, `tc_mar`), by `type_value`, and by the element names as text:

| reader | reads | now |
|---|---|---|
| `model/content/table.py` `TableCell.width` (Office JS) | `w` with `type_value`: 0 unless `dxa` | **moved** onto `table_width`: `3cm` under `pct` is 85.05 pt, `50%` under `pct` 0 |
| `model/revisions/tables.py` `remove_cell` (check 27's widened neighbour) | both cells' `w` with `type_value`: the sum where both are `dxa` | **moved** onto `table_width`; where the neighbour's stated type isn't `dxa` (a universal measure under `pct`), the sum is written with `w:type="dxa"` (14.8 item 5) |
| `validator.py` `_Walker._range` (CR-022's report) | `w` with `type_value` as the limits row's context | **moved**: a width `MeasureText` takes `table_width`'s value and type as the context, so `100cm` under `auto` (dxa, 56,700) is reported and `40000` under `auto` (no row, CR-022 Q3) is not, as before |
| `model/content/table.py` `Table.column_widths_twips` | with no `w:tblGrid`, the first row's `w:tcW` `w` alone, through `values.integer` | unchanged: it gets the reading (14.11 item 1) |
| `docx/table.py` `_Cell.width` (python-docx facade) | `tcW`'s `w` alone, through `values.integer` | unchanged: it gets the reading (14.11 item 1) |
| `model/property_catalogue.py` `_merge_tbl_width`, `_merge_tbl_cell_mar`, `_merge_tc_mar` | copy `w` and `type_value` together | unchanged: a copy, not a reading, so the pair travels whole |
| `model/property_catalogue.py` `_is_empty_tbl_width` | `w is None` | unchanged |
| `model/property_resolver.py` `_twips`, `docx/table.py`, `wml/builders.py`, `model/markdown/importer.py`, `content/table.py`'s setter | write an `int` and `"dxa"` | writers, unchanged |
| `openpackaging/repeated.py` (CR-039) | a repeated `w:tcW`, the later copy whole | by element, no reading |

No lxml reader of `w:tblW`, `w:tcW` or the other holders' `w:w` was found outside the normaliser's mirror: a search
for the twelve element names as text and as `{W}` names found only `repeated.py`'s `_w("tcW")`. So `table_width_text`'s
only caller is the mirror.

### 14.6 The results, per fixture

"load pass" is the measured node's `MeasureText` kind and reading; "`table_width`" its reading with the type. "Default
save" is the measured `w:w` and `w:type` in this package's save after the main part was read, equal to Word's save on
both, with the rows it recorded. "Canon" is `compare(normalise=True)` against the default save, then `compare()` against
`normalise=False`'s save, each `identical`, `word-normal-form` counting the rows. Only the measured attribute and its
type are compared with Word's save, which also adds a `w:tblInd`, a `w:tblCellMar` and fits the grid.

| Probe | input | Word's save | load pass | `table_width` | default save (rows) | `normalise=False` | canon |
|---|---|---|---|---|---|---|---|
| d01 `w:tblW` | `5cm` `dxa` | `2835` `dxa` | `measure` 2835 | 2835 `dxa` | `2835` `dxa` (1) | `5cm` `dxa` | 0 (1) / 0 |
| d02 the first `w:tcW` | `3cm` `dxa` | `1701` `dxa` | `measure` 1701 | 1701 `dxa` | `1701` `dxa` (1) | `3cm` `dxa` | 0 (1) / 0 |
| d03 `w:tblInd` | `1cm` `dxa` | `567` `dxa` | `measure` 567 | 567 `dxa` | `567` `dxa` (1) | `1cm` `dxa` | 0 (1) / 0 |
| d04 `w:tblInd` | `-1cm` `dxa` | `-567` `dxa` | `measure` -567 | -567 `dxa` | `-567` `dxa` (1) | `-1cm` `dxa` | 0 (1) / 0 |
| d05 `w:tblCellMar/w:left` | `5mm` `dxa` | `283` `dxa` | `measure` 283 | 283 `dxa` | `283` `dxa` (1) | `5mm` `dxa` | 0 (1) / 0 |
| d06 `w:tcMar/w:left` | `5mm` `dxa` | `283` `dxa` | `measure` 283 | 283 `dxa` | `283` `dxa` (1) | `5mm` `dxa` | 0 (1) / 0 |
| d07 `w:tblPr/w:tblCellSpacing` | `2mm` `dxa` | `113` `dxa` | `measure` 113 | 113 `dxa` | `113` `dxa` (1) | `2mm` `dxa` | 0 (1) / 0 |
| d08 the second row's `w:wBefore` | `2cm` `dxa` | `1134` `dxa` | `measure` 1134 | 1134 `dxa` | `1134` `dxa` (1) | `2cm` `dxa` | 0 (1) / 0 |
| d09 `w:tblW` | `50%` `pct` | `2500` `pct` | `percent` 2500 | 2500 `pct` | `2500` `pct` (1) | `50%` `pct` | 0 (1) / 0 |
| d10 `w:tblW` | `5cm` `pct` | `2835` `dxa` | `measure` 2835 | 2835 `dxa` | `2835` `dxa` (2) | `5cm` `pct` | 0 (2) / 0 |
| d11 `w:tblW` | `5cm` `auto` | `2835` `dxa` | `measure` 2835 | 2835 `dxa` | `2835` `dxa` (2) | `5cm` `auto` | 0 (2) / 0 |
| d12 `w:tblW` | `5cm` no type | `2835` `dxa` | `measure` 2835 | 2835 `dxa` | `2835` `dxa` (2) | `5cm` no type | 0 (2) / 0 |
| d13 the first `w:tcW` | `50%` `pct` | `2500` `pct` | `percent` 2500 | 2500 `pct` | `2500` `pct` (1) | `50%` `pct` | 0 (1) / 0 |
| d14 `w:tblW` | `-5cm` `dxa` | `-2835` `dxa` | `measure` -2835 | -2835 `dxa` | `-2835` `dxa` (1) | `-5cm` `dxa` | 0 (1) / 0 |

The same readings over Word's saves, where each width is an integer: every probe's `table_width` there equals the input's
(`test_the_load_pass_reads_each_probe_as_word_s_save`). `part.kept` lists each value as before (`reason="invalid"`), and
the fork warns once per value (Q4). After a save the field is the `MeasureText` again and `type_value` the stated one
(d10 `CtTblWidthType.PCT`, d12 None); a second save writes the same bytes. The content API's `TableCell.width` reads d02's first cell
85.05 pt over the input and Word's save, and d13's 0 (`pct`). No probe is reported out of range: -2835 is within
`w:tblW`'s int16 row.

**Beyond the round** (`test_universal_measures.py`, 197 tests, 91 of them new):
- **The readings:**
  - `-0.5mm` -28 (toward zero), `+1cm` 567, and twips' `-1cm` still 567;
  - `percentage`'s 16 texts that are none, and None and an `int`;
  - `table_width_text` over 18 pairs: `5cm` is `dxa` under `pct`, `auto`, `nil`, `PCT` and none; `50%` is read only
    under `pct`; `720.5` is 720; `""` is 0.
- **A percentage unread:** under `dxa`, `auto`, no type and `PCT`, a plain `str`; read under `pct`, then its type set to
  `"dxa"` in code, (None, `dxa`).
- **The revision engine:** a rejected inserted cell widens a `3cm` `pct` neighbour to 2701 `dxa`; under `dxa`, 2701 as
  before; a `50%` `pct` neighbour is not summed.
- **The range:** `100cm` under `auto` and with no type reported (`word_reads` -8,836); `1000%` under `pct` reported
  (50,000 fiftieths, -15,536); `1000%` under `dxa` (unread) and `40000` under `auto` not.
- **A type outside the enumeration:** `DXA` (kept as its text) beside `5cm` is written `dxa`, two rows, the canon at
  zero with 2, and `DXA` put back in the tree.
- **The save beside other rows:** `5cm` `auto`, a typeless `-1cm` `w:tblInd` and a `50%` `dxa` margin in one table: five
  rows, the canon at zero with 5.
- **The mirror:** `normalise_tree` over one table: `w:tblW`, `w:tblInd`, both margins, `w:wBefore` and `w:tcW`, a border's
  `w:left` untouched.
- **The cost:** a kept `50%` in `w:ind` calls the pass and starts no walk; `50%` `dxa` in `w:tblW` one walk, nothing
  read; `50%` `pct` one walk, read.
- **Fragments and copies:** `wml('<w:tblPr>...')` reads `50%` `pct` and `-1cm`; `deep_copy` and `copy.deepcopy` keep
  the kind; `w:trPr`'s `w:wAfter` `1in` `auto` (1440 `dxa`) and `w:tblCellSpacing` `2mm` (113 `dxa`); `insert_ooxml` of a
  `3cm` `auto` cell, 85.05 pt; a plain `"5cm"` set in code, None.

### 14.7 The save's type rows

The first normal-form rows that write a sibling attribute. Each is a `Normalised` of its own, after the `w:w` row of the
same element, in the typed save and in the canon's mirror alike:

| probe | `w:w` row | `w:type` row |
|---|---|---|
| d10 | `5cm` -> `2835` | `w:document/w:body/w:tbl/w:tblPr/w:tblW/@w:type`, `pct` -> `dxa` |
| d11 | `5cm` -> `2835` | the same path, `auto` -> `dxa` |
| d12 | `5cm` -> `2835` | the same path, **None** -> `dxa` (the attribute added) |

None is written where the type already reads `dxa` (d01 to d08, d14), and none for a percentage (d09, d13), whose type
stays `pct`. `normalise=False` writes the source's `w:w` and `w:type` exactly, `w:type` absent where it was absent (d12).
Beyond the round, a type outside the enumeration (`DXA`) beside a universal measure is written `dxa` too.

### 14.8 Departures and choices, with why

1. **The unit is called `"width"`,** as the brief suggested, not a unit's name such as `"signed-twips"`. Its unit is its
   type's, not fixed: twips for a universal measure, read as `dxa`, and fiftieths of a percent for a percentage. And
   `ST_SignedTwipsMeasure` drops the sign, so `"signed-twips"` would mislead.
2. **`kind`, not `effective_type`, on `MeasureText`.** Every `MeasureText` has a kind (`"measure"` by default), so the
   field means the same in a twips measure. The mapping to a type (`measure` is `dxa`, `percent` is `pct`) lives in
   `table_width`, the one place that reads the pair.
3. **A percentage is read under `pct` as the node now stands.** The load pass reads the sibling at the parse; after it,
   `table_width` reads a percent `MeasureText` only while the stated type is still `pct`. Code that sets `type_value =
   "dxa"` over a `50%` gets (None, `dxa`) and a save that drops `w:w`, as CR-021 reads a percentage under `dxa`. A
   universal measure is `dxa` whatever the type says, before or after code changes it, as Word reads it.
4. **`nil` and a type outside the enumeration** beside a universal measure are read and written as `dxa`, by Q9's
   "whatever its `w:type` says". Only `pct`, `auto` and none were measured (d10 to d12).
5. **The revision engine writes the type with the sum.** docx4j's `Tables.removeCell` sums two `dxa` widths. Read as Word
   reads them, a universal measure under `pct` is `dxa`, so it is summed. The sum is written as an `int`, which would
   read in the stated `pct`, so the neighbour's `w:type` is written `dxa` with it. docx4j never meets the case, since it
   reads no universal measure in a width.
6. **The validator's context is the effective type.** CR-022's ranges, rows and 16-bit readings are unchanged. Only the
   context of a width the load pass read is `table_width`'s type rather than the stated one. So a universal measure under
   `auto` or with no type, which had no row, is now checked against `dxa`'s.
7. **`Normalised.before` is `str | None`,** None for the `w:type` a save added (d12). Elsewhere it is the plain text as
   before. An enumeration's `before` is its value (`"pct"`), never the member.
8. **`integer(..., measure="width")` reads no percentage,** since its reading depends on `w:type`. `table_width_text`
   reads the pair.

### 14.9 Pre-existing tests whose expectation changed

- **`test_the_table_s_counts`:** 74 pairs, 12 of them widths, and 59 fields, where it was 62 and 55; 72 keyed by element,
  where it was 60.
- **`test_every_row_s_class_and_field_exist_in_the_model`:** the units admit `"width"`.
- **`test_what_is_not_in_the_table`:** `w:tblW`, `w:tcW` and `w:tblInd` leave its list. `w:gridSpan` and `w:gridBefore`
  join it, so it still names `ST_DecimalNumber` attributes.
- **`test_a_form_that_is_no_universal_measure_is_dropped_as_cr_021_drops_it`:** its `w:tblW w:w="5cm" w:type="dxa"`, a
  drop in Phase A, is now read: the row `("5cm", "2835")` replaces `("5cm", None)`. The row count (8) and the canon are
  unchanged.
- **`test_the_fixtures_are_as_copied`:** it lists both rounds.
- **`tests/content/test_integer_readers.py`, the CR-021 census:** one new `int(` call, `percentage::int(fiftieths)`,
  under `UNIVERSAL`, whose text names `percentage`.
- **Nothing else:** no golden, no ratchet and no acceptance artefact moved, since no sample holds a universal measure
  or a percentage in a width (all 1,249 tracked packages scanned: only CR-021's decimals, `9000.5` and the like).

### 14.10 The gates (at `fbf0edd`)

| gate | result |
|---|---|
| the fast suite (`-m "not slow"`) | 10,946 passed, 8 skipped, 2,120 deselected, 1 failed (4 min 27 s): the 91 new tests among the passed (Phase C's 10,855 and 91); the failure is the Office JS subset's, which already failed (section 10.8) |
| the slow suite (`-m slow`) | 2,120 passed, 1 skipped (3 min 19 s), `tests/test_performance.py` among them, passing at a load average of about 4 |
| `scripts/roundtrip.py --models-module docx4j_py.wml --runtime docx4j_xsdata` | 50 of 50 canonically identical, 0 differences, 34 `boolean-spelling`, 0 skipped, 0 kept, 0 normalised: unchanged (section 10.8), since no sample holds a universal measure or a percentage in a width |
| `scripts/generate_universal_measures.py --check` | as generated: 74 attributes (54 twips, 8 half-points, 12 width), 59 fields |
| `ruff check` on the changed files | clean, but for `validator.py`'s `__all__` (RUF022), which predates this phase (14.11 item 5) |

### 14.11 Found, and not done

1. **Two readers read a width's `w:w` without its type:** `Table.column_widths_twips` and the facade's `_Cell.width`.
   - They read through `values.integer`, so they get the reading. But they treat it as twips, so a `pct` width reads as
     twips there, as an integer `2500` under `pct` already did.
   - What's new is that a `50%` under `pct` now reads 2500 in them, where it read None (the facade) or the default width
     (`column_widths_twips`).
   - python-docx 1.2.0's `CT_TblWidth.width` returns None unless the type is `dxa`.
   - They don't combine `w` and `w:type`, so they're outside the brief, and left for a decision.
2. **Unmeasured, and read by the rule:**
   - a percentage under `dxa`, `auto` or none (left unread, Q8 (a));
   - a decimal or negative percentage (read by `ST_Percentage`'s pattern);
   - `nil` beside a universal measure (`dxa`, 14.8 item 4);
   - the holders not probed one by one (`w:wAfter`, `w:trPr`'s `w:tblCellSpacing`, the margins' other edges, `w:start`
     and `w:end`), which share the type;
   - a percentage past int16 (`1000%`, reported, and Word's reading unmeasured).
3. **Section 10.9 item 1 holds for widths too:** a fragment's kept width inserted into a part whose own parse kept nothing
   is written as read, with its `w:type` (`50%` `pct`, `3cm` `auto`; checked over j00, no rows). It reads correctly
   (85.05 pt), and Word reads both forms.
4. **The save round `cr043-d2`** (section 13.4: the Word check of this package's saves of the 14 inputs) is not staged.
   That's the user's to stage. The hand-off to docx4j through the portfolio is not done either.
5. **`docx4j_py/validator.py`'s `__all__` fails ruff's RUF022** (unsorted). That predates this phase, and it's left.

## 15. Phase D's Word check: round `cr043-d2` (2026-11-29): passed

The round was to-vm 542, go 493, under the user's "Run it, and later ones". It ran this package's default saves of
`cr043-d1`'s 14 inputs, with the main part read, so each width is written as Word's integer and type. That makes 28
jobs (each run a and b) and 2 controls. Built by `out/cr043-c/build_d2.py`.
- **All 30 opened silently,** the controls included.
- **Word's save of each of our saves equals its own `cr043-d1` save of the input,** on every width element's `w:w` and
  `w:type` and on `w:gridCol`.
- **Each PDF equals `cr043-d1`'s** in page size and in the position of every measured word (`MEASURED`, `CELL`,
  `FIRST`, `SECOND`). That includes d04's table 28.35 pt into the left margin, d09's half-width table, and d10 to d12's
  5 cm tables under `pct`, `auto` and no type.

## 16. The facade's `_Cell.width` through `table_width` (2026-11-29)

The user: "route our facade through values.table_width".
- **The rule.** `docx4j_py.docx.table._Cell.width` reads `w:tcW` through `values.table_width` and returns `Twips(value)`
  only where the effective type is `dxa`; anything else is None. That's python-docx 1.2.0's own rule
  (`CT_TblWidth.width`), applied after Word's reading:
  - `3cm` under any type is `Twips(1701)`, where python-docx raises `ValueError`, since its `w` is an `XsdInt`;
  - a percentage, `50%` or `2500` under `pct`, is None. The facade used to read `2500` as 2500 twips.
  - an `auto` width is None;
  - a `w:tcW` with no `w:type` is None. That agrees with the content API's `TableCell.width`, which reads 0 there, while
    python-docx raises, since it treats the type as required. Word's reading of an integer width with no type is
    unmeasured.
- **`_Column.width`** reads `w:gridCol`, which is always twips, and is unchanged.
- **Test:** `test_the_facade_s_cell_width_is_python_docx_s_over_word_s_reading`, over d01, d02 and d13 and Word's
  saves of them.
- **Suite:** the fast suite is 10,947 passed, 1 failed (the Office JS subset's, which was already failing). No other test
  changed.
- **Upstream:** python-docx's `CT_TblWidth` says in its source that `w` is "actually ST_MeasurementOrPercent" and that
  the semantics of other values are "not entirely clear". Section 13.5 measures them. No python-docx issue asks for
  this (searched 2026-11-29: #1030, #1305, #360 and #247 are the nearest). Filing one is the user's call.

## 17. Q8 amended after docx4j's round `cr089-w1` (2026-11-29)

docx4j's round `cr089-w1` measured what `cr043-d1` left open: percentages under the other types, decimal and
signed percentages, and three more holders. docx4j-76 reported it through the portfolio, and I read Word's saves
here. Word 16.0.20326.20318 opened all 16 cases silently.

| Case | Input | Word's save | Q8 as built in Phase D |
|---|---|---|---|
| w01 to w04 | `w:tblW` `50%` under `dxa`, `auto`, no type, `nil` | **2500 `pct`**, the type rewritten | dropped |
| w05, w06 | `33.3%`, `33.339%` `pct` | **1650**: a whole percent, then x 50 | 1665, 1666 |
| w07 | `-50%` `pct` | -2500 | -2500 |
| w08 | `100.0%` `pct` | 5000 | 5000 |
| w09 | `+50%` `pct` | 2500 | dropped |
| w10 | `.5%` `pct` | 0 | dropped |
| w11 | `5.%` `pct` | 250 | dropped |
| w12 | `5cm` `nil` | 2835 `dxa` | 2835 `dxa` (Phase D's untested assumption, confirmed) |
| w13 | `w:tblInd` `10%` `pct` | **ignored**: Word writes its default indent | 500 `pct` |
| w14 | `w:wBefore` `10%` `pct` | 500 `pct` | 500 `pct` |
| w15 | `w:tblCellMar/w:start` `5.40pt` | 108, Word's default, left out | 108 |
| w16 | `w:tblCellMar/w:start` `14pt` | 280, written as `w:left` | 280, kept as `w:start` |

**The ruling.** The user: "yes, amend Q8 to follow Word's rule as above".
- **A percentage in `CT_TblWidth/@w:w` is read under any type, as `pct`,** mirroring Q9's `dxa` for a universal
  measure. The default save writes `w:type="pct"` with the fiftieths, recorded as a row of its own.
- **Its value is truncated toward zero to a whole percent, then times 50,** the sign applied. The pattern is the
  universal measure's number with `%`: `([+-]?)([0-9]+(\.[0-9]*)?|\.[0-9]+)%`. That's wider than the second edition's
  `ST_Percentage`.
- **On `w:tblInd` a percentage is ignored, as Word ignores it.** It stays a plain `str`, unread, and the save drops the
  `w:w`, as CR-021 drops any unread value. The load pass knows a `w:tblInd` by its holder's `tbl_ind` field, met first
  in the walk, since `TblWidth` serves eight element names; the lxml side knows it by its tag.

**Not changed:**
- w16's `w:start` written as `w:left` is Word's save form for the element, not a reading. The value agrees, and this
  package keeps `w:start` as read. It's outside this CR.
- The holders `cr089-w1` didn't probe (`w:tcW` beyond d13, `w:tblCellSpacing`, `w:wAfter`, the cell margins) follow the
  `w:tblW` rule.

**Built (`values.percentage`, `table_width`, `table_width_text(..., indent=)`, the load pass, `_width_changes`,
`_width_rows`):**
- **Tests:** seven of Phase D's tests changed to Word's values, each citing its case. `cr089-w1`'s 16 inputs and Word's
  16 saves are fixtures in `tests/fixtures/universal-measures/cr089-w1/`. Two parametrised tests check Word's saves and
  this package's default save of each input; the canon is at zero both ways.
- **Suite:** `test_universal_measures.py` is 230 passed.
- **Next:** a save round, `cr043-d3`, is the Word check.


## 18. Q8's Word check: round `cr043-d3`, and a percentage indent dropped whole (2026-11-29)

The round was to-vm 548, go 499: this package's default saves of `cr089-w1`'s 16 inputs, built by
`out/cr043-c/build_d3.py`. That's 32 jobs (x01 to x16, each a and b) and 2 controls.
- **All 34 opened silently.**
- **15 of the 16 match Word's own `cr089-w1` results,** in both runs: Word's save of each equals its save of the
  w-input on every width attribute and type, and each PDF equals the w-input's in page size and word positions.
  - That includes the w:start margins (x15, x16): kept as `w:start` here, read and saved by Word exactly as w15 and w16.
- **x13 differs.** It's the percentage indent, which this package's save wrote as `<w:tblInd w:type="pct"/>` with the
  `w:w` dropped.
  - **Word reads a `w:tblInd` with no `w:w` as 0:** its save has no `w:tblInd`, and the table border is at 55.94 pt.
  - **Word's reading of the original ignored the percentage,** keeping its no-style default indent of 10: its save has
    `w:tblInd` 10 `dxa`, with the border at 56.42 pt.
  - **So an indent with no width isn't an absent one.** The portfolio read the same, to the hundredth of a point.

**The fix (the user's rule, faithfully saved).**
- **The typed save** drops a `w:tblInd` whose `w:w` is a percentage, whole: a change on its holder's `tbl_ind`, restored
  after the save. Word's default indent then applies, as it does to the original.
- **The record** names the element with no attribute: `.../w:tblPr/w:tblInd`, before `10%`, after None.
- **The lxml mirror** drops the element the same way, so the canon is at zero against the source.
- **`normalise=False`** keeps the source's `10%`.
- **Tests:** `test_a_default_save_writes_word_s_percentage`'s w13 case now holds no `w:tblInd` and the one record.
- **Gates:** fast suite 10,979 passed, 1 failed (the Office JS subset's, which was already failing); round trip 50/50
  clean.

**The confirming round `cr043-d4` passed** (to-vm 550, go 501). It ran x13's new save, with no `w:tblInd`, as y13 a and
b, plus 2 controls. All 4 opened silently. Word's save of y13 equals its own `cr089-w1` save of w13 (`w:tblInd` 10
`dxa`), and its PDF the w13 PDF, the measured text at 57.144 pt in both. Q8 as amended is Word-checked.

## 19. A negative size counts as absent when run properties are merged (2026-11-29)

docx4j's phase 5 (`5a2d20619`) draws a negative `w:sz` at the run's inherited size. That's the user's ruling there:
"Use the run's inherited size instead, record Word's behaviour as a defect". Word wraps `-24` to 65,512 and draws the
run at its largest size, 1638.48 pt (`cr043-c` p14; the portfolio's WD-006). This package read `font.size` as -12.0,
matching neither. The user, here: "items 2 and 4 yes".
- **The rule.** `property_catalogue.is_empty_size`: a `w:sz`, `w:szCs` or `w:kern` whose value reads negative is empty
  in the merge, so the inherited size stands, and `Font.size` reads it.
  - **`w:position` is not one of them:** its sign is kept, since a negative position lowers the text, as Word reads it
    (p04).
  - **The direct view** (`get_font(direct=True)`) reads the run's own value.
  - **The file** keeps the value as written, and CR-022's report flags it.
- **Tests:** `test_a_negative_size_is_the_inherited_size` (the resolver, the four elements) and
  `test_a_negative_size_reads_inherited_through_font`.
- **Suite:** the fast suite is 10,981 passed, 1 failed (the Office JS subset's, which was already failing).
- **No Word check:** this changes reads, not what a save writes.
