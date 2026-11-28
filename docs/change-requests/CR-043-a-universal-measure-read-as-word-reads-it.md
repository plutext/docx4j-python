# CR-043: A universal measure (`10mm`, `0.5in`, `36pt`) in a twips or half-point attribute, read as Word reads it (docx4j CR-089 class J, `8005a5dda`)

**Status:** Proposed 2026-11-29, on the user's "write the CR", after docx4j's hand-off (docx4j-76, 2026-11-29).
**Decided 2026-11-29: Q1 to Q6 as recommended** (the user: "CR-043's six questions decided as recommended"; section 7).
Phases A to C not started.

**Depends on:** nothing, to build. docx4j's `8005a5dda` (CR-089 phase 4, class J, committed 2026-11-29) is the
reference: `LenientInteger.universal` and its callers, with `LenientIntegerTest`'s two new tests. Word's round
`cr089-j1` is the oracle, read here from Word's own saves (section 3). It amends CR-021's rule (an integer attribute
holding letters is refused) for the attributes section 4.2 lists.

**Counterpart:** docx4j CR-089 section 8 U8; core-ts gets the same hand-off from docx4j. The portfolio's
`word_defects.md` drafts the dropped minus sign as WD-005 (uncommitted, awaiting the user's word).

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
  - the sign is dropped: `-0.5cm` is 283, while `-283` is -283.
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
- **Q3:** the sign dropped.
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
