# CR-034: An absent or unreadable numbering or properties part, read as Word reads it --- Word's default list for a numbered paragraph, and a property field over a missing part (WD 0.76)

**Status:** **Complete 2026-11-10** (Phases A to C; sections 11 to 13). Proposed 2026-11-04, at the user's word ("draft
CR-032 to CR-034"). It ports the two text-model rulings of
WD 0.76 (portfolio `7c5ee35`, recorded with this package's measurements in `4956d94`):
- **A numbered paragraph with no numbering part, or one that can't be read,** is counted as REQ-510's model counts
  Word's default definition (D1 to D4). A new warning, `part.absent`, marks the absent part; `part.not_read` marks the
  unreadable one.
- **A property field, or the metadata, over a core, application or custom properties part that is absent or can't be
  read** reads the part as absent: TITLE and the application properties empty, a custom DOCPROPERTY Word's "Error!
  Unknown document property name.". An unreadable part raises `part.not_read`, once a part (D5 to D8).

Three phases (section 6): A, the properties; B, the numbering; C, the records. About 1½ days (section 9). No Word
check: both rulings are held to Word's own saves of docx4j's broken-part family. **Q3 measured 2026-11-10** (the user:
"CR-034 Q3 perform the Word measurement"; section 10): over a missing core part Word keeps no cached result, giving
CREATEDATE the time of opening, SAVEDATE and PRINTDATE its zero date and REVNUM 1, and a package with no properties
parts at all reads as the cut ones (Q1's risk closed). Two differences found in the control are Q9's.
**Decided 2026-11-10** (the user: "CR-034 Q1 to Q9 as recommended; please start phase A", then "follow the WD's
table, then start phase A"; section 11): the WD's 7 November table, as docx4j built it at `6e6483a0f`. A property
field reads by the property, not the part; the date fields keep their cached result, an extractor having no clock
(REQ-506). **Phase A done 2026-11-10** (section 12): docx4j's port (`PropertyAbsentError`, the resolver read lazily
per part, the evaluators' three changes, the public route's None), `part.not_read` for a properties part a field or the
metadata read, and Q9's picture; docx4j's `absent-properties` round and the `core-dates` round copied as fixtures; the
20 fields docx4j computes as Word does equal Word's text saves in all six files, the broken-part family's rows 115 to 117
and row 120's 12 pending checks pass, no harness row or golden moved. **Phase B done 2026-11-10** (section 13; the user:
"do CR-034 phase B then phase C"): Word's default definition (`model/listnumbering/default_definition.py`) counts a
numbered paragraph over a numbering part absent or unreadable, its level indents Word's, with `part.absent`, new, or
`part.not_read`; the four list files equal Word's text saves, docx4j's rows 103, 104 and 107 to 109 (264 checks) pass,
CR-033 section 14's cuts read as Word read them, the WD's three unmeasured cases pinned; part-not-read's moved lines and
rows listed as CR-034's, docx4j's addendum not landed; no harness row or golden moved. **Phase C done 2026-11-10** (the
records). **Complete.** Questions in section 8, every one decided (section 11.6).

*The number:* CR-032 and CR-033 are drafted beside this one the same day.

**Depends on:**
- **CR-031** (complete 2026-11-03): the refusal this reads around, `XmlPart.unreadable`, `PackageTrees.part_not_read`
  and `Extractor.consult`. Phase B replaces CR-031 section 4.6's numbering half in the text model (section 4.4).
- **docx4j's broken-part family** (`docx4j-core-tests/src/test/resources/text-extraction/broken-part/`, `e2af12b74`,
  touched since by `7af22e9dd`), with Word 365's text saves of each file. It is copied in Phase A (section 5.1).
- **docx4j CR-046's section 11 addendum** (WD 0.76; docx4j's defect (d) and the absent part, to come: CR-046 ends at
  section 10.1 at `7af22e9dd`). Not blocking. Its re-pin of `part-not-read/` moves our copy (section 5.3), and its
  phase 0 adds the absent-part files Word has not yet been run on (section 7).
- Nothing in another repository blocks it.

## 1. Why

Measured 2026-11-04 at `f23bbbb`, on docx4j's broken-part family (exported by `git archive e2af12b74` into the
scratchpad), against Word 365's text saves of the same files. Every row differs from Word, and none raises a warning
where the ruling asks for one.

**Numbering** (`list_labels: true`; Word's save writes one space after a label where ours writes the level's suffix,
a tab, which is the converter difference REQ-1002's NOTE records):

| file | here | Word | warnings here |
|---|---|---|---|
| `numbering` (part cut early) | `first heading`, `second heading`, `first item`, `second item` | `1. first heading`, `2. second heading`, `1. first item`, `2. second item` | `part.not_read /word/numbering.xml` |
| `numbering-absent` | the same, no labels | the same as above | none |
| `numbering-order` (cut; heading, item, item, heading, item) | no labels | `1.`, `1.`, `2.`, `3.`, `4.` | `part.not_read /word/numbering.xml` |
| `numbering-order-absent` | no labels | `1.`, `1.`, `2.`, `3.`, `4.` | none |

Markdown, with labels off, writes the direct list as bullets (`- first item`): `_numbering` builds a `TextNumbering`
with no format (`extractor.py:1180`), and `_create_list_block` makes a level with no format a bullet list
(`markdown.py:1120`). `TextNumbering.value` is None.

**Properties** (`fields: update`; each file's three fields are TITLE, DOCPROPERTY Company and DOCPROPERTY Custom1,
their cached results `*_FIELD_STALE`):

| file | here | Word |
|---|---|---|
| `core` (core.xml cut) | `TITLE_FIELD_STALE`, the other two updated | `""`, the other two updated |
| `app` | `COMPANY_FIELD_STALE` | `""` |
| `custom` | `CUSTOM_FIELD_STALE` | `Error! Unknown document property name.` |

No warning in any of them. Under `metadata: true` the unreadable part's section is left out of the metadata, also
with no warning. **An absent part reads the same way:** with each part's entry, relationship and override removed
from the intact twin, `fields: update` still keeps that field's cached result. This is docx4j's behaviour too. Its
evaluators are the ones CR-025 ported, and docx4j confirmed the absent case the same day (WD 0.76's NOTE).

## 2. What the WD says, and docx4j

- **REQ-510** (0.76): "Where the package has no numbering part, or it cannot be read (REQ-801), a numbered paragraph
  is counted as this model counts Word's default definition: one abstract definition of nine decimal levels, each
  level `w:start` 1 and `w:lvlText` `%{level+1}.`, one instance per `w:numId` other than 0 on that definition, the
  instance a style's `w:numPr` names plain and the instance direct `w:numPr`s name carrying a `w:startOverride` of 1
  at every level, each paragraph at its own `w:ilvl`." The reading raises `part.absent`, or `part.not_read` where the
  part is present but can't be read, once, at the first numbered paragraph. Unmeasured and read from the model until
  measured: a plain instance used after the restarting one has counted (predicted to continue the shared count), two
  direct `w:numId`s, and no style-numbered paragraph.
- **Word's definition, as its repaired save holds it** (the WD's 0.72 item, point 2):
  - one `w:abstractNum` 0, `multiLevelType` multilevel;
  - level n (0 to 8): `w:start` 1, `w:numFmt` decimal, `w:lvlText` `%{n+1}.`, `w:lvlJc` left;
  - at each level, a tab and a left indent at 720·(n+1) twips, hanging 720;
  - level 0 carrying `w:pStyle` Heading1;
  - `w:num` 1 the plain instance, `w:num` 2 the same definition with a `w:startOverride` of 1 on every level.
- **REQ-801** (0.76): `part.not_read` also names a document-properties part, core, application or custom, "where
  `fields: update` reads it for a property field or `metadata` is on". The reading proceeds as for a package lacking
  it, "a property field over a properties part that cannot be read evaluating as REQ-506 has it for the absent part".
  `part.absent` "is raised once per part where a part the reading needed is not in the package and the reading
  supplies what the part would have, today the numbering part for a numbered paragraph". Its selector is "the part's
  name the package would have held", and a part the document did not need raises nothing.
- **REQ-506** lists DOCPROPERTY and the core-property fields among those `fields: update` recomputes. It says nothing
  of a missing part. The 0.76 ruling supplies the reading: TITLE and the application properties empty, DOCPROPERTY of
  a custom property Word's error text.
- **docx4j** (17.3.6-SNAPSHOT at `7af22e9dd`) gives no label in all four numbering files and keeps the cached results
  over a cut or absent properties part. With the custom part cut it keeps all three fields stale, its defect (d). Its
  CR-046 section 11 addendum is to come, and will carry the same two rulings.

## 3. What exists here (measured 2026-11-04 at `f23bbbb`)

### 3.1 The numbering route

- `PackageTrees.__init__` (`trees.py:222-232`) builds `self.emulator` only where the main part has a numbering part:
  `emulator_of(package)`, or `Emulator(package, read_styles=False)` where the styles part couldn't be read (CR-031's
  fix (a)). With no numbering part, `emulator` is None.
- `Extractor._numbering_emulator` (`extractor.py:908`) consults the numbering part for a paragraph with a `w:numId`
  and returns None where it can't be read, raising `part.not_read` through `consult` (`extractor.py:938`).
  `_counting_emulator` (`extractor.py:919`) counts nothing where the part is known unreadable.
- `Emulator.number_of` returns None where `self.part is None` (`emulator.py:672`), so no absent-part paragraph is
  ever counted.
- The property resolver's paragraph merge asks the package's emulator for a numbered level's indent
  (`PropertyResolver.numbering_indents`, `property_resolver.py:327`; `Emulator.get_ind`, `emulator.py:748`). Over an
  unreadable part that raises the part's refusal. The text model then resolves again over `_WithoutNumbering`
  (`trees.py:117-149`; `Extractor._without_numbering`, `extractor.py:1162`; markdown's style indents,
  `markdown.py:606-615`), which gives no level indent.
- `_numbering` (`extractor.py:1180`) builds `TextNumbering(num_id, ilvl, fmt, text, start, value, abstract)`. Where
  the emulator is None, `fmt` and `text` are None and `start` is 1.

**A probe of the design** (scratchpad `wd076/default_def.py`) synthesises Word's definition as a `w:numbering` tree:
abstract 0, nine decimal levels with Word's indents, a plain `w:num` for each `w:numId` a style names, and one with
a `w:startOverride` of 1 at every level for each other `w:numId` a paragraph names. The tree is read by today's
`read_definitions` (`definitions.py:818`) into an `Emulator` subclass whose resolver asks it for indents. Today's
counting, with no change, gives Word's labels on all four files:
- `1. 2. 1. 2.` on `numbering` and `numbering-absent`;
- `1. 1. 2. 3. 4.` on the two order files;
- each paragraph at left 720, hanging 720.

The counters are per abstract definition and level, and a `w:startOverride` is spent on an instance's first use
(`NumberingState`, `definitions.py:226-279`). That is the WD's model as written, so no counting code changes.

### 3.2 The property route

- `DocPropertyResolver.__init__` (`model/fields/resolvers.py:91`) reads all three parts at once, each through
  `_contents`, which turns any failure into None (`resolvers.py:63`). So a cut part and an absent part are the same
  None, and neither is reported.
- `value` (`resolvers.py:97-123`) looks a key up in the custom properties first, then lets a built-in core or app
  name override it. A key with no value raises `FieldValueError`, and `evaluate` (`evaluators.py:115-145`) and
  `FieldValues.compute` (`model/text/field_values.py:96`) keep the cached result for it.
- `metadata.read` (`model/text/metadata.py:77-99`) reads each part through its own `_contents`, leaving a part that
  won't read out of the maps with no record. The maps are filled whatever the options; the text holds them under
  `metadata: true` (REQ-515).

### 3.3 Reach

- **No committed file is touched by the numbering change** apart from three fixtures that test the case: a scan of
  every `.docx` under `samples/` and `tests/` for one naming a `w:numId` other than 0 with no numbering part, or one
  not well formed, found only `tests/fixtures/part-not-read/part-not-read-numbering-absent.docx`, `-numbering.docx`
  and `-numbering-unneeded.docx`.
- **Phase B moves the part-not-read pins.** The last of the three numbers no paragraph and is unchanged.
  `tests/text/test_part_not_read.py` reads the other two with `list_labels=True` (line 123). So their six expected
  texts gain labels, and `expected-warnings.tsv` gains `part.absent /word/numbering.xml` on numbering-absent's three
  rows (section 5.3).
- No committed fixture has a property field over an absent or cut properties part apart from the broken-part family.

## 4. Design

### 4.1 Word's default definition (D1, Q5)

`model/listnumbering/default_definition.py`, new, hand written, added to `codegen/clean.py`'s `KEEP`:
- **`default_numbering(style_num_ids)`:** a `w:numbering` lxml tree holding:
  - one `w:abstractNum` 0, `multiLevelType` multilevel, nine levels;
  - at level n: `w:start` 1, `w:numFmt` decimal, `w:lvlText` `%{n+1}.`, `w:lvlJc` left, and `w:pPr` with a tab and
    `w:ind` left 720·(n+1), hanging 720, as Word's repaired save holds them;
  - a plain `w:num` on it for each `w:numId` the styles name.

  It is built in memory, read by `read_definitions`, never attached to the package and never saved.
- **`DefaultNumberingEmulator(Emulator)`:** an emulator over that tree.
  - **Its `part`** answers that there is a definition, so `number_of` counts.
  - **Its `_ensure`** reads the tree with the style map the package's styles give: `read_styles` honoured, so
    CR-031's fix (a) holds where the styles can't be read either.
  - **An instance per new `w:numId`:** a `w:numId` met that the styles don't name gets an instance the first time a
    paragraph names it. It carries a `w:startOverride` of 1 at every level, added to the instances through the same
    `read_definitions` reading of a one-`w:num` tree.
  - **A `w:numId` both a style and a paragraph name** is the style's, and plain.
  - **Its `resolver`** is the property resolver of section 4.4, so the merge's level indent is the default
    definition's.
- Level 0 carries no `w:pStyle`. Word's save writes Heading1 there, but REQ-510's owner rule already gives the level
  to the first paragraph style whose own `w:numPr` names it, which is what the family needs. Writing a `w:pStyle`
  would hand a level to a style the document may not have.

### 4.2 Where it is used (D2)

`PackageTrees` gains `default_numbering`, a `DefaultNumberingEmulator` made on first need:
- where the main part has no numbering part, or the part is found unreadable at its first consult;
- not where the document has no main part, and not one level down for a detached body.

`Extractor._numbering_emulator` returns it in both cases, after the warning of section 4.3. `_counting_emulator`
returns it where the part is known unreadable or absent, so `_count` (`extractor.py:1218`) counts. Nothing else in
`_numbering` and `_count` changes:
- `TextNumbering` gets format `decimal`, level text `%{n+1}.`, start 1, abstract id `0` and a counted value;
- under `list_labels: true` the label is `%1.`'s text plus the level's suffix, a tab, as `_list_label` writes any
  label (`extractor.py:2644`);
- Markdown's `_list_paragraph` writes an ordered list for it, as for a real part, and a heading's label leads the
  heading under `list_labels: true`.

### 4.3 The warnings (D3, Q6)

- **`TextWarning.PART_ABSENT = "part.absent"`** (`model/text/result.py`), in the kinds' docstring with
  `part.not_read`.
  - Raised once, with no address. Its selector is `/word/numbering.xml`, the name the package would have held.
  - Raised where today's `consult` would have been asked: the first paragraph naming a list, before the owner test of
    `style_linked_elsewhere`. That is REQ-801's "on first need" and docx4j's `consult`; a paragraph whose style
    names a level it doesn't own still needs the definitions to learn so.
  - One level down, it names the outer package's part, as `part.not_read` does (`Extractor.nested`'s rule).
  - Only the numbering part raises it (Q6): an absent styles or settings part supplies nothing, and the WD names the
    numbering part alone.
- **`part.not_read` for numbering** stays where it is (`consult`), once a part, now with the default definition's
  reading after it.
- A numbering part no paragraph needs raises nothing, as now (`numbering-unneeded`, and
  `test_a_numbering_part_no_paragraph_needs_raises_nothing`).

### 4.4 CR-031's route replaced (D4)

`without_numbering` and `_WithoutNumbering` (`trees.py:117-149`) become a resolver whose `numbering_indents` is the
default definition: `_DefaultNumberingResolver(PropertyResolver)`, its `numbering_indents` the
`DefaultNumberingEmulator`. It is used:
- where the numbering part is absent: today's resolver finds no emulator, so the merge gives no level indent, where
  Word's default definition gives one;
- where the numbering part's refusal is met: `Extractor._without_numbering` and markdown's style indents, as today.

A numbered paragraph's `indent_left` and `indent_hanging` are then Word's, 720·(n+1) and 720.

**`Emulator(package, read_styles=False)` stays.** It reads numbering without styles where the styles part can't be
read, which this CR doesn't change. The default emulator honours it.

**The content API is untouched.** CR-031 A2's list readers still refuse an unreadable numbering part over a
paragraph naming a list. An absent numbering part still gives no list item there. The WD is the text model's
specification, and the content API's lists are Office JS's (Q7).

### 4.5 A property part read as absent (D5, D6, Q1 to Q4)

*Superseded 2026-11-10 by section 11, the WD's table: a field reads by the property, not the part, and DOCPROPERTY of
a core text name gives Word's error text, not `""`.*

`DocPropertyResolver` (`model/fields/resolvers.py`) reads each part lazily, the first time a key needs it, and
records, per part, whether it was absent, read, or unreadable. Unreadable means its read raised the part's own
`XmlPart.unreadable`, as `PackageTrees.part_not_read` tells it; any other failure is absent, as now. The resolver
keeps the parts it found unreadable: `unreadable_parts`, each part once, in the order met.

`value(key)`:
- **A built-in core name** (`_CORE`) needs only the core part, and **a built-in application name** (`_EXTENDED`) only
  the application part. The custom part is not read for a built-in name: it can't change the answer, since the
  built-in lookup overrides it (`resolvers.py:113-117`).
  - Where that part is absent or unreadable, the value is `""`: the core text properties (Title, Author, Comments,
    Keywords, LastSavedBy, Subject, so TITLE, AUTHOR, COMMENTS, KEYWORDS, LASTSAVEDBY and SUBJECT too) and every
    application property (Company, Template, Pages and the rest).
  - **Not dates:** CreateTime, LastSavedTime, LastPrinted and RevisionNumber, so CREATEDATE, SAVEDATE, PRINTDATE and
    REVNUM, keep their cached result, as now. Word over a missing core part is unmeasured for them (Q3).
- **Any other name** needs the custom part. Where it is absent or unreadable, the value is Word's `Error! Unknown
  document property name.`. It is returned as the field's result with no formatting switch applied (Q4).
- **A part that is present and read** is unchanged: a key with no value there still raises `FieldValueError`, and
  the field keeps its cached result (Q2).
- `Bytes` stays None.

`DocVariableResolver` and every other evaluator are unchanged.

### 4.6 The warnings for properties (D7)

- **Fields.** `FieldValues.compute` (`model/text/field_values.py`), after each evaluation, hands the resolver's newly
  unreadable parts to the extractor. The extractor warns `part.not_read` once a part, its selector the part's name
  (`/docProps/core.xml`, `/docProps/app.xml`, `/docProps/custom.xml`). So it is raised only where `fields: update`
  evaluated a property field over the part. A DOCPROPERTY Company over a cut custom part raises nothing, the custom
  part not being read.
- **Metadata.** `metadata.read` distinguishes the unreadable part from the absent one in the same way, and
  `Extractor.extract` warns `part.not_read` for each unreadable one where `metadata: true`. Under `metadata: false`
  the maps are still filled, the unreadable part still left out, and nothing is raised: the text holds no metadata,
  and REQ-801 asks for the warning where `metadata` is on.
- **No duplicates.** One part read by both a field and the metadata raises one warning. The extractor's `warn` keeps
  `part.not_read` once a part.
- **One level down,** an embedded package's properties are not read (`metadata` is turned off at
  `extractor.py:831`), and its fields name its own parts under the outer part's name, by `Extractor.nested`'s rule.

### 4.7 The CHANGELOG lines (Phase C)

- **Changed:**
  - the text model counts a numbered paragraph with no numbering part, or an unreadable one, with Word's default
    definition, labels and indents;
  - a property field over an absent or unreadable properties part evaluates as Word's does.
- **Added:** `TextWarning.PART_ABSENT`; `part.not_read` for the three properties parts.
- **Fixed:** a property field over a cut properties part kept its stale cached result with no warning.

### 4.8 Not here

- **The relationships prefix** (WD 0.76 point 3) is CR-033's option. Where it is built, a properties part only a lost
  package relationship named reads as absent through section 4.5. The family's `package-rels` Word save is then the
  oracle for both (section 5.2).
- **A styles part cut late kept as its prefix** is the "one rule" still open in the WD.
- **The caps language** is CR-029, amended 2026-11-04 for WD 0.80.
- **docx4j's fixes (b) and (c)** stay with CR-031 section 10.8.

## 5. Tests and oracles

### 5.1 The fixture (Phase A)

docx4j's whole broken-part family, 63 files and 732 KiB:
- **Copied unedited into `tests/fixtures/broken-part/`** by `git archive <commit> <dir> | tar -x` into a scratch
  directory, then into place, at docx4j's latest commit touching it when Phase A runs (`7af22e9dd` today, which
  relabelled the intact rows' REQ-607 tokens).
- Its README as `docx4j-README.md`, and a `README.md` of ours naming the commit.
- `SHA1SUMS` of the copied files, each docx4j's git blob, held by a copy test as `test_the_copy_is_docx4js` holds
  part-not-read's.
- The builder, `build_broken_part.py`, is copied with the rest but not run.

The whole family is copied, not the seven files this CR reads. CR-033's relationships prefix and CR-029's caps runs
read the same family, and the copy is cheap.

**Copied 2026-11-10 by CR-033 Phase D** (its section 13), as above, at `6e6483a0f`, docx4j's latest commit touching the
folder then; `test_the_copy_is_docx4js` is in `tests/openpackaging/test_relationships_cut.py`. Phase A re-takes it by
the same route only where docx4j has moved it since.

### 5.2 The tests (`tests/text/test_absent_or_unreadable_parts.py`, new)

Each file is held to the lines of Word's `-word365-utf8.txt` save that the ruling covers. A label is compared with the
separator normalised, Word's one space against the level's tab, the converter difference of REQ-1002's NOTE.
- **Phase A, properties** (`fields: update`):
  - `core`, `app` and `custom` against Word's saves, each with its one `part.not_read`;
  - the intact twin with each part removed (entry, relationship and override, built in the test as section 1's
    probe built it) reading the same, with no warning;
  - a DOCPROPERTY Company over the cut custom part: updated, no warning;
  - `metadata: true` over each cut part: its section absent, its `part.not_read`; `metadata: false`: nothing raised;
  - CREATEDATE and REVNUM over a missing core part keeping their cached results (Q3);
  - the error text taking no switch (Q4).
- **Phase B, numbering** (`list_labels: true`, and Markdown with labels off):
  - all four numbering files against Word's saves, `1. 2. 1. 2.` and `1. 1. 2. 3. 4.`;
  - `part.absent` on the two absent files, `part.not_read` on the two cut ones, each once;
  - `TextNumbering` format `decimal`, level text `%1.`, a counted value;
  - Markdown's ordered lists, and each paragraph's indents at 720 and 720;
  - `numbering-unneeded`: nothing raised;
  - styles and numbering both cut: the direct items counted, as fix (a) counts them;
  - one level down, the outer part's name.
- **The WD's unmeasured cases** are pinned as the model predicts them, so that a measurement which moves them is
  visible: a plain instance used after the restarting one, two direct `w:numId`s, and no style-numbered paragraph.
  They are built in the test.

### 5.3 The part-not-read pins (Phase B, Q8)

Under `list_labels=True` the numbering and numbering-absent files' six expected texts gain Word's labels, and
numbering-absent's three warning rows gain `part.absent /word/numbering.xml`. docx4j's addendum will regenerate the
same files.
- If it has landed when Phase B runs, the copy is re-taken at its commit by the same `git archive` route. That also
  takes `7af22e9dd`'s ISTANBUL lines, which stay pending until CR-029.
- If not, `test_part_not_read.py` keeps docx4j's files byte for byte and lists the moved lines and rows as CR-034's,
  as it lists CR-029's pending lines today (line 97). They are named with their reason and checked against this
  CR's reading, and the re-copy removes the list.

### 5.4 The suite

The full suite, the conformance harness and the goldens are run before and after each phase. No golden or harness row
is expected to move, by section 3.3's scan. One that does is recorded with its reason. CR-031's tests whose
expectation changes are named in the phase's notes: `test_a_part_that_cannot_be_read_reads_as_a_part_that_is_absent`
for numbering keeps its equality (cut and absent now both read Word's default definition), its warnings differing by
kind.

## 6. Phases

| Phase | What | Effort |
|---|---|---|
| A | The fixture copy (5.1); `DocPropertyResolver` read lazily per part, absent and unreadable told apart; the empty values and the custom error text (4.5); `part.not_read` from fields and metadata (4.6); the properties tests | ½ day |
| B | `default_definition.py` and the default emulator (4.1, 4.2); `part.absent` (4.3); CR-031's numbering route replaced (4.4); the numbering tests; the part-not-read pins (5.3) | ¾ day |
| C | The records: implementation notes, the Status line, the index, CHANGELOG [Unreleased], CLAUDE.md's text-model sentence in "Nothing may be dropped silently", `tests/README.md` | ¼ day |

Each phase commits on its own, and its registry entry changes in the same session, through the portfolio.

## 7. Risks

- **Word's reading of a package with no properties part is measured only once, through a repair.**
  - **The file.** `broken-part-package-rels.docx` has its `_rels/.rels` cut after the main part's relationship. So the
    three properties parts, themselves intact, are named by no relationship, and are not part of the package.
  - **Word's save of it** reads TITLE and Company empty, and Custom1 as the error text: the same as the three cut
    files.
  - **The gap.** That reading came after the relationships part's repair prompt. A package that simply lacks the parts
    hasn't been run in Word. docx4j's addendum phase 0 adds such files with a Word check.
  - **If Word reads one differently,** the absent case moves and the unreadable one stays.
  - **Closed 2026-11-10** (section 10): `cd-05`, with no properties part at all, reads as the cut ones.
- **The default definition's unmeasured cases** (section 2) are read from the WD's model. A later measurement may
  move them; the tests pin them so that it shows.
- **Markdown over a previously unlabelled list changes shape**, from bullets to an ordered list. That is the point,
  but a caller who diffed Markdown output over such a file sees it move. Only three committed files have the shape.
- **`DocPropertyResolver` read lazily** changes when each part is read, not what a present part answers. The CR-025
  field tests hold it.
- **A field evaluated outside the text model** (`model.fields.evaluate` with a `FieldContext` of the caller's) also
  gets the empty values and the error text, since the resolver is shared. That is the same reading, and no warning
  path is there: the caller can ask the resolver's `unreadable_parts`. Section 4.5's change is the evaluators', which
  CR-025 ported from docx4j, so docx4j's addendum should make the same change; the portfolio is told.

## 8. Questions

| # | Question | Recommendation |
|---|---|---|
| Q1 | Does an absent properties part read as the unreadable one does (empty, the error text)? | Yes. The ruling says "as absent", and Word reads `package-rels`, whose properties parts no relationship names, that way (section 7). Revisit if docx4j's phase-0 Word check of a package that simply lacks them differs. **Decided 2026-11-10: yes** (section 11). |
| Q2 | A property missing from a part that is present (no `dc:title`; a custom name the custom part lacks): empty and the error text too? | No, not here. It stays the cached result, as REQ-506's NOTE has it for Word's other error results. It's outside the ruling and unmeasured. The disagreement with the absent part's reading is named in the notes, and a probe is asked of the portfolio. **Decided 2026-11-10: reversed, by the WD's table** (section 11): the property decides, not the part. |
| Q3 | CREATEDATE, SAVEDATE, PRINTDATE and REVNUM over a missing core part? | Keep the cached result until Word is measured. The ruling names TITLE and the application properties, and Word may show a default date rather than nothing. **Measured 2026-11-10** (section 10). Now: Word's values, CREATEDATE the time the package was loaded, SAVEDATE and PRINTDATE Word's zero date, REVNUM 1, the same where the core part is present and the element missing. **Decided 2026-11-10: the cached result** (the WD, REQ-506; section 11); PRINTDATE never computed. |
| Q4 | Does a formatting switch apply to the error text? | No: it is Word's error, written as is. Unmeasured; a `\* Upper` over it is pinned so that a measurement shows. **Decided 2026-11-10: as recommended.** |
| Q5 | The default definition's indents and tabs (720·(n+1), hanging 720): Word's, or none? | Word's, from its repaired save. The WD's definition names the format, text and start, and Word draws the indents. Markdown's follow-on paragraphs read them. **Decided 2026-11-10: as recommended.** |
| Q6 | `part.absent` for an absent styles or settings part too? | No. The WD raises it "where the reading supplies what the part would have", today numbering alone; an absent styles or settings part supplies nothing. **Decided 2026-11-10: as recommended.** |
| Q7 | The content API over an absent numbering part: Word's default list too? | No. The WD is the text model's. The content API's list readers keep A2's refusal of an unreadable part and read an absent one as no list. Recorded as a departure between the two readings. **Decided 2026-11-10: as recommended.** |
| Q8 | The part-not-read pins: wait for docx4j's addendum, or move them here? | Don't wait. Re-copy if the addendum has landed when Phase B runs; else keep docx4j's bytes and list the moved lines as CR-034's (5.3). **Decided 2026-11-10: as recommended.** |
| Q9 | PRINTDATE, and DOCPROPERTY of a built-in date, as Word reads them over a whole core part (section 10)? | Yes, in Phase A, about ¼ day more. **Decided 2026-11-10: the `\@` half alone** (section 11.4); PRINTDATE never computed (REQ-506). |

## 9. Effort

About 1½ days: A ½, B ¾, C ¼. More than the 1¼ first estimated, for the fixture copy and the part-not-read pins.
The counting itself needs no change (section 3.1's probe).

## 10. Q3, measured (2026-11-10)

The user: "CR-034 Q3 perform the Word measurement". It isn't part of Phase A, which as written pins the cached results
until Word is measured; measured first, Phase A builds Word's reading once. The round `core-dates-word-check`
(`out/core-dates-word-check/build.py`, git-ignored) sent six packages, each run twice on the bridge (`ed94a27`, Word
16.0.20326.20232; the VM in UTC+11, its locale en-AU), every field a `w:fldSimple` marked `w:dirty` with a cached
result `<NAME>_STALE`, and Word's "update fields?" answered Yes. Each pair agreed but for the time of opening, and the
portfolio's control opened silently.

- `cd-00`, the control: a core part with every value (`dcterms:created` 2001-02-03T04:05:06Z, `modified`
  2002-03-04T05:06:07Z, `cp:lastPrinted` 2003-04-05T06:07:08Z, `cp:revision` 42), and app and custom parts.
- `cd-01`, the core part absent: no part, relationship or `Override`.
- `cd-02`, the core part cut early, as `broken-part-core.docx` cuts it. Word repairs it; every other file opened
  silently.
- `cd-03`, the core part present with a title and no dates or revision: Q2's shape, for these fields.
- `cd-04`, the core part and its `Override` present and no relationship naming it: `package-rels`'s shape.
- `cd-05`, no core, app or custom part at all: section 7's first risk.

| Field | `cd-00` | `cd-01` to `cd-05` |
|---|---|---|
| TITLE | `CORE_TITLE` | empty (`CORE_TITLE` in `cd-03`, which has it) |
| CREATEDATE | `3/02/2001 3:05:00 PM` | the time Word opened the file, local, to the minute: `10/11/2026 2:02:00 PM` |
| CREATEDATE `\@ "yyyy-MM-dd HH:mm:ss"` | `2001-02-03 15:05:00` | `2026-11-10 14:02:00` |
| SAVEDATE | `4/03/2002 4:06:00 PM` | `0/00/0000 0:00:00 AM` |
| SAVEDATE `\@` | `2002-03-04 16:06:00` | `0000-00-00 00:00:00` |
| PRINTDATE | `5/04/2003 4:07:00 PM` | `0/00/0000 0:00:00 AM` |
| PRINTDATE `\@` | `2003-04-05 16:07:00` | `0000-00-00 00:00:00` |
| REVNUM | `42` | `1` |
| DOCPROPERTY CreateTime | `3/02/2001 3:05 PM` | the time of opening, `10/11/2026 2:02 PM` |
| DOCPROPERTY CreateTime `\@` | `2001-02-03 15:05:00` | `2026-11-10 14:02:00` |
| DOCPROPERTY LastSavedTime | `4/03/2002 4:06 PM` | empty |
| DOCPROPERTY LastPrinted | `5/04/2003 4:07 PM` | empty |
| DOCPROPERTY RevisionNumber | `42` | `1` |
| DOCPROPERTY Company | `APP_COMPANY` | `APP_COMPANY`; empty in `cd-05` |
| DOCPROPERTY Custom1 | `CUSTOM_VALUE` | `CUSTOM_VALUE`; "Error! Unknown document property name." in `cd-05` |

What it settles:
- *Superseded by section 11: the WD keeps the cached result, an extractor having no clock.* **Q3: no cached result survives.** Over a core part absent, cut or named by no relationship, CREATEDATE and
  DOCPROPERTY CreateTime are the time Word opened the file; SAVEDATE and PRINTDATE are Word's zero date, its digits all
  `0` under a picture as without one; DOCPROPERTY LastSavedTime and LastPrinted are empty; REVNUM and DOCPROPERTY
  RevisionNumber are `1`. The new recommendation (section 8): Phase A reads them so. This package's nearest thing to
  "the time Word opened the file" is the time the package was loaded, read in `pkg.date_time_zone` to the minute as
  CR-025 reads every date; one instant a package, so two extractions agree. The zero date needs a value of its own
  through the date formatter, since no `datetime` holds year 0. About ¼ day more.
- **Q2, for these fields: a core part with no dates reads as absent** (`cd-03`). So the four take Word's values where
  the part is present and the element missing, not the cached result. Q2 stays as recommended for a title or a custom
  name missing from a present part, which this round doesn't measure.
- **Q1's risk is closed** (section 7): a package that simply lacks all three parts (`cd-05`) reads TITLE and Company
  empty and Custom1 as the error text, as the cut parts and `package-rels` do, with no repair. A core part no
  relationship names (`cd-04`) reads as absent, as this package already reads it.
- **Word's `.docx` saves aren't the oracle for these fields.** Each writes a new core part, `dcterms:created` and
  `modified` the time of the save, the control's 2001 not kept; its text save is the oracle.

Found in the control, where this package differs from Word over a core part that is present and whole:
- **PRINTDATE keeps its cached result here** (docx4j's D14, not ported by CR-025), where Word reads `cp:lastPrinted`
  to the minute.
- **DOCPROPERTY of a built-in date** (CreateTime, LastSavedTime, LastPrinted) gives the raw value,
  `2001-02-03T04:05:06Z`, and ignores a `\@` picture. Word gives the local date and the time without seconds
  (`3/02/2001 3:05 PM`) and applies the picture.
- The default date format here is en-US (`2/3/2001`) and Word's on the VM en-AU's (`3/02/2001`): the system locale's,
  which CR-025 sets, and not counted as a defect. Both read the time to the minute.

**Q9** (new): fold the first two into Phase A, which already rewrites `DocPropertyResolver`? Recommended: yes, about ¼
day more, held to `cd-00`. With Q3's reading, Phase A becomes about 1 day, and the CR about 2.

## 11. Decided 2026-11-10: Phase A follows the WD's table

The user: "CR-034 Q1 to Q9 as recommended; please start phase A". Told that Q2, Q3 and Q9's PRINTDATE half conflicted
with the WD, the user then said "follow the WD's table, then start phase A". The WD's NOTE of 7 November 2026 (the
discussion of REQ-801's properties ruling, 0.72 (4)) rules this area, after docx4j's `absent-properties` round: 36
fields, six files, each run twice. docx4j built it at `6e6483a0f` (its CR-067 section 16, D36). Where section 4.5, section 7's
last risk and section 10's recommendations differ from what follows, they are superseded. This section is Phase A's
design.

### 11.1 The reading: by the property, not the part

Under `fields: update`, in the text model, a property field whose property has no value reads as Word reads it. That
covers a part absent, a part that can't be read, a part no relationship names, and a part present without the property.

| Field | Result |
|---|---|
| TITLE, SUBJECT, KEYWORDS, COMMENTS, LASTSAVEDBY, and INFO naming one of them | empty |
| DOCPROPERTY of Title, Subject, Author, Keywords, Comments or LastSavedBy, or of a name no part holds | "Error! Unknown document property name." |
| DOCPROPERTY of Company, Manager, HyperlinkBase, LastSavedTime or LastPrinted | empty |
| REVNUM, DOCPROPERTY RevisionNumber | `1` |
| DOCPROPERTY TotalEditingTime | `0` |
| AUTHOR, CREATEDATE, SAVEDATE, DOCPROPERTY CreateTime, and DOCPROPERTY of Word's own values (Template, NameofApplication, Pages, Words, Characters, CharactersWithSpaces, Lines, Paragraphs, Security) | the cached result: an extractor has no user or clock (REQ-506) |
| PRINTDATE | never computed (REQ-506), as today |
| DOCPROPERTY of a built-in name docx4j reads no value for and hasn't measured (Category, Format, HiddenSlides, MMClips, Notes, Slides) | the cached result |

No formatting switch applies to Word's result (Q4). The values Word gives under its clock, measured in section 10 and in
docx4j's round, are recorded there and not computed.

### 11.2 How, after docx4j

- **`PropertyAbsentError`**, a `FieldValueError` (`model/fields/formatting.py`; docx4j's `PropertyAbsentException`),
  carries Word's result as `result`. `DocPropertyResolver.value` raises it where a name in the table, or a name that is
  no property, has no value. It raises `FieldValueError`, as now, for the names whose cached result stands.
- **The evaluators** make docx4j's three changes:
  - `_doc_info`: AUTHOR raises a plain `FieldValueError`, its cached result kept as USERNAME's is. REVNUM passes on the
    resolver's `1`, and the rest carry `""`, where DOCPROPERTY of the same property gives the error text.
  - `_core_date`: an absent property is `None`, the cached result.
  - `_info`: the field it names, its absence passed on.
- **Only the text model sees Word's result.** `evaluators.evaluate`, the public route over a caller's own
  `FieldContext`, turns `PropertyAbsentError` into `None`, the cached result, as docx4j's D5 does. The text model's
  `FieldValues.compute` returns `result` with no switch applied. So nothing reaches a caller outside the text model,
  and section 7's last risk is gone.
- **`Manager` is a built-in**, read from the extended properties (`manager`), where it was taken for a custom name.
- **A part that can't be read reads as absent,** as `resolvers._contents` already reads all three.

### 11.3 What this package adds: `part.not_read`

As section 4.6 has it. The resolver reads each part lazily and keeps those it found unreadable (`unreadable_parts`).
The text model raises `part.not_read` once a part, where a field read it or `metadata` is on. docx4j leaves this to its
CR-046 section 11.

### 11.4 Q9: a `\@` picture on DOCPROPERTY of a built-in date

DOCPROPERTY CreateTime, LastSavedTime or LastPrinted with a `\@` picture reads the property as CREATEDATE reads its
own: the instant to the minute, in `pkg.date_time_zone`, with the picture applied. `cd-00` gives
`2001-02-03 15:05:00` in UTC+11, as Word does. Without a picture it stays as today, the property's lexical form. There
Word writes a date in its locale (`3/02/2001 3:05 PM`), which is docx4j's open item ("the locale of a date
DOCPROPERTY"). *Since CR-053 section 3.6 (2027-01-02) it is the short date and time of the document's language, `2/3/2001 3:05 PM`.* docx4j is told of the picture. PRINTDATE's half of Q9 is dropped: REQ-506 forbids computing PRINTDATE.

### 11.5 Oracles and fixtures

- **docx4j's `cr067-absent-properties/`**, copied whole at `6e6483a0f` into `tests/fixtures/absent-properties-cr067/`
  with `git archive`. Its README goes in as `docx4j-README.md`, beside a README of ours naming the commit, with
  `SHA1SUMS`. Its tests port docx4j's `AbsentPropertyFieldsTest`:
  - the 20 `AS_WORD` fields in all six files equal Word's text saves;
  - the two DOCPROPERTY dates are empty where absent;
  - TITLE and DOCPROPERTY Title differ, and a part present but empty reads as one gone;
  - the kept fields keep their cached results in `fp-04`;
  - the public route keeps the cached result.
- **The `core-dates-word-check` round (section 10):** its six inputs and Word's `-a` saves (`.word.docx`, `.txt`),
  copied unedited into `tests/fixtures/core-dates/` with `SHA1SUMS` and a README. Beyond docx4j's six shapes, they
  give `cd-02` (the core part cut: `part.not_read`, read as absent) and `cd-04` (no relationship), plus `cd-00`'s
  `\@` lines for 11.4. Their fields under Word's clock are held as kept, not to Word's text.
- **docx4j's broken-part family** stays as copied (`6e6483a0f` is still its latest commit). Row 120's 12 pending
  property-field checks become checked, and `test_the_property_fields_keep_their_cached_results_until_cr_034` moves to
  Word's reading.

### 11.6 The questions as decided

- Q1: yes.
- Q2: reversed. The property decides, not the part.
- Q3: the cached result, for CREATEDATE and SAVEDATE (and DOCPROPERTY CreateTime); PRINTDATE is never computed.
- Q4 to Q8: as recommended.
- Q9: the `\@` half alone.

Phase A is about ¾ day: docx4j's port, two fixture copies and the picture.

## 12. Phase A: implementation notes (2026-11-10)

The user: "follow the WD's table, then start phase A". Built as section 11 has it, after docx4j's `6e6483a0f` (its
CR-067 section 16, D36), with these points. Section 4.5 is superseded where section 11 says so; sections 4.6, 5.1 and
5.2 were followed where it doesn't.

### 12.1 What was built

- **`PropertyAbsentError(FieldValueError)`** (`model/fields/formatting.py`; docx4j's `PropertyAbsentException`),
  carrying Word's result as `result`. `UNKNOWN_PROPERTY` ("Error! Unknown document property name.") is
  `model/fields/resolvers.py`'s, as docx4j's resolver holds it.
- **`DocPropertyResolver`** (`model/fields/resolvers.py`), section 11.1's table as docx4j's `WITHOUT_A_VALUE` and
  `BUILT_IN_NOT_MEASURED`:
  - a name with no value raises `PropertyAbsentError`: "Error! Unknown document property name." for Title, Subject,
    Author, Keywords, Comments and LastSavedBy and for a name that is no property; `""` for Company, Manager,
    HyperlinkBase, LastSavedTime and LastPrinted; `"1"` for RevisionNumber; `"0"` for TotalEditingTime;
  - a plain `FieldValueError`, the cached result, for CreateTime, Word's own values (Template, NameofApplication,
    Pages, Words, Characters, CharactersWithSpaces, Lines, Paragraphs, Security) and Category, Format, HiddenSlides,
    MMClips, Notes and Slides;
  - `Manager` in `_EXTENDED`, read from the model's `manager`;
  - each part read the first time a name needs it (section 4.5's rule): a core name the core part alone, an
    application name the application part alone, `Bytes` none, any other name the custom part. `core`, `extended` and
    `custom` are now lazy properties where they were slots filled at construction.
  - `unreadable_parts`: each part whose read raised its own refusal (`XmlPart.unreadable`, the test
    `PackageTrees._consult` makes), once, in the order met. It is filled by `_contents(part, unreadable)`, the same
    private reader as before, so `tests/openpackaging/test_private_readers.py`'s census of `read_contents` callers is
    unchanged.
- **The evaluators** (`model/fields/evaluators.py`), docx4j's three changes:
  - `_doc_info`: AUTHOR raises a plain `FieldValueError` (Word's user: the cached result), REVNUM passes the
    resolver's `"1"` on, the rest raise `PropertyAbsentError` with `""`;
  - `_core_date`: an absent property is None, the cached result (CREATEDATE's CreateTime raises the plain error and
    keeps it too); PRINTDATE stays out of the text model's `COMPUTED`;
  - `_info` evaluates the field it names through `_evaluate_or_absent` (docx4j's `evaluateOrAbsent`), so `INFO Title`
    over an absent title is empty in the text model;
  - the public `evaluate()` turns `PropertyAbsentError` into None (docx4j's D5).
- **`FieldValues.compute`** (`model/text/field_values.py`) returns `result` with no switch applied (Q4).
  `FieldValues.unreadable_parts` is the resolver's list, empty where no property was asked.
- **`part.not_read`** (section 4.6):
  - `metadata.read` returns the parts it found unreadable (it returned None), and `Extractor.extract` warns
    `part.not_read` for each where `metadata: true`; the maps are filled whatever the options, as before.
  - `Extractor._computed` wraps both of the walk's calls of `compute` (`_update` and `_simple_field`) and warns for
    each part in `unreadable_parts` after it. The extractor's `warn` keeps one per part, so a part read by a field and
    by the metadata raises one warning.
  - One level down the warning names the outer part (`read_nested`'s rule): a chunk whose core part is cut raises
    `part.not_read` with `/word/chunk.docx`.
- **Q9** (section 11.4). `DOCPROPERTY` of CreateTime, LastSavedTime or LastPrinted (any case) with a `\@` picture reads
  the property's instant as `_core_date` does, to the minute in the context's zone, and applies the picture.
  `_instant_shown` is `_core_date`'s body, now shared. Without a picture the value is the property's lexical form, as
  before. It applies on the public route too.

### 12.2 The numbers

- **docx4j's `AbsentPropertyFieldsTest`, ported:** the 20 `AS_WORD` fields equal Word's text saves in all six files,
  120 comparisons. The other 16 per file are the fields section 11.1 keeps cached or reads from the file, and differ
  from Word's text where Word speaks for itself: AUTHOR, CREATEDATE, SAVEDATE, PRINTDATE and DOCPROPERTY CreateTime
  cached where absent; PRINTDATE cached where present; Word's own values the file's where present; the default date
  of a present CREATEDATE or SAVEDATE in en-US (`1/1/2001`) against Word's en-AU (`1/01/2001`); and DOCPROPERTY of a
  present date, which Word writes in its locale (section 11.4).
- **The broken-part family:** row 120's 12 property-field checks, which pended on this phase, pass
  (`tests/openpackaging/test_relationships_cut.py`, `PENDING` 36 to 24, all CR-029's). Rows 115 to 117 (the core, app
  and custom parts cut), 162 checks in three views under the default and the preset, all pass; nothing ran them here
  before. Each raises one `part.not_read` naming its part under `fields: update`, and under `metadata: true`.
- **The core-dates round:** in every file the seven property lines (TITLE, REVNUM, DOCPROPERTY LastSavedTime,
  LastPrinted and RevisionNumber, Company, Custom1) equal Word's text, but `cd-00`'s two DOCPROPERTY dates without a
  picture (the locale); the clock lines are their cached results; `cd-00`'s three `\@` lines equal Word's at UTC+11.
- **The conformance harness** (`phase0/`, `dpp/`) and the goldens: nothing moved.
- **The fast suite:** 10,689 passed and 8 skipped, from 10,634 and 8: the 55 new tests, the four moved ones keeping
  their count.
- **The commits:** `623ddad` (the two fixture folders, the validator's allowance), `3b6a3ff` (the code, the tests,
  `tests/README.md`, `.gitattributes`), and this section with the Status line, the index and the CHANGELOG.

### 12.3 Fixtures

- `tests/fixtures/absent-properties-cr067/`: docx4j's `fields/cr067-absent-properties/` at `6e6483a0f`, the folder's
  only commit, by `git archive` into the scratchpad, 21 files, each file's git blob id checked against `git ls-tree`;
  its README as `docx4j-README.md`, ours naming the commit, `SHA1SUMS`.
- `tests/fixtures/core-dates/`: the round's six inputs (`out/core-dates-word-check/cd-*.docx`, each compared with the
  bridge's copy of its job's input) and Word's first-run saves from the share's `cd-*-a/` folders, `<name>.word.docx` as
  `<name>-word365.docx` and `<name>.txt` as `<name>-word365.txt`, 18 files, unedited, with `SHA1SUMS` and a README
  (Word 16.0.20326.20232, bridge `ed94a27`, the VM in UTC+11 and en-AU, the `.txt` Windows-1252). Nothing under the
  share's `__tmp/` was read.
- `tests/test_validator.py`'s corpus sweep allows `cd-02-core-cut.docx`'s `part.not_well_formed`, as it allows the
  broken-part family's.
- `.gitattributes` marks both folders `-text`, as it marks CR-027's and CR-068's oracles: Word's text saves are CR LF,
  held to `SHA1SUMS`, and a checkout must not convert them.

### 12.4 Tests

- **New:** `tests/text/test_absent_or_unreadable_parts.py`, 55 tests: the two copies; `AbsentPropertyFieldsTest`'s
  five that apply (14 tests), a reading writing nothing in place of its `FieldUpdater` case, and the
  six files under `metadata: true` raising nothing; the resolver's results and `Manager`; no switch on Word's result;
  `INFO`; rows 115 to 117; each cut part's warning in every view, under `metadata` on and off, once with both, none
  for a field reading another part (DOCPROPERTY Company over the cut custom part, the resolver's list empty, then one
  entry after two custom names); the intact twin less each part (entry, relationship and `Override`, as section 1's
  probe) reading as the cut file with nothing said; one level down; the core-dates round's property lines, clock lines,
  `cd-00`'s pictures, `cd-02`'s warning, `cd-04` and `cd-03`; Q9 on the public route; a picture over a date that is
  no date.
- **Moved to Word's reading:**
  - `test_relationships_cut.py`: `test_the_property_fields_keep_their_cached_results_until_cr_034` is
    `test_the_property_fields_read_as_word_reads_them_over_the_lost_parts`, held to Word's three lines and the one
    warning (the relationships part's cut); row 120's 12 pends are checks.
  - `test_docproperty_case.py`: `test_the_probe_updated_gives_words_results_but_for_a_missing_property` is
    `test_the_probe_updated_gives_words_results`: K7, a name that is no property, is Word's error text, where it kept
    its cached result. CR-025's tests needed no change: each absent property they hold
    (`DOCPROPERTY nope`, an absent SAVEDATE, a never-printed PRINTDATE) is on the public route, None as before, or a
    date, cached as before.
  - `test_dtd.py`: `test_the_core_properties_read_as_absent_with_nothing_said` is
    `test_the_core_properties_read_as_absent_with_part_not_read_under_metadata`: `dtd-14-core-bare` under
    `metadata: true` raises `part.not_read` for `/docProps/core.xml`, and nothing under the default.

### 12.5 Departures and choices section 11 didn't make

- **The registry's "formats itself" by the instruction.** Q9 needs DOCPROPERTY to read its own `\@` for three names
  and not otherwise. `register(..., formats_itself=)` takes a test of the instruction as well as a bool, and
  `formats_itself()` takes an instruction as well as a name; for a name it says whether the evaluator always formats
  itself, so `formats_itself("DOCPROPERTY")` stays False. `evaluate()` and `FieldValues.compute` ask it of the
  instruction. docx4j has no counterpart; it has no Q9.
- **Q9's edges.** An empty `\@` (no picture) over a built-in date is left to the switches, Word's "Error! Switch
  argument not specified." as before, not CREATEDATE's short date: section 11.4 names "a `\@` picture". A built-in date
  with a picture whose value is no W3CDTF date keeps the cached result, as CREATEDATE's does (docx4j's `CoreDate`);
  without a picture it is the value as written, as before. A DOCPROPERTY CreateTime with a picture over an absent
  property keeps the cached result (the plain error), and LastSavedTime or LastPrinted reads `""`, the table's; Word
  wasn't measured with a picture over either absent.
- **The custom part isn't read for a built-in name** (section 4.5's rule), where docx4j reads it for every name first.
  The answers are the same, the built-in lookup overriding it; what differs is that a DOCPROPERTY Company over a cut
  custom part raises nothing (section 4.6).
- **A read refused for another reason** (a strict load's skipped content) reads as absent with nothing said, in the
  resolver and the metadata, as `PackageTrees._consult` reads it. Unchanged from before.
- **`INFO` of DOCPROPERTY** passes the absence on, so `INFO DOCPROPERTY NoSuchName` is Word's DOCPROPERTY error text in
  the text model, as docx4j's `evaluateOrAbsent` gives it. Unmeasured. `INFO Author` keeps its cached result, as
  AUTHOR does.
- **Where the metadata's warning comes:** at the start of the reading, with the load's warnings, since the metadata
  is read there; a field's where the field is first met. One part raises one warning either way.
- **`metadata.read`'s return** is the list of unreadable parts, where it returned None. It has no caller outside the
  text model.
- **docx4j's `anUpdaterKeepsTheCachedResult`** has no counterpart: this package has no `FieldUpdater`. The public
  route's None (`theRegistrysAnswerIsNull`, ported) and a reading writing nothing stand for it.
- **A custom property named Manager** is no longer found by `DOCPROPERTY Manager`: the built-in overrides it, as docx4j
  `6e6483a0f` has it. Word reads the extended property; unmeasured with both.

### 12.6 Left

- **DOCPROPERTY of a present built-in date with no picture** is its lexical form (`2001-02-03T04:05:06Z`) where Word
  writes its locale's date and time to the minute (`3/02/2001 3:05 PM`): docx4j's open item, "the locale of a date
  DOCPROPERTY".
- **Word's own values where the file holds one** (Template, the counts, Security) read the file's, where Word shows
  its own: docx4j's "left" item too.
- **PRINTDATE over a present `cp:lastPrinted`** keeps its cached result in the text model, as REQ-506 has it, where
  Word reads it to the minute (section 10's finding).
- **Phase B** (numbering) and **Phase C** (the records, CLAUDE.md's sentence) are not this phase's. docx4j is to be
  told of Q9's picture (section 11.4), which is the coordinator's. *Both done 2026-11-10: section 13.*

## 13. Phase B: implementation notes (2026-11-10)

The user: "do CR-034 phase B then phase C". Built as sections 4.1 to 4.4 have it, with Q5 to Q8 as recommended. The
behaviour follows core-ts `f769515`'s `PackageTrees.numberingFor` (its CR-012 section 28.6). Nothing in the WD had
changed on this since 0.76. The points below are where this differs or chooses.

### 13.1 What was built

- **`model/listnumbering/default_definition.py`**: new and hand written. It is listed in `codegen/clean.py`'s `KEEP`,
  as other files inside `model` are, though `model` is kept whole.
  - **`default_numbering(style_num_ids)`** is section 4.1's `w:numbering` lxml tree:
    - one `w:abstractNum` 0, `multiLevelType` multilevel;
    - nine levels, each `w:start` 1, `w:numFmt` decimal, `w:lvlText` `%{n+1}.` and `w:lvlJc` left;
    - each level's `w:pPr` holding a `num` tab and `w:ind` left 720·(n+1), hanging 720;
    - a plain `w:num` for each `w:numId` given, once each;
    - no `w:pStyle`.
  - **`restarting_num(num_id)`** is the other kind of `w:num`, with a `w:startOverride` of 1 at every level.
  - **`NUMBERING_PART_NAME`** is `/word/numbering.xml`.
  - **`DefaultNumberingEmulator(Emulator)`**:
    - Its `_ensure` reads the tree through `read_definitions`. It makes a plain instance for each `w:numId` that a
      paragraph style's own `w:numPr` names in the emulator's style map.
    - `read_styles` is honoured. With False there is no style map, so every `w:numId` restarts.
    - Its instances are a mapping that makes a restarting instance for any other `w:numId` the first time it is asked
      for.
    - Its `part` is the tree, never None, so `number_of` counts.
    - Its `resolver` is a `DefaultNumberingResolver` over the package. It is None where the styles aren't read, or
      the package has no styles part.
    - No counting code changed: section 3.1's probe held.
  - **`DefaultNumberingResolver(PropertyResolver)`**: its `numbering_indents` is the default emulator, so the merge
    gives a numbered level Word's indent. This is section 4.4's `_DefaultNumberingResolver`. It is public here because
    the emulator makes it and the text model tests for it.
- **`PackageTrees.default_numbering`** (`model/text/trees.py`): the emulator, over the package, made the first time
  it's needed and then kept. It reads the styles unless the styles part was found unreadable.
- **`trees.resolve_paragraph(resolver, source, absent, default)`** replaces CR-031's `without_numbering` and
  `_WithoutNumbering`, which are gone. With `refused_numbering`, it is CR-031's test: the numbering part's own
  `unreadable`, and nothing else. It returns a paragraph's or a style's effective properties and the resolver to read
  on with. It resolves over the given resolver first. It resolves again over the default definition's resolver in two
  cases, and the reading then goes on over that resolver:
  - where the first resolution meets the numbering part's refusal;
  - where the part is absent and the merge met a `w:numPr`.
- **`Extractor._properties`** resolves a paragraph through `resolve_paragraph`. It does so only where it must: after
  an exception, or where the effective `w:numPr` is set and the part is absent. `_without_numbering` is gone.
- **`Extractor._numbering_emulator`** returns the default definition:
  - where the part is absent, after `part.absent`;
  - where `consult` finds the part unreadable, after `part.not_read`.

  It is asked where it was asked before: at a paragraph whose effective `w:numPr` names a `w:numId` other than 0,
  before the owner test. Content with no main part gets neither the default nor a warning. The extractor keeps the
  emulator it returned. `_counting_emulator` counts with it where the part is absent or known unreadable. Before the
  first paragraph naming a list it is None, since no paragraph before that one needs counting.
- **`TextWarning.PART_ABSENT = "part.absent"`** (`model/text/result.py`), described with the other kinds:
  - raised once, with no address;
  - its selector `/word/numbering.xml`;
  - one level down, the outer part's name, by `read_nested`'s rule, as for `part.not_read`.
- **Markdown** (`model/text/markdown.py`): the quote style's own indent goes through `resolve_paragraph` too, with the
  package's `absent`. A quote's depth is its indent beyond its style's, so both are read over the same definition.
- **The content API is unchanged** (Q7):
  - Its list readers refuse an unreadable numbering part, and read an absent one as no list.
  - The package's resolver and emulator are never the default definition's.

### 13.2 The numbers

- **Word's text saves:** the four list files read as Word's `-word365-utf8.txt` saves in their list lines:
  - `1. 2. 1. 2.` and `1. 1. 2. 3. 4.`, Word's space after a label against the level's tab;
  - in the three views, under `list_labels: true` and under the preset, 24 readings;
  - one warning each, with labels on or off: `part.not_read` on the two cut files, `part.absent` on the two absent ones.

  `numbering-unneeded` raises nothing, and its numbering part is never read.
- **docx4j's harness rows 103, 104 and 107 to 109** (the five list files): 44 rows and 264 checks, under the default
  and each row's option in the three views, and all pass. Nothing ran them here before, since the old reading gave no
  label. Findings rows 103 and 108 (`part.not_read` once) hold in every view.
- **CR-033 section 14's round:** the intact twin's document relationships cut as `rr-s02` to `rr-s05`, built in the
  test as `test_relationships_cut.py` builds its cuts, and read under `repair="word"`.
  - **Styles and numbering both lost:** the headings are unlabelled, and the direct items are `1.` and `2.`.
  - **Styles kept:** the headings are `1.` and `2.` too.

  Each cut gives Word's labels. Each raises the relationships part's `part.not_read`, then `part.absent`: the
  numbering part no relationship names is absent here.
- **`TextNumbering`:** format `decimal`, level text `%1.`, start 1, abstract `0` and the counted value.
  `indent_left` and `indent_hanging` are 720 and 720 at level 0, and 1440 and 720 at level 1. Markdown writes the
  direct items as an ordered list, where it wrote bullets.
- **The part-not-read pins** (section 5.3): docx4j's CR-046 has no section 11 yet, so its files stay byte for byte and
  `test_the_copy_is_docx4js` is unchanged. `test_part_not_read.py` lists the moves as CR-034's:
  - `CR034_LABELS`, 24 lines: the four list lines of the numbering and numbering-absent files in three views, each
    docx4j's unlabelled line with `1.` or `2.` and a tab before it;
  - `CR034_WARNINGS`, numbering-absent's three warning rows, `part.absent /word/numbering.xml` where docx4j's are
    empty.
- **The conformance harness and the goldens:** nothing moved, as section 3.3's scan predicted. `phase0/` stands at
  1,294 pass, 0 fail and 478 pending, and `dpp/` at 9, 0 and 183.
- **Cost:** none measured, at best of fifteen, against `HEAD` before this phase.
  - Readings of five samples are within noise, with and without labels: `Symbols.docx` 45.1 against 45.4 ms,
    `tables.docx` 4.69 against 4.70, and `toc.docx`, `invoice2013.docx` and `sample-docx.docx` alike. The first four
    have no numbering part.
  - A first build made the default definition's resolver the reading's wherever the part was absent. It cost
    `toc.docx` 4.84 against 4.27 ms, because the fresh resolver's style caches start cold on every reading. Section
    13.4's swap replaced it.
- **The fast suite:** 10,750 passed and 8 skipped, from 10,689 and 8: the 61 new tests, the moved ones keeping their
  count. The text model's slow tests (`test_agreement.py`, `test_private_readers.py`, `test_performance.py`,
  `test_threads_and_import.py`) pass, 2,072.
- **The commits:** `56a56ac` (the code, the tests and our two fixture READMEs), and this section with the Status line,
  the index, the CHANGELOG, `CLAUDE.md` and `tests/README.md`.

### 13.3 Tests

- **New in `tests/text/test_absent_or_unreadable_parts.py`:** 60 tests in Phase B's section.
  - **Word's saves:** the four list files against Word's text saves (24); their warning with labels off (4);
    `part.absent`'s kind and form.
  - **The model:** `TextNumbering` and the indents (4); Markdown's ordered lists, with labels and without;
    `numbering-unneeded` (2).
  - **Parts lost:** styles and numbering both lost (2); the relationships cuts (4); one level down, the chunk's name (2).
  - **docx4j's tables:** rows 103, 104 and 107 to 109; findings rows 103 and 108 (3).
  - **Q7:** the content API unchanged; a reading writing nothing.
  - **The definition:** checked level by level against Word's repaired `numbering.xml`
    (`broken-part-numbering-word365.docx`), except level 0's `w:pStyle`; an instance made for a `w:numId` the first
    time it's asked for, on the one abstract definition.
  - **Cases built in the test:** the WD's three unmeasured cases (below); each paragraph at its own level; a second
    style at one level; a list named nowhere raising nothing; a `w:numId` 0 reading the same before and after the first
    list (section 13.4).
- **The WD's unmeasured cases are pinned as the model predicts them** (section 5.2). Each is built in the test with a
  styles part whose Heading1 names `w:numId` 2.
  - **A plain instance after the restarting one has counted** goes on with the count: item, item, heading reads
    `1. 2. 3.`.
  - **Two direct `w:numId`s** each restart at their first paragraph, and the shared count goes on from the last:
    heading, a, a, b, b, heading reads `1. 1. 2. 1. 2. 3.`.
  - **With no style-numbered paragraph** the direct items count `1. 2. 3.`, with a styles part or without one.
- **New in `tests/content/test_list_readers_refused.py`:** two tests in place of one:
  - `test_resolve_paragraph_answers_only_the_numbering_part_s_own_refusal`, which replaces
    `test_without_numbering_answers_only_the_numbering_part_s_own_refusal`: the level's indent is 720 and 720, and the
    content API still refuses;
  - `test_resolve_paragraph_over_an_absent_part_swaps_only_where_the_merge_met_a_num_pr`.
- **Moved,** each for the reason section 5.4 gives or its own:
  - `test_part_not_read.py`:
    - `test_each_fixture_reads_as_docx4j_expects`: the six numbering readings, by `CR034_LABELS` and `CR034_WARNINGS`.
    - `test_a_part_that_cannot_be_read_reads_as_a_part_that_is_absent`, for numbering: the equality kept, the absent
      file's warning now `part.absent`, as section 5.4 predicted.
    - `test_each_cut_part_reads_as_the_part_removed[numbering]`: the same; the heading and the direct item each read
      `1.`, where every label was gone.
    - `test_one_warning_a_part_however_often_the_reading_needs_it`: its Markdown holds the twenty direct items `1.` to
      `20.`, where it held no label.
  - `tests/content/test_list_readers_refused.py`:
    `test_the_text_model_reads_a_numbered_quote_style_as_without_the_numbering` is renamed
    `..._as_with_the_part_absent`, and its equality is unchanged. The dry run's test passes as it was.
- **Our fixture READMEs:** `tests/fixtures/part-not-read/README.md` says what moved, and
  `tests/fixtures/broken-part/README.md` says which tests read which rows.

### 13.4 Departures, and choices section 4 didn't make

- **The swap to the default definition's resolver.** Section 4.4 gives the absent part's reading the default
  definition's resolver. Here the reading keeps the package's resolver until a paragraph's merge meets a `w:numPr`, any
  `w:numId` included, and then swaps for the rest of the reading.
  - **Why it gives the same results:** a merge reaches the numbering only through a layer's `w:numPr`, so every
    paragraph reads as it would were the default definition the document's from the start. In particular, CR-036's
    rule applies before the first list paragraph as after it: a `w:numId` 0 clears the inherited left, hanging and
    first-line indents where the inherited `w:numPr` names a list that exists, and on the default definition it does.
    A test pins this.
  - **Why not from the start:** a document with no numbering part keeps the package's cached resolver, so it costs
    nothing (section 13.2).
  - **The unreadable part** swaps where CR-031 swapped: at the first merge that touches a `w:numPr`, which meets the
    refusal.
- **An instance is made on any lookup** of a `w:numId` (`get`, `in` or indexing), not only at a paragraph.
  - The merge's numbering-off rule asks `in` for an inherited `w:numId`.
  - On the default definition, every `w:numId` other than 0 names a list.
  - A key that is 0, or not in the emulator's decimal form, names none, as in a real part's map.
- **A restarting instance is read by `ListNumberingDefinition`,** over the emulator's own abstract definitions. That
  is the constructor `read_definitions` uses for a `w:num`; section 4.1 has it read by `read_definitions` of a
  one-`w:num` tree.
  - **Why:** a second reading would make a second abstract definition, and REQ-510's owner rule compares abstract
    definitions by identity.
  - The new `w:num` is appended to the tree, so `part` shows every instance made.
- **"The styles name"** is read as a paragraph style's own `w:numPr`, as core-ts reads it.
  - A numbering style's `w:numPr` names no plain instance, since the default definition has no `w:numStyleLink`.
  - A style based on a numbered one inherits its `w:numId`, which is plain already.
- **Markdown's absent case too.** Section 4.4 names only the refusal for Markdown's style indents. Without the absent
  case, a numbered quote style's depth would count the level's indent in the block and not in the style.
- **core-ts builds every instance at the first numbered paragraph,** walking every story for a `w:numPr`. This package
  builds each when it is asked for. The counting is the same, since the counters are per abstract definition and
  level.
- **`without_numbering` is gone** from `trees.__all__`. It had no caller outside the text model and its tests, and no
  CHANGELOG line.
- **The owner rule over one abstract definition** (unmeasured, and pinned):
  - Two paragraph styles naming different `w:numId`s at one level both name the default definition's level.
  - The level belongs to the first of them in styles.xml order (REQ-510), so a paragraph in the second has no label
    and isn't counted.
  - That paragraph still raises `part.absent`, having needed the definitions.
  - Word's repaired save names Heading1 at level 0, so it would read the same where Heading1 comes first.

### 13.5 Left

- **docx4j's CR-046 section 11 addendum** will regenerate `part-not-read/`'s expected texts and warning rows.
  - The re-copy then removes `CR034_LABELS` and `CR034_WARNINGS`.
  - It also brings `7af22e9dd`'s ISTANBUL lines, which are CR-029's.
- **A Word round** is needed for the unmeasured cases above, and for a second style at one level.
- **`expected-findings.tsv`** has no `part.absent` row for rows 104 and 109, since docx4j doesn't raise it. The test
  checks this package's one warning beside the table.
