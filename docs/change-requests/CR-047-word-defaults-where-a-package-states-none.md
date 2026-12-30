# CR-047: Word's defaults where a package states none (no styles part, or no `w:rPrDefault` / `w:pPrDefault`), the port of docx4j CR-085

**Status:** **Complete 2026-12-29**, Phases A, B and C, Word-checked. Proposed 2026-12-13, on the user's "yes" to writing
it, after docx4j CR-085's phase 2 hand-off (relayed by the portfolio). Section 9 holds the user's questions, each with a recommendation. Amended the same
day for docx4j CR-085's phase 1b, three style rules (section 5.5, Q2 and Q7). **Decided 2026-12-22** (the user:
"CR-046, CR-047: as recommended"; section 9): the rule as docx4j built it (Q1); the 10 twips and the built-in Normal
Table as phase 1b has them (Q2); the python-docx facade as python-docx reads (Q3); `ensure_style` adding no styles
part, a departure recorded in CR-002 section 12.3 (Q4, superseded by Q8); Word's 12 pt a stated size for CR-008 (Q5); Phase B's Word
check (Q6); phase 1b's default paragraph style and `w:pStyle` rule, the save keeping the `w:pStyle` (Q7).
**Phase A done 2026-12-23** (`71331fd`, `b4ac5b4` and the records' commit; section 11), on the user's "build: - CR-046,
xsi:nil read as Word reads it; - CR-047, Word's defaults where a package states none; - the equation fix docx4j already
made (5f1bf4945)": `DocumentDefaults`, the resolver's defaults, the fonts in use, the 10-twip cell margins and phase 1b's
three rules, with docx4j's 59 probes as fixtures. Against `DocumentDefaultsTest`'s and `StyleFallbacksTest`'s numbers,
36 of 36 probes agree on face, size and spacing (10 before), 36 of 36 on the cell margins (2 before) and 30 of 30 of
phase 1b's checks (9 before). **Phase B done 2026-12-23, Word-checked** (round `cr047-b`, section 12), on the user's
"push and do the Word checks": all 32 jobs silent, every `w:sz` written kept and none added, and each edited word drawn
in the face and at the size this package reads. One finding, **Q8** (section 13, the user's): in a package with no
styles part, Word reads a style `ensure_style` names but can't define as Normal, and its save drops it. **Q8 decided
2026-12-23: (b)** (section 13), once the portfolio's language policy was settled (its L4): `ensure_style` adds a
styles part holding only the styles it adds. **Phase C built 2026-12-29** (section 14), on the user's "yes, build Phase
C and prepare the Word check". Its Word check, round `cr047-c`, passed 2026-12-29 (section 14.5): **complete**.
**Brought to docx4j 17.3.9 on 2026-12-29** (section 15), once docx4j-core-ts regenerated the goldens: a style id given
directly, and the theme fonts of East Asian and right-to-left text.

**Depends on:** docx4j CR-085 phase 1, done 2026-12-13 at `605cf60dd` on `VERSION_17_3_9`, local and unpushed (commits
`ab4ea1dfa` the rule, `bcd226ab7` the cell margins, `9a4eba48d` activating a style, `77d96dad5` a paragraph with no
style; `c8bd76ba8` adds §1's note on East Asian and complex-script runs). docx4j is the reference; its oracle is Word
365 for Windows (16.0.20326.20440) and for Mac (16.115.3), rounds `word-defaults`, `word-defaults-modes` and
`word-defaults-2`, read 2026-11-15 and 2026-12-13. Registry: `docx4j/CR-085.1`. And docx4j CR-085 phase 1b, the
three style rules, done 2026-12-13 at `34b1c918b` (unpushed), measured in rounds `normal-default` and
`style-fallbacks` on both Words. Registry: `docx4j/CR-085.1b`.

## 1. Why

A package can leave Word's document defaults unstated in three ways: no styles part; a styles part with no
`w:docDefaults`; or a `w:docDefaults` with no `w:rPrDefault` or no `w:pPrDefault`. Word then sets the text in its own
new-document defaults: the theme's minor font at 12 pt, 8 pt after, line 278 auto (1.16). This package reads every
such form as if the element were present and empty: Times New Roman 10 pt, nothing after, single. So for these
documents every effective read is wrong: `Font.name` and `Font.size`, the resolver's `w:rPr` and `w:pPr`, the fonts in
use. Two content-API writes that compare effective formatting then write the wrong thing (section 4.3).

docx4j's load survey (CR-085 §4: 3,242,806 Common Crawl documents) puts about 75,600 (2.3%) under the rule:
- 6,588 with no styles part;
- 15,448 whose styles part has no `w:docDefaults`;
- 736 with an empty `w:styles`;
- 52,680 with `w:pPrDefault` absent and `w:rPrDefault` present (PHPWord 39,028);
- 152 with `w:rPrDefault` absent and `w:pPrDefault` present.

Here, 379 of the 1,300 `.docx` files under `tests/` and `samples/` with a main part are such forms: 302 with no styles
part, 74 whose styles part has no `w:docDefaults`, and 3 with `w:pPrDefault` absent (the `cr043/comments` revisions
fixtures). That count comes from a scan of each fixture's `word/styles.xml`, run in a scratch directory.

Three style rules of Word's go with these (docx4j's phase 1b, section 5.5), and this package reads each unlike Word
today: a paragraph style named Normal that isn't marked as the default is still the default; a table style named
"Normal Table" is Word's built-in unless it's custom, and a table with no style in a package without that built-in
has 10-twip margins; a `w:pStyle` naming a character, table or missing style reads as the default paragraph style. Of
`StyleFallbacksTest`'s 30 checks on docx4j's 23 probes, 9 agree today.

## 2. What Word does (docx4j CR-085 §1, measured)

- **The rule is per element.**
  - An absent `w:rPrDefault` takes Word's run defaults:
    - `w:rFonts` `asciiTheme` and `hAnsiTheme` `minorHAnsi`, `eastAsiaTheme` `minorEastAsia`, `cstheme` `minorBidi`;
    - `w:kern` 2;
    - `w:sz` and `w:szCs` 24;
    - no `w:lang`. Word applies the installation's `w:lang`, and docx4j's D4 (a) leaves it unstated.
  - An absent `w:pPrDefault` takes `w:spacing` after 160, line 278, `lineRule` auto.
  - Each holds under the other element present (wdd22: Times New Roman 10 with Word's spacing; wdd23: Aptos 12 with
    none).
- **Absent forms.** No styles part, an empty `w:styles`, no `w:docDefaults` and an empty `<w:docDefaults/>` leave both
  elements absent (wdd01 to wdd12, wdd14, wdd17 to wdd21, wdd32, wdd33).
- **Present means the element is there, whatever it holds.** `<w:rPrDefault/>`, `<w:pPrDefault/>`, an empty `w:rPr` or
  `w:pPr`, and an `w:rPrDefault` holding only `w:lang` all keep the standard's defaults: Times New Roman 10 pt, single,
  nothing after (wdd13, wdd24 to wdd27).
  - Word itself writes `<w:pPrDefault/>`, in 1,125,791 of the survey's documents.
- **The face comes from the theme, never the compatibility mode.**
  - With no theme part it is the 2023 Office theme's Aptos, at modes 11, 12, 14 and 15 (wdd03, wdd17 to wdd21, both
    Words).
  - The 2013 theme gives Calibri (wdd02, wdd08, wdd20).
- **A Normal style applies over Word's defaults as over stated ones.** wdd28 (Normal states 14 pt) is Aptos 14 with
  Word's spacing; wdd29 (Normal states spacing) is Aptos 12, single.
- **Theme references with no theme part are Aptos** (wdd30, wdd31).
- **Headers and footers take the same defaults as the body** (wdd32 to wdd34).
- **Table cell margins.**
  - Where the styles part has no table style, under every form, Word's save writes `w:tblCellMar` left 10 and right
    10. The text is 0.74 pt inside the 0.5 pt border (wdd01 to wdd34; and CR-089's rounds `cr043-d1`, `cr089-w1` and
    `cr089-w2`, whose inputs are this repository's `tests/fixtures/cell-margins/cr089-w2/`).
  - A default table style named Normal Table gives 108, whether it states nothing (wdd35) or 108 (wdd36).
- **Unmeasured:**
  - whether the values come from the installation's Normal template (docx4j D5 (a): not measured);
  - East Asian and complex-script runs with no theme part (§1 at `c8bd76ba8`);
  - a package that has table styles but none named Normal Table (section 3, D7).

Word's numbers per probe are the constants of docx4j's `DocumentDefaultsTest` (`docx4j-core-tests`,
`org.docx4j.model.styles`): face, `w:sz`, after and line for the 36 forms, and the cell margins.

## 3. What docx4j does (CR-085 §3 and §5, at `605cf60dd`)

- **One rule, one place:** `org.docx4j.model.styles.DocumentDefaults`.
  - Constructors: `of(DocDefaults)`, `of(Styles)`, `of(StyleDefinitionsPart)`, each taking null for none.
  - Readers: `getRPr()` and `getPPr()` give copies of what is stated, or `wordRunDefaults()` and
    `wordParagraphDefaults()` where the element is absent. `statesRunDefaults()` and `statesParagraphDefaults()` say
    which. A childless element is an empty `w:rPr` or `w:pPr`.
  - Constants: `WORD_SZ` 24, `WORD_KERN` 2, `WORD_SPACING_AFTER` 160, `WORD_SPACING_LINE` 278.
  - Nothing is made explicit there.
- **`PropertyResolver.init`** takes `documentDefaultRPr` and `documentDefaultPPr` from it. The 10 pt of a present
  `w:rPr` with no size is still made explicit there. Word's 12 pt counts as a stated size for the table-style size
  exception (`docDefaultsStateSize`; not measured).
- **The other readers:**
  - `StyleTree` takes the defaults as copies, and `StyleDefinitionsPart`'s three default strings are deprecated;
  - `MainDocumentPart.fontsInUse()` counts the effective defaults' fonts, so Aptos is offered to the mapper;
  - `RunFontSelector.getDefaultFont` already read the resolver's defaults, and needed no change;
  - the comment balloons' font.
- **Table cell margins (`bcd226ab7`).** `getEffectiveTableStyle` puts `withoutTableStyles()` (10 left and right; top,
  bottom and `w:tblInd` 0) under a table where Normal Table underlies it and the package has no table style at all.
  - "No table style at all" (`packageHasNoTableStyle()`) means no styles part, or no style of `w:type="table"`. It
    rescans the styles list when its count changes, so a table style added later is seen (`aTableStyleAddedLaterIsSeen`).
  - Every other case is as before: 108 under a style named Normal Table, and 108 in a package with table styles but no
    default one (not measured).
- **D3 (c): a render adds no styles part** (Jason: "follow REQ-204 strictly now").
  - `getPropertyResolver()` gives the resolver over the default styles held apart where the package has none.
  - Activating a style is an edit, and adds docx4j's default styles part (`9a4eba48d`). That part states Word 2010's
    defaults, so Word draws the whole document in them after such an edit.
- **Out of scope in docx4j:**
  - `createPackage`'s defaults (Word 2010's, stated explicitly);
  - the language of fields where the defaults state none.
- **Decisions** (Jason, 2026-12-13, "CR-085 remaining decisions as recommended"):
  - D1 (a): Word 365's defaults;
  - D2: per element, settled by phase 0;
  - D3 (c): add nothing on render;
  - D4 (a): the language stays unstated;
  - D5 (a): the Normal template is not measured.

## 4. What this package does today (verified by hand, 2026-12-13, main `261a646`)

### 4.1 The code

- **`model/property_resolver.py:225-237`, `PropertyResolver._init`.** An absent `w:docDefaults`, `w:pPrDefault` or
  `w:rPrDefault` gives an empty `PPr()` or `RPr()`, the same as present but empty. `w:sz` 20 is then made explicit.
  This is docx4j's `init` before 17.3.9.
- **`model/fonts/run_font_selector.py:282-314`, `default_font_of` and `default_font`.** These read the resolver's
  default `w:rFonts`: Times New Roman where the defaults name no font.
  - `theme_font` (:233-255) already answers a themeless package's Latin slots from the package's default theme (2023,
    Aptos, by `pkg.default_theme`).
  - It answers nothing for `minorEastAsia` and `minorBidi`, as docx4j's default theme does.
- **`model/fonts/fonts_in_use.py:208-237`.** It reads `w:rPrDefault` straight from the styles tree, and nothing where
  there is no styles part, so the default font it adds is Times New Roman.
- **`model/property_resolver.py:740-800`, `get_effective_table_style`.** Word's built-in Normal Table, 108 left and
  right, underlies any table that names no style or reaches the default table style, whether or not the package has a
  table style. (It decides "reaches" by the default style's id, where docx4j 17.3.1 decides by the name Normal Table:
  that is CR-008's, proposed, and doesn't touch this CR, as section 5.3 shows.)
- **Never adding a styles part.** This package already does what docx4j's D3 (c) asks, and more.
  - `WordprocessingMLPackage.get_property_resolver` (`openpackaging/packages/wordprocessingml_package.py:124-144`) reads
    the styles part with `read_contents()` and never adds one (`PropertyResolver._read_source`, :180-195).
  - `ensure_style` (`model/content/styles.py:568-572`) writes a style id as it stands in a package with no styles part,
    so no edit adds one either. docx4j's `activateStyle` does add its Word 2010 part.
  - The python-docx facade (`docx/styles.py`) adds none.
  - The comment at `model/text/markdown.py:320` ("asking a package with no styles part for a resolver would add one to
    it") is stale.
- **`create_package`** (`wordprocessingml_package.py:380-382`) states Word 2010's defaults explicitly
  (`resources/openpackaging/styles.xml`: `minorHAnsi`, `w:sz` 22, after 200, line 276), as docx4j's `createPackage`
  does. It is out of scope, as in docx4j.
- **The defaults' language.** `customxml/bindings.py:388-405` `document_language` reads the XML, unchanged by D4 (a).

### 4.2 The 36 probes

Each probe went through the resolver in docx4j's test's own shape: `get_effective_rpr(None, None)`,
`get_effective_ppr(None)`, `default_font_of(get_document_default_rpr().r_fonts)`, and the first table's
`get_effective_table_style`. Each was compared with `DocumentDefaultsTest`'s constants.

| Probes | Word | This package today |
|---|---|---|
| wdd01-12, 14, 17-21, 32, 33 (both absent) | the minor font (Aptos; Calibri for wdd02, 08, 20), 24, 160/278 | Times New Roman, 20, none |
| wdd22 (`pPrDefault` absent), wdd27 (lang only, `pPrDefault` absent) | Times New Roman, 20, **160/278** | Times New Roman, 20, none |
| wdd23 (`rPrDefault` absent) | **Aptos, 24**, none | Times New Roman, 20, none |
| wdd28 (Normal 14 pt) | **Aptos**, 28, **160/278** | Times New Roman, 28, none |
| wdd29 (Normal spacing) | **Aptos, 24**, 0/240 | Times New Roman, 20, 0/240 |
| wdd31 (theme refs, no size, no theme) | Aptos, 20, **160/278** | Aptos, 20, none |
| wdd13, 15, 16, 24-26, 30, 34-36 | as stated | the same as Word |

- **Face, size and spacing together:** 10 of 36 agree with Word, and 26 don't.
- **Cell margins:** 2 of 36 agree (wdd35, wdd36: 108). The other 34 read 108 where Word gives 10.
- **The package:** no read or save added a part to any probe.

The same comparison with the rule applied in a scratch module (`_init` given Word's elements where one is absent;
not the implementation) gave face, size and spacing 36 of 36. Under it, `tests/content/test_properties.py` (28 tests)
passes unchanged.

### 4.3 Two writes that follow the effective read

- **`model/content/span_edits.py:1113`, `format_span`.** A `font` write over a range across paragraphs goes only where
  a run doesn't already read the value (`_reads`, :1083, effective; core-ts's check 54 case 23).
  - On wdd07 today, `font.size = 10` over paragraphs 1 and 2 **writes nothing**: the runs read 10 here, but Word shows
    them at 12. `font.size = 12` writes `w:sz` 24.
  - On wdd15 (Word's defaults stated) it is the reverse, which is what Word's own setter does.
  - Under the scratch rule, wdd07 behaves as wdd15.
  - Writes over a single paragraph's range, and `Font.size` on a paragraph, write whatever is asked and don't move.
- **`span_edits.py:896`, `look_of`.** Text carried into a paragraph of another style keeps the look the first replaced
  character had, as its effective properties.
  - Today that look's size is the resolver's 20 (10 pt), and it names no font, where Word showed 12 pt Aptos.
  - Under the rule it carries `w:sz` 24, the theme `w:rFonts` and `w:kern` 2, which is what Word drew.

So the defaults change what an edit writes, in these two places. Nothing else this package saves reads them: the
save, the normaliser and the gate never ask the resolver.

### 4.4 Readers that don't move

- **The text model** (`model/text/extractor.py:1513-1525`, `:2483-2500`) reads `w:vanish`, bold, italic and strike
  from the effective `w:rPr`, and a monospace face from an explicit `w:ascii`. The defaults state none of these.
- **The numbering emulator** (`listnumbering/emulator.py:416`) and the text model's trees (`text/trees.py:179`) read
  `w:numPr` and `w:ind`. Word's paragraph defaults add only `w:spacing`.
- **The content API's paragraph spacing readers** (`Paragraph.space_after`, `line_spacing`, `paragraph.py:796-840`)
  read the paragraph's own `w:spacing`.
- **The python-docx facade** reads direct values only, as python-docx does.
- **`describe()`** reads no run or paragraph properties.

## 5. The change

### 5.1 The rule (D1)

A new hand-written module, `docx4j_py/model/document_defaults.py`, holds docx4j's `DocumentDefaults` under snake_case
names. `model` is in `codegen/clean.py`'s `KEEP` already, and the file gets its own line there by the convention.
- `DocumentDefaults.of(doc_defaults)` and `of_styles(styles)` take None for none. `of_package(package)` reads the
  styles part with `read_contents()`, so nothing is unmarshalled.
- `r_pr()` and `p_pr()` give private copies: the stated element, an empty `RPr()` or `PPr()` for a childless one, and
  Word's elements for an absent one.
- `states_run_defaults` and `states_paragraph_defaults` say which.
- `word_run_defaults()` gives the rule's run elements: `w:rFonts` with the four theme references, `w:kern` 2,
  `w:sz` and `w:szCs` 24, no `w:lang`. `word_paragraph_defaults()` gives `w:spacing` after 160, line 278,
  `lineRule` auto.
- The constants are `WORD_SZ`, `WORD_KERN`, `WORD_SPACING_AFTER` and `WORD_SPACING_LINE`.
- Nothing is made explicit in the module.

### 5.2 The readers (D2)

- **`PropertyResolver._init`** takes its two defaults from `DocumentDefaults.of_styles(self._styles)`. The `w:sz` 20
  stays, applied only where a stated `w:rPr` has no size, as docx4j's does.
  - `get_document_default_rpr`'s and `get_document_default_ppr`'s docstrings say so.
  - `states_size` (docx4j's `docDefaultsStateSize`) is recorded for CR-008's size exception, which this package hasn't
    built (section 9, Q5).
- **`fonts_in_use`** adds the resolver's effective default `w:rFonts`, as docx4j's `fontsInUse` does, in place of
  reading `w:rPrDefault` from the tree. This holds with no styles part too. `default_font_of` is then given those
  `w:rFonts`.
- **`RunFontSelector`** doesn't change: it reads the resolver's defaults, and the themeless answer is already Aptos.
- **The stale comment** at `model/text/markdown.py:320` is corrected. `_resolver_of`'s guard can stay: the Markdown
  writer asks the resolver only for a block quote's style indent.

### 5.3 Table cell margins (D3)

*Amended by section 5.5 (B):* the condition below, "no table style at all", is phase 1's. Phase 1b's measurement
(wps04) replaced it with "the table resolves to no style and the package has no built-in Normal Table", and decides the
built-in by name. Section 5.5 is the design to build; this section stands for the 10-twip style itself.

`get_effective_table_style` puts a new `_without_table_styles()` under a table where the built-in underlies it today
and the package has no table style at all. That style has `w:tblCellMar` top 0, left 10, bottom 0 and right 10, and
`w:tblInd` 0.
- "No table style at all" (`_package_has_no_table_style`) means no styles part, or no style of `w:type="table"` at the
  last scan. The resolver's `_scanned_style_count` already notices a style added later, so a table style that
  `ensure_style` adds (`TableGrid`, from `insert_markdown`) is seen.
- The new constant is `WORD_CELL_MARGIN_WITHOUT_TABLE_STYLES_TWIPS = 10`, beside `WORD_DEFAULT_CELL_MARGIN_TWIPS`.
- In a package with no table style, our id-based "reaches the default" and docx4j's by-name "Normal Table underlies"
  agree for every table: there is no default table style, so a table naming none, or naming a missing style, takes it.
  CR-008 can change the condition later without changing this rule.

### 5.4 What isn't changed

- `create_package`'s explicit Word 2010 defaults, as docx4j §3 says.
- The language (D4 (a)).
- The python-docx facade's direct reads.
- `ensure_style` with no styles part: it adds no part today, which is REQ-204's reading and keeps Word's look. docx4j
  adds its Word 2010 part on `activateStyle`. This package doesn't follow docx4j there, and section 9 Q4 records it as
  a departure.
- The East Asian and complex-script slots with no theme part, which are unmeasured.

### 5.5 The three style rules (D5; docx4j CR-085 phase 1b, `34b1c918b`)

docx4j-76 measured three more of Word's style rules on 2026-12-13 and built them as CR-085's phase 1b (CR-085 section
1, "Three style rules", and section 5, "Phase 1b"). The rounds are `normal-default` (wnd01 to wnd10) and
`style-fallbacks` (wcs01 to wcs08, wps01 to wps05). Word for Windows and Word for Mac agree within 0.03 pt. Word's
numbers are `StyleFallbacksTest`'s constants (docx4j-core-tests).

**Today**, measured 2026-12-13 at `f2820ba` over the 23 probes, through `get_default_paragraph_style_id`, the content
API's `Font.name` and `Font.size` of the body's second paragraph, and `get_effective_table_style`'s left cell margin:
9 of 30 checks agree.

| Probe | What it holds | Word | This package |
|---|---|---|---|
| wnd01, 03, 07, 09, 10 | a paragraph style named Normal, not marked `w:default="1"` (09: `w:default="0"`; 03: no `w:docDefaults`; 07: another style first; 10: mode 12) | Normal is the default: Arial 14 | no default paragraph style: Times New Roman 10 |
| wnd05 | named Normal, id `BodyCopy`, unmarked | `BodyCopy` is the default: Arial 14 | none: Times New Roman 10 |
| wnd02, 04 | Normal unmarked but custom; id Normal named "Body Copy" | none: Times New Roman 10 | the same (agrees) |
| wnd06, 08 | a marked default | it | the same (agrees) |
| wcs02, 03, 07 | the default table style named "Normal Table" (07: "Table Normal") with `w:customStyle="1"`, stating 0, 300, 0 | as written: 0, 300, 0 | 108 |
| wcs06 | the table names a non-custom "Normal Table"; another style is the default | 108 | 0 |
| wcs08, wps01-05, wnd01, wnd06 | a table naming no style, no built-in Normal Table in the package | 10 | 108 |
| wcs01, 04, 05 | built-in (04: `w:customStyle="0"`); the table names a custom one | 108, 108, 0 | the same (agrees) |
| wps01, 02 | `w:pStyle` naming a character style (02: linked to a paragraph style) | the default, Normal: Arial 14 | the character style's run properties: Georgia 18 |
| wps04 | `w:pStyle` naming a table style | Normal: Arial 14 | Times New Roman 10 |
| wps03, 05 | a missing style; the paragraph style itself | Normal; the style (Courier New 16) | the same (agrees) |

- **(A) The default paragraph style.** The paragraph style marked `w:default` (on/off, so `"0"` is unmarked), else the
  first paragraph style whose `w:name` is exactly "Normal" and which isn't `w:customStyle` on, else, as docx4j and
  unmeasured, one named "Default", else one of id `style0`. That's docx4j's
  `StyleDefinitionsPart.defaultParagraphStyleOf` and the fallbacks after it. Today `PropertyResolver._init`
  (`model/property_resolver.py:205-217`) takes the marked one only. It is a read: nothing is written into the part. The
  16 readers of `default_paragraph_style_id` take it from there; the implementation lists any code that reads
  `w:default` itself (grep) and routes it through the resolver.
- **(B) The built-in Normal Table.** `is_built_in_normal_table(style)`, as docx4j's public static
  `isBuiltInNormalTable`: `w:name` exactly "Normal Table" and not `w:customStyle` on (a style with no name isn't). It,
  not the default flag, decides where the built-in (108) stands in for a style's own layer, in
  `get_effective_table_style` and the table style chains (`_reaches_default`, `_built_in_table_normal`, `:740-800`).
  - A custom style of that name, or "Table Normal", applies as written, as the default or named by the table.
  - The 10 twips (5.3's style) apply where the table resolves to no style and the package has no built-in Normal
    Table, or has no styles part (docx4j's `packageHasNoBuiltInNormalTable()`). That replaces 5.3's "no table style at
    all": wps04 has a table style, neither the default nor Normal Table, and Word gives 10.
  - Kept as docx4j keeps it, unmeasured: a table naming no style, with no default table style, in a package that holds
    a built-in Normal Table, has 108.
- **(C) A `w:pStyle` naming no paragraph style** resolves to the default paragraph style: a character style (linked or
  not), a table or numbering style, or a missing id. A style with no `w:type` counts as a paragraph style. Every
  resolution of a paragraph's style takes it (`get_effective_ppr`, `get_effective_rpr`, the chains), and a public
  `paragraph_style_id_for(style_id)` gives the answer, as docx4j's `paragraphStyleIdFor`. Logged once per id.
  - The save keeps the `w:pStyle` as it stands, as docx4j does; Word's own save drops it. An untouched part is byte for
    byte anyway (Q7).
  - The content API's `Paragraph.style` and `style_built_in` keep reading the stated `w:pStyle`. What Office JS reports
    for such a paragraph is unmeasured.

## 6. Tests and oracles

- **Fixtures.** The 36 probes, copied unedited from `../docx4j/docx4j-core-tests/src/test/resources/word-defaults/`
  at `605cf60dd` into `tests/fixtures/word-defaults/`, with `SHA1SUMS` and a `README.md`.
  - The README names the commit, the generator (`docx4j-layout-fidelity/tools/word_defaults_probes.py`) and the three
    rounds.
  - Purpose-built probes, Apache-2.0 as docx4j's tests are.
- **The 23 phase 1b probes** (wnd01-10, wcs01-08, wps01-05), copied unedited from the same directory at `34b1c918b`
  into the same fixture directory, the README naming the two rounds and the generators (`word_defaults_probes.py`,
  `word_style_probes.py`).
- **`tests/content/test_document_defaults.py`** (new) holds `DocumentDefaultsTest`'s constants as Word's numbers:
  - `DocumentDefaults` per form: which elements it states, Word's elements where one is absent, empty for the
    childless forms;
  - through the resolver: `w:sz`, after and line of `get_effective_rpr(None, None)` and `get_effective_ppr(None)`, and
    the face by `default_font_of`, for all 36;
  - the content API: `Font.name` and `Font.size` of the first paragraph of wdd01, wdd07, wdd22, wdd23 and wdd28;
  - fonts in use: Aptos (Calibri for wdd02) where the run defaults are absent;
  - cell margins: 10 on wdd01 to wdd34, 108 on wdd35 and wdd36. As docx4j's `aTableStyleAddedLaterIsSeen` holds it
    since phase 1b, a table style added to wdd07 that is neither the default nor Normal Table leaves 10, and one named
    Normal Table brings 108. The cr089-w2 inputs (no styles part) read 10;
  - phase 1b: `StyleFallbacksTest`'s three tables (the default paragraph style's id, face and size per wnd probe; the
    cell margins of every wcs and wps probe and of wnd01 and wnd06; each wps probe's resolved style, face, size, bold
    and italic), `is_built_in_normal_table`'s five forms and `paragraph_style_id_for`'s five cases;
  - nothing added: the part list after every read and after a default save equals the source's;
  - the two writes of section 4.3 on wdd07: `format_span` writes `w:sz` 20 for 10 and nothing for 12, and `look_of`
    carries `w:sz` 24. These are the held behaviour of Phase B's inputs.
- **Existing tests.** Each that fails is read and changed only where it tested the old fallback. Otherwise it is given
  its own `w:docDefaults` (docx4j §5's rule). Three test files build `PropertyResolver(styles=...)` over a tree with no
  `w:docDefaults`, in seven calls (`test_properties.py` 5, `test_cell_margins.py` 1, `test_universal_measures.py` 1).
  `test_properties.py` passes under the scratch rule.
- **The parity goldens don't move.** Every one of the 46 with a fixture here states both elements and has table
  styles (checked from each fixture's styles part). `tests/content/goldens.py`'s `PINS` is unchanged.
- **The gates:**
  - the fast suite, then the slow suite, run one at a time;
  - the text conformance suites (`phase0/`, `dpp/`), unchanged;
  - `scripts/acceptance.py`'s twelve documents, compared with `scripts/compare_acceptance.py`. They are made by
    `create_package`, which states its defaults, so they should be identical.

## 7. Phases

- **A (1½ days): sections 5 and 6, section 5.5 included.** Built by an agent, verified here by hand against
  `DocumentDefaultsTest`'s and `StyleFallbacksTest`'s numbers.
  - Records: a CHANGELOG entry under "Behaviour changes". A document that states no defaults now reads 12 pt in its
    theme's minor font with 8 pt after and 1.16 lines, and a table with no table style has 10-twip cell margins.
  - The implementation notes go in this CR's section 11 (section 10 is the sources).
- **B (½ day): the Word check of section 4.3's writes**, a save round staged with the user's go.
  - Inputs, for each of wdd01 (no styles part), wdd07 (no `w:docDefaults`), wdd22 (`w:pPrDefault` absent), wnd05
    (Normal by name, another id) and wps01 (`w:pStyle` naming a character style):
    - a range across two paragraphs set to 10 pt;
    - the same range set to 12 pt;
    - a replacement carried into a paragraph of another style. In wdd07, a `Heading1` added by `ensure_style`.
  - Expected: each opens silently. Word's PDF draws the edited text at the size and face this package reads. Word's
    save keeps the `w:sz` written, and writes none where nothing was written.
  - The control set is `cr043-c-control`'s two jobs, renamed, as round `cr044-b` did.
- **C (½ day, added 2026-12-23): Q8 (b), section 13.** In a package with no styles part, `ensure_style` adds a styles
  part holding only the styles it adds: no `w:docDefaults`, no `w:latentStyles` and no `w:lang` (the language policy's
  rule 4). The definitions stay `resources/KnownStyles.xml`'s until docx4j CR-103 is ported.
  - Every caller goes through it: `Paragraph.style`, lists' List Paragraph, the comments' styles, the Markdown
    importer's headings and `TableGrid`, and the python-docx facade's style setters.
  - Reading should not move: an absent `w:docDefaults` reads as Word's (D1), and no built-in Normal Table is added, so
    a table with no style keeps its 10-twip cell margins (D3). The tests hold the probes' numbers for every paragraph
    the edit doesn't touch.
  - Records: CR-002 section 12.3 item 14 amended (the part is added, holding only what's named, where docx4j adds its
    whole default part), a CHANGELOG entry, and the implementation notes in a section of this CR.
  - **The Word check (round `cr047-c`, with the user's go):** wdd01's `carried` again, now with Heading 1 defined; a
    list, a comment and a Markdown import holding a heading and a table, each in a package with no styles part.
    Expected: each opens silently; the heading draws as Heading 1 and Word's save keeps its `w:pStyle` and definition;
    every other paragraph draws in Word's defaults. A `TableGrid` table whose `basedOn` names a Normal Table that isn't
    defined is unmeasured, so its cell margins are read from Word's save and PDF, not assumed. The control set is round
    `cr047-b`'s two jobs, renamed.
- **Registry:** `python/CR-047`, `.A` and `.B`, proposed, sent to the portfolio when this CR is committed; `.C` added
  2026-12-23.

## 8. Risks

- **Numbers change for 2.3% of real documents.** That's the point, but a caller that measured text on such a package
  gets different numbers. The CHANGELOG says so.
- **The Word version.** D1 (a) fixes this package to Word 365. Word 2016 draws Calibri 11 for the same file.
- **Unmeasured cases follow docx4j's guesses:**
  - a table naming no style, with no default table style, in a package holding a built-in Normal Table (108);
  - the default paragraph style's "Default" and `style0` fallbacks (docx4j's, for OpenOffice's conversions);
  - East Asian and complex-script runs with no theme part;
  - Word's 12 pt counting as stated for CR-008's size exception.

  docx4j records each, and a later docx4j round may change them.
- **`ensure_style` and docx4j diverge** (Q4). docx4j's edit adds Word 2010's defaults; this package's keeps Word's look.
  A docx4j parity test of "a style activated in a package with no styles part" would differ.

## 9. Questions (decided 2026-12-22, as recommended)

The user, 2026-12-22: "CR-046, CR-047: as recommended". Each question below is decided as its recommendation.

- **Q1. The rule as docx4j built it:** per element, Word 365's values, present-even-childless keeping the standard's,
  no language, Aptos with no theme. **Recommended: yes.** It's docx4j's D1 (a), D2, D4 (a) and D5 (a), as Jason
  decided them, and docx4j is the oracle.
- **Q2. The 10 twips and the built-in Normal Table as phase 1b has them:** the built-in decided by name ("Normal
  Table", not custom), and the 10 twips where the table resolves to no style and the package has no built-in Normal
  Table. **Recommended: yes.** It replaces phase 1's "no table style at all", which this question asked about before
  Word answered it (wps04).
- **Q3. The python-docx facade stays as python-docx reads**, with direct values only. **Recommended: yes.** python-docx
  is its oracle, and it reads no defaults.
- **Q4. `ensure_style` keeps adding no styles part to a package that has none.** It writes the style id, which Word
  resolves against its latent styles. docx4j adds its Word 2010 part instead. **Recommended: keep ours, recorded as a
  departure in CR-002 section 12.3.**
  - It is REQ-204's reading, and keeps the Word 365 look this CR is for.
  - docx4j's part would switch the whole document to 11 pt with 10 pt after in Word.
- **Q5. Word's 12 pt counts as a stated size for the table-style size exception when CR-008 builds it.** This is
  docx4j's `docDefaultsStateSize`, unmeasured. **Recommended: yes, recorded now as a rule for CR-008.** CR-008 gets a
  line naming this CR, and docx4j's `77d96dad5` fix (a paragraph with no style in such a table) goes with it.
- **Q6. Phase B, the Word check of the two writes.** **Recommended: yes**, per the repository's rule for a change to
  the content API's writes. The reads are held to docx4j's Word numbers in Phase A, and need no round of their own.

- **Q7. The default paragraph style and the `w:pStyle` rule as docx4j's phase 1b built them** (section 5.5 (A) and
  (C)): Normal by its name where nothing is marked, docx4j's unmeasured "Default" and `style0` fallbacks after it, a
  `w:pStyle` naming no paragraph style read as the default, and the save keeping that `w:pStyle`, which Word's save
  drops. **Recommended: yes.** docx4j is the oracle. Dropping the `w:pStyle` on save would be a normal-form change of
  its own, unmeasured beyond Word's save, and could be a later CR.

## 10. Sources

- **docx4j:**
  - `docs/developer/change-requests/CR-085-word-defaults-where-a-package-states-none.md` (§1 at `c8bd76ba8`; §3 to
    §6);
  - `org.docx4j.model.styles.DocumentDefaults`;
  - `PropertyResolver` (`init`, `getEffectiveTableStyle`, `packageHasNoTableStyle`, `withoutTableStyles`,
    `activateStyle`);
  - `DocumentDefaultsTest`, and `export-fo-tests`' `WordDefaultsPdfTest`;
  - the fixtures `docx4j-core-tests/src/test/resources/word-defaults/wdd01` to `wdd36`;
  - phase 1b (`34b1c918b`): `StyleDefinitionsPart.defaultParagraphStyleOf`, `PropertyResolver.isBuiltInNormalTable`,
    `packageHasNoBuiltInNormalTable`, `paragraphStyleIdFor`; `StyleFallbacksTest` and `StyleFallbacksPdfTest`; the
    fixtures wnd01 to wnd10, wcs01 to wcs08 and wps01 to wps05 beside the wdd ones.
- **This package:**
  - `model/property_resolver.py`, `model/fonts/run_font_selector.py`, `model/fonts/fonts_in_use.py`,
    `model/content/span_edits.py`, `model/content/styles.py` and `model/text/markdown.py`;
  - CR-008 (the by-name rule, proposed);
  - CR-044 (the cr089-w2 fixtures).
- **The survey scripts** (scratch, not committed): the 36-probe comparison, the fixture-form scan, the span-write probe
  and the scratch rule.

## 11. Phase A implementation notes (2026-12-23)

Phase A as built, sections 5 and 6, every question decided as recommended (section 9), on the user's "build: - CR-046,
xsi:nil read as Word reads it; - CR-047, Word's defaults where a package states none; - the equation fix docx4j already
made (5f1bf4945)". Phase B (the Word check) is not started: no round is staged, nothing is on the bridge share, and no
input is prepared beyond what Phase A's tests read. docx4j was read with git at `605cf60dd` (phase 1: `ab4ea1dfa`,
`bcd226ab7`, `9a4eba48d`, `77d96dad5`, `c8bd76ba8`) and `34b1c918b` (phase 1b: `83795c2a8` and its record), never from
the working tree, which sits at a later commit.

**Commits.**
- `71331fd`: the fixtures, `tests/fixtures/word-defaults/` (11.3).
- `b4ac5b4`: `DocumentDefaults`, the resolver, the readers, `tests/content/test_document_defaults.py` and the two
  existing tests that moved (11.4).
- the commit after `b4ac5b4`: the records: this section, the Status line, section 7's pointer, CR-002 section 12.3
  item 14 (Q4), CR-008's notes (Q5, and its name rule), the index row, CLAUDE.md, the CHANGELOG and `tests/README.md`.

### 11.1 What landed

| piece | where | what |
|---|---|---|
| the rule (5.1) | `docx4j_py/model/document_defaults.py` (new; `codegen/clean.py`'s `KEEP`, its own line) | `DocumentDefaults`: `of(doc_defaults)`, `of_styles(styles)`, `of_package(package)` (the live tree where the part is unmarshalled, else `read_contents()`), each taking None; `r_pr()` and `p_pr()` private copies (the stated element, an empty one for a childless element, Word's for an absent one); `states_run_defaults`, `states_paragraph_defaults`; the static `word_run_defaults()` and `word_paragraph_defaults()`; `WORD_SZ`, `WORD_KERN`, `WORD_SPACING_AFTER`, `WORD_SPACING_LINE`, module constants and class attributes. Nothing is made explicit |
| the resolver's defaults (5.2) | `model/property_resolver.py`, `PropertyResolver._init` | `DocumentDefaults.of_styles(self._styles)`; the 10 pt made explicit only where a stated `w:rPr` has no `w:sz`; `states_size` (a property, docx4j's `docDefaultsStateSize`, Word's 12 pt counting); the docstrings of `get_document_default_rpr` and `get_document_default_ppr` |
| the fonts in use (5.2) | `model/fonts/fonts_in_use.py`, `fonts_in_use` | the resolver's `get_document_default_rpr().r_fonts`, with or without a styles part, in place of the tree's `w:rPrDefault`; `default_font_of` is given the same |
| the stale comment (5.2) | `model/text/markdown.py`, `_resolver_of` | corrected; the guard stays |
| (A) the default paragraph style (5.5) | `property_resolver.py`, `default_paragraph_style_id_of(styles)` and `default_paragraph_style_id_among(facts)`; `_init` | docx4j's `defaultParagraphStyleOf` and `getDefaultParagraphStyle`'s fallbacks: the first marked paragraph style, else the first named exactly Normal that isn't `w:customStyle` on, else one named Default, else id `style0`; a style with no `w:type` is never it, nor one with no `w:styleId`. `get_default_paragraph_style_id()` and `default_paragraph_style_id` are it |
| (A), the grep | `model/listnumbering/emulator.py`, `_read_styles` | every reader of `w:default`: the resolver's `_init` (above); the emulator's lxml reading, the fallback where there is no resolver, now `default_paragraph_style_id_among` over the same facts; the python-docx facade's `Styles.default` (`docx/styles.py`), left as python-docx reads it (Q3). The emulator's main path, `fonts_in_use`'s styles in use, and the text model take the resolver's |
| (B) the built-in Normal Table (5.3, 5.5) | `property_resolver.py`, `is_built_in_normal_table(style)`; `get_effective_table_style`, `reaches_default_table_style`, `get_table_style_id_of` (new), `_built_in_table_normal_underlies`, `_table_chain_above_built_in`, `_package_has_no_built_in_normal_table`, `_without_table_styles`; `WORD_CELL_MARGIN_WITHOUT_TABLE_STYLES_TWIPS` | docx4j's `getEffectiveTableStyle` at `34b1c918b`: the table's style is its `w:tblStyle`, else the default table style whatever its name; the built-in (108) underlies where the chain reaches a style `is_built_in_normal_table` accepts, the style is missing, or there is none, and stands in for that style and everything it is based on; every other style applies as written; where the built-in would underlie and the package has no built-in Normal Table (or no styles part), 10 twips left and right, top, bottom and `w:tblInd` 0. The flag is kept by `_scan_styles` and `_activate`, and the part is scanned again where its count has changed, so a style added later is seen |
| (C) a `w:pStyle` naming no paragraph style (5.5) | `property_resolver.py`, `paragraph_style_id_for(p_style_val)`; `_paragraph_style_of` | docx4j's `paragraphStyleIdFor`: the id where it names a paragraph style (or one with no `w:type`); the default's for None, empty, missing, character, table or numbering; a warning once per id. Every resolution of a paragraph's style goes through it: `get_effective_ppr(p_pr)`, `get_effective_rpr(r_pr, p_pr)`, `get_effective_paragraph_mark_rpr`, `is_vanished_by_styles`. The emulator's `effective_numbering` asks it first. The save keeps the `w:pStyle` (Q7); `Paragraph.style` and `style_built_in` read it as stated |
| the content API's table style | `model/content/table.py`, `Table.effective_style_id` | the resolver's ids (the table's `w:tblStyle`, else the default table style's, else `TableNormal`), where it read the merged style's id: a default table style that isn't the built-in now applies as written, and a merged style carries no `w:styleId`. Its answers are as before for every table |
| the departure of Q4 | CR-002 section 12.3, item 14 | `ensure_style` adds no styles part; docx4j's `activateStyle` adds its Word 2010 part |
| Q5 | CR-008, sections 2 and 3.4 | Word's 12 pt a stated size for the [MS-DOCX] exception, with `77d96dad5`; and its section 2's name rule recorded as built here |

No fork stage, generated file, schema patch or pin changed. `tests/content/goldens.py`'s `PINS` is still `()`.

### 11.2 The numbers

Against the constants of docx4j's `DocumentDefaultsTest` and `StyleFallbacksTest` at `34b1c918b`, Word's numbers, over
the 59 probes (a scratch script outside the fixtures, `-I`): "before" is `71331fd`'s code, "after" `b4ac5b4`'s.

| | before | after |
|---|---|---|
| `DocumentDefaultsTest`: face, `w:sz`, after and line through the resolver, per probe | 10 of 36 | **36 of 36** |
| `DocumentDefaultsTest`: the first table's cell margins (10, or 108 on wdd35 and wdd36; top and bottom 0) | 2 of 36 | **36 of 36** |
| `StyleFallbacksTest`: the default paragraph style's id, face and size (10), the cell margins (15), each `wps` probe's resolved style, face, size, bold, italic and space after (5) | 9 of 30 | **30 of 30** |

That is sections 4.2 and 5.5's "today", measured again, and the CR's expectation. Of phase 1b's 30, the 21 that moved
are the six `wnd` probes with an unmarked Normal (A), wcs02, 03, 06, 07 and the eight tables in a package with no built-in
Normal Table (B), and wps01, 02 and 04 (C).

`tests/content/test_document_defaults.py` holds all of it: 273 tests, of which 181 fail on `71331fd`'s code (some only
for a name that didn't exist).

### 11.3 The fixtures

`tests/fixtures/word-defaults/`: docx4j's 59 probes, `wdd01` to `wdd36`, `wnd01` to `wnd10`, `wcs01` to `wcs08` and
`wps01` to `wps05`, copied unedited on 2026-12-23 with docx4j-76's leave, each file's bytes taken from
`34b1c918b` with `git archive` and checked against its blob there. The 36 `wdd` blobs are the same at `605cf60dd`.

- **The document properties.** No probe has a `docProps` part: each holds `[Content_Types].xml`, the two relationships
  parts and `word/document.xml`, and as its form asks `word/styles.xml` (47), `word/settings.xml` (57),
  `word/theme/theme1.xml` (50) and a header and footer (15). A search of every part of the 59 for a creator, a
  modifier, a company, a path or an address found nothing.
- `README.md` names the commits, the generators (`docx4j-layout-fidelity/tools/word_defaults_probes.py`,
  `word_style_probes.py`), the five rounds and the Words they ran on, and credits the probes as Apache-2.0 docx4j test
  resources, purpose-built. `SHA1SUMS` lists the 59.

### 11.4 The tests

`tests/content/test_document_defaults.py`, 273 tests, section 6 bullet by bullet: the fixtures (`SHA1SUMS`, no
`docProps`); `DocumentDefaults` per form (36), the childless forms (4), the constructors, Word's elements and the copies,
`of_package` unmarshalling nothing; through the resolver (36: `w:sz`, after, line, the face by `default_font_of`, no
part added); the face among the fonts in use (36); `states_size`; `Font.name` and `Font.size` of wdd01, wdd07, wdd22,
wdd23 and wdd28; a resolver over a tree with no `w:docDefaults`, and one over none; the cell margins (36), a table style
added to wdd07 (neither the default nor Normal Table: 10; named Normal Table: 108) and one activated, and CR-044's 11
`cr089-w2` inputs (10); phase 1b's three tables (10, 15 and 5), the emulator's default and its lxml reading,
`reaches_default_table_style` on nine probes, `Table.effective_style_id` on wcs02 and wcs08, `is_built_in_normal_table`'s
five forms, `paragraph_style_id_for`'s six cases (docx4j's five and wnd04's None), the rule over facts, a style id given
directly resolving as that style (11.5, 1), the warning logged once, the emulator reading a `w:pStyle` naming a
character style as the default; nothing added by a read or a default save of any of the 59, every part not unmarshalled
saved byte for byte; an edited save keeping a `w:pStyle` that names a character style (Q7); and section 4.3's two writes
on wdd07, Phase B's inputs' held behaviour: `font.size` over a range across two paragraphs writes `w:sz` 20 for 10 and
nothing for 12 (as wdd15 does, Word's defaults stated), and a replacement carried into a `Heading1` paragraph (added by
`ensure_style`) carries `w:sz` 24 and the minor theme fonts, reading 12 pt Aptos.

Of `DocumentDefaultsTest`'s ten tests, six are ported; `throughTheStyleTree` and `anHtmlRenderAddsNoStylesPart` have no
counterpart here (no `StyleTree`, no exporter: "nothing added" is held over every read and a save instead), and
`activatingAStyleAddsTheStylesPart` and `aStylesPartAskedForIsAddedAndResolvedOver` are Q4's departure. Of
`StyleFallbacksTest`'s six, five are ported; `theDefaultParagraphStyleInHtml` has no counterpart.

**Existing tests that moved.** The fast suite's first run over the code found 13 new failures, two tests:

- `content/test_universal_measures.py::test_the_facade_and_the_content_api_read_word_s_value` (12 cases) tested the old
  fallback: each input of round `cr089-j1` has no styles part and read 10 pt, Word's save 12. Both read 12 now, as Word
  draws them; the test holds that, j12's run its own 24.
- `openpackaging/test_private_readers.py::test_every_read_contents_caller_is_listed`: `DocumentDefaults.of_package` is a
  new caller of `read_contents`, so it is in the table and the docstring, and `read_resolver` reaches it (and calls
  `paragraph_style_id_for` and `get_table_style_id_of`).

Section 6's three files that build `PropertyResolver(styles=...)` over a tree with no `w:docDefaults` pass unchanged:
none asserts a default size or spacing. The 46 parity goldens pass, `PINS` unchanged (11.5, 1).

### 11.5 Departures

1. **(C) is read where a paragraph names its style, not where a style id is given directly.** docx4j's
   `getEffectivePPr(String)` goes through `existingParagraphStyle`, so since 17.3.9 it answers a character or table
   style's id with the default paragraph style's properties. Here `get_effective_ppr(style_id)` resolves the style it is
   given, whatever its type, as before. The 46 parity goldens, made by a docx4j before 17.3.9, ask `effectivePPr` of every
   style id, `TableGrid` and `DefaultParagraphFont` among them, and with (C) there too 34 of them failed; `PINS` stays
   unchanged. Every paragraph is read as docx4j reads it: `_paragraph_style_of` and the emulator's `effective_numbering`
   (docx4j's `Emulator` passes the paragraph's `w:pStyle` to `getEffectivePPr(String)`) go through
   `paragraph_style_id_for`. When core-ts regenerates the goldens at 17.3.9 or later, the str path can follow.
   **It did, 2026-12-29: section 15.1.**
2. **docx4j 17.3.8's reading of a `w:tblStyle` naming no table style is not ported.** docx4j's `getTableStyleIdOf` reads
   a `w:tblStyle` naming a missing style, or one of another type, as naming none, so the table takes the default table
   style (CR-089 round `cr089-ag1`). That is outside this CR. Here `get_table_style_id_of` returns the id named, so a
   missing style resolves to no style (the built-in, or the 10 twips), and a paragraph or character style's layer applies
   as it did. **Ported 2026-12-30, by CR-008 Phase A0.**
3. **The default rule passes over a style with no `w:styleId`.** docx4j returns the first marked paragraph style even
   when it has no id, and then has no default. Here it is passed over, as `_init` passed it over before: no paragraph can
   name it.
4. **A `w:pStyle` of `""` reads as the default without the "not found" warning** docx4j's `paragraphStyleOf` logs.
5. **`states_size`** is a public property, where docx4j's `docDefaultsStateSize` is private; section 5.2 names it.
6. **Section 5.5 (B) brings CR-008 section 2's name rule with it.** The CR's own table (wcs02, 03, 06, 07) needs it: a
   table naming no style takes the default table style, which applies as written unless it is the built-in, and a
   chain reaching a built-in Normal Table that isn't the default takes the built-in. So `reaches_default_table_style` is
   "the built-in underlies" (docx4j's) where it was "the chain reaches the default's id", and the styles a built-in Normal
   Table is based on are no longer applied. CR-008 records it.

Section 4.4's readers don't move, as the CR says. The python-docx facade is unchanged (Q3). `ensure_style` adds no
styles part (Q4, CR-002 section 12.3 item 14).

### 11.6 Found, and not done

1. **docx4j after `34b1c918b`.** On `origin/VERSION_17_3_10` nothing has changed `DocumentDefaults`, `PropertyResolver`,
   `StyleDefinitionsPart`, `MainDocumentPart`, `StyleTree`, the two tests or the probes since. docx4j's local branch is
   three commits ahead of origin; one of them, `d517fc0d3` (CR-103, unpushed), makes `KnownStyles.xml` and the default
   `styles.xml` Word 365's own and has `activateStyle` add a copy, with a list style's numbering; it changes one assertion
   of `DocumentDefaultsTest` (`aStylesPartAskedForIsAddedAndResolvedOver`, 22 to 24), a test this package has no
   counterpart of (Q4). Not ported: it isn't on docx4j's origin and isn't this CR's.
2. **Phase B**, the Word check of section 4.3's writes, waits for the user's go. Nothing is staged.
3. **The portfolio's registry.** Phase A's status belongs in `../docx4j-portfolio/tasks.yaml` (`python/CR-047.A`),
   through the docx4j-portfolio session; it isn't edited here.

### 11.7 The gates

Run one at a time.

- `scripts/acceptance.py` into `out/acceptance-cr047-before` (at `71331fd`, before any change) and `out/acceptance`
  (at `b4ac5b4`), compared by `scripts/compare_acceptance.py`: "17 artefacts, 246 entries compared, 0 differ beyond the
  wall-clock dates". Every artefact is made by `create_package` or a loaded sample, each stating its defaults.
- The fast suite (`-m "not slow"`), at `b4ac5b4` with the records in place: 11,977 passed, 8 skipped, 6 xfailed,
  1 failed: the known `test_office_js_subset.py::test_the_script_would_write_what_is_committed` (core-ts section 67's
  `shadingColor`). The baseline was 11,704 passed with the same failure; the 273 more are this file's.
- The text conformance suites (`tests/text/conformance.py`, its two reports written to a scratch directory and compared
  with the committed ones): `phase0/` 1,294 passed, 0 failed, 478 pending, goldens 12 of 12; `dpp/` 9 passed, 0 failed,
  183 pending, goldens 0 of 2, as committed. Both reports are byte for byte the committed ones: no row moved.
- The slow suite (`-m slow`): 2,120 passed, 1 skipped, 0 failed, as at CR-046's records (the corpus round trip, the
  `el` regeneration, the private readers over every document and `tests/test_performance.py`).
- The 46 parity goldens (`test_properties_goldens.py`, `test_fonts_goldens.py`, `test_numbering_goldens.py`): 277
  passed, `PINS` unchanged.

### 11.8 The fonts in use, where a `w:pStyle` names no paragraph style (2026-12-29)

Rule (C) (section 5.5) puts such a paragraph in the default paragraph style. Phase A gave that to the effective reads
and the emulator, and missed `walk_stories`, under `fonts_in_use()` and `styles_in_use()`: any `w:pStyle` counted as a
style of the paragraph's own, so where nothing else used the default style, neither it nor its font was in use, and the
font mapper was never offered the face the text is set in. docx4j had missed the same and fixed it in `7fec31c53`
(2026-12-28). Fixed here on the user's "fix the 2 defects": `walk_stories` asks the resolver's `paragraph_style_id_for`.
The id the paragraph names still counts as in use, as docx4j's does. A read only: no save changes.

The test is docx4j's `FontsInUseTest.aStyleWhichIsNoParagraphStyleIsTheDefaultOne`, with a numbering style added
(`test_document_defaults.py`): a character, table, numbering and missing style fall back, a paragraph style doesn't.

## 12. Phase B, the Word check: round `cr047-b` (2026-12-23): passed, with one finding (Q8)

The user: "push and do the Word checks". The round was to-vm 1081 (after `cr046-b`), staged with its controls
(`cr047-b-control`, `cr043-c-control`'s two jobs renamed) and handed to the VM by the portfolio. It ran on bridge
`958f35f`, Word 16.0.20326.20440, from 09:23:07 to 09:34:43 AEDT.
- **The inputs:** five of the fixtures: wdd01 (no styles part), wdd07 (no `w:docDefaults`), wdd22 (`w:pPrDefault`
  absent), wnd05 (Normal by name, another id) and wps01 (`w:pStyle` naming a character style). Each was given three
  edits, each saved by default:
  - `sz10`: a range across paragraphs 1 and 2 set to 10 pt (`format_span`);
  - `sz12`: the same range set to 12 pt;
  - `carried`: paragraph 3 given the style "Heading 1" (`ensure_style`), then the text from "short" in paragraph 2 to
    "quick" in paragraph 3 replaced by "Carried" (`look_of`).

  Each was run a and b, with docx and PDF: 30 jobs and the two controls. Built by `out/cr047-b/build.py`, read by
  `out/cr047-b/read_results.py`, against `out/cr047-b/expected.json`, which is what this package read and wrote for
  each job. Each save dropped, lost and introduced nothing, and kept its input's parts.
- **All 32 jobs opened silently,** with no dialog, `complete` true, a and b agreeing, and the inputs the bytes built here.
- **Word's save keeps every `w:sz` this package wrote, and adds none where it wrote none,** character by character over
  the edited paragraphs.
- **Word draws the edited text in the face this package reads and at the size it reads.** The face is pdftohtml's
  font family of the text holding the edited word. The size is the word's height over the size read, which is one
  figure per face across every job: Aptos 1.221 to 1.231 (12 jobs), Times New Roman 1.107 to 1.116 (4), Aptos Display
  1.231 (2), Arial 1.109 to 1.124 (12).

| Probe | `sz10`: written, drawn | `sz12`: written, drawn | `carried`: written, drawn |
|---|---|---|---|
| wdd01 | `w:sz` 20, Aptos 10 | nothing, Aptos 12 | nothing, Aptos 12 (Q8) |
| wdd07 | `w:sz` 20, Aptos 10 | nothing, Aptos 12 | `w:sz` 24 and the minor theme fonts, Aptos 12 in a Heading 1 drawn in Aptos Display |
| wdd22 | nothing, Times New Roman 10 | `w:sz` 24, Times New Roman 12 | `w:sz` 20, Aptos Display 10 |
| wnd05 | `w:sz` 20, Arial 10 | `w:sz` 24, Arial 12 | `w:rFonts` Arial, Arial 14 |
| wps01 | `w:sz` 20, Arial 10 | `w:sz` 24, Arial 12 | `w:rFonts` Arial, Arial 14 |

Before Phase A, wdd07's `sz10` wrote nothing (section 4.3) and Word drew the runs at 12 pt. Now it writes `w:sz` 20 and
Word draws 10.

**What Word's saves add,** each confirming the rule:
- In wdd22, Word's save writes the paragraph defaults out: `w:pPrDefault` with after 160, line 278 auto, the values
  `DocumentDefaults` gives an absent `w:pPrDefault`.
- In wdd22, Word's save drops the probe's own direct `w:sz` 20 on its "Reference" line, outside the edits. With
  `w:rPrDefault` present and empty, the inherited size is the standard's 10 pt, so the direct value is redundant. In
  wdd07 the inherited size is Word's 12 pt, and the same `w:sz` 20 is kept. The reader reports it as a note.
- In wdd22's `carried`, only the size is carried. The replaced text's Times New Roman is the standard's fallback face,
  stated nowhere, so Heading 1's Aptos Display applies. This package read that, and Word drew it.

### 12.1 The finding: a style named in a package with no styles part (Q8)

In wdd01's `carried`, `paragraph.style = "Heading 1"` wrote `w:pStyle w:val="Heading1"` with no definition, since
`ensure_style` adds no styles part (Q4). Word drew the whole paragraph as Normal (Aptos 12), and its save dropped the
`w:pStyle` and defined no Heading 1. So Word doesn't resolve the id against its latent styles, as Q4's reasoning
assumed. It reads an undefined style as Normal, as docx4j's wps03 measured with a styles part present.
- **This package's reading agrees with Word's.** Rule (C) reads the undefined id as the default paragraph style, so the
  carried text read Aptos 12, and `look_of` wrote nothing.
- **But the edit is lost in Word.** A heading set through the content API in such a package isn't a heading in Word,
  and Word's save forgets it.
- **wdd07 shows the alternative works.** Its styles part has no `w:docDefaults`. `ensure_style` added Heading 1 there,
  Word drew it in Aptos Display, and the rest of the document kept Word's defaults (Aptos 12, 8 pt after).

That's Q8, below. Nothing is changed until the user decides it.

## 13. Questions after Phase B

- **Q8. `ensure_style` in a package with no styles part.**
  - (a) Keep Q4: write the style id alone. Word reads it as Normal and drops it on save, and this package reads it the
    same way, so the edit is lost.
  - (b) Add a styles part holding only the styles `ensure_style` adds: no `w:docDefaults` and no latent styles. That's
    wdd07's form, measured in this round: the added style works, and every other paragraph keeps Word's defaults,
    because an absent `w:docDefaults` reads as Word's.
  - (c) docx4j's: add its default styles part. Before docx4j CR-103, that part was Word 2010's, and Word drew the whole
    document in Word 2010's defaults (11 pt, 10 pt after), which Q4 rejected. *Amended 2026-12-23:* since CR-103
    (`d517fc0d3`, on docx4j's origin at `edd8d90cd`, handed off by docx4j-76 the same day), it's Word 365's: 23 styles
    and Word 365's `w:docDefaults` stated (12 pt, 8 pt after, line 278, `w:kern` 2, standard contextual ligatures, and
    `w:lang` en-US). So (c) would no longer change the size or spacing. It would still state a language, where Word
    applies the installation's (this CR's D4 (a); Word's save of wdd22 in round `cr047-b` wrote en-AU), and it would
    add all 23 of docx4j's default styles, not only the one the edit named. It also needs this package's copy of that part, which is still docx4j 17.3.9's.

  **The definitions `ensure_style` adds are Word 2010's** in every option. This package's
  `resources/KnownStyles.xml` is docx4j 17.3.9's (the same blob, `0ede7bf5`), whose Heading 1 is the bold 14 pt
  `365F91` that round `cr047-b` drew. docx4j CR-103 replaced it with Word 365's own 413 styles, and added
  `KnownNumbering.xml` for the 13 list styles. Porting CR-103 is a CR of its own, independent of Q8.

  **Recommended: (b).** It keeps both Word 365's look, which Q4 was for, and the edit. It departs from docx4j as (a)
  does, in a different way. It changes what a save writes, so it needs a Word check of its own. It is one change in
  `ensure_style`, which every style the content API names goes through: `Paragraph.style`, lists' List Paragraph, the
  comments' styles, the Markdown importer's headings and `TableGrid`, and the python-docx facade's style setters.

  **Decided 2026-12-23: (b).** The user put Q8 off until a language policy across the ports was settled ("once that is
  settled, we can decide Q8 of CR-047"). The policy is the portfolio's `docs/language_policy_across_ports.md`, decided
  the same day ("decisions L1–L8 as recommended"). Its L4 (rule 4) says a part an engine adds to an existing document
  states no language. (b) meets that as it stands; (c) would meet it only with its `w:lang` taken out, and would still
  give every table with no style Normal Table's 108-twip cell margins, where Word reads 10. The user then chose (b) when
  Q8 was put to them. Phase C (section 7) builds it, and did on 2026-12-29 (section 14).

## 14. Phase C: implementation notes (2026-12-29)

### 14.1 What landed

`ensure_style` (`model/content/styles.py`) adds `/word/styles.xml` where the package has none, with its relationship and
content type, and puts the definition in it. The part holds the styles that are added and nothing else: no
`w:docDefaults`, no `w:latentStyles`, no `w:lang`. A second style goes into the same part.

- **It is made as the numbering part is** (`numbering_part_of`), so a `dry_run()` takes it back: the part, its
  relationship and its content type.
- **Only a definition makes the part.** An id nothing defines raises `StyleError` (`style.not_creatable`), as it does in
  a package with a styles part, where it had been written as it stood. The raw `style_id` setter still writes what it's
  given, and the seven modern table styles `KnownStyles.xml` lacks still go in undefined.
- **`ensure_comment_styles`** had a return of its own for such a package. It goes through `ensure_style` now.
- **The change report** names `/word/styles.xml` in `parts_touched`.

Every route went through `ensure_style` already, so none changed: `Paragraph.style` and `Table.style`, a list's List
Paragraph, a comment, a hyperlink, a Markdown import, and the python-docx facade. **Not covered:** the Placeholder Text
style of a bound control (`require_placeholder_style`), which doesn't go through it, and which CR-014 section 13.2
decided to leave as it is in a package with no styles part.

### 14.2 Reading doesn't move

On the 12 probes with no styles part, a Heading 1 set on the first paragraph leaves every other paragraph's style, face,
size and spacing, and the table's 10-twip cell margins, as they were, in the live package and in its save loaded again.

**`TableGrid`'s cell margins aren't in doubt today**, which section 7 left to the Word check: the definition added, docx4j
17.3.9's, states 108 twips itself. Word 365's own Table Grid, which CR-051 would bring, states none and leaves them to
Normal Table. In a part holding no Normal Table this package then reads no cell margins at all. The round measures that
form too, as `grid365`, so that CR-051 can be decided on Word's reading.

### 14.3 The tests

`tests/content/test_styles_part_added.py` (23): each of the 12 probes; the part related and typed once, however many
styles; six routes, each defining exactly the styles it names; a list style's numbering defined with it; the facade; a
trial leaving nothing behind; what nothing defines adding no part. `test_comments.py`'s test of a document with no
styles part now holds the opposite of what it did, over wdd01. 24 tests fail without the change.

The whole suite: 14,156 passed, 8 skipped, 6 xfailed, 1 failed, the known
`test_office_js_subset.py::test_the_script_would_write_what_is_committed`. The acceptance documents are canonically the
same before and after (17 artefacts, 0 differ): none is made from a package with no styles part.

### 14.4 The Word check, prepared: round `cr047-c`

Built by `out/cr047-c/build.py` into `out/cr047-c/round/`, 22 jobs (11 cases, each run twice) and the control set.
It was staged and run on the user's "yes to both" (2026-12-29); section 14.5 has the results.

| Case | What it holds |
|---|---|
| `source`, `source06` | wdd01 and wdd06 as they are, to compare every untouched paragraph with |
| `carried` | round `cr047-b`'s case that lost its heading, with Heading 1 now defined |
| `heading`, `heading06` | a Heading 1 and a Heading 2, in wdd01 and in the document that is `document.xml` alone |
| `list`, `bullet` | List Paragraph; List Bullet, with its numbering |
| `comment` | the three comment styles |
| `markdown` | a heading, a list item, code and a table |
| `grid` | Table Grid as this package adds it |
| `grid365` | Word 365's Table Grid over no Normal Table: a measurement for CR-051, not one of this package's saves |

`read_results.py` expects each job to open silently, Word's save to keep and define every style named, each edited word
to be drawn as this package reads it, and every other word as in the source's job. It reports the cell margins without
judging them. Run over round `cr047-b`'s files, made before this phase, it flags the lost headings as it should.

### 14.5 The Word check, run: passed (2026-12-29)

Word 16.0.20326.20440, through the bridge. All 24 jobs opened silently, both controls matched, and each case's two runs
have the same word boxes. Results: `~/claude-scratch-archive/python/cr047-c-results/`.

- **Every style is kept.** Word's save has each style name on the text it was put on, and a definition with the formatting
  written. Only the cached colours differ: Word rewrites a theme colour's `w:val` from the theme (`365F91` to `0F4761`),
  as it does in any document.
- **The styled text is drawn as this package reads it:** Heading 1 in Aptos Display 14 pt and Heading 2 in 13 pt, both bold,
  in the document that is `document.xml` alone too; the code in Consolas 10 pt. List Paragraph is numbered 1. and 2., and
  List Bullet has its bullet. `carried`, which lost its heading in round `cr047-b`, keeps it.
- **Word's save drops each added style's `w:basedOn`, and its `w:link`,** where the part we add doesn't define the style
  named. The part holds no Normal, so Heading 1 stops being based on it: it is drawn the same, but a later change to Normal
  won't reach it. `read_results.py` compares formatting only and didn't report this; it was found the same day, answering a
  question on CR-051's Q4, which now proposes the fix.
- **Everything else is drawn as in the untouched document**, in the same face and at the same height. In `comment` the
  whole page is drawn smaller, to fit the comment beside it, so there only the faces were compared.
- **Table Grid as this package adds it** has 108-twip margins in Word, as read here.
- **`grid365`, for CR-051:** Word 365's Table Grid over no Normal Table has **no cell margins at all**. Word's save states 0
  on all four sides, and the text is drawn against the border. A table with no style has 10 twips there.

## 15. The parity goldens at docx4j 17.3.9 (2026-12-29)

docx4j-core-ts regenerated the shared goldens from docx4j 17.3.9 (its `e3c2e99`), and 40 golden tests failed here. Both
causes are docx4j CR-085's. Ported on the user's "yes" to "bring our code into line with docx4j 17.3.9 on the two
differences".

### 15.1 A style id given directly (34 tests)

`get_effective_ppr(style_id)` reads an id naming a character, table or numbering style as the default paragraph style, as
docx4j's `getEffectivePPr(String)` does and as a paragraph's `w:pStyle` was read already. That closes departure 1 of
section 11.5. Nothing in this package asked by such an id, so no paragraph or table reads otherwise.
`get_chain_ppr(style_id)` still gives a table style's own paragraph properties, and `get_effective_rpr(style_id)` a
character style's run properties.

### 15.2 Theme fonts for East Asian and right-to-left text (6 tests)

docx4j `7acd34e4f`, after docx4j-core-ts's Word check 85 (Word 16.0.20326.20440, Windows).

- **With no theme part,** all four slots take the bundled Office theme's faces, by `w:themeFontLang`. Only the Latin
  ones did.
- **Where the document names no East Asian language,** `pkg.default_east_asia_language` is used, with a theme part or
  without: `ja-JP` unless set, `""` for none. Word uses its installation's there, and no file says which. The
  process-wide fallback is `set_default_east_asia_language_setting()`, as `default_theme` has.
- **A `w:rtl` or `w:cs` run** whose theme reference names no face, and which states no `w:cs`, is in Times New Roman. It
  was dispatched by range. Word's reading is measured for `w:rtl`; `w:cs` is docx4j's.
- **Six more East Asian names** are known in English (`游明朝` is Yu Mincho), docx4j's table at 17.3.9.

So `fonts_in_use()` lists one more face in a document that uses the theme's fonts and names no East Asian language. No text
is drawn otherwise unless it is East Asian or right to left. `Font.name`, a Latin face, doesn't move.

**Not ported:** docx4j's choice of Arial or Times New Roman for Arabic in a face with no Arabic glyphs. It is in the
coverage half of font fallback, which this package doesn't have (`fallback.py`).

### 15.3 A language written as a hex code (found here)

`w:themeFontLang w:val="0409"`, `ST_Lang`'s other form, is read by the model as bytes, and `Font.name` and
`fonts_in_use()` raised `TypeError` on it, in 0.2.0 too. So did a run's `w:lang` in `spans()`. It is now read as its text,
as docx4j holds it, which selects no script. What Word makes of one isn't measured.

### 15.4 Tests

`tests/content/test_theme_fonts.py` (19) rebuilds check 85's ten packages and holds the faces in Word's PDFs of them,
which were read again here (`pdffonts`): the same with a theme part and without. Without the
change 18 of the 19 don't pass, two of them for want of the setting itself.
`test_document_defaults.py`'s test of an id given directly now holds the opposite. All 277 golden tests pass, `PINS`
still empty. No saved file changes, so there is no Word check.

**The whole suite:** 14,619 passed, 8 skipped, 6 xfailed, 2 failed: the known `test_office_js_subset.py`, and one of the new
tests, whose own expectation was wrong (it took the 2007 theme's simplified Chinese face for SimSun; all three themes name
DengXian). It was corrected while the suite ran, and passes; no code changed.
