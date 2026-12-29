# CR-051: The built-in styles, a new document's styles and the list styles' lists as Word 365 writes them (docx4j CR-103)

**Status:** Proposed 2026-12-29, on the user's "write a CR porting docx4j's CR-103". **Phase A done 2026-12-29** (section
11), on the user's "build CR-051 Phase A", which decides Q3. **Q6 decided 2026-12-29: as Word does**, which adds Phase 0,
a Word round. **Q5 decided 2026-12-29: as recommended**, after a second opinion the user asked for. **Phase A2 done
2026-12-29** (section 12; section 3.1, a second defect in released versions), on the user's "yes", and Word-checked
the same day (round `cr051-a2`, section 12.1). **Q4 decided in part 2026-12-29: an
added style brings its linked style** (section 13, done, and Word-checked the same day, round `cr051-q4`, section 13.1).
Phases 0, B and C are proposed; Q1, Q2 and the rest of Q4 (the styles an added one is based on) are the user's.

**Depends on:**
- docx4j CR-103, done 2026-12-23 (`d517fc0d3`, on its origin at `edd8d90cd`): the three files and the list rule.
- Phase B: round `cr047-c` (CR-047 section 14.5), passed 2026-12-29. Its `grid365` case is Q5's evidence.
- Phase A depends on nothing.

## 0. Summary

This package adds a built-in style a document lacks from docx4j's `KnownStyles.xml`, and starts a new document from
docx4j's default `styles.xml`. Both copies are docx4j 17.3.9's, in Word 2007/2010's form. docx4j has since replaced them
with Word 365's own definitions, written by Word itself, and added `KnownNumbering.xml`, the lists behind Word's 13 list
styles. This CR brings the three files here.

- **Phase A fixes a defect 0.1.0 and 0.2.0 have**, and changes no style's look: a heading or a List Bullet added to a
  document with lists of its own joins one of those lists (section 1.1).
- **Phase B switches the files.** Every new document looks different: body text at 12 pt instead of 11, headings no longer
  bold. 17.3.9's pair stays available.

## 1. What this package did (measured 2026-12-29 at `26b0380`; section 1.1 is fixed by Phase A)

### 1.1 An added style takes the document's own lists

17.3.9's `KnownStyles.xml` gives Heading 1 to 9 `w:numId` 3, List Bullet to List Bullet 5 numIds 4 to 8, and List Number
to List Number 5 numIds 9 to 13. The lists themselves were never shipped. CR-003 section 20.9 handled a numId the document
doesn't define (`_reconcile_style_numbering`), but where the document does define it, the style keeps it.

In `samples/2010-sample1.docx` given four numbered lists, then a paragraph in each style:

| Paragraph set to | Read as | Should be |
|---|---|---|
| Heading 1 | `2.` in the document's list 3 | not numbered |
| Heading 2 | `a.` in the document's list 3 | not numbered |
| List Bullet | `2.` in the document's list 4 | a bullet |

It needs a document that defines numId 3 or above and lacks the style. docx4j found the same defect in its own
`activateStyle` (CR-103 section 0).

### 1.2 The definitions are Word 2007/2010's

- **Formatting:** of the 164 styles here, 71 differ from Word 365's in formatting. All 164 ids are in the new file, with
  the same names.
- **A new document mixes two generations:** `create_package` writes the 2023 theme (Aptos) and Word 2007's sizes.
- **249 of Word's 413 built-ins are missing.** Seven of them, the modern table styles `Word.Style` names (Plain Table 1 to
  5, Grid Table 1 Light, List Table 1 Light), are written with nothing defining them (CR-003 section 14.9). The new file
  has all seven.

What an added style reads as in `samples/2010-sample1.docx` (Calibri 11 pt, the 2007 theme):

| Style | 17.3.9 | Word 365 |
|---|---|---|
| Heading 1 | 14 pt bold, 24 pt before | 16 pt, 12 pt before |
| Heading 2 | 13 pt bold, 10 pt before | 13 pt, 2 pt before |
| Heading 3 | 11 pt bold, 10 pt before | 11 pt, 2 pt before |
| Title | 26 pt, a border below | 28 pt, no border |
| Subtitle | Cambria 12 pt italic | Calibri 11 pt, grey |
| Quote | italic, no indent | italic, grey, indented 43.2 pt, centred |
| Caption | 9 pt bold | 9 pt italic |

The last column is the file's definition copied as it stands. Under Q6, Heading 3 would be 12 pt there, as in Word.

### 1.3 An added style is based on nothing where the document has ids of its own (found 2026-12-29; fixed by Phase A2)

A definition is added with the style ids `KnownStyles.xml` uses. Word in other languages writes other ids: a German document's
Normal has the id `Standard`, and its Normal Table `NormaleTabelle`. There `w:basedOn w:val="Normal"` names nothing.

Measured on docx4j's `numPicBullet-word2019-pict.docx`, a German Word document, with its Normal set to 18 pt:

| Paragraph set to | Size read | Why |
|---|---|---|
| Quote, which the document defines as `Zitat` | 18 pt | based on the document's Normal |
| List Bullet, added | 12 pt | based on nothing |
| Body Text, added | 12 pt | based on nothing |

0.1.0 and 0.2.0 add the definition the same way. Word's save then drops the `basedOn` (round `cr047-c`). A Table Grid added
there has its margins today, because 17.3.9's definition states them. Word 365's states none, so Phase B without this fix
would leave a table with no margins in every such document.

**A second style of the same name, which redraws the document's own text.** Some routes look for the English id only, find
nothing, and add the definition beside the document's own style of that name. Word merges the two, and the
later in `styles.xml` is the definition kept (round `styleids-w1`, t1 to t3, 2026-12-29). Ours is added last. So text the edit never
touched changes its look. On the same German document, given German-id styles for comments, a table grid and a bullet:

| Route | Adds a second |
|---|---|
| `insert_comment` | annotation text, annotation reference |
| `start_new_list` | List Paragraph |
| `paragraph.style_built_in = ...`, and `paragraph.style = "Heading2"`, by id | the style named; for Normal, the document's whole body text |
| `ensure_style(package, id)` | the style named |
| `paragraph.style = "Heading 2"`, by name; a Markdown import; the facade; a control's placeholder | none |

0.1.0 and 0.2.0 have this too. docx4j's `activateStyle` had it, with a second default Normal added by the chain (d1).

## 2. What docx4j did

Its CR-103 has the Word rounds (ks1 to ks4, build 16.0.20326.20440). All three files come from one Word save.

| File | Holds | git blob | sha256 |
|---|---|---|---|
| `KnownStyles.xml` | 413 styles, `docDefaults`, 376 latent styles | `41056aa4c02484aa` | `b4b4a9b79ceac26f` |
| `styles.xml` | 23 styles (the 22 here, plus No List), the same defaults | `ba2619c6a17f3ea9` | `512c583ce1872155` |
| `KnownNumbering.xml` | 13 `abstractNum`s and `num`s, numIds 1 to 13 | `fd358086f9ce95ab` | `6184cc3ce8a2bf9e` |

- **The defaults** are Word 365's: 12 pt, 8 pt after, line 278, kern 2, standard ligatures, with docx4j's `en-US` kept.
- **Header and Footer** have A4 tab stops, 4513 and 9026.
- **A list style brings its list:** a copy of its definition at the document's next free ids, and the style pointed at it.
- **17.3.9's pair** is kept in a folder `docx4j-17.3.9/`, with no `KnownNumbering.xml`, so choosing it copies no lists.

## 3. Phase A: an added style never joins a list of the document's

`_reconcile_style_numbering` stops looking at what the document's numIds hold, because a numId in `KnownStyles.xml` never
means the document's own list:

- a List Bullet or List Number style always gets a new list, as it does today where the numId is undefined;
- any other style's `w:numPr` that names a list is dropped. Two name none and are kept: Subtitle's, which has a level and
  no numId, and TOC Heading's numId 0, which turns off the numbering it would inherit from a numbered Heading 1.

A style the document already defines is still never touched, so a document saved with the defect keeps it.

### 3.1 Phase A2: an added style is based on the document's own styles, and never added twice

**One rule, shared with docx4j** (agreed with its session, 2026-12-29): the document's own version of a built-in style is
the one with the built-in's stored `w:name`, in any case, and its `w:type`. Its id is never evidence.
- **A custom style doesn't match, unless the built-in's own definition is custom.** The 40 Char styles in `KnownStyles.xml`
  are: "Heading 1 Char" is `w:customStyle="1"` in Word's own files.
- **A name is taken up to its first comma**, so "heading 2,h2" is the document's heading 2. This is a choice, not Word's
  reading (below): it keeps a second "heading 2" out of the document.

What follows from it:

- Every route that takes a built-in's English id looks for the document's style by that rule first, and uses its id.
- The ids in an added definition's `w:basedOn`, `w:link` and `w:next` become the document's ids for those styles. Where the
  document has no such style, the id is left as it is, as today, until Q4 is decided.
- A linked Char style is found through its paragraph style's own `w:link`: German Word names it `Überschrift 2 Zchn`.
- Where the English id belongs to another style, the added one takes a new id, as Word's save does (`TableNormal1`).

**What Word does**, read from round `styleids-w1` (the docx4j session's, run on the user's word there; results in
`~/claude-scratch-archive/docx4j/styleids-w1-results/`) and docx4j's rounds `normal-default` and `style-fallbacks`:

| Question | Word | Case |
|---|---|---|
| Name or id? | the name | wnd04, wnd05, q4 |
| The name in another case ("Heading 2", "Caption", "normal") | the built-in | p1, p2 |
| A custom style of the name | not the built-in | wcs02, wcs03, wnd02 |
| The name on another `w:type` | not the built-in: renamed "Heading 21", custom | p4 |
| Two of one name | merged: paragraphs on either id take the last definition, and the save has one style | t1, t2, t3 |
| A name with a comma, "heading 2,h2" | not the built-in: custom, named "heading 2" with the alias h2, and given no outline level, where "heading 3" with a `w:aliases` is given one | p3 |
| `basedOn` naming nothing | drawn from the document defaults, and dropped on save | q1 |
| `basedOn` the document's own id | followed, and kept | q2 |
| Word 365's Table Grid based on nothing, and on `NormaleTabelle` | margins of 0, and of 108 | q3, t5 |

`is_built_in_normal_table` and the default paragraph style's rule (CR-047) match the name exactly, and should ignore case
too. No name with a comma was found in the ports' fixtures.

## 4. Phase B: the files

1. **The resources.** The three files are copied as docx4j has them; they are already UTF-8. All three parse here with
   nothing skipped. `NOTICE`, `resources.py`'s docstring and `release_check.sh`'s list of files follow.
2. **The list styles.** A style whose numId is in `KnownNumbering.xml` gets a copy of that list at the next free ids, in
   place of Phase A's list made from docx4j's default bullets. That also covers the three list styles (1 / 1.1 / 1.1.1,
   1 / a / i, Article / Section), which Phase A's rule leaves with no list. The copy keeps its `w:styleLink` and level links.
   The list is found by the style its level names (`w:pStyle`, `w:styleLink`), never by number, as core-ts does
   (`21f6540`): 17.3.9's headings name numId 3, which in `KnownNumbering.xml` is Article / Section.
3. **Reading the file.** It is 876 KB against 78 KB. Typed whole, it takes 263 ms on first use against 16 ms. So it's read
   with lxml (11 ms) and indexed by id, and only a definition asked for is parsed typed. The wheel grows by about 24 KB
   for this file.
4. **The style table.** `BUILT_IN_STYLES` grows from 171 rows to 413, written by a script from the file, so that
   `paragraph.style = "Grid Table 4 Accent 1"` works. The rows there today must come out unchanged.
5. **A new document.** `create_package` uses the new `styles.xml`. `CUSTOM_STYLE_XML` (Code Char, Source Code) stays.
6. **17.3.9's pair** is kept, chosen as Q2 decides.
7. **A definition is fitted to the document's defaults** as it's added (Q6, decided): section 5.1.

**A trial run** of the fast suite with the two style files swapped in, and nothing else changed (all then restored):

| Swapped | New failures | What they hold |
|---|---|---|
| `KnownStyles.xml` | 15, in 2 files | CR-047 Phase C's 14 pt bold Heading 1; Plain Table 1 having no definition |
| both | 21, in 5 files | those, and 11 pt or line 276 in a new document |

Each is a test of the old look. The slow suite and the acceptance documents weren't in the trial.

## 5. Where the new definitions meet other work

- **A table style's cell margins (Q5, decided).** 17.3.9's Table Grid states 108 twips. Word 365's table styles state none
  and take them from Normal Table. In a document with no Normal Table, Word then gives them 0. So an added table style is
  based on the document's Normal Table, whatever its id (section 3.1). Where there is none, 108 left and right and 0 top and
  bottom are written into the added definition, and its `w:basedOn` is removed.
- **Documents with other defaults (Q6, decided: as Word does).** Section 5.1.
- **CR-047 Phase C** holds either way. The part it adds takes only the definition, never the file's `docDefaults`.
- **The language policy.** The new `styles.xml` states `en-US`, as today's does. `create_package(language=...)` is that
  policy's own work, not this CR's.

### 5.1 Fitting a definition to the document's defaults (Q6)

Word holds a built-in style by the look it gives, and writes what differs from the document's defaults. docx4j's rounds ks2
(11 pt, 10 pt after, line 276) and ks4 (12 pt, 8 pt after, line 278) each made Word write all 413 built-ins. Comparing the
two saves (2026-12-29), **32 definitions differ**. docx4j's CR-103 names only Heading 3 and the Index and TOC levels, and
copies ks4's form into every document.

| Styles | In the 11 pt save | In the 12 pt save | So Word holds |
|---|---|---|---|
| Heading 3 and its Char, Normal (Web), Envelope Address, Message Header and its Char, TOA Heading | 12 pt stated | no size | 12 pt |
| Subtitle and its Char | no size | 11 pt stated | 11 pt |
| Quote, Subtitle | 8 pt after stated | no spacing after | 8 pt after |
| Caption | no spacing after | 10 pt after stated | 10 pt after |
| Body Text First Indent and First Indent 2 | 10 pt after | 8 pt after | the default spacing after |
| TOC 2 to 9, Index 1 to 9, Table of Authorities | 220 twips a level | 240 twips a level | the default size, a level |
| Block Text, Subtitle and its Char | `minorEastAsia` stated | not stated | the `minorEastAsia` face |

**The design.** A script writes these 32 as a committed table from the two saves. `ensure_style` states each value where the
document's defaults differ from it, and leaves it out where they agree. The defaults are read through CR-047's
`DocumentDefaults`, so a document that states none counts as 12 pt. This is a departure from docx4j, to be recorded in
CR-002 section 12.3.

**Not measured, so Phase 0's:**
- defaults other than these two: 10 pt or 14 pt, and other spacing;
- whether an indent follows the defaults' size or Normal's own, where Normal states one. One Word-made fixture, with 10 pt
  defaults and a 12 pt Normal, has TOC 3 at 480, which suggests Normal's.

## 6. Not ported

- `Inspect`'s fix (`3de8d48c5`), the PDF tests, and `anon.Names`: this package has none of the three.
- docx4j's deep copy of an activated style: `ensure_style` always made one.

## 7. Phases

- **Phase A.** Section 3, with tests over a document that has its own lists 1 to 5. No Word check of its own: Phase C
  covers it. It can go in the next release without Phase B.
- **Phase A2, done 2026-12-29** (section 12; Q4's linked style, section 13). Section 3.1, with tests over a German Word document. Like Phase A it changes no style's look in an English
  document, and can go in the next release without Phase B. It mattered most of the phases then left: a comment or a list
  added to a German document could change how its other comments and lists looked.
- **Phase 0, a Word round** (`cr051-0`), on the user's word. ks2's method, Word writing every built-in, over documents with
  10 pt and 14 pt defaults, other spacing, no defaults, and a Normal with a size of its own. It fixes section 5.1's rule.
- **Phase B, after Phase 0.** Section 4: the files, the lists, the style table, the fitting and the old pair, then the
  tests, readme examples and user docs that hold the old look, and a CHANGELOG entry that says new documents look different
  and how to get the old look.
- **Phase C, the Word check**, on the user's word. The rebuilt acceptance documents, and a round `cr051-c`: a new document
  using the headings, Title, Subtitle, Quote and Caption; each of the 13 list styles in a document with lists 1 to 5 of its
  own; and the seven modern table styles. For Q5, Table Grid with its margins stated and no `basedOn`, over no Normal Table
  and over wcs02, where the id `TableNormal` is a custom style's. For section 3.1, a list and a table added to a German document.

## 8. Questions for the user

**Q1. Switch both files, as docx4j did?** `KnownStyles.xml` alone would leave a new document at 11 pt with Word 365's
headings. **Recommended: both.**

**Q2. How does a caller choose 17.3.9's styles?** docx4j has two `docx4j.properties` keys, which this package has no
equivalent of.
- (a) `create_package(default_styles="17.3.9")`, and `pkg.known_styles = "17.3.9"` for a loaded document, `"365"` by
  default and never saved. It follows `pkg.default_theme`.
- (b) No choice: the old pair isn't shipped.

**Recommended: (a).** A template built on the old look needs a way to keep it.

**Q3. Build Phase A on its own, ahead of the rest?** It is a defect in released versions, and it changes no style's look.
**Recommended: yes, for the next release.** *Decided 2026-12-29: yes ("build CR-051 Phase A").*

**Q4. Should an added style bring the styles it's based on, and its linked style?** docx4j adds the whole `basedOn` and
`link` chain. This package adds only the style named. What Word shows (checked 2026-12-29):
- **Word's files hold both.** Of 2,318 Word-made documents among the ports' fixtures, all 79 with TOC Heading define Heading
  1, and all 144 with Comment Subject define Comment Text. 23,002 of their 23,005 `w:link`s name a style that is defined.
- **Where one is missing, Word's save drops the `basedOn` or the link** (round `cr047-c`). The style is drawn the same, but a
  later change to Normal no longer reaches it. This happens to a heading added to a document with no styles part, which has
  no Normal (CR-047 section 14.5).

**Recommended: add both chains, with Normal and Default Paragraph Font where the document lacks them, but never Normal
Table.** Normal and Default Paragraph Font state no formatting, so adding them should change nothing, which Phase C's round
would check. Adding Normal Table changes the cell margins of every table with no style. *(Revised 2026-12-29: this had
left out the linked style, Normal and Default Paragraph Font, which wasn't from Word's behaviour.)*

**Decided in part 2026-12-29: "add the linked character style".** Done, section 13. The other half, the styles an added one is
based on, is open. In 17.3.9's file it concerns two kinds of document: one with no Normal or Default Paragraph Font, such as
one with no styles part; and any document given TOC Heading (based on Heading 1), Comment Subject (on Comment Text), Body
Text First Indent or Body Text First Indent 2 (on Body Text and Body Text Indent), without the style named.

**Q5. A table style where the document has no Normal Table.** None of Word 365's 246 table styles states cell margins; each
takes them from Normal Table. Without one, Word gives the table margins of 0, with its text against the border (`grid365`,
CR-047 section 14.5). Today's Table Grid states 108 twips, and Word draws them (`grid`).
- (a) Add the style as Word wrote it. A Markdown table added to such a document would lose its margins.
- (b) Write Normal Table's margins into the definition being added, and remove its `w:basedOn`.
- (c) Add Normal Table too, as docx4j does. That changes the margins of the document's own unstyled tables, from 10 to 108.
- (d) Add Normal Table, and write onto each existing table the margins it has today. This is what Word's save does: in 15 of
  the 16 test cases with no Normal Table and an unstyled table, it wrote 10 left and right onto the table.

**Decided 2026-12-29: (b) ("Q5 as recommended").** The user asked why not as Word does, and had a Fable agent consider it.
It chose (b) too, at about 80% confidence:
- (d) is what Word does on opening and saving a whole document, which CR-047 Q8 already declined for an edit. Both draw the
  same, and Word does it itself at its next save.
- (d) changes tables nobody edited, and a table missed in a header or a text box would move. Adding Normal Table would also
  give a base to any table style with a dangling `basedOn="TableNormal"`, as Pandoc's has. (The agent reasoned this from the
  files and didn't test it.)
- **The `w:basedOn` goes**, which was the agent's correction. Word drops it anyway, and in 5 of the 195 fixtures with no
  Normal Table the id `TableNormal` is another style's, whose margins the added style would take.

The resolver should read 0 for a table style that states no margins over no Normal Table. It reads none today.

**Q6. Adjust Heading 3 and the TOC and Index indents to the document's defaults, as Word does?** Recommended: no, as
docx4j. **Decided 2026-12-29: yes ("Q6 as Word does").** Section 5.1 has the rule, which covers 32 styles, more than the
question named.

## 9. Risks

- **The changed look** is the purpose, and Q2 keeps a way back. Code that relies on a new document being 11 pt will notice.
- **Word's built-ins change between builds.** The files record build 16.0.20326.20440.
- **A later docx4j change to the files** has to be copied here again; the hashes in section 2 say which version is held.

## 10. Sources

- docx4j `docs/developer/change-requests/CR-103-known-styles-as-word-365-writes-them.md`, and `d517fc0d3`.
- This repository: `model/content/styles.py`; CR-003 sections 14.9 and 20.9; CR-047 sections 13 and 14.
- `docs/language_policy_across_ports.md` in docx4j-portfolio.

## 11. Phase A: implementation notes (2026-12-29)

`_reconcile_style_numbering` (`model/content/styles.py`) no longer looks for the numId in the document. A List Bullet or
List Number style always gets a new list, any other named list is dropped, and Subtitle's and TOC Heading's `w:numPr` are
kept. Every route that adds a style goes through it: `Paragraph.style`, a Markdown import and the python-docx facade.

- **In section 1.1's document** the two headings now read with no number, and List Bullet with a bullet from a fifth list.
- **The three list styles** (1 / 1.1 / 1.1.1, 1 / a / i, Article / Section) lose their list in every document, where they
  had taken the document's lists 1 to 3. Phase B gives them Word's.
- **A document that already holds the defect keeps it.** Its style is defined, so nothing is added.

**Tests:** `tests/content/test_known_style_lists.py`, 24 over a document with 14 lists of its own, one more than the
highest numId `KnownStyles.xml` names. They hold all nine headings, the ten list paragraph styles, every known style with a
`w:numPr` in one document, the document's own lists going on as before, Markdown, the facade and a trial. 22 fail on the
old code; the other two hold what was already right (a heading the document defines and numbers itself; the trial).

The whole suite: 14,179 passed, 8 skipped, 6 xfailed, 2 failed. One is the known
`test_office_js_subset.py::test_the_script_would_write_what_is_committed`. The other is a timing,
`test_performance.py::test_the_list_check_leaves_the_parse_within_ten_percent`, on a machine under load (load average near
20): it failed the same way without the change, which doesn't touch the parse. The acceptance documents are canonically the
same before and after (17 artefacts, 0 differ).

**No Word check of its own.** What it writes, a heading with no `w:numPr` and a list style over a list of its own, is what
acceptance documents 5, 6 and 11 hold, which passed in Word (CR-003 section 20.9). Phase C covers a document with lists.

**The other engines.** docx4j fixed this in CR-103. docx4j-core-ts never had it, because it drops every known style's
`w:numPr`, so a List Bullet it adds has no bullet. The user calls that an issue. core-ts has confirmed it, and
that an added TOC Heading is numbered where the document's Heading 1 is (2026-12-29).

## 12. Phase A2: implementation notes (2026-12-29)

**One lookup, used by every writer** (`model/content/styles.py`). `find_own_style_id(package, "Heading2")` answers
`berschrift2` in a German document, by section 3.1's rule, and `own_style_id` answers the English id where the document has
no such style. Neither unmarshals the styles part. `ensure_style` and `define_built_in` ask it first and **return the id to
write**, which every caller now writes. `fit_definition` points an added definition's `basedOn`, `link` and `next` at the
document's styles.

- **The routes:** `style` and `style_built_in` on a paragraph, range and table; `insert_paragraph` and `insert_table`;
  comments, replies and an edited comment; lists; hyperlinks, set and removed; placeholders, in the document and in its
  glossary; Markdown; `docx4j_py.docx`.
- **Two routes section 1.3 hadn't found.** `Table.style` and `insert_table(style=)` added a second Table Grid where the
  styles part hadn't been read yet. A Markdown link, and a control's placeholder, wrote the English id beside the document's
  own Hyperlink and Placeholder Text.
- **The getters go by the name too.** `style` reads "Heading 2" and `style_built_in` "Heading2" for `berschrift2`; they read
  "berschrift2" and "Other". So what was set reads back, and `to_api_script` names a built-in in a form any document takes.
- **An id is no longer evidence.** A style of id `Heading1` named "My Heading One" isn't heading 1 to Word, so asking for
  Heading 1 now adds one, as `Heading11`. It was used as Heading 1 before (`test_markdown.py` pinned that, and is changed).
- **A list on a paragraph in `Standard`** now takes List Paragraph, as one in `Normal` does.
- **Choices the section didn't settle.** Of two styles of one name, the last is used, being the definition Word keeps. A
  reference whose id is another style's here is dropped, since the added style would follow that one. An added definition
  isn't marked default where the document has a default of its type. A linked Char style is added with a comment only where
  the text style's `w:link` would name nothing.
- **Normal and Normal Table are found in any case** (CR-047's rules in `property_resolver.py`).

**Not changed.** The text model's Markdown writer knows a quote and a list's follow-on paragraph by the ids `Quote`,
`IntenseQuote` and `ListParagraph`, as docx4j's does, so it doesn't see a German document's `Zitat`. A document that already
holds two styles of one name keeps both.

**Tests:** `tests/content/test_own_styles.py`, 36, over eight inputs of round `styleids-w1` (`tests/fixtures/style-ids/`):
fourteen routes on a German document, each adding no style and, where the route doesn't read the part, leaving `styles.xml`
byte for byte; all 171 built-ins found under made-up ids, with the names, types and custom flags held to
`KnownStyles.xml`; the whole of `KnownStyles.xml` added to a German document; p1 to p4, q1, q2 and q4; the glossary; a trial. 28 fail on
the old code (run with the new lookup's name answering the English id, as the old code did).

**The whole suite:** 14,215 passed, 8 skipped, 6 xfailed, 2 failed, the same two as section 11's. The timing passes when run
alone, with and without the change. The acceptance documents are canonically the same before and after (17 artefacts, 0
differ). An edit costs up to 0.5 ms more, over a 44 KB `styles.xml`.

### 12.1 The Word check, round `cr051-a2` (2026-12-29): passed

On the user's "yes". Word 16.0.20326.20440, through the bridge, 11 cases run twice and two controls, built with
`cf1e853`'s code: **24 of 24 opened silently, no repair and no dialog**, each a and b pair the same. Results in
`~/claude-scratch-archive/python/cr051-a2-results/`, read by `out/cr051-a2/read_results.py`. One case is the document untouched and
ten are one edit each, nine of them to a document with German Word's ids, its styles each with a look of their own.

- **No style is doubled or lost**, and none is taken for a custom one. Word's save has each style once, with every defined `basedOn`, `link` and
  `next` naming the same style, and every reference on the same text.
- **Text no edit named is drawn as before**, in face, size and colour. A comment added beside one that was there leaves both
  in the document's own Georgia.
- **An added style takes the document's Normal.** List Bullet and Body Text are drawn in its green Courier New 14 pt, and
  Caption in Courier New at its own 9 pt.
- **A taken id does no harm.** Heading 2 added as `Heading21`, beside "My Heading" of id `Heading2`, is drawn as heading 2,
  and "My Heading" keeps its look.
- **Every style set is drawn as this package reads it**, by face and size.

What else it showed:

- **This Word, in English, gives every built-in its English id on save**, and names `Überschrift 2 Zchn` "Heading 2 Char". So
  the ids in a file are those of the Word that saved it last. The reader first compared ids and failed every German case; it
  now compares names, and a linked character style by its partner.
- **Word drops a `w:link` that names nothing**: heading 3's, Body Text's and the added heading 2's, whose Char styles aren't
  added. That is Q4.

### 12.2 docx4j's version of the rule, compared (2026-12-29)

docx4j pushed its half the same day (`c983ea346` and `a7cf54ad5`, for 17.3.10). Two of its cases were wrong here:

- **A name with a comma is used only where there is no other.** In a document with both "heading 2" and a later
  "heading 2,h2", `_own_id` answered the second, which Word doesn't read as its heading 2 (p3). It now answers the first.
- **Two ids of one name are one style to a list.** docx4j's `activateStyle` can leave a document with List Bullet under two
  ids, and the list's level names one of them. Word bullets both (round `styleids-w3`, g2, docx4j's). This package read the
  other as having no bullet, in the text model and the list readers. `Emulator.is_same_style`, docx4j's
  `PropertyResolver.isSameStyle`, takes two styles of one type and `w:name`, neither custom, as one. A reading only: it
  changes no file.

One case differs, and is left. For a built-in that is its type's default, such as Normal, docx4j also takes the document's own default
of that type, whatever its name. Here the name decides, so in a document whose default style isn't named Normal, an added
heading's `w:basedOn` names nothing. That belongs with the open half of Q4. docx4j's guard against a copy based on itself has no
counterpart, since this package never copies a document's style under a second id.

**Tests:** seven more in `tests/content/test_own_styles.py` (48 in all), three of which fail on the old code, over g2, copied
to `tests/fixtures/style-ids/`. The whole suite: 14,228 passed, 8 skipped, 6 xfailed,
1 failed, the known `test_office_js_subset.py` one.

## 13. Q4's linked style: implementation notes (2026-12-29)

On the user's "add the linked character style". `ensure_style` (`model/content/styles.py`) now adds a linked style with its
partner, each linked to the other. Before, an added Heading 1 named `Heading1Char`, which nothing defined, and Word dropped
the link on save (sections 8 and 12.1).

- **It works from either side.** Asking for `Heading1Char` brings Heading 1: they are one linked pair in Word.
- **A partner the document has is linked to, not added**, whatever its id. Where a partner's English id is another style's,
  the partner takes a new one, and the link names it.
- **It covers the 40 pairs in 17.3.9's `KnownStyles.xml`**, by every route that adds a style. Phase B's file goes through
  the same code.
- **A style the document already has is left alone**, its link too, even one that names nothing. So a comment no longer adds
  Comment Text Char beside a Comment Text that is there.
- **A document with no styles part** is given the pair (CR-047 section 14 said the one style). The Char style is based on
  Default Paragraph Font, which such a document lacks, as Heading 1 is on Normal: the open half of Q4.

**Tests:** five more in `tests/content/test_own_styles.py` (41 in all): the pair from either side, live and saved; all 40
pairs; a partner the document has; a partner's id taken. `tests/content/test_styles_part_added.py` now expects the pair.

**The acceptance documents:** nine of the 17 change, only by the Char styles they lacked (`5`, `6`, the three `8`s and the
four `12`s), and none of the 17 names a style nothing defines any longer. **The
whole suite:** 14,221 passed, 8 skipped, 6 xfailed, 1 failed, the known `test_office_js_subset.py` one.

### 13.1 The Word check, round `cr051-q4` (2026-12-29): passed

On the user's "yes". Word 16.0.20326.20440, through the bridge: acceptance documents 5, 6, 8 and 12, three styles added to
the German document, and Heading 1 in one with no styles part, each with the change and without it, run twice, and two
controls. **26 of 26 opened silently, no repair and no dialog.** Results in `~/claude-scratch-archive/python/cr051-q4-results/`, read by
`out/cr051-q4/read_results.py`.

- **The page doesn't change.** With the change and without it, each document has the same words at the same places, in the
  same faces. The portfolio session, which ran the round, also compared the pages at 150 dpi: the same pixels.
- **Both styles and the link are kept.** In Word's saves of the new files each linked style names its partner, and the
  partner names it back. Without the change Word dropped the link, as in round `cr051-a2`.
- **The Char styles keep their formatting**, 44 pairs compared (`out/cr051-q4/char_formatting.py`). Word rewrites only the
  RGB stored beside a theme colour, to the document's theme's, as it does in the paragraph styles.
