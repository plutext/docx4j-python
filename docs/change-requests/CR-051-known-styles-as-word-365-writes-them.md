# CR-051: The built-in styles, a new document's styles and the list styles' lists as Word 365 writes them (docx4j CR-103)

**Status:** Proposed 2026-12-29, on the user's "write a CR porting docx4j's CR-103". **Phase A done 2026-12-29** (section
11), on the user's "build CR-051 Phase A", which decides Q3. Phases B and C are proposed; Q1, Q2 and Q4 to Q6 (section
8) are the user's.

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

## 4. Phase B: the files

1. **The resources.** The three files are copied as docx4j has them; they are already UTF-8. All three parse here with
   nothing skipped. `NOTICE`, `resources.py`'s docstring and `release_check.sh`'s list of files follow.
2. **The list styles.** A style whose numId is in `KnownNumbering.xml` gets a copy of that list at the next free ids, in
   place of Phase A's list made from docx4j's default bullets. That also covers the three list styles (1 / 1.1 / 1.1.1,
   1 / a / i, Article / Section), which Phase A's rule leaves with no list. The copy keeps its `w:styleLink` and level links.
3. **Reading the file.** It is 876 KB against 78 KB. Typed whole, it takes 263 ms on first use against 16 ms. So it's read
   with lxml (11 ms) and indexed by id, and only a definition asked for is parsed typed. The wheel grows by about 24 KB
   for this file.
4. **The style table.** `BUILT_IN_STYLES` grows from 171 rows to 413, written by a script from the file, so that
   `paragraph.style = "Grid Table 4 Accent 1"` works. The rows there today must come out unchanged.
5. **A new document.** `create_package` uses the new `styles.xml`. `CUSTOM_STYLE_XML` (Code Char, Source Code) stays.
6. **17.3.9's pair** is kept, chosen as Q2 decides.

**A trial run** of the fast suite with the two style files swapped in, and nothing else changed (all then restored):

| Swapped | New failures | What they hold |
|---|---|---|
| `KnownStyles.xml` | 15, in 2 files | CR-047 Phase C's 14 pt bold Heading 1; Plain Table 1 having no definition |
| both | 21, in 5 files | those, and 11 pt or line 276 in a new document |

Each is a test of the old look. The slow suite and the acceptance documents weren't in the trial.

## 5. Where the new definitions meet other work

- **A table style's cell margins (Q5).** 17.3.9's Table Grid states 108 twips. Word 365's table styles state none and take
  them from Normal Table. In a document with no Normal Table, Word then gives them 0.
- **Documents with other defaults (Q6).** Word adjusts a few definitions to the document's defaults when it writes them:
  in an 11 pt document, Heading 3 states 12 pt and each TOC and Index level is indented 220 twips, not 240. docx4j copies
  the 12 pt form everywhere. There Heading 3 reads 11 pt, as it does today.
- **CR-047 Phase C** holds either way. The part it adds takes only the definition, never the file's `docDefaults`.
- **The language policy.** The new `styles.xml` states `en-US`, as today's does. `create_package(language=...)` is that
  policy's own work, not this CR's.

## 6. Not ported

- `Inspect`'s fix (`3de8d48c5`), the PDF tests, and `anon.Names`: this package has none of the three.
- docx4j's deep copy of an activated style: `ensure_style` always made one.

## 7. Phases

- **Phase A.** Section 3, with tests over a document that has its own lists 1 to 5. No Word check of its own: Phase B's
  covers it. It can go in the next release without Phase B.
- **Phase B.** Section 4: the files, the lists, the style table and the old pair, then the tests, readme examples and user
  docs that hold the old look, and a CHANGELOG entry that says new documents look different and how to get the old look.
- **Phase C, the Word check**, on the user's word. The rebuilt acceptance documents, and a round `cr051-c`: a new document
  using the headings, Title, Subtitle, Quote and Caption; each of the 13 list styles in a document with lists 1 to 5 of its
  own; and the seven modern table styles.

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

**Q4. Should an added style bring the styles it's based on?** docx4j adds the whole `basedOn` and `link` chain. This package
adds only the style named. Seven definitions are based on another that a document may lack (TOC Heading on Heading 1, Body
Text First Indent on Body Text, Comment Subject on Comment Text and so on), and they lose that formatting.
**Recommended: add the `basedOn` chain, but never Normal, Normal Table, Default Paragraph Font or No List.** Adding Normal
Table would change the cell margins of every table with no style. The linked style stays out, as now.

**Q5. A table style where the document has no Normal Table.** None of Word 365's 246 table styles states cell margins; each
takes them from Normal Table. Without one, Word gives the table margins of 0, with its text against the border (`grid365`,
CR-047 section 14.5). Today's Table Grid states 108 twips, and Word draws them (`grid`).
- (a) Add the style as Word wrote it. A Markdown table added to such a document would lose its margins.
- (b) Where the document has no Normal Table, write Normal Table's margins (108 left and right, 0 top and bottom) into the
  definition being added.
- (c) Add Normal Table too, as docx4j does. That changes the margins of the document's own unstyled tables, from 10 to 108.

**Recommended: (b)**, which keeps what this package writes today. *(Revised 2026-12-29: before the round this recommended
(a).)* Whichever is chosen, the resolver should read 0 there. It reads none today.

**Q6. Adjust Heading 3 and the TOC and Index indents to the document's defaults, as Word does?** **Recommended: no, as
docx4j.** Heading 3's size in an 11 pt document stays what it is today, and an indent differs by 1 pt a level.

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
