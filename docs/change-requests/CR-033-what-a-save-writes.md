# CR-033: What a save writes --- the session's findings recorded on every save (repair policy P6), a save that would lose what Word's save keeps refused unless the caller accepts the loss, and Word's repairs of a relationships part read under `repair: word`

**Status:** Decided 2026-11-09, every question as recommended (the user: "update CR-033 as per your
recommendations, including the portfolio-wide context"), after the user had the question of section 3.3 put to docx4j,
core-ts and the portfolio ("regarding 'Which repair value lets a save go ahead when content was skipped' ask the other
engines and portfolio for their view"). Rewritten the same day for WD 0.102 and 0.103 and for those three views.
**Phase 0 done 2026-11-09** (the user: "do CR-033 phase 0"): the `unmeasured-repeats` round ran, 34 jobs silent, and
this package now reads its children as Word does (CR-039 section 9.13). **Phase A done 2026-11-09** (the user: "do
CR-033 phase A"; section 10). **Phase B done 2026-11-09** (the user: "do phase B"; section 11). **Phase C done
2026-11-09** (the user: "do phase C"; section 12). **Phase D done 2026-11-10** (the user: "do CR-033 Phase D";
section 13). **Phase E closed, not built, 2026-11-12** (the user: "keep refuse; close Phase E"; section 4.7): D10's count found
the shapes `repair="word"` reads in 9 of 3,242,806 real documents, so `refuse` stays the default. Phase F not built. **Q7's Word check ran 2026-11-10** (the user: "CR-033 please do Q7 Word check"; section 14): Phase C's saves and Phase D's of `broken-part-package-rels` open silently, Word reads the six cuts Phase D chose without a Word file as this package does, and Word repairs every save whose cut lost the comments part, for its comment references. Q16, the remedy, is open. **Amended 2026-12-29** (section 15): a `w:` attribute ISO/IEC 29500 declares and the model lacks is lost, not dropped, and ISO's password attributes are modelled (schema patch 9); and section 16: `w:cnfStyle`'s twelve attributes are modelled (schema patch 10), so that a changed part holding them is no longer refused. **Amended 2026-12-31** (section 17): a list's custom number format is modelled (schema patch 11) and numbered as Word numbers it, so that a list can be added to a document holding one; and a level with no `w:start` is counted from 0 (section 17.2), a 0 in other alphabets, a legal-style number and a start of -1 as Word draws them (section 17.3). Proposed 2026-11-04, at the user's word ("draft CR-032 to CR-034"), and decided in part on 2026-11-05
(the user: "decisions as recommend": Q1, Q5, Q8 and Q9). Two of those four are amended here: Q1 (what the gate covers)
and Q5 (its switch).

What this CR now builds, in seven phases (section 6, about 2¾ days):
- **P6.** The default save runs the validator's walk over the parts it re-marshals and records what the session
  introduced on `last_save.introduced`, where today it records nothing. `save(check=True)` still refuses.
- **The save gate, measured against Word's save.** What a lenient load skipped and Word's own save also drops is
  written without it and recorded (`last_save.dropped`), never refused. What Word's save keeps, or what has no Word
  reading, is refused (`SaveLossError`, `save.content_lost`) unless the caller accepts the loss with
  `pkg.check_loss_on_save = False`, core-ts's switch (`last_save.lost`).
- **`repair` reads, and never opens the gate.** `duplicate_entries`, unreleased, is dropped: `repair="word"` takes its
  readings. Under `word` a relationships part in a wrong namespace is read by local name, and one not well formed as
  far as its error, each saved as Word's repaired save holds it.
- ~~**`repair="word"` as the default,** with `strict=True` keeping every refusal, once the WD's table says so.~~ Closed
  2026-11-12, not built: `refuse` stays (section 4.7).
- **A Word round** on the repeated children REQ-322 doesn't measure, such as a second `w:tcPr`.

**Depends on:**
- **CR-032** (complete): `LoadOptions(repair=)`, the `External` repair under `all`, and `duplicate_entries`, which
  Phase C drops.
- **CR-031** (complete): a relationships part in a wrong namespace or not well formed refuses the load. Phases C and D
  read both under `word`; the refusal stays at `refuse`.
- **The WD**, for Phase E alone: REQ-207's table gives `refuse` as the default. The user has the same question for
  core-ts's CR-031, asked of the engines on 2026-11-09 (section 3.6). Phases 0 to D and F wait on nothing.
- **The repair policy's P7**, amended for python by this decision (section 3.2): the gate covers what a lenient load
  skipped, except what Word's own save also drops. The portfolio records it.

## 1. Why

### 1.1 The default save says nothing of what it writes wrong (P6)

The content API refuses most misplaced content as code adds it (CR-020 Phase A). What it cannot see is left to the
validator:
- a wrong object put in a single-valued field (`p.p_pr = ...`);
- a list assigned whole;
- a table cell left without its closing paragraph;
- an out-of-range measurement.

The validator runs only under `save(check=True)` or `package.misplaced()`. The default save, `check=False`, writes all
of these silently. That is the departure the repair policy's P6 names. The user ruled the remedy, a warning on
`last_save`, together with the cost it has to pay for.

Measured 2026-11-04 at `f23bbbb` (scratchpad `p6/`; warm, medians of 9, `save(check=True)` against `check=False` on
one loaded package with its main part re-marshalled):

| document | document.xml | save | with the walk | added |
|---|---|---|---|---|
| `sample-docx.docx` | 17 KiB | 9.1 ms | 9.7 ms | +0.7 ms (7%) |
| `tables.docx` | 51 KiB | 54.5 ms | 56.7 ms | +2.2 ms (4%) |
| about 50 pages (`sample-docx.docx`'s body ten times) | 148 KiB | 57.7 ms | 64.1 ms | +6.3 ms (11%) |
| `Symbols.docx` | 772 KiB | 254.5 ms | 289.1 ms | +34.6 ms (14%) |

- **Per operation:** across a whole load, edit and save, that is about 6% on 50 pages and 8% on `Symbols.docx`.
- **A document that already holds a finding doubles its save.** One `w:ind w:left="7205001"` in the source took the
  50-page save from 57.9 to 119.3 ms, and `Symbols.docx` from 255.3 to 509.1 ms. To tell what the session introduced
  from what the file held, `check_for_save` (`validator.py:864`) parses the part's source again
  (`XmlPart.source_tree`, `xml_part.py:381`) on every save.
- **None of the 16 samples holds a finding.**

### 1.2 A save that drops what the load skipped

Probed 2026-11-09 at `4e4bcb0`. Each item below lands in `part.skipped`, and a save that re-marshals the part drops it
with nothing said:

| The part holds | `part.skipped` | Word 365 |
|---|---|---|
| `zz:x` in a `w:p` or a `w:pPr`, or `zz:a` on a `w:p`, `zz` in `mc:Ignorable` | `x`, `a` | Opens it with no message; its save drops it (check 76) |
| `w:madeUp` holding a run, in a `w:p` | `madeUp` (its tags; the run stays, CR-037) | The same |
| `zz:x` in a `w:p`, `zz` not ignorable | `x` | Can't open the file (check 76's `76e`) |
| A second `w:tcPr` in a `w:tc` | `tcPr` (the first kept) | Unmeasured then; Phase 0 found the two merged |

As first drafted, this CR refused all four by default, and Q1 called every such drop the engine's own repair. Check 76
has since shown that Word's own save drops the first two with no message (section 3.2). A gate refusing them refuses a
save Word makes without asking.

### 1.3 A relationships part Word reads only through its repair

CR-031 refuses the load of a package whose relationships part is in a wrong namespace (its section 13), or isn't well
formed (its D5). Text extraction of such a file returns nothing. Word repairs both after its prompt:
- **A wrong namespace:** every `Relationship` read by its local name, element by element (the portfolio's
  `rels-namespace` round, read by docx4j, `rn-02` to `rn-07`; WD section 8's NOTE). REQ-207 makes it one of `word`'s three readings,
  `package.relationships_namespace`, and docx4j built it at `598fe9212`. This package doesn't read it yet, so under
  `word` it still refuses where the WD says to read.
- **Not well formed:** every relationship before the break kept (WD 0.76 (3), which allows a refusal too). lxml gives
  that prefix (scratchpad `wd073/prefix.py`): on docx4j's hand-off file, a `document.xml.rels` cut after its third
  relationship, an `iterparse` keeps `rId1` to `rId3` and stops at "Premature end of data in tag Relationships", as
  Word does.

### 1.4 `duplicate_entries` and `repair` say the same thing twice

`LoadOptions(duplicate_entries="first")` reads the first of two entries of one name and the last of two `officeDocument`
relationships (`follows_word_repairs`, `load.py:302`), which is what `repair="word"` reads. Both options are unreleased.
The WD only allows an implementation to offer `duplicate_entries`; docx4j 17.3.6 has `RepairMode` alone; core-ts's CR-031
drops its `duplicateEntries` (section 3.4).

## 2. What exists here (measured 2026-11-09 at `4e4bcb0`)

- **`save_package`** (`openpackaging/save.py:102`) runs `check_before_save` (`save.py:88`) first, then writes the core
  times and runs the save hooks, then writes inside `normalised_package`. It records the check's carried findings in
  `last_save.findings`, and `checked` whether it ran. `OpcPackage.save` runs the check before it opens the sink.
- **`check_for_save`** (`validator.py:864`) walks the unmarshalled parts. A misplaced finding is always the session's;
  any other is matched against the source's, by key, from `part_findings(part, part.source_tree())`. It raises
  `SaveCheckError` for what the session introduced, and returns what the source held.
- **`XmlPart.source_tree()`** (`xml_part.py:381`) parses the part's source bytes through the part's own `_read_root`
  and `_parse`, with `_parse_settings()`: the passes of CR-030, CR-037 and CR-039 included, so it reads the source as the
  first read did.
- **`checking()`** (`save.py:69`) is the context variable that sets the default for `check=None`, off outside the test
  suite.
- **`SaveReport`** (`normalise.py:237`) has `normalise`, `normalised`, `added`, `checked`, `findings`, `times`, and
  `out_of_range` derived.
- **`part.skipped`** is per part, and `package.skipped` gathers it (`opc_package.py:417`). Each item is the fork's
  `SkippedNode` (`kind`, `qname`, `parent_qname`, `path`, `line`). The passes make theirs with `breaks.skipped_node`
  (`breaks.py:443`): CR-030's rule 2, CR-037's read-through and CR-039's merges and roots. Nothing in `save.py` reads
  `part.skipped`.
- **`LoadOptions`** (`load.py:286`) has `duplicate_entries` (`refuse`, `first`) and `repair` (`refuse`, `word`, `all`),
  with `follows_word_repairs` for the duplicate and two-main-parts checks; `TextOptions` names both (29 options).
  `strict=True` doesn't refuse what the switch reads.
- **`RelationshipsPart`** (`relationships_part.py:104` and `:116`) refuses a root not in the relationships namespace,
  and a `Relationship` child in a wrong one, from the fork's skipped report (CR-031 section 13). A part not well formed
  refuses the load through `XmlPart`'s refusal (CR-031 D5).

## 3. The portfolio's context

### 3.1 The WD (0.102 and 0.103)

- **REQ-207** names `repair` for an extractor: `refuse`, the default, keeps every refusal; `word` follows Word's repair
  where the WD states one (REQ-206's first copy, the last of two main relationships, a relationships part in a wrong
  namespace) and raises its warning; `all` may add the implementation's own repairs, which `repaired: own` marks. It
  acts at the load, and a read under it never changes the package.
- **REQ-208:** a shape the WD names as refused (REQ-318, REQ-321) is refused at `refuse` and `word`. `External` beside
  an internal relationship is refused at both (REQ-206's NOTE).
- **The options table** (WD section 10) gives `refuse` as `repair`'s default.
- The save isn't the WD's. `save.content_lost` is offered to it as R2's vocabulary (Q4).

### 3.2 The repair policy (`../docx4j-portfolio/docs/repair_policy_across_ports.md`)

- **The tiers.** 1: Word opens the file with no message. 2: Word opens it through its repair prompt. 3: Word won't
  open it.
- **P6** (decided 2026-11-04): warn on `last_save`, the source's findings cached once per part. Phases A and F.
- **P2 as R1** (decided 2026-11-04): a read-only operation reads what Word's repair would give, marked; a write that
  would lose content is refused by default; an untouched save of the source bytes is allowed.
- **P7** (decided 2026-11-05 for python and core-ts): the gate covers content a lenient load skipped. Its premise was
  that an element Word doesn't understand makes Word refuse the file. **Check 76** (core-ts's, Jason's two rounds of
  2026-11-05, 27 files) refuted that for most of it, and section 4.2 says so: "P7's gate asks more than Word does for
  tier 1 content, and in no case measured is there a Word prompt for a repair switch to answer." Its tier 1, Word
  opening with no message and its save dropping the item: anything ignorable, element or attribute, in `w:sdtPr`,
  `w:p`, `w:r`, `w:tc`, `w:b` or `w:t`; a non-ignorable attribute (`76i`); an unknown `w:` name, element (read through)
  or attribute (`76j`). Its tier 3: a foreign element not in `mc:Ignorable`, in all seven hosts tried (`76e` in a `w:p`,
  `76o` in a `w:sdtPr`, ...), and an element in no namespace in a `w:t`. **This CR amends P7 for python** (Q1 as
  amended): the gate covers what Word's save keeps, not what it drops.
- **Section 4.3** (2026-11-08): `repair: all` is a small mode. Jason: "repair: all is aimed at a class of documents
  which should be very small: anything which produces them for production/distribution purposes (ie other than as test
  cases) is buggy and ought to be fixed. Similarly, anything which produces documents which Word needs to repair should
  be considered buggy." An engine's own repair sits under `all`, so that `word` keeps meaning Word.
- **Section 5's principle:** an engine writes a load's repair as Word's own save would. Its precedent is the `w:br`
  outside a run (docx4j CR-073, core-ts CR-021, python CR-030): Word opens it with no prompt, its save holds the
  repaired form, and the engines write that form with a warning and no gate. The portfolio's view (3.3) applies it to
  the gate: a save's loss is measured against Word's save, not against the source.
- **DI-021** (`differences_between_implementations.md`): python's way past the gate was `repair`, core-ts's
  `checkLossOnSave`. It closes with Phase B (Q5 as amended).

### 3.3 The three views on the gate (2026-11-09, asked at the user's word)

The question: which `repair` value lets a save go ahead that would drop what a lenient load skipped? The four items of
section 1.2, and three options: A, `all` for everything (this CR's draft); B, Word's own drops at `word` and the rest at
`all`; C, Word's own drops not gated, only recorded and logged, and the rest at `all`.

| | Portfolio | docx4j | core-ts |
|---|---|---|---|
| What Word's own save drops with no message | C | C | B |
| What Word's save keeps but the model can't hold (1b) | Gated | (not asked) | (under B, not `word`) |
| A foreign element not ignorable (tier 3) | `all` | `all` | `all` |
| A repeat Word hasn't measured | `all`, and measure it | `all`, and measure it | `all` until measured |

- **The portfolio:** "C for what Word's save also drops, gated for what Word keeps". It split item 1 in two: an
  ignorable namespace Word doesn't understand either (1a), dropped by Word's save, so not gated; and one Word
  understands but this model lacks (1b), kept by Word's save, so a real loss. B gives `word` a second meaning, since
  tier 1 has no prompt for it to answer.
- **docx4j:** C, since gating tier 1 "makes the default `repair: refuse` refuse to save ordinary Word files"; B next;
  A worst. docx4j's `shouldContinue` drop is ungated and silent today, and would move to a report plus an `all` gate
  for tier 3 under a docx4j CR on Jason's ruling.
- **core-ts:** B, since C reverses P7 for tier 1, which core-ts's CR-025 D2 decided knowing check 76's result. Its
  refinements, taken here: (a) the tier is per measured shape, not the ignorable flag, so a non-ignorable foreign
  attribute is tier 1 (`76i`) and only a foreign element is tier 3; (b) a shape nobody has measured counts as not
  tier 1; (c) a repeat Word hasn't measured is gated until it is.
- **Then core-ts's CR-031 was revised** at Jason's word (uncommitted, his to decide): `repair` no longer touches
  `checkLossOnSave` at any value (its D6 reversed). So in core-ts no `repair` value opens the gate either, and the tier-1
  question is CR-025's: whether its gate passes tier 1 by default. That is this CR's separation (Q5, Q10).

The user's decision (2026-11-09): C, with the portfolio's split and core-ts's refinements, the gate's own switch
core-ts's (section 4).

### 3.4 What each engine does today

- **docx4j 17.3.6** (`c0a66b610`, read from the code by its session): `RepairMode` `NONE`, `WORD`, `ALL`. Its one save
  gate, `OpcPackage.refuseSaveThatLoses` (CR-075 D8), covers a relationships part read up to its break, opening at
  `WORD` (`followsWord()` is true for `WORD` and `ALL`). The `shouldContinue` drop of what JAXB can't bind is logged
  and nothing else, at every value. CR-076 reads an unknown `w:` element through with no finding (C already). CR-079
  phase 3 (`8c23c444f`) merges the five one-parent pairs as Word does (CR-039 section 9.12); an unmeasured repeat keeps
  JAXB's last copy.
- **core-ts** (`main` at 2026-11-09): a part read and not changed is copied byte for byte (CR-025 D3); a changed part
  that would lose a skipped item throws `SaveLossException` (`save.content_lost`, D2); `pkg.checkLossOnSave = false`
  writes it, each item on `lastSave.lost` (D8). An unmeasured repeat keeps the last copy, unreported. Its CR-031 (the
  repair option, proposed) now drops `duplicateEntries` (D1 reversed) and keeps `repair` off the gate (D6 reversed).
  It found a trap on 2026-11-09: its copy step re-read the source without the runtime's callbacks, so an untouched
  part holding an unknown element counted as changed and was refused. Section 4.3 keeps python clear of it.
- **python:** sections 1 and 2. For a second `w:tcPr` it kept the first copy, where docx4j and core-ts keep the
  last, so the three dropped different copies. Since Phase 0 it reads Word's merge (CR-039 section 9.13).

### 3.5 1b, measured

- **Word's saves.** All 373 Word 365 saves in the fixtures (16.0.20326.20232), every part read: nothing skipped,
  nothing failed. Their roots list `w14`, `w15`, `w16`, `w16cex`, `w16cid`, `w16du`, `w16sdtdh`, `w16sdtfl` and `w16se`
  in `mc:Ignorable`, and `wp14` in some; what they hold is in `w14`, `w15`, `w16cid` and `wp14` alone.
- **Probes** of the other namespaces' items: `w16du:dateUtc` on a `w:ins`, `w16sdtdh:storeItemChecksum` on a
  `w:dataBinding`, `w16sdtfl:formattingAllowed` on a `w:sdtPr` and `w16se:symEx` in an `mc:Choice` are read and saved.
- **[MS-DOCX] revision 23.0** (2026-08-18) lists ten Word namespaces (its sections 5.1 to 5.10). The schema copy holds
  seven. `w16` defines no element or attribute, only `CT_Extension` and `CT_ExtensionList`, used inside `w16cex` and
  `cei`. `w16cex` is `commentsExtensible.xml`, which this package keeps as a tree. The tenth is new: `cei`
  (`http://schemas.microsoft.com/office/word/2026/wordml/cei`, its section 2.14), one element, `commentEntityInfo`, in
  docx4j's understood set and not in this model.
- **The portfolio's `cei-comments` round** (2026-11-09, the user: "do the bridge save of a comment of a newer kind";
  4 jobs, silent): Word 16.0.20326.20232 writes no `cei` at all, neither the element nor the declaration, in any part,
  for a person's comment or for Office JS's comments, replies and a resolved one. Office JS's save adds
  `commentsExtensible.xml`, whose `mc:Ignorable` lists `cr` (comment reactions), and `people.xml`. This package loads
  every file of the round with nothing skipped: `commentsExtensible.xml` as a tree, `people.xml` typed. docx4j's reading
  of the spec puts `commentEntityInfo` in `commentsExtensible.xml` too.

So 1b is empty on this build, and gating it costs nothing today.

### 3.6 `repair`'s default (2026-11-09)

Jason, on core-ts's CR-031: "CR-031 says 'refuse' is the default value for the Load Option. I wonder whether 'word'
would be the better default? ask the other engines and portfolio for their opinion." Python's answer: `word`, for
these reasons:
- **0.2.0 read all three shapes** with nothing said, two of them as Word doesn't: two entries of one name as the last
  copy, an untouched save dropping the first (and, for a relationships part, the parts it named); two `officeDocument`
  relationships as the first; a relationships part in a wrong namespace as none, a save losing every part it named.
  The refusals are unreleased. Under a `refuse` default, 0.3.0 raises on files that loaded; under `word`, they load as
  Word reads them, warned, and save repaired.
- **Nothing is silent:** each repair is a warning on `package.warnings`, a log line, a text-model warning and
  `repaired: word`.
- **The save writes Word's repaired form:** one copy of each entry, one main relationship, each reloading with nothing
  said, and opened silently by Word (CR-039 section 9.7).
- **The case against:** Word asks before it repairs, and a refusal shows a producer's defect where a warning can be
  ignored.

Its conditions: `strict=True` keeps the refusals unless `repair` is given; `all` stays opt-in; the gate is separate
(Q10); and the relationships-namespace reading is built first (Phase C). The default is the WD's table's, so Phase E
waits on it.

## 4. Design

### 4.1 The session's findings on every save (Phase A; D1, Q2, Q3)

- **The modes.** `check` takes three meanings:
  - `None`, the default: walk and record;
  - `True`: walk and refuse, as now;
  - `False`, given explicitly: no walk, the documented opt-out for a caller that saves in a loop and accepts the risk.

  `checking(True)` keeps making `None` refuse for the suite.
- **The default save.** It runs `check_for_save`'s walk without raising. What the session introduced goes to the new
  `last_save.introduced` (`list[Finding]`, in part and document order), and what the source held to `last_save.findings`,
  as under `check=True`.
- **The log.** A non-empty `introduced` also logs one WARNING line on `docx4j_py.openpackaging`, as the load logs a
  skip: "save wrote 2 findings this session introduced; the first: target.misplaced at /word/document.xml: ...;
  last_save.introduced holds them".
- **`checked`.** `last_save.checked` is True whenever the walk ran.
- **The refusal.** `SaveCheckError` still comes only from `check=True`.

### 4.2 The source's findings, once per part (Phase A; D2)

`check_for_save` asks the part for `source_findings()`: the `Counter` of finding keys in its source, computed once from
`source_tree()` and kept on the part (a new slot). The source bytes never change while the package holds the store.
`ZipPartStore.reopen()`, after a save over the same path, makes the package's parts read from the new file; the cache
is dropped then, keyed by the store's identity and a reopen count. A document carrying a finding then pays one parse
of that part's source per package, not one per save.

### 4.3 The gate (Phase B; D3, Q1, Q4, Q8, Q11, Q12)

- **When it runs.** Before anything is put in the sink, beside the check, `save_package` asks each part it will
  re-marshal what writing it would drop: the items in its `part.skipped`.
- **A part read and not changed is copied** (Q8). There is no dirty tracking, so reading a part marks it for
  re-marshalling. For a part with skipped content, and only such a part, the save compares the part's marshal with
  `source_tree()`'s. Where they are equal, the source bytes are written, as for an untouched part, and nothing is
  dropped. **The re-read is `source_tree()`**, which runs the part's own `_read_root` and `_parse` with its own
  settings, so the passes read the source as the first read did. A re-read without them would count every part those
  passes repaired as changed: core-ts's trap (3.4). A test holds it on CR-037's and CR-039's files.
- **What a changed part's items are.** Each is classed by the Word file that measured its shape, as core-ts's
  refinement (a) has it, and a shape nobody has measured is lost (refinement (b)):

| The item | Word | Class |
|---|---|---|
| An element or attribute in a namespace Word doesn't understand (not in `understood-namespaces.txt`), the namespace in the root's `mc:Ignorable` (1a) | Opens with no message; its save drops it (`76a` to `76d`, `76f` to `76h`, `76k`, `ui-06`) | Dropped |
| An attribute in such a namespace, not ignorable | The same (`76i`) | Dropped |
| An attribute in `w:` that the model doesn't hold (amended 2026-12-29: nor ISO/IEC 29500; one ISO has is 1b's, section 15) | The same (`76j`) | Dropped |
| What a pass takes out as Word reads it: an unknown `w:` element's tags (CR-037), what CR-030's rule 2 takes from a `w:t`, what a later copy replaced or a later `w:sectPr` named (CR-039, REQ-322, the `ur-*` children included), a branch not taken | Word's own reading, and its save holds the same | Dropped, each pass's items listed with their Word file |
| An element or attribute in a namespace Word understands that the model doesn't hold (1b) | Its save keeps it | Lost |
| An element in a namespace Word doesn't understand, not ignorable | Won't open the file (`76e`, `76o`): tier 3 | Lost |
| What an unexpected root held (REQ-320) | No reading to copy: its save moves a header's words into the separator footnote | Lost |
| Anything else: a known element out of place, an item under a `mc:Ignorable` below the root, a second copy of a child REQ-322 still doesn't read (`w:tblGrid`, which Word's save builds again, `w:txbxContent`, `w:tcPr`'s other children) | Unmeasured, or no reading to copy | Lost |

- **Dropped** items are written without, as Word's save writes them, each on the new `last_save.dropped`
  (`list[ContentLost]`, one per part: its name, the kind `skipped`, the count, the items' names). One WARNING line
  says so. No `repair` value and no switch is needed: there is no prompt in Word to answer.
- **Lost** items refuse the save: `SaveLossError`, a `Docx4JException` with `code = "save.content_lost"` and `losses`,
  one `ContentLost` per part:

  > Saving would lose content the load skipped (part.skipped) that Word's own save isn't known to leave out: /word/document.xml: 1 item (w:tblGrid). pkg.check_loss_on_save = False writes the part without it

  (as built, section 11; first drafted as "content Word keeps", which a file Word can't open isn't)

  With `pkg.check_loss_on_save = False` the save writes, each on `last_save.lost`, with one WARNING line.
- **What the gate never refuses:** a part never re-marshalled, which is written byte for byte; a part read and not
  changed (above); an unreadable part, written byte for byte (CR-031); and what the caller removed through the API,
  which is the caller's edit, not a loss.
- **What the gate never sees:** a repair the caller chose at the load (`repair`'s readings, sections 4.4 to 4.6), which
  the load's warnings record and the save writes as read, in Word's repaired form.
- **Where each item's class comes from.** The fork's items are classed at the gate, by kind, namespace, the
  understood set and the root's `mc:Ignorable`, an unknown `w:` attribute by the model's attribute names. A pass's items
  carry their class from `breaks.skipped_node`, which takes it from the pass, the Word file named beside each call site.
- **The code** is a proposal for the WD's vocabulary (R2).

### 4.4 The switches (Phases B and C; D4, Q5, Q10, Q13)

- **The gate's switch** is core-ts's (its CR-025 D8): `pkg.check_loss_on_save`, a bool, True by default, set on the
  package; no save argument and no load option. False lets a save write what is lost, recorded on `last_save.lost`.
  DI-021 closes.
- **`repair` never opens the gate** (Q10), at any value, as core-ts's CR-031 D6 now has it. It is REQ-207's: it decides
  what a load reads. The gate decides what a save may lose.
- **`duplicate_entries` is dropped** (Q13), from `LoadOptions` and `TextOptions` (28 option names), and
  `follows_word_repairs` becomes `repair != "refuse"`. `repair="word"` reads the first of two entries (REQ-206) and the
  last of two main relationships, as `duplicate_entries="first"` did, and saves only what it read. It is unreleased, so
  nothing is deprecated; CR-032's sections 10 and 11 gain a pointer here.

### 4.5 A relationships part in a wrong namespace, read under `word` (Phase C; D5)

- **The load.** Under `word` or `all`, `RelationshipsPart` reads every `Relationship` by its local name, whatever the
  namespace of the root and of each child, as Word does (`rn-02` to `rn-07`). One warning,
  `package.relationships_namespace`, selector the part, `detail` how many were read, as docx4j's is; `repaired: word`.
- **The save** writes them in the relationships namespace, as Word's save and docx4j's do.
- **Under `refuse`** CR-031 section 13's refusal stands, its message naming `LoadOptions(repair="word")`.
- **The fixtures:** the `rels-namespace` round's files and Word's saves, copied unedited from the share's `-a` runs.

### 4.6 A relationships part read as far as its error, under `word` (Phase D; D6, Q6, Q7)

- **The load.** Under `word` or `all`, on lxml's `XMLSyntaxError` `RelationshipsPart` reads the complete
  `Relationship` children before the error, by `etree.iterparse` (scratchpad `wd073/prefix.py`), and records
  `cut = RelationshipsCut(part_name, kept, reason)`. The load carries on with those relationships.
- **The parts the lost relationships named** are never reached, so they are absent: a missing comments part reads as
  one, the property parts as WD 0.76 (1) has it (CR-034).
- **The text model** raises `part.not_read` naming the relationships part, `detail` the count kept, once.
- **The save** writes the relationships from the prefix, and the parts after the cut are not written, as Word's repaired
  save holds them. It is a repair the caller chose at the load, so the gate doesn't see it.
- **Under `refuse`** CR-031 D5's refusal stands. docx4j reads the prefix at every value and gates the save at `NONE`
  instead (3.4). The two agree on what a save may write, and differ on a read at `refuse`; a `word` default (Phase E)
  removes the difference by default.
- **A part inside an embedded package** gets the same reading, by its own load.
- **CR-031's records.** D5 and Q3 are amended where this lands, `load.py`'s docstring with them; CR-031 gains a
  pointer here.

### 4.7 `repair`'s default (Phase E; D7, Q14)

**Closed 2026-11-12, not built.** The user: "keep refuse; close Phase E". The count came back: docx4j CR-075 D10's count over 3,242,806 documents of the portfolio's corpus (`~/fidelity-cc/owed/2026-11-12/docs-cr075-d10.json`): no zip entry name given twice, four documents with two internal `officeDocument` relationships, none with an `External` one beside an internal one, and five with a relationships part in another namespace (three in Office 2007's beta namespace, `http://schemas.microsoft.com/package/2005/06/relationships`, two in `https://schemas.openxmlformats.org/package/2006/relationships`). So the 0.2.0 regression section 3.6 argued from (a `refuse` default raising on files 0.2.0 loaded) reaches about three documents in a million, and `refuse` keeps a producer's defect visible, as docx4j 17.3.6 and core-ts's CR-031 D9 do. `repair` stays `"refuse"` by default; every refusal names its `repair` value as the remedy, and `CHANGELOG.md` carries the upgrade note (`cabf70f`). The rule below is kept as designed, not built. Not measured: whether Word reads the beta namespace without a repair, as the `rn-*` round's invented namespaces were not; if it does, `refuse` is stricter than Word for those three files.

- **When.** Once the WD's table gives `word` as the default. Until then `refuse` stays.
- **Held, 2026-11-10.** Jason, in the portfolio session: "keep refuse in the WD for now, and decide on the D10 count".
  `portfolio/wd-repair-default` is deferred (registry `98f96d0`), and REQ-207 keeps `refuse`. The count is docx4j
  CR-075 D10's: the three shapes, and an `External` main relationship beside an internal one, in real producers' files,
  queued for the corpus's home copy. If the count argues for a change, the portfolio would weigh docx4j's option (b)
  beside a plain `word` default: `word` at the load, and a separate yes before a save makes a repair permanent. That
  would change this section's rule. Meanwhile every refusal at `refuse` names its `repair` value as the remedy
  (`DuplicateEntryException`, `MultipleMainPartsException`, a relationships part in a wrong namespace or not well
  formed name `repair="word"`; `ExternalMainPartException` names `repair="all"`).
- **The rule.** `LoadOptions.repair` and `TextOptions.repair` default to `None`, read as `"refuse"` under `strict=True`
  and as `"word"` otherwise; a value given is used as given. So a strict caller keeps every refusal without asking, and
  `strict=True, repair="word"` still reads Word's repairs.
- **What changes:** a load of any of `word`'s three shapes reads, with its warning, where it raised. The tests that
  expect the default refusal pass `repair="refuse"`. `all` stays opt-in, and REQ-208's refusals stand at `word`.

### 4.8 The repeated children Word hasn't measured (Phase 0; Q15)

A Word round of the one-parent round's kind (CR-039 section 9.12): one child given twice, in its parent or in two
copies of it, the first copy stating something the later leaves out and the later changing one value, so that Word's
save tells first kept, merged and last kept apart. The candidates: `w:tcPr` in a `w:tc`, `w:trPr` in a `w:tr`,
`w:tblGrid` in a `w:tbl`, `w:sdtPr` in a `w:sdt`; in one `w:pPr`, `w:tabs`, `w:shd` and `w:pStyle`; in one `w:rPr`,
`w:color`, `w:u` and `w:rStyle`; and `w:tcW` in one `w:tcPr`. Built and staged at the user's word. What Word reads goes
into CR-039 (REQ-322, `repeated.py`'s table) and moves the shape out of the last row of 4.3's table into the class
Word's reading gives it.

**Done 2026-11-09** (CR-039 section 9.13). Word merges `w:tcPr`, `w:trPr`, `w:sdtPr` and `w:u`, joins `w:tabs`, and
keeps the later of `w:tcW`, `w:shd`, `w:color`, `w:pStyle` and `w:rStyle` whole; it builds a table's grid again from the
content, so `w:tblGrid` stays in the last row. `repeated.py` reads each as Word does.

### 4.9 Not here

- **The one rule for every non-story part** (a part cut late read as its complete children before the error) is an
  open WD item, the user's. It would reach styles, numbering and settings, reverse CR-031 A2, and move the text model's
  `part.not_read` readings.
- **An `mc:Ignorable` below a part's root** is unmeasured (CR-040 section 9): its items are lost (4.3) until a round
  measures it.
- **A Word check** isn't needed for A or B: nothing new is written. C's and D's saves are ordinary output of the same
  writer; Q7 opens one anyway, at the user's word.

### 4.10 The CHANGELOG lines (Phase F, and E's own)

- **Changed:**
  - The default save runs the validator's walk over the parts it re-marshals, and records what the session introduced
    in `last_save.introduced`, with one WARNING log line. `save(check=False)` skips the walk.
  - A save that would drop content Word's own save keeps is refused (`SaveLossError`, `save.content_lost`) unless
    `pkg.check_loss_on_save = False`. What Word's own save also drops is written without it and recorded in
    `last_save.dropped`.
  - Under `repair="word"`, a relationships part in a wrong namespace is read by local name
    (`package.relationships_namespace`), and one not well formed as far as its error (`part.not_read`), where the load
    was refused.
  - ~~Phase E: `repair` defaults to `"word"`, and to `"refuse"` under `strict=True`.~~ Not built (section 4.7).
- **Added:** `pkg.check_loss_on_save`, `last_save.introduced`, `last_save.dropped`, `last_save.lost`, `SaveLossError`,
  `ContentLost`, `RelationshipsCut`.
- **Removed** (unreleased): `LoadOptions(duplicate_entries=)` and `TextOptions`' `duplicate_entries`, which
  `repair="word"` replaces.
- **Fixed:** a document carrying a validator finding no longer parses its source again on every checked save.

## 5. Tests and oracles

**Phase 0:** the round's inputs and Word's saves as fixtures in `tests/fixtures/repeated/`, a new prefix, copied
unedited, held by `test_repeated.py` as `op-*` are.

**Phase A**, `tests/openpackaging/test_save_findings.py`:
- **The routes:** a wrong single-valued field, a list assigned whole, a cell emptied, and an out-of-range value set
  under `unchecked()` each land in `last_save.introduced` on a default save, with the WARNING line, and `check=True`
  still raises.
- **The opt-out:** `check=False` records none and walks nothing; a counter on `part_findings` proves it.
- **Carried findings:** a source finding goes to `last_save.findings`, not `introduced`.
- **The cache:** a second save of a document carrying a finding parses no source (the counter), and after `reopen()` it
  parses again once.
- **The guard:** `test_performance.py` gains a guard on `Symbols.docx`'s default save, at the measured +14% with the
  suite's usual margin.
- **The suite's own saves:** every save passes through the walk, with `checking(True)` as today.

**Phase B**, `test_save_gate.py`:
- **One probe per row of 4.3's table**, with the Word file that measured it. Check 76's rows are copied from core-ts's
  `test/check76/` (`33bae48`) into `tests/fixtures/check76/`, which holds `76m`, `76n`, `76u`, `76w`, `76z` and the `76t*` files today.
- **Dropped:** the part saves without the item, `last_save.dropped` names it, and the save reloads with nothing
  skipped; where Word's save exists, the two read the same.
- **Lost:** refused, the message naming the part, the item and the switch; with `pkg.check_loss_on_save = False` it
  saves, `last_save.lost` naming it.
- **Copied:** a part read and not changed is written byte for byte, for every row, and for a part whose read went
  through CR-037's read-through and CR-039's merge (core-ts's trap).
- **Never refused:** an untouched part, an unreadable part beside it, an API removal.
- **`repair` at each value** leaves the gate as it is.

**Phase C**, `test_relationships_namespace.py`, on the `rn-*` files against Word's saves: each read under `word` as
its control, the warning and its count, the save in the right namespace reloading with nothing said, and the
refusal at `refuse`. `test_duplicate_entries.py` and `test_multiple_main_parts.py` move to `repair="word"`;
`test_texts.py` counts 28 options.

**Phase D**, `test_relationships_cut.py`, on docx4j's `broken-part-document-rels.docx` and
`broken-part-package-rels.docx` (`e2af12b74`, copied with `SHA1SUMS` as CR-031 Phase A copied `part-not-read/`),
against their Word 365 saves:
- the document's text and its comment references, the comments read as absent;
- the property fields read as CR-034 gives them;
- `part.not_read` with its count;
- refused at `refuse`; under `word`, the saved relationships are the prefix;
- a cut inside a `Relationship` element (no complete child) keeps none.

**Phase E:** the default at each `strict`, an explicit value at each, and `TextOptions` the same.

## 6. Phases

| Phase | What | Effort |
|---|---|---|
| 0 | The Word round of 4.8, staged at the user's word; its result into CR-039 | ¼ day, more if Word's reading changes `repeated.py` |
| A | D1, D2: the default save's walk and record, `check=False`'s opt-out, the per-part cache, the tests and the guard | ½ day |
| B | D3, D4: the gate, its classes and their Word files, the copy through `source_tree()`, `check_loss_on_save`, `SaveLossError`, the tests | ⅝ day |
| C | D4, D5: `duplicate_entries` dropped; a relationships part in a wrong namespace read under `word`, the `rn-*` fixtures | ⅜ day |
| D | D6: a relationships part read as far as its error under `word`, CR-031 D5 amended, the fixtures and tests | ½ day |
| E | D7: `repair="word"` as the default, `strict=True` keeping `refuse`. **Closed 2026-11-12, not built** (4.7) | ¼ day |
| F | The records: CHANGELOG, CLAUDE.md (the engine paragraph and "Nothing may be dropped silently"), `tests/README.md`, CR-020, CR-031 and CR-032 pointers, the index | ¼ day |

0 runs beside A to D. F follows D. E is closed and not built (4.7).

## 7. Risks

- **The default save gets slower:** 4 to 14% of the save on the measured documents (1.1). `check=False` is the
  documented way out.
- **A save that worked today raises:** a re-marshalled, changed part holding something Word's save keeps or never
  measured. That is rare: 1b is empty on Word 16.0.20326.20232 (3.5), and the samples' report is empty. The message
  names the switch.
- **A save that worked today drops content and says so,** where the drop is Word's own save's. It was silent before.
- **A class is wrong where its shape is measured on one file,** as several of check 76's rows are. Each row names its
  file, so a new measurement moves one row.
- **Phases C, D and E reverse refusals** CR-031 and CR-032 decided. The WD allows each reading; E waits on the WD.

## 8. Questions

| # | Question | Decision |
|---|---|---|
| Q1 | The repair policy's P7: does the gate cover content a lenient load skipped? | **Decided 2026-11-05: yes.** **Amended 2026-11-09:** what Word's own save keeps, or what has no Word reading. What Word's save also drops is recorded, not refused (4.3). |
| Q2 | `check=False` given explicitly: skip the walk, or still record? | **Decided 2026-11-09: skip it**, as a named, documented opt-out; the default `None` records. |
| Q3 | The log line as well as `last_save.introduced`? | **Decided 2026-11-09: yes, one line per save**, as the load logs a skip, so a caller who never reads `last_save` still sees it. The same for `dropped` and `lost`. |
| Q4 | The gate's code, `save.content_lost`, and `SaveLossError`. | **Decided 2026-11-09: as proposed**, sent to the WD as R2's vocabulary. core-ts's code is the same. |
| Q5 | The gate's switch. | **Decided 2026-11-05: `repair`, on the load and the package.** **Superseded 2026-11-09:** `pkg.check_loss_on_save`, core-ts's (4.4). DI-021 closes. |
| Q6 | Read a relationships part not well formed as far as its error? | **Decided 2026-11-09: yes, under `word`** (Phase D). Either reading conforms. |
| Q7 | A Word check of Phases C's and D's saves? | **Decided 2026-11-09: one, optional**, through the bridge at the user's word. **Ran 2026-11-10** (section 14): Phase C's clean; Phase D's repaired where the cut lost the comments part. |
| Q8 | A part read and not changed: copied, or refused? (core-ts's CR-025 section 2.2.) | **Decided 2026-11-05: copied** (4.3). **Amended 2026-11-09:** the comparison re-reads through `source_tree()`, the passes included. |
| Q9 | `part.skipped` as the code shared with core-ts's warning? (Its CR-025 D1.) | **Decided 2026-11-05: yes.** It fits `part.not_read` and `part.not_well_formed`. |
| Q10 | Which `repair` value opens the gate? (WD 0.102.) | **Decided 2026-11-09: none.** `repair` decides the read, the gate the save (3.3, core-ts's CR-031 D6 as revised). |
| Q11 | Is an element `mc:Ignorable` properly covers a loss? (`ui-06`.) | **Decided 2026-11-09: no, where Word doesn't understand its namespace** (1a): Word's save drops it too. Yes where Word understands it and this model doesn't (1b). |
| Q12 | A class per measured shape, and an unmeasured shape not tier 1? (core-ts's refinements.) | **Decided 2026-11-09: yes.** |
| Q13 | Drop `duplicate_entries`, which `repair="word"` reads the same? | **Decided 2026-11-09: yes**, while it is unreleased, as core-ts's CR-031 D1 now does. |
| Q14 | `repair="word"` as the default? (Jason, on core-ts's CR-031.) | **Decided 2026-11-09: yes, once the WD's table says so**, with `strict=True` keeping `refuse` (4.7). **Held 2026-11-10:** the WD keeps `refuse` until docx4j CR-075 D10's count (4.7). **Closed 2026-11-12: `refuse` stays** (the user: "keep refuse; close Phase E"), after D10's count: 9 documents of 3,242,806 (4.7). |
| Q15 | A Word round on the repeated children REQ-322 doesn't measure? | **Decided 2026-11-09: yes** (Phase 0), staged at the user's word. |
| Q16 | A save after a cut that lost the comments part is a file Word repairs (section 14). Make Word's empty comments under `repair="word"`? | **Open, the user's.** Recommended: yes, as Word's repair makes them (Phase G, about ⅜ day). |

## 9. Effort

About 2¾ days in all: 0 ¼, A ½, B ⅝, C ⅜, D ½, E ¼, F ¼. More than the 1¾ last estimated (2¼ with the prefix), for
the gate's classes and their Word files, the relationships-namespace reading, and the default. No fork change.

## 10. Phase A: implementation notes (2026-11-09)

The user: "do CR-033 phase A". Built as sections 4.1 and 4.2 have it, with these points.

- **The walk without the refusal.** `validator.save_findings(package)` returns (what the session introduced, what the
  source held) and raises nothing. `check_for_save` is it plus the refusal, as before. `save.check_before_save` returns
  a `SaveCheck(carried, introduced)`, or None under an explicit `check=False`: True, or None under `checking()`, refuses;
  None otherwise records. `save_package` puts them on `last_save.findings` and the new `last_save.introduced`.
- **The log line comes after the write.** A save can still fail in the serialiser after the check: a `R` put in
  `p.p_pr`, a misplaced finding, raises "R is not derived from PPr" when written, as it did before. A line saying "save
  wrote" before that would be wrong, so `_log_introduced` runs once the sink is finished. The tests' single-field route
  is therefore one the serialiser writes: a `PPr` in a `w:pPrChange`, declared `CT_PPrBase`, written with an
  `xsi:type` Word doesn't write.
- **Document order.** The old check listed a part's misplaced findings before its cells and values. Both lists are now
  in document order within each part, so a `SaveCheckError`'s code is its first finding in the document. No test
  depended on the old order.
- **The cache.** `XmlPart.source_findings()` keeps `validator.source_keys(part)` with the store it was read from and
  that store's `generation`, a new count on `ZipPartStore` that `reopen()` raises after a save over the package's own
  path. It hands out a copy, which the check counts down. The source tree isn't kept: a key is a tuple of strings.
- **The cost, measured.** `Symbols.docx` with its main part re-marshalled: 284.5 ms a default save against 250.0 ms
  under `check=False`, +14% (best of nine), as section 1.1 measured before it was built.
  `test_the_default_save_s_walk_costs_under_a_quarter_of_the_save` guards it at 25%.
- **The suite's own saves** go through the walk as before: `checking(True)` makes the default refuse.
- **Tests:** `tests/openpackaging/test_save_findings.py`, 14. The CHANGELOG's Changed and Fixed lines, both readmes and
  CLAUDE.md are written with this phase rather than left to F, so that a release in between says what the default save
  does.

## 11. Phase B: implementation notes (2026-11-09)

The user: "do phase B". Built as sections 4.3 and 4.4 have it, in `openpackaging/save_gate.py`, with these points.

- **Where it runs.** `save.check_before_save` runs the validator (Phase A) and then `save_gate.gate(package)`, whatever
  `check` says: `save(check=False)` skips the walk, not the gate. A loss refuses before the target is opened, as a
  `SaveCheckError` does. `SaveCheck` gains `checked` and `gate`; `save_package` writes a copied part's bytes through
  `_Saver.copied` and leaves it out of `normalised_package` (its new `skip`), so a copied part is neither re-marshalled
  nor normalised.
- **The copy is asked only of a part holding a lost item.** Section 4.3 said "a part with skipped content". But a part
  whose items are all dropped is written in Word's repaired shape, Word's own save's, as CR-030, CR-037 and CR-039
  decided, and copying its bytes would undo that for a part read and not changed. So such a part is written anew, and
  only a part that would lose something is compared and copied. `XmlPart.read_unchanged()` parses the bytes the part
  was read from (`_bytes` where set, else the source) through its own `_read_root` and `_parse` and compares marshals.
  The passes run in that parse, so core-ts's trap doesn't arise: `test_the_copy_reads_the_bytes_again_through_the_passes`
  holds a part with a read-through element, a merge and a lost item, copied byte for byte.
- **A pass's items carry their class.** `breaks.TakenAsWord`, a `SkippedNode` subclass, is what
  `breaks.skipped_node(element)` makes by default. Six call sites pass `as_word=False`, where no Word file stands
  behind the reading:
  - two tab stops at one position (`ur-*` gave none);
  - a later document's non-body children;
  - what a branch holds after what it reads;
  - what an unknown root holds beside a `w:body`;
  - REQ-320's root content;
  - what a header's or other part's branch holds beyond its root.
- **A gap this found.** A later `w:document`'s `w:background` is one of those children, and `c79-21` shows Word keeps
  it, where `repeated.py` lists and drops it. Until CR-039 reads it as Word does, the gate refuses a changed part that
  holds one, where before the save dropped it with nothing said.
- **One row more than 4.3's table.** An element in `w:` that the model doesn't hold, which no pass read through, in a
  host check 76 measured or in a `w:pPr`, is dropped: `76g`, an empty `w:madeUp` in a `w:pPr`, which CR-037's pass
  leaves to the fork, is in Word's save no more. In any other host it is lost. The fork's `parent_qname` is the parent's
  schema type (`CT_PPr`), so the gate reads the parent element from the item's path.
- **The classes, as built** (`save_gate.item_class`): a `TakenAsWord` item is dropped. An attribute is dropped if it is
  in `w:` with a local name no model class holds, or in a namespace outside the understood set; any other attribute is
  lost. An element is dropped if its namespace is outside the understood set and in the root's `mc:Ignorable` (declared
  there, REQ-323), or if it is the `w:` case above; any other element is lost.
- **The records.** `ContentLost(part_name, kind, count, items)`, `items` each name once in prefix form (`w:tblGrid`,
  `@w:madeUp`), else Clark (`{urn:docx4j:check76}opaque`). `last_save.dropped` and `last_save.lost`, and one WARNING
  line for each list that isn't empty, after the write. `pkg.check_loss_on_save` is a package slot, True, never saved.
- **The message** is reworded from the draft: "Saving would lose content the load skipped (part.skipped) that Word's
  own save isn't known to leave out: ...". A file Word can't open isn't one whose content "Word keeps".
- **What changed in other tests.** `ur-12`'s second grid, read and not changed, is now written as read, both grids
  included, and refused once edited (`test_a_second_grid_stays_as_it_was_since_word_builds_its_own`). The two check 76
  inventories count 156 files.
- **The oracle.** Word's saves of `76-control` and `76a` to `76l` but `76e` are copied unedited from core-ts's
  `test/check76/` (committed there at `30e84d8`, each matching its manifest's sha1) into `tests/fixtures/check76/`.
  core-ts keeps no sources for them, so the tests build each from its `build.mjs` definition.
- **Tests:** `tests/openpackaging/test_save_gate.py`, 47.

## 12. Phase C: implementation notes (2026-11-09)

The user: "do phase C". Built as sections 4.4 and 4.5 have it, with these points.

- **`duplicate_entries` left the load, not `TextOptions`.** Q13 said both, 28 option names. But REQ-1001 says an
  implementation MUST accept every name and value in the WD's section 10 table, and that table still lists
  `duplicate_entries` (`refuse`, `first`), though REQ-206 says only that an implementation MAY offer it. So
  `LoadOptions` has no such field, and `follows_word_repairs` is `repair != "refuse"`. `TextOptions` keeps the name,
  documented as `repair: word` to whoever loads, so there are still 29 names. The conformance adapter loads a
  scenario's `duplicate_entries: first` as `repair="word"`. If the WD drops the row, as core-ts's CR-031 D1 does for
  core-ts, the name goes here too. No caller in the MCP server used the option.
- **The reading.** `RelationshipsPart.local_names`, a new slot, is set by the load from `follows_word_repairs`, for
  `_rels/.rels` and every part's `.rels`, before the part is read. Where it is set, `_read_root` parses the bytes. A
  root whose local name is `Relationships`, in any namespace or none, has every child whose local name is
  `Relationship` rebuilt in the relationships namespace, its attributes as they were. Anything else is left out, as
  docx4j leaves it, and a `RelationshipsNamespace(part_name, count)` is the root's warning. The parse then reads the
  rebuilt bytes, so the part's tree and its save are in the right namespace. A part already right is returned as it
  was, at no cost but the parse. Bytes not well formed go to the parse unchanged, which refuses them, naming the part,
  as CR-031 D5 has it. A root of another local name is refused at every value: the WD calls it unmeasured.
- **The record.** `RelationshipsNamespace` lives in `relationships_part.py`, exported from `docx4j_py.openpackaging`;
  `load.py` can't hold it, since it imports the part. The load adds each to `package._load_warnings`, so that
  `package.warnings` lists it once, beside `DuplicateEntry` and `MultipleMainParts`. The part's parse logs it once,
  as every part warning is logged. The text model raises `package.relationships_namespace` once a part, its selector
  the part, `detail` the count, and `repaired: word`.
- **The refusal at `refuse`** is CR-031 section 13's, its message now ending 'LoadOptions(repair="word") reads its
  relationships by local name, as Word's repair does'.
- **The oracle.** The portfolio's `rels-namespace` round, copied unedited from the share's `-a` runs into
  `tests/fixtures/rels-namespace/`: `rn-00` to `rn-09`, inputs, Word's saves and text saves. Word repaired `rn-02` to
  `rn-09` (one prompt, "Word found unreadable content") and read each wrong one as its control. Under `word` this
  package reads all seven as their controls, and its saves reload with nothing said. `rn-08`, a document with no
  `document.xml.rels`, is the orphan rule, as CR-031 section 13 says, and isn't this phase's.
- **Tests:** `tests/openpackaging/test_relationships_namespace.py`, 41. The tests of CR-032's option moved to
  `repair="word"`: `test_duplicate_entries.py`, `test_multiple_main_parts.py` and `test_duplicate_entry_warnings.py`.


## 13. Phase D: implementation notes (2026-11-10)

The user: "do CR-033 Phase D". Built as section 4.6 has it, with these points.

- **The reading.** Under `local_names` (`repair="word"` or `"all"`), where `breaks.parse` meets lxml's
  `XMLSyntaxError`, `RelationshipsPart._read_root` reads the part again with `etree.iterparse` (start and end events; no
  entities resolved, no network, no DTD loaded, `huge_tree` as the package's own parsers have it) and keeps each child
  of the root whose local name is `Relationship` and whose end event came before the error. Those are rebuilt in the
  relationships namespace, as Phase C rebuilds a wrong-namespace part, and the parse reads the rebuilt bytes, so the
  part's tree, and its save, is the prefix. `RelationshipsCut(part_name, kept, reason)`, `reason` lxml's message, is the
  root's warning. A cut inside a `Relationship`, in its start tag or after the start tag of one with content, keeps
  none of it; a part cut before its first whole child keeps none. The load carries on with what was kept.
- **The record.** `RelationshipsCut` lives beside `RelationshipsNamespace` in `relationships_part.py`, exported from
  `docx4j_py.openpackaging`, frozen, `code` `part.not_read`, `detail` the count kept, with `message`, `to_dict()` and
  `__str__`. `load._note_namespace` is now `_note_repairs` and records either kind on `package._load_warnings`, so
  `package.warnings` lists it once; the part's parse logs it once. The text model's `_load_warnings` raises
  `part.not_read`, its selector the relationships part, `detail` the count, and `repaired: word`.
- **`_rels/.rels`.** Where no `officeDocument` relationship is among those kept, the load is refused with the part's
  own parse error, "Problem with part /_rels/.rels: <lxml's message>", lxml's error its cause (`load._refuse_cut`), as
  docx4j's `populatePackageRels` refuses it (its CR-075 D6), not with "No relationship of type officeDocument". At
  every value: at `refuse` it is CR-031 D5's refusal.
- **The refusal at `refuse`** is CR-031 D5's, its message now ending 'LoadOptions(repair="word") reads the relationships
  before the error, as Word\'s repair does' (`RelationshipsPart._parse`), lxml's error still the deepest cause. CR-031's
  cases 17 to 19 (`test_not_well_formed.py`) now hold the message with that ending, the refusal of every other part its
  cause.
- **The save.** The relationships part is written from the prefix. The parts only a lost relationship named are never
  reached, so they are not in the package and not written. The gate never sees the repair: the part is not in
  `part.skipped`, and `last_save.dropped` and `lost` stay empty with the main part edited
  (`test_the_gate_doesn_t_see_the_repair`). Each save reloads under the default with nothing said.
- **`[Content_Types].xml`: found and fixed for this case.** `ContentTypeManager.to_bytes` writes every `Override` the
  source held, so the save declared parts it didn't write: `/word/comments.xml` and `/word/commentsExtended.xml` after
  the document-rels cut, the three properties parts after the package-rels cut. docx4j's `buildTypes` writes every
  `Override` it read too. Where a load records a `RelationshipsCut`, it now removes the `Override` of every part it didn't
  reach (`load._drop_unreached_overrides`; one naming a relationships part is left as it is), as the load already removes
  a second main part's. A package read otherwise keeps every `Override`, an orphan's too, as CR-032 section 11 recorded
  and CR-039 section 9.7 found Word opening silently; so do the parts reached only from a second main part dropped under
  `word`. Whether a save should declare only what it writes, in general, is left open.
- **An embedded package: its own load doesn't get the option.** The engine never loads an embedded package; the text
  model does (`model/text/embedded.py`'s `_load`), with `load(data)`, the default, whatever the outer package's
  `repair`. So an embedded package or a chunk whose relationships part is not well formed is refused by its own load and
  contributes nothing (`content.not_read`, `altchunk.not_expanded`), at every outer value. Passing the outer `repair`
  through is a line, but a nested reading raises none of its load's warnings (`_load_warnings` runs at the top alone,
  "one level down there are none"), so the repair would be silent, and `repaired` would need carrying up. Not small:
  left open. A caller that loads the embedded bytes itself with `repair="word"` gets section 4.6's reading.
- **Choices section 4.6 doesn't make, each docx4j's (`readRelationshipsBeforeTheBreak`, read at `e2d51d1e2`):**
  - A whole `Relationship` with no `Id`, `Type` or `Target` before the break is left out, as docx4j leaves it ("one
    Word's reader couldn't use either"); a well-formed part's is kept, as before.
  - A cut part in a wrong namespace is read by local name as well, and records one `RelationshipsCut`, not a
    `RelationshipsNamespace` too: docx4j's one finding.
  - A root whose start tag never ended is no root, so the part keeps none and records the cut. libxml2 reports such a
    tag at the end of the data as begun, under as much of its name as it holds (`<R`), where docx4j's StAX reports no
    element; the reading tells the two apart by lxml's `ERR_GT_REQUIRED` with no event after the root's. A root of
    another local name, its start tag whole, is refused at every value, as Phase C has it. Both are unmeasured in Word.
  - Only the root's children are read, as Phase C reads them; docx4j's reader takes a `Relationship` at any depth.
- **Two refusals reworded on the way.** At `refuse`, a well-formed root of another local name no longer names
  `repair="word"`, which refuses it too; and a part both not well formed and with a wrong root is refused as not well
  formed (the parse's message, naming the option), where Phase C refused it for its root. A part whose root is right
  still pays the read of one start tag at `refuse`.
- **A difference from Word's save.** Word's repaired save of `broken-part-document-rels.docx` writes a new comments part
  holding two empty comments for the two dangling references (`word/comments.xml`, ids 3 and 2, the references
  renumbered to match). This package's save leaves `document.xml` with its two `w:commentReference`s and writes no
  comments part. No comments part is built here: Q7's optional Word check would show whether Word opens this save
  without a prompt.
- **The property fields are CR-034's.** Over `broken-part-package-rels.docx` under `fields: update` the three property
  fields keep their cached results (`TITLE_FIELD_STALE`, `COMPANY_FIELD_STALE`, `CUSTOM_FIELD_STALE`), where Word gives
  an empty title and company and "Error! Unknown document property name." (row 120's `defect (e)`). CR-034 Phase A moves
  them; `test_the_property_fields_keep_their_cached_results_until_cr_034` holds today's reading.
- **The oracle.** docx4j's whole broken-part family, 63 files, copied unedited into `tests/fixtures/broken-part/` at
  `6e6483a0f` (docx4j's latest commit touching it) by `git archive`, as CR-034 section 5.1 specifies: its README as
  `docx4j-README.md`, ours naming the commit and that CR-034 Phase A reads the same copy. `SHA1SUMS` holds the files'
  SHA-1s, as `part-not-read/`'s does, and each file's git blob id was checked against `git ls-tree 6e6483a0f` when copied.
  Rows 119 and 120 of `expected-tokens.tsv`, through the conformance harness's `verify` and the adapter's scenarios: 168
  checks (28 rows, three views, the default and the row's option), 132 as Word read the files and 36 pending, each
  named: 24 caps checks of row 119 (REQ-607, CR-029) and 12 property-field checks of row 120 (CR-034). Both rows of
  `expected-findings.tsv` hold in every view.
- **Found, and left open.** `broken-part-document-entity.docx`, a main part declaring an internal entity in a DOCTYPE
  and using it, is read here with the entity expanded (`ENTITY_EXPANDED` in the text) and nothing said, where Word won't
  open it and docx4j refuses it (REQ-801). It is CR-031's area and CR-034's copy; not this phase's.
- **What moved in other tests.** The two corpus walks that load every fixture (`test_validator.py`'s and
  `test_not_well_formed.py`'s) load the two relationships files under `repair="word"`, as Phase C's `rn-*` files are
  loaded, and the validator's allows the family's parts not well formed, as it allows `part-not-read/`'s. No test
  expected the old refusal under `word`.
- **Tests:** `tests/openpackaging/test_relationships_cut.py`, 41. The fast suite: 10,568 passed, 8 skipped (10,525 at
  Phase C). No Word round (Q7's is the user's to order).
- **lxml 6.2 (2026-12-22, `d183798`): a silent regression, fixed.** `_before_the_break` read with `etree.iterparse`,
  which since lxml 6.2.0 loses every event of the 32 KB it was reading when the parse fails in it (CR-031 section 14.3).
  A part cut at its end read as before, its error coming at the end of the parse, but one with an error inside, a tag
  mismatch after two whole relationships say, kept none of them, with a `RelationshipsCut` of 0, and no test saw it.
  It now reads through `runtime.parse_events`, 32 KB at a time, which gives every event before the error under either
  lxml and none of the `end` events lxml 6.2's `close()` makes for what a cut part leaves open; the `alone` test and
  `ERR_GT_REQUIRED` read as before. `test_an_error_inside_the_part_keeps_each_whole_relationship_before_it_as_a_cut_does`
  holds it: two kept and the cut recorded, as for a part cut there.

## 14. Q7: the Word check of Phases C's and D's saves (2026-11-10)

The user: "CR-033 please do Q7 Word check". The round `rels-repair-word-check` (`out/rels-repair-word-check/build.py` and
its `PLAN.json`, git-ignored) sent 30 files, each run twice on the bridge (`ed94a27`, Word 16.0.20326.20232). Every
pair agreed and the portfolio's control opened silently. Each save is this package's under `repair="word"`, and none
introduced, dropped or lost anything.

- **Phase C: clean.** The saves of `rn-02` to `rn-07` and `rn-09`, each untouched and with a paragraph appended (so the
  main part is written anew), 28 jobs. Every one opened silently, its text Word's reading of its source
  (`rn-*-word365.txt`) apart from the appended paragraph.
- **Phase D, `broken-part-package-rels`: clean.** Both saves opened silently, their text Word's reading of the source
  but for one line (below).
- **Phase D, `broken-part-document-rels`: Word repairs this package's save.** Both saves open with "Word found
  unreadable content", and Show Repairs lists one item, "Comments 1": the two `w:commentReference`s, with their ranges,
  whose comments part the cut lost. Word's repair writes what its repair of the source writes, a comments part holding
  an empty comment for each reference (`w:author=""`, one `CommentText` paragraph holding the `w:annotationRef`), with
  `commentsExtended`, `commentsIds` and `people` beside it. Its `comments.xml` is `broken-part-document-rels-word365.docx`'s
  but for paragraph ids and rsids. The text is Word's reading of the source.
- **The six cuts Phase D chose without a Word file (section 13): Word reads each as this package does.** Each was sent
  as built from the intact twin (`-source`, as `test_relationships_cut.py` builds it) and as this package's save. The
  intact twin's document relationships are `rId5` styles, `rId6` numbering, `rId7` settings, `rId8` comments and `rId9`
  commentsExtended.

  | Cut | Kept here | Word's reading of the source |
  |---|---|---|
  | `rr-s01`, inside the fourth `Relationship`'s start tag | 3 | styles and numbering read: the same |
  | `rr-s02`, inside the root's start tag | 0 | no styles or numbering: the same |
  | `rr-s03`, before the root | 0 | the same |
  | `rr-s04`, inside a `Relationship` with content, its end tag never reached | 1 | styles, not numbering: the same |
  | `rr-s05`, a whole `Relationship` with no `Target`, then the cut | 1 | the same |
  | `rr-s06`, a cut in a wrong namespace | 3 | the same |

  Word repairs every source and every save, for the comments alone ("Comments 1" in each list): each cut loses
  `rId8`. Its reading of each save is its reading of the source, in the text and in the parts its save writes. Where no
  numbering is read (`rr-s02` to `rr-s05`), Word labels the directly numbered paragraphs `1.` and `2.`, and where the
  styles are read (`rr-s04`, `rr-s05`) the headings their style numbers too: CR-034's default list, measured again.
- **One line differs from the user's runs, and it is the bridge's text save.** `direct language caps`, a run in `w:caps`
  with `w:lang` tr-TR, reads `ISTANBUL_LANG` in every bridge job, the sources included, where the user's UTF-8 saves read
  `İSTANBUL_LANG`. The bridge saves text as Windows-1252, which has no `İ` and writes `I` for it (the bridge's
  `docs/phase-1.md` section 9; found by the docx4j session, checked by the portfolio, 2026-11-10). It is no evidence of
  Word's casing, and row 119's oracle stands. A source and its save go through the same substitution, so every
  comparison above holds.
- **What it means.** A save after a cut whose lost relationships named the comments part writes a file Word repairs.
  The references are the main part's, as read, but the save is this package's, and saved output should open without a
  repair prompt. Nothing else was measured: a cut losing a part the main part names by `r:id` (a header, a picture, a
  hyperlink) leaves a dangling reference whose repair in Word is unknown.
- **Q16** (new, the user's) is the remedy. Recommended: under `repair="word"`, where a cut leaves comment references
  with no comments part, the load makes the comments part Word's repair makes, an empty comment for each id, so that
  the save opens silently, held to the Word saves above. It would be recorded with the cut (`RelationshipsCut`, or a
  record of its own). About ⅜ day, Phase G. The alternatives are to say so in `RelationshipsCut`'s message and leave
  the references, or to drop them, which Word doesn't. A dangling `r:id` waits for a round of its own.

## 15. ISO's password attributes, and the names `76j` never measured (2026-12-29)

Two defects found on 2026-12-29 while checking docx4j's commits since 23 December, and fixed on the user's "fix the 2
defects" (the second is CR-047 section 11.8's). They are one mistake in two places: the model's names were taken for all
the names Word knows.

**The password.** docx4j CR-088 part 1 (`6ba991b67`): `w:documentProtection` and `w:writeProtection` in ISO's form hold
the password in `w:algorithmName`, `w:hashValue`, `w:saltValue` and `w:spinCount`. The schema copy had the 1st
edition's group alone. The load skipped the four, and a save that wrote the settings part anew (a caller reading it, or
`change_tracking_mode`) kept the restriction and lost its password. A save after a text edit, a comment or a Markdown
insert doesn't write the settings part, so it kept them. The portfolio counts ISO's form on `w:documentProtection` in
132 of 3,242,806 documents, and on `w:writeProtection` in none (docx4j CR-088 section 2).

Schema patch 9 (`schemas/PATCHES.md`) is docx4j's change, exactly. Word opens a document protected in this form with its
password (docx4j CR-088 D4, measured by the user), so losing it isn't Word's reading. docx4j's password check and
its anonymiser's clearing have no counterpart here: this package neither sets, checks nor clears a protection password.

**The gate.** Section 4.3 classed "an attribute in `w:` that the model doesn't hold" as dropped, on `76j`. But `76j`
measured `w:madeUp`, a name nobody has. The same table's 1b row, a name Word understands that the model doesn't hold, is
lost. An ISO attribute missing from the model is 1b's, and the gate read it as `76j`'s: it wrote the part without it and
logged that Word's own save leaves it out too. Section 3.5 found 1b empty for the Word namespaces; it didn't ask about
`w:` itself.

`save_gate.ISO_W_ATTRIBUTES` now lists the 18 names that ISO/IEC 29500's transitional `wml.xsd` declares and the model
holds on no element. They came from comparing every type's attributes in that schema (ECMA-376's transitional copy)
with the model's. Each is lost. A name in neither is `76j`'s, dropped as before. A test holds the list to names the
model lacks, so a later patch that binds one takes it off.

| Where ISO has it | The names |
|---|---|
| `w:cnfStyle` (off the list since section 16) | `evenHBand`, `evenVBand`, `firstRowFirstColumn`, `firstRowLastColumn`, `lastRowFirstColumn`, `lastRowLastColumn`, `oddHBand`, `oddVBand` |
| `w:numFmt` (off the list since section 17) | `format` |
| `w:objectEmbed`, `w:objectLink` | `drawAspect`, `fieldCodes`, `lockedField`, `progId`, `shapeId`, `updateMode` |
| `w:charset`, `w:document`, `w:optimizeForBrowser` | `characterSet`, `conformance` (kept by the root's wildcard), `target` |

**What changes for a caller.** A changed part holding one of these, and nothing else lost, now raises `SaveLossError`
where it was written without it. A part read and not changed is still copied.

**Found, and not done: `w:cnfStyle`.** Word writes ISO's twelve on/off attributes beside `w:val` on a table's rows,
cells and paragraphs (41,958 of the 3,242,806 documents, 1.3%; docx4j CR-088 section 2). The model holds `w:val` alone.
Four of the twelve names are `w:tblLook`'s too, so the gate already called them lost, and since Phase B **a changed main
part holding one is refused**: measured here on a one-row table with a paragraph added after it. 0.2.0 wrote it without
them. The fix is docx4j CR-088's part 2 (`CT_Cnf` takes the twelve, `w:val` optional), with CR-008's `from_cnf` to read
them. docx4j hasn't built it yet. It is the user's call, and should come before the next release. *Done the same day:
section 16.*

**The tests.** `tests/openpackaging/test_protection_passwords.py`, after docx4j's `IsoPasswordAttributesTest`: both
elements, in ISO's form, the 1st edition's and both together, kept through a changed settings part, normalised or not,
with nothing dropped or lost; the four typed; a strict load and a strict fragment taking them. `test_save_gate.py` gains
two 1b rows (`w:cnfStyle/@w:oddHBand`, gone since section 16, and `w:numFmt/@w:format`, `@w:drawAspect` in its place since section 17) and the list's check. Each fails without its fix.

**No Word check was run.** The settings part is saved with the source's attributes and values, which the tests compare.

**The gates.** `generate.sh --check` byte identical. The corpus round trip clean, 50 of 50 parts. The whole suite, with
CR-047 section 11.8's fix in place: 14,116 passed, 8 skipped, 6 xfailed, 2 failed. One failure is the known
`test_office_js_subset.py::test_the_script_would_write_what_is_committed`. The other is a timing,
`test_performance.py::test_the_list_check_leaves_the_parse_within_ten_percent` (213.7 ms against a limit of 211.2),
under a load average above 5; run alone it passes three times of three, with this change and without it. Two tests that
pin the schema copy's facts moved with patch 9: the canon's integer pairs in `w:` are 219, not 217 (`w:spinCount` on the
two elements), and the defaults test knows the group's new name.

## 16. `w:cnfStyle`'s twelve attributes (2026-12-29)

Section 15's finding, fixed on the user's "yes to both" (to porting docx4j's change once committed, and to the push).
docx4j CR-088 part 2 is `56c8370a4`, local there, handed off the same day by the portfolio.

**What was wrong.** Word writes `w:cnfStyle` in two forms at once: `w:val`, a string of twelve bits, and ISO/IEC 29500's
twelve on/off attributes. The model held the first. Since Phase B, saving a changed part that holds the second raised
`SaveLossError`. That is 41,958 of the portfolio's 3,242,806 documents (1.3%), counted over the main part, headers,
footers and notes. 0.2.0 saved them without the twelve. 178 of the documents have some with no `w:val`, which lost
everything. Section 3.5's measurement missed it: none of the 373 Word saves in the fixtures holds a table with one.

**What landed.**
- **Schema patch 10** (`schemas/PATCHES.md`): `CT_Cnf` as docx4j has it. `CTCnf` gains the twelve, and the eight of them
  on `ISO_W_ATTRIBUTES` leave it, which now holds ten names.
- **The property merge** (`property_catalogue._merge_cnf` and `_is_empty_cnf`), docx4j's `StyleUtil.apply` and
  `isEmpty`: an element stating either form is taken whole, neither form merged with the other's, and one stating
  neither is empty. It had carried `w:val` alone. `w:cnfStyle` still isn't formatting (`has_direct_formatting_of`).

**Nothing keeps the two forms in step**, as in docx4j: a save writes what the source had. Word doesn't mind. In docx4j's
round `cr088-w1` it drew eleven tables by position, whichever form was wrong or missing, and its save rewrote both.

**Not ported: the reading.** docx4j's `TableStyleConditions.fromCnf` has no counterpart here until CR-008, whose
section 3.1 now has docx4j's rule and the corner bits' order.

**The tests** are `tests/openpackaging/test_cnf_style.py`, after docx4j's `CnfStyleAttributesTest`, over its
`attributes-only.docx` (`tests/fixtures/cnf-style/`): both forms on a row, a cell and a paragraph kept through an edit,
normalised or not, under a strict load; each attribute alone kept with no `w:val` added; the merge. docx4j's Strict case
isn't here, since this package reads no Strict document. Also run, and not kept as a test: an edit of each input and each
Word save of round `cr088-w1` (`~/claude-scratch-archive/docx4j/cr088-w1-results/`) but the Strict input. Every
`w:cnfStyle` was kept, Word's own 48, 80 and 48 in its saves of p03, p04 and p09 among them.

**Found, and not done: a custom number format.** Word writes `w:numFmt w:val="custom"` inside an `mc:AlternateContent`
in a `w:lvl`. At most 1,138 of the portfolio's 3,242,806 documents have a custom format, 0.04% (its count of
2026-12-29; docx4j CR-088 section 2's 2,098 is of levels, not documents). The model has no place for the element there, so the
load skips it and the gate calls it lost. A text edit saves, since the numbering part isn't changed. An edit that
changes the numbering part, such as a Markdown list, is refused (measured on Word's save of p05). It is docx4j CR-088's
part 3, being built there. *Done on 2026-12-31: section 17.*

**No Word check of this package's saves was run.** Each `w:cnfStyle` is written with the source's attributes, and Word
opened docx4j's saves of the same shapes silently (round `cr088-w3`).

**The gates.** `generate.sh --check` byte identical; the corpus round trip clean, 50 of 50 parts; the fast suite 12,013
passed, 8 skipped, 6 xfailed, 1 failed, the known `test_office_js_subset.py::test_the_script_would_write_what_is_committed`;
the slow suite 2,120 passed, 1 skipped.

## 17. A list's custom number format (2026-12-31)

Section 16's finding, fixed on the user's "yes" (2026-12-30). The port of docx4j CR-088 part 3, `6ccfaaa53`, with
`936cc3ccb` (`japaneseCounting`), both pushed there and in its 17.3.10.

**What was wrong.** Word can number a list `001, 002, 003, ...`, or in Greek numerals, by a `w:numFmt w:val="custom"` whose
`w:format` holds that text. It writes it in an `mc:AlternateContent` in the `w:lvl`: a Choice `Requires="w14"` with the custom
format, and a Fallback with `decimal`. The model had no place for the element there, for the attribute, or for the value.
- **An edit that changed the numbering part was refused** (`SaveLossError`): adding a list, by Markdown or
  `start_new_list`, or changing a level's indent. A text edit saved, the part being copied. 0.2.0 has no gate, and writes such a
  part without the number format.
- **The labels were plain decimal**, `1.` where Word shows `001.`, in `list_string`, the text model and every export.
- At most 1,138 of the portfolio's 3,242,806 documents have such a format (0.04%). By format, in documents: `α, β, γ, ...` 932,
  `001, 002, 003, ...` 74, the Turkish alphabet 55, the Bulgarian 32, the other Greek and padded ones 44. Many define the
  level and never use it (docx4j CR-088's sample).

**What landed.**
- **Schema patch 11** (`schemas/PATCHES.md`): `Lvl.alternate_content`, `NumFmt.format`, `NumberFormat.CUSTOM`, `BAHT_TEXT` and
  `DOLLAR_TEXT`. `w:numFmt` is docx4j's 62nd root element in a branch (`root_elements.json`, derived again), so the two branches'
  are typed. Both are kept, in either load mode. `mce_preprocess` leaves the Choice's, bare, which Word reads alike.
- **`ListLevel`** reads the `w:numFmt` Word reads: the level's own, else that of the branch Word takes. `custom_format` is its
  `w:format`. `num_fmt_of(lvl)` (`model/listnumbering`) is the same for a typed `w:lvl`, docx4j's `ListLevel.numFmt`.
- **`CUSTOM_FORMATS`** (`formats.py`), docx4j's `CustomNumberFormats`: zero-padded to two, three, four and five digits; Greek
  numerals, small and capital; the Turkish and Bulgarian alphabets; and the CJK one, which is also the built-in
  `japaneseCounting`, decimal until now. Word knows a format by its whole text, and draws any other in decimal, however plain
  (`a, b, c, ...`), not as the Fallback has it. So does this, with one warning a format, for a hundred formats at most.
- **`set_level_numbering` and `set_level_bullet`** clear the `mc:AlternateContent`, or the level would hold two formats.
- `w:format` leaves `ISO_W_ATTRIBUTES`, which now holds nine names.

**Changed for a caller.** `Lvl.num_fmt` is still None for a level in Word's form, as it was; `num_fmt_of` gives the one that
counts. `ListLevel.num_fmt` and the text model's `numbering.format` are `custom` there, where they were None.

**Departures from docx4j.** `CT_Lvl` has the two as optional elements, not a choice (patch 11). There is no
`numbering.custom_format` report, docx4j's being its PDF and HTML output's; here it is the log. The anonymiser's half has no
counterpart.

**Held to Word.** `tests/fixtures/custom-num-fmt/word-labels.tsv` holds 705 labels in 20 formats, read from Word's own text and
PDFs of docx4j's rounds `cr088-w1` to `w4`, and every one is this package's. Over all of the rounds' files, `w5`'s included,
1,190 of 1,190 numbered paragraphs have Word's label (`out/cr088/word.py`).

**The tests** are `tests/content/test_custom_number_formats.py`, 47, after docx4j's `CustomNumberFormatTest` and over its
three documents: the labels; both forms kept through an edit, in both load modes, normalised or not, under a strict load; an
overriding level in either form; the branch Word takes; three ways of changing the lists; the setters; the text.

**Still refused.**
- A second `mc:AlternateContent` in one level, or one beside the custom format: listed in `part.skipped`, and the gate's. The
  count found none.
- **The same element round a `w:numFmt` that isn't a level's**: a section's or the settings' `w:footnotePr` or `w:endnotePr`. A
  bare custom format is kept there. An `mc:AlternateContent` is skipped, so in a section it stops any edit of the document. Word
  wasn't seen to write one there: given the bare form in a section it draws `001`, and its save writes `decimal`, with no
  custom format and no `mc:AlternateContent` (section 17.1). Real documents are not counted yet.

**Found, and not touched: a level with no `w:start`.** This package, docx4j and docx4j-core-ts number it from 1. ECMA-376
Part 1 section 17.9.25 says 0, and Word's save of a level starting at 0 leaves `w:start` out (round `cr088-w4`, j03, whose list
Word drew `000.`, `001.`, `002.`). Word's answer is section 17.1's.

**The Word check** is section 17.1.

**The gates.** `generate.sh --check` byte identical; the corpus round trip clean, 50 of 50 parts; the whole suite 16,383
passed, 8 skipped, 7 xfailed, 1 failed, the known `test_office_js_subset.py::test_the_script_would_write_what_is_committed`.

### 17.1 Word round `cr033-l` (2026-12-31)

Run on the user's word ("run the eight-file check cr033-l in Word"), in Word 16.0.20326.20440: eight files, each twice, and a
control pair. Results in `~/claude-scratch-archive/python/cr033-l-results/`; `out/cr033-l/build.py` made the files and
`out/cr033-l/compare.py` reads them. Both runs of every file agree.

**This package's saves: passed.** All four opened silently, with every label as expected (the bullets are `*` in Word's text
export and `•` in its PDF): Word's form with lists added after it, the bare form with a list added, a custom level given Roman
numerals and another a bullet, and an overriding level in Word's form.

**A level with no `w:start` starts at 0.** Word draws it as it draws one stating 0:

| The level | Word draws |
|---|---|
| decimal, none or 0 | `0.`, `1.` |
| `001, 002, 003, ...`, none or 0 | `000.`, `001.` |
| lower and upper letters, lower and upper Roman, none or 0 | `.`, then `a.`, `A.`, `i.`, `I.`: a count of 0 draws nothing |
| a second level, none or 0, under a first starting at 1 | `1.0.`, `1.1.`, and `2.0.` after the restart |
| both levels, none or 0 | `0.`, `0.0.`, `0.1.`, `1.`, `1.0.`; with no first-level item before it, `0.0.`, `0.1.`, `1.`, `1.0.` |
| none, under a `w:startOverride` of 5 | `5.` |
| an overriding `w:lvl` with none, over a level starting at 5 | `5)`; with a `w:startOverride` of 9, `9)` |

When the round ran, this package was right on the last two rows and on a stated 0 in decimal, and wrong on the rest: a level with none
started at 1 here, and a count of 0 in letters or Roman numerals was drawn `0`. docx4j and core-ts had the first by reading their code.

**This package wrote such a level itself** (`lists._blank_level`): `set_level_numbering`, `set_level_bullet` or
`set_level_indents` on a level the definition lacks added a `w:lvl` with no `w:start`, which Word numbers from 0. The lists
`start_new_list` and a Markdown import make state one on every level.

**Both are fixed**, in section 17.2.

**A level the definition lacks**, used by a paragraph: Word opens it silently and draws no number, as here.

**`w:start` with no `w:val`**: Word asks to repair the file, and replaces the list's definition with a default one. Here it loads,
and is numbered from 1.

**A section's footnotes in a bare custom format**: Word draws `001`, in the text and the note, and its save writes
`w:numFmt w:val="decimal"`, in the section and in the settings part, so Word's own save loses the format.

### 17.2 A level with no `w:start` counts from 0 (2026-12-31)

At the user's word ("do the 2 fixes"), once docx4j had its own (`c107a79c3`, its CR-014, `LevelWithoutStartTest`).

- **Reading.** `ListLevel.start_value`, `w:start` less one, is -1 for a `w:lvl` with no `w:start`, so its count begins at 0. An overriding
  `w:lvl` with none keeps the abstract level's, and a `w:startOverride` applies, both as before. A count of 0 in `upperLetter`,
  `lowerLetter`, `upperRoman` or `lowerRoman` has no numeral, only the level's other text (`ListLevel.current_value_formatted`).
  `format_value` itself still answers `"0"`, as docx4j's `NumberFormatter` does. Every reader goes through these: `list_string`, the text
  model and its Markdown, `Emulator` and `labels_for`.
- **Writing.** The level a setter makes where the definition lacks it states `w:start` 1.
- **Left as they were**, as in docx4j: a 0 in another alphabet, drawn `0`, and an inherited 0 under `w:isLgl`; neither is measured (since then
  they are: section 17.3). A
  `w:start` with no `w:val` counts from 1: Word repairs the file, and its new definition starts at 1.
- **For a caller:** code that builds a `w:lvl` and expects 1 must now state it. `TextNumbering.start` is 0 for such a level.

**Checked.** All 152 lines of Word's text save of `ask-start` (`tests/fixtures/list-start/`), by `list_string` and by the text model;
docx4j's test, ported. Of 1,740 documents read before and after, two real ones change, and both now have the numbers of Word's PDF of them (docx4j's, `1.`, `2.`,
where they had `2.`, `3.`). No Word check was run on a level a setter makes: the one change
is the `w:start` of 1 that every level `start_new_list` writes has.

### 17.3 A count of 0 in other formats, legal-style numbers, and a start of -1 (2026-12-31)

The last of three fixes, at the user's word ("yes"). Section 17.2 left the first two unmeasured; the portfolio's Word round `wd116`
(Word 16.0.20326.20440, each file twice and alike) answers them.

| | Word draws |
|---|---|
| a 0 in `russianUpper`, `russianLower`, `hebrew1`, `arabicAlpha`, `thaiLetters`, `chicago` and two custom alphabets | nothing, as in Latin letters |
| a 0 in `japaneseCounting` and `chineseCountingThousand`; in `chineseCounting` | `〇`; `○` |
| a 0 in the 17 other formats with a formatter here | as here already |
| a level with `w:isLgl` whose own format is `upperLetter`, both levels from 0 | `0.0.`, `0.1.`: its own number is decimal too |
| a `w:start` of -1 | no label on any item; its save writes the level as `w:numFmt w:val="none"` with an empty `w:lvlText` |

- **Zeros**: `_ZERO` and `_CUSTOM_ZERO` in `definitions.py`, for a list label alone. `format_value` answers as docx4j's `NumberFormatter`, since
  it serves the fields' switches too, which weren't asked. The Turkish capitals go by the small letters, and the CJK custom format by
  `japaneseCounting`. A Greek numeral's 0 isn't measured: `0`, as before.
- **`w:isLgl`**: the level's own number is decimal unless its format is `decimalZero`, which Word keeps (`Section 1.01`). Only `upperLetter` was
  measured; ISO/IEC 29500 says every format. `none` and `bullet` are left as they were.
- **A negative `w:start`** gives the level `none` and no text (`ListLevel._read`). Only -1 was measured. The level's indents stay, where Word drops them.

docx4j, at `2ad9245bb`, has none of the three.

**Checked.** Word's text saves of the three files, by both readers (`tests/fixtures/list-zero/`, `tests/content/test_list_zero.py`): all 92 lines of the
inherited and legal lists, and the 0, 1 and 2 of all 27 formats of the 59 that have a formatter here. 1,794 real documents and fixtures are as
they were. Of 343 real files and fixtures with lists, 9 use `w:isLgl`, always on a `decimal` or `decimalZero` level, and none has a negative start.

**Left.** 32 of the 59 formats (29 since section 17.4) have no formatter here or in docx4j, and count in decimal with a warning in the log. A `w:start` or a
`w:startOverride` with no value or one that is no number: Word repairs the file, and what this package shows of it is as it was.

### 17.4 Letters, words and counting characters past the first few (2027-01-01)

The user's "yes" to fixing the faults docx4j-core-ts's Word rounds found that morning, which docx4j had too. Word 16.0.20326.20440, each file twice and alike.

| | 0.2.0 | Word |
|---|---|---|
| `cardinalText`, `ordinalText` | `Twenty-One`, `One Hundred First` | one capital, on the first word: `Twenty-one`, `One hundred first` |
| `chineseCounting` 10 to 19 | `一十`, `一十一` | `十`, `十一` |
| `chineseCounting` from 100 | `一百`, `一百零一` | digit by digit: `一○○`, `一○一` |
| `thaiLetters` | `ฆ` 4th of 42 letters | 41 letters, without it: `ง` is 4th |
| `lowerLetter`, `thaiLetters` | a letter repeated without end | from the start again once each has been repeated 30 times: after 780 and 1,230 |
| `hebrew1` | goes on | from the start again after 392 |
| `taiwaneseCountingThousand`, `ideographLegalTraditional`, `ideographDigital` | decimal, with a warning in the log | `十一`, `壹拾壹`, `一一` for 11; added the same day, docx4j's `55a276376` |
| `w:isLgl` over a `decimalZero` level | `1.1.` | it keeps its zero: `01.1.` |

**Checked.** Word's text saves of two files (`tests/fixtures/number-formats/`, `tests/content/test_number_formats.py`), by both readers: 1,380 labels in six formats to 32766, and
126 in English words and ordinals, all equal. Then 1,041 in the three added formats, and the 138 lines of docx4j's legal-style file (round `cr043-tw1`). Word's en-GB and en-AU
labels are its en-US ones. Of 1,821 real documents and fixtures, only this section's own and section 17.3's
`zero-formats` read differently, the last now Word's in 30 formats, where it was in 27.

**The second round, the same day** (`core-ts-numfmt-2`, 24 formats, at the user's second "yes"). `upperLetter` goes by `lowerLetter`, as taken; the words, `ordinal`, `hex` and the digit
formats were right. These were not:

| | 0.2.0 | Word |
|---|---|---|
| `chineseCountingThousand` | `一十`, `一百零一` | `十`, `一百〇一` |
| `chineseLegalSimplified` from 10000 | `壹万`, `壹万壹` | `壹萬`, `壹萬零壹` |
| `russianLower`, `russianUpper` | 28 letters, on without end | 29, with `ы` after `щ`: wrong from 26. From the start again after 870 |
| `arabicAlpha`, `chicago` | on without end | from the start again after 392, and after 120 |
| `decimalEnclosedCircleChinese` | circled to 20 | circled to 10, then ordinary digits |
| `lowerRoman`, `upperRoman` past 3999 | decimal, with a warning | an m for each thousand |

All 9,681 of its labels in the formats this package has are Word's, 7,637 of them held by test files. U+200C, which Word writes after each Arabic letter, is left out, as section 17.3 has it.
docx4j's `0cb95bc64` (for 17.3.10) makes the same changes, and writes the U+200C.

**A field's `\* FirstCap`** changes the first letter and nothing else, where it made the rest small (docx4j `f79d25de6`). A first word that begins with a digit is left alone, and an opening
bracket or space is passed. 
**A field's `\* Caps`** (at the user's "yes", 2027-01-01) leaves a word that is all capitals as it is, unless it ends the text or the text has no small letter: `in the USA today` is
`In The USA Today`, `in the USA` is `In The Usa`, `ONE TWO` is `One Two`. A word is letters and digits, with an apostrophe between two, so `mary-jane` is `Mary-Jane`. It made the rest of every
word small, as docx4j did until its `4e6544b74` the same day (for 17.3.10), which has the same rule.
**A second capitalisation switch** is applied after the first (`\* Upper \* Caps` is `One Two`), where only the
first was read.

All 224 of the round's `QUOTE` and `REF` cases are Word's (`tests/fixtures/field-capitals/`, `tests/text/test_first_cap.py`). Taken to be alike, not measured: a typographic apostrophe.
**Since CR-053** (2027-01-02) `\* Caps` follows two later rounds, and the first two items under **Left** are done.

`bahtText` and `dollarText` have no formatter and count in decimal, as Word counts them.

**Left.**
- `\* CardText`, `\* OrdText` and `\* DollarText` aren't computed: such a field keeps its stored result, or its value in digits.
- The capitals of Turkish and Azerbaijani (`i` to `İ`) in a field's switches: Word goes by the text's language, this package doesn't.
- A label in words goes by its paragraph's language in Word. Here it is English.

