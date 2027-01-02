# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

docx4j-python is the Python port of docx4j (Java, sibling checkout `../docx4j`). The OOXML object
model is **generated** from docx4j's own schema tree by a fork of xsdata; the engine (Open
Packaging, parts, load and save, MCE) is **hand written** over it. The design follows
docx4j-core-ts (`../docx4j-core-ts`) so the two engines stay recognisably one design, and Java
docx4j is the behavioural oracle: names, defaults and quirks are docx4j's unless a CR records a
departure.

The design lives in `docs/change-requests/`, indexed in its `README.md`. Each CR's
implementation-notes sections record what was actually built, the numbers and every deliberate
departure; read them before changing the area they cover. Status, 2026-10-25:

- **CR-001** (the object model): Phases A to C implemented; D (PML and SML) proposed.
- **CR-002** (the engine): Phases A and B implemented. B (section 15) is `PropertyResolver` and
  `StyleUtil` over a property catalogue, the numbering emulator completed and
  `org.docx4j.fonts`' decision half, with **zero differences on all 46 of docx4j's parity
  goldens with a fixture here**, which this repository consumes from
  `../docx4j-core-ts/test/golden/` and never builds. C (PML, SML, flat OPC, less the flat OPC read
  half) proposed. The xsdata fork's CR-001 (`~/git/docx4j-xsdata/docs/fork/CR-001-serialiser.md`)
  is the throughput work: its Phase A is this engine's `XmlPart._marshal` (CR-002 section 12.13,
  `Symbols.docx` 887 ms to 484 ms), and B to D are the fork's.
- **CR-003** (the content API): every phase implemented (sections 10 to 20; 21 is
  `Range.hyperlink`, 22 docx4j CR-043's hand-off). With Phase E it covers every non-extension
  member of `tests/office_js_subset.json`; with Phase J, `docx4j_py.docx` covers 305 of the 312
  members of `tests/python_docx_subset.json`.
- **CR-004** (PresentationML, a python-pptx facade), **CR-005** (SpreadsheetML, an openpyxl
  facade) and **CR-006** (the MCP server's contract; code in `../docx4j-mcp-py`): proposed.
- **CR-007** (PyPI): closed 2026-09-20. `docx4j` (import name `docx4j_py`) is on PyPI: 0.1.0 over
  `docx4j-xsdata 26.2.1`, 0.2.0 (2026-10-25) over `docx4j-xsdata 26.2.3`, and 0.3.0 (2027-01-02) over `docx4j-xsdata 26.2.5`, each published by
  trusted publishing from a GitHub release (`RELEASING.md`; the fork's is its `REBASING.md`
  "Releasing"). 0.3.0's tag `v0.3.0` is on `7984e12`, and PyPI's wheel is byte for byte the one
  `scripts/release_check.sh` built at `72ff602`, Word-checked (round `v030-w2`, `tests/README.md`). The gates are
  `scripts/release_check.sh` plus the Word check. `pyproject.toml` depends on
  `docx4j-xsdata[lxml]>=26.2.5,<26.3` (since CR-031 Phase A) and `lxml>=6.2.1` (its security releases,
  2026-12-22, CR-031 section 14.3); `CHANGELOG.md` is the record, and `docs/pypi-readme.md`
  the PyPI page, every fence executed by `tests/test_readme.py`.
- **CR-008** (table conditional formatting; docx4j CR-030): complete 2026-12-30 (its section 11). `model/table/` says which conditional formats a cell is under, and the resolver's three
  effective reads take a `cell_context`: `resolver.text_context_of(p)` for a caller with a paragraph, `TableContextTracker` for a walk. `Font`'s effective reads, `Paragraph.alignment`, the indents and spacing, and
  hidden text in both text readers are read in the cell; `direct=True`, the facade's `Font` and every write are not. A new effective read of a paragraph or a run passes the context. Conditions fall by the **stored** rows
  and cells, tracked ones included, in every view (Word round `cr008-w1`), so the accepted view of a table with a tracked row can differ from its accepted copy. A `w:cnfStyle` cache is believed, as docx4j's, where Word goes by position. **CR-009** (theme colours): Phase A
  implemented; B implemented 2026-10-24 (`model/color/`, the WordprocessingML half of docx4j's
  `org.docx4j.model.color` at `a9e0303ff`; `PropertyResolver.theme_colors` and `resolve_color`;
  `Font.color`'s effective view reads a theme colour as Word draws it, the direct view `w:val`;
  docx4j's vectors in `tests/fixtures/theme-colors/`); C proposed.
- **CR-010** (tracked changes as Word resolves them, `model/revisions/`): complete, 2026-10-21. Sections 15 and 16 (2026-12-31, docx4j CR-043
  section 19): a `w:del` holding a field's begin or end deletes the field whole (`fields.py`), listed as one change; and what became of a
  paragraph whose mark was taken away and that joined nothing is judged when the resolution is settled (`end_paragraphs.py`), never at the mark.
- **CR-011** (one text model, `model/text/`): Phases A to D implemented, 2026-10-21. E, the HTML
  reader, is proposed. Its fork change (stage 10) was released in docx4j-xsdata 26.2.2
  (2026-10-22). Section 20 (2026-12-31, docx4j CR-046 section 13): a complex field with no `end` in its story, as the view
  leaves it, is no field: its code and what follows it are text (`text/field_ends.py`, which pairs a story's field characters
  when its first field is met), with the warning `field.no_end`. A walk that passes content by must still meet its field characters
  (`Extractor._pass_by`). Section 21: an inserted field is one listed change, and what is tracked inside it shows only when it is
  resolved, so the views' plan is made from `Lister(after=accepted)`, never from the plain listing.
- **CR-012** (`mc:AlternateContent` kept at every level, its branches typed): decided 2026-10-21;
  Phases A and A2 (docx4j CR-051 phases 1 and 2) implemented and Word-checked; B (docx4j's 62
  root elements typed in a branch) and C (VML in the model, typed wherever it stands, with the
  `w:object` order fix) implemented and Word-checked 2026-10-22. Its fork changes (stages 11 and
  12) were released with CR-011's in docx4j-xsdata 26.2.2.
- **CR-013** (ranges across paragraphs, the port of docx4j-core-ts CR-014 on Office JS's
  characters): complete, 2026-10-23. A, Office JS's characters (`\r` marks, U+000B breaks, Word's
  own writers); B, a `Range` with two ends and the reads; C, the writes (`span_edits.py`,
  core-ts's phases 2 and 3 and check 57); D, the records and CR-003 section 23.4's review point
  (keep parity). Each phase that changed output is Word-checked. The Office JS subset is read from
  core-ts's committed `HEAD` (246 members).
- **CR-014** (content control data binding; phases 1, 1b and 1c from docx4j CR-058): decided 2026-11-02 (every
  question as recommended); phases 1, 1b and 1c done 2026-11-05 (Word-checked), for the next release. Phase 1d (the text model reading
  every kind of bound control as Word shows it, REQ-509, docx4j CR-072; section 14) done 2026-12-30, for 0.3.0: `text/bound_values.py`
  says which controls show a value or a document and what they show, dates and lists by the binder's own `date_text` and
  `list_text`; a repeating section has an item for each node, one the document lacks read again within its node
  (`RepeatedItem`); a control round a row, several cells or a larger table keeps its stored text, with `sdt.binding_differs` (CR-049 section 13); a rich-text one bound
  by `w15:dataBinding` is its document, at `.../binding:0/`. A bound block control Word reads as plain text holds one paragraph
  (`controls.refuse_second_block` under every block writer, `binding.one_paragraph`; `insert_paragraph` joins a
  single-line one; `set_mapping` refuses more; `apply_bindings` writes one, `BindingEntry.notes` saying so; such a control
  reads `PlainText`, and a `w:richText` one is bound as text); a bound date is formatted through the field code's
  converter (`h` 1 to 12), in Word's own names since CR-053 (`format_word_date`, over
  `word_dates.py`; English in Japanese, Korean, Chinese and Yi), `pkg.bound_dates_converted_as_word` off by default; a stale `w:storeItemID` is resolved as Word repairs it
  (`customxml/store_items.py`, `XmlMapping.resolved_part`; `custom_xml_part` stays strict). **CR-015** (Markdown output safety, the port of docx4j CR-056's Markdown half): complete 2026-11-07, for the next release; 0.2.0 has its defects. A link outside docx4j's allowlist is its text (`model/text/link_targets.py`, `link_schemes` on every reader, never a text option), a marker's detail is text, and an address comment, `Outline.to_markdown()` and a reader's picture destination write no document value raw.
  **CR-016** (core-ts's cell, font, placeholder and wildcard
  changes): decided 2026-10-24. Phase A (a table cell ends with a paragraph, as Word reads it:
  `model/content/table_rules.py`, docx4j's `TableRules`) implemented 2026-10-24; B implemented
  2026-10-24 (`Font` reads every run in scope, `None`/`""`/`"Mixed"` where they differ, a paragraph
  its text's runs, else a placeholder's, else its mark, an automatic colour `#000000` in the
  effective view, a read splitting nothing; a run in a control showing its placeholder is no text to
  every Office JS reader, `hidden_runs_of`; its writes are CR-019's since, which superseded B's
  refusal of `paragraph.text = ...` over a run-level one before release; no `\r` after a deleted mark in the default view, none after an inserted one in the original); C
  implemented 2026-10-24 (Word's wildcards match a paragraph's mark where `^p` does, `^13` is one
  and a wildcard pattern `re.DOTALL`; a paragraph searches its `"Whole"` range, a body or block
  control its `"Content"`; a wildcard `replace_text` refuses a hit holding a mark,
  `range.replaces_mark`; no search hit cuts a grapheme cluster; `find` stays a paragraph at a
  time); D done 2026-10-24 (the records, and the Word check of A to C together, passed): complete.
- **CR-018** (run properties read as Word 365 reads them, the counterpart of docx4j CR-060 and
  CR-061; the fork's stage 13, released as docx4j-xsdata 26.2.3): decided 2026-10-24; Phases A and
  C done (Word-checked); B and D done 2026-10-24 (Word-checked): complete. **0.2.0 waited for CR-016, CR-018 and CR-009 Phase B** (the
  user, 2026-10-24); all three are done. **It also waited for core-ts's CR-002 section 63** (Word's writes into a
  control showing its placeholder, checks 63 and 64) **and its port here** (the user, 2026-10-25; CR-016 section 13.5).
- **CR-019** (writing into a content control showing its placeholder, and placeholders written in Word's form: the
  port of core-ts CR-002 section 63, `020c039` to `09dc3d2`, after Word checks 63 to 70; docx4j CR-063 is the binder's
  counterpart): decided 2026-10-25. Every text write into such a control replaces it, by any route and in both forms
  (`ContentControl._write_placeholder`): the flag cleared, a copy of the control's `w:sdtPr/w:rPr` and nothing of the
  placeholder's (D11, check 68), only the insertion tracked; a Replace or delete over a whole control takes it (D3);
  a control's own ranges write inside it (D4); a `"Content"` delete leaves Word's five-space filler under the flag in
  the bare form (D10); every write into a bound control writes its node (D7). Placeholders are written in Word's form
  (`w:placeholder` naming a glossary entry): `placeholder_text` reads the entry, `str | None`; `show_placeholder()`;
  each kind's default entry (`default_placeholder_entry`); the binding pass's empty value and made controls show it;
  `package.glossary_entries` (`model/content/placeholders.py`) reads the glossary privately and the save writes new
  entries through `OpcPackage.save_hooks`, making the glossary document and styles parts where a file has none. A
  write at a paragraph's end (`insert_text(..., "End")`, its `"End"` range, its `"Content"` range at `"End"` and
  `"After"`) goes after everything the paragraph holds, into none of it, in the last item's look only where that is a
  run holding text (D12 to D14, `Paragraph._write_at_end`).
  Phases A (`b17bbab`, `dc027fd`), A2 (check 63's run 2, `dbce995`; run 1 had been made in Design Mode) and B
  (`dfb05fa`, `0dc354a`, `a3a9571`) implemented 2026-10-25, held to Word's runs of checks 63 to 68; C (the records and
  the Word check) done 2026-10-25, Word-checked (a glossary reshuffle in Word's first save was Word's session, not the
  file: section 14.5); D (`971612a`, checks 69 and 70) done 2026-10-25, Word-checked:
  complete. **0.2.0 released 2026-10-25** (tag `v0.2.0` on `9e153b3`): PyPI's wheel is byte for byte the one
  `release_check.sh` built at `21a60d9`, whose artefacts were Word-checked (`tests/README.md`).
- **CR-020** (content refused where it does not belong: a check on every typed list as code adds to it, derived from the
  model, with the parse unchecked, and a validator walk, which also reports an out-of-range measurement): decided
  2026-10-26 (Q1 to Q9 as recommended). Phase A implemented 2026-10-27 (section 10; its five open points decided as
  recommended, 10.14); B (the validator `misplaced()`, `save(check=...)` and the out-of-range report, held to the 413
  cases Word's save changed) implemented 2026-10-28, its five points kept as built (11.12); C (the records) done
  2026-10-28 (section 12): complete.
- **CR-021** (integer attributes read as Word reads them, docx4j CR-065's rule: a decimal truncated toward zero, the
  empty string 0, any other form refused; one `values.integer`, the normaliser's integer rows, the fork's `int` made exact):
  decided 2026-10-26 (Q1 to Q6 and Q8 as recommended; Q7 discussed separately). Phases 0 (the fork's stage 14,
  docx4j-xsdata 26.2.4, `int` in `runtime.EXACT_TYPES`), A (`values.integer` under every reader, a census) and B
  (the normaliser's integer rows, the empty rsid dropped, today's output outside `w`, `w14`, `w15`) done 2026-10-26;
  C done, its Word check passed (section 10.13): complete, 2026-10-26. **CR-043** amends it for the twips and half-point
  measures: a universal measure (`10mm`, `0.5in`, `36pt`) in one of docx4j's binding set (62 `w:` pairs,
  `resources/universal-measures.json`, written by `scripts/generate_universal_measures.py` from the schema copy, never
  hand-edited) is read as Word reads it (a millimetre 56.7 twips, truncated; the minus sign dropped in twips and kept in half-points, as
  Word does, round `cr043-c`; docx4j CR-089 class J, `8005a5dda`, drops it in both). Phase D adds table widths
  (`CT_TblWidth/@w:w`, unit `width`: twips with the sign kept, `dxa` whatever `w:type` says, the save writing the type;
  a percentage read as `pct` under any type, in whole percents, ignored on `w:tblInd`, after docx4j's round `cr089-w1`;
  `values.table_width`). The load pass (`openpackaging/universal_measures.py`, run from `runtime.UncheckedXmlParser.parse`, keyed on
  the parse's kept list) puts a `values.MeasureText` in the field, which `values.integer` reads. So every reader reads
  Word's value, the default save writes Word's integer, and `normalise=False` keeps the text. An lxml reader passes
  `integer(text, measure="twips")`.
- **CR-022** (integer measurements refused beyond Word's range as code sets them, after Word's 16-bit wrap; the shared
  probe's round 5 is phase 0, done, with round 6 and core-ts's check 71): decided 2026-10-26 (Q1 to Q7 as
  recommended). Phase A done 2026-10-26 (section 10; the user's four decisions in 10.13: `Font.size = 0` still
  removes, an exact line or row height 1 to 32,768, 65,534 where Word writes 0xFFFF back as `"-1"`, the facade's rule
  setters re-check): `values.measure_in_range` over the per-attribute table `resources/integer-limits.json` (60
  rows, docx4j CR-066's rounds 5 and 6 as fixtures), `MeasureRangeError` (`value.out_of_range`) under every setter of
  the content API (Office JS's limits where it has them), the facade and the builders, held by a census
  (`test_measurement_writes.py`). B, the records, done 2026-10-27 (section 11): complete. No Word check: a refusal
  writes nothing. CR-020 Phase B's out-of-range report reads the same table.
- **CR-023** (`List.set_level_indents` as Word 365 writes it: the second indent a first-line indent, negative for
  hanging; the port of core-ts CR-002 section 65.5): complete 2026-10-26 (`fa22937`; Word-checked).
- **CR-024** (the content API's spacing, line, list indent and font size setters as Word 365's own, after core-ts's
  check 71b; the port of core-ts CR-002 section 65.9): complete 2026-10-28 (`be92666`; Word-checked).
  `Paragraph.line_spacing` writes `w:line` = 20 x points under `w:lineRule="auto"` (a multiple of single spacing, as
  Word's setter writes it; it wrote exact); the content API's limits are Word's own, on the value as written
  (`CallerLimit(stored=True)`), superseding CR-022's 1,638 pt from check 71; `to_api_script` expresses an auto rule;
  `test_office_js_setters.py` holds the 51 cases to Word's run.
- **CR-025** (dates in the package's zone, and docx4j CR-067 phase 1's fields in the text model, after the portfolio's
  date rule, `../docx4j-portfolio/docs/date_handling_across_ports.md` section 3.6): complete 2026-10-28, Q1 to Q10 and
  13.10's points decided as recommended. `pkg.date_time_zone` (the client's zone, a `tzinfo` or an IANA name, never
  saved; unset, the process's) is where a revision's and a comment's stamp go and where a `w:date` without `dateUtc`
  is read; `pkg.write_times_on_save` (off) stamps `dcterms:modified`; `fields: update` computes docx4j's set, with
  `CREATEDATE`/`SAVEDATE` an instant in that zone to the minute, `INFO`, `SECTION`, `NOTEREF` and the user fields
  (`TextOptions(field_user=)`), held to Word's probes (`tests/fixtures/field-probe-cr067/`, `date-forms-cr067/`); a
  bare core-property date is UTC, a date-only `w:date` local midnight; the names are docx4j-core-ts's CR-018's.
- **CR-027** (the text model's WD 0.41 to 0.49 additions, at docx4j's `docx4j-17.3.5`): decided 2026-11-02; complete
  2026-11-05. A, the suite re-pinned at the tag with `dpp/`, part-named warnings and a part the text model cannot read
  named; B, revision and comment dates in REQ-702's form (`model/revisions/dates.py`), `TrackedChange.author_local_time`
  and `author_offset`; C, `TextObject` on every object run, an OLE 1.0 package's names (`model/text/ole.py`, a read-only
  compound file reader) and `TextOptions(embedded_filter=...)` (REQ-522); D, `profile: word-text` (REQ-1002), every route
  of setting an option recorded so that the preset fills the rest, its 24 values with `list_labels: true` after docx4j
  `87c421731`, `drop_caps` and `small_caps` being CR-029's; E, the records. `phase0/` 1,294 pass, 0 fail, 478 pending;
  `dpp/` 9, 0, 183, six of Word's own text saves checked. No Word check: extraction writes no file.
- **CR-042** (an `mc:AlternateContent` in run properties resolved on load as Word reads it; docx4j CR-091, WD
  REQ-302): decided 2026-12-22 (Q1 to Q7 as recommended); Phases A (the pass, Q7's merge outside the main part,
  `canon`'s `mc-resolved`, the fixtures `tests/fixtures/mc-rpr/`) and B (`insert_ooxml`'s fragment route, the records)
  done 2026-12-22; C, the Word check, passed 2026-12-22 (round `cr042-c`, all silent, Word reading each save as it
  read the original input): complete. The caps rows of `mcvanish1` wait on CR-029 Phase A.
- **CR-044** (`w:start` and `w:end` in a cell's own margins, `w:tcMar`, kept on load; docx4j `5a2d20619`): complete
  2026-11-30. Schema patch 8 gives `CT_TcMar` the two sides; the property merge is docx4j's, each level's start taken over
  its left and its end over its right, held as `w:left` and `w:right`, in `w:tcMar` and `w:tblCellMar` alike. A save
  writes `w:start` after `w:left` (docx4j's order, not ECMA-376's), which Word reads, saves and draws as the input (round
  `cr044-b`, Word-checked).
- **CR-046** (`xsi:nil` read as Word reads it, ignored on every element whatever its value; WD REQ-324, docx4j CR-089
  phase 9, `5636c75d7`): decided 2026-12-22 (Q1 to Q4 as recommended); Phase A done 2026-12-23. Where
  `runtime.may_hold_xsi_nil` says a source may hold one (the XML Schema instance URI or `&#` in a `BytesIO`'s bytes, or a
  source it can't read: not a `BytesIO`, UTF-16), `UncheckedXmlParser.parse` makes `_start_hiding_xsi_nil` the parser's
  `start` for that parse alone, so every typed parse, a fragment's too, reads the element whole; a part written anew
  writes none, an untouched one byte for byte; an lxml-held part keeps it; `canon.compare` counts each as `read-as-word`.
  Fixtures `tests/fixtures/xsi-nil/` (rounds `cr089-nil1`, `xsinil-w1`, `cr089-p9`). B, the Word check (round
  `cr046-b`), passed 2026-12-23: complete.
- **CR-047** (Word's defaults where a package states none, and three style rules; docx4j CR-085 phases 1 and 1b,
  `605cf60dd` and `34b1c918b`): decided 2026-12-22 (Q1 to Q7 as recommended); Phase A done 2026-12-23.
  `model/document_defaults.py`'s `DocumentDefaults` is the rule, per element: an absent `w:rPrDefault` takes Word's run
  defaults (the minor theme fonts, `w:kern` 2, `w:sz` 24, no `w:lang`), an absent `w:pPrDefault` after 160, line 278
  auto; a present one, even childless, is taken as it stands (the 10 pt still made explicit where it states no size,
  `states_size` docx4j's `docDefaultsStateSize`). The resolver reads its defaults through it, and `fonts_in_use` the
  resolver's. The default paragraph style is the marked one, else the one named Normal that isn't custom
  (`default_paragraph_style_id_of`, the emulator's lxml reading too). The built-in Normal Table is decided by name and
  not custom (`is_built_in_normal_table`), which brings CR-008 section 2's name rule (`get_table_style_id_of`, the chain
  from above the built-in), and a table that resolves to no style in a package with no built-in Normal Table has 10-twip
  cell margins. A paragraph's `w:pStyle` naming a character, table or numbering style reads as the default
  (`paragraph_style_id_for`), kept on save; a style id given directly to `get_effective_ppr` reads the same
  way since section 15, the goldens being docx4j 17.3.9's. Section 15 also: theme fonts of East Asian and right-to-left text as Word
  draws them, by `w:themeFontLang`, else `pkg.default_east_asia_language` (`ja-JP`). Fixtures
  `tests/fixtures/word-defaults/` (docx4j's 59 probes). B, the Word check of the two writes (round `cr047-b`), passed
  2026-12-23. Q8 (section 13): with no styles part, Word reads the style `ensure_style` names as Normal and drops it.
  Decided 2026-12-23 as (b), after the portfolio's language policy (`docs/language_policy_across_ports.md`, L4: an added
  part states no language): a styles part holding only the styles `ensure_style` adds, with no defaults and no language
  (`_add_styles_part`; CR-002 section 12.3 item 14). Phase C done 2026-12-29 (section 14), Word-checked (round
  `cr047-c`): complete.
- **CR-049** (every bound content control bound, as docx4j's binders do; `apply_bindings` raised on one round a cell or a row):
  decided 2026-12-29 (Q1 to Q4 as recommended); Phases 0 and A done 2026-12-29 (sections 7, 10 and 11). A bound cell
  (`controls.is_bound_cell_control`) is cut to its first paragraph, holding the value, and the editing calls hold it to
  one as at block level (`is_value_control`, `value_control_of`), each write reaching the node; a control bound round a row, or round
  several cells, is left alone both ways (`bound_row`, `bound_cells`) with a warning, since Word repairs any file with one (round
  `cr049-w0`). `apply_bindings` binds what
  `every_control_of` walks: every branch of a kept `mc:AlternateContent` and every text box too (Word refreshes each, round
  `cr049-w1`), writing through `EveryBranchBody`; an entry the content API doesn't list has `address=None` and a note
  (`binding.other_branch`, `.in_text_box`, `.in_branch`). A plain-text control round a row, several cells or a table of them is repaired by Word even
  unbound: `set_mapping` and the `sdt` builder refuse to make one, and `xml_mapping.delete()` takes its `w:text` too. A table of one cell is a bound cell (`is_bound_cell_control`); a control holding other controls stays a container. The Word checks
  (rounds `cr049-b` and `cr049-c`) passed 2026-12-29: complete. **Amended 2026-12-30** (the user; section 13): one round a row,
  several cells or a table of several keeps every cell's text by default, read and bound; `LoadOptions(repair="word")` cuts it to
  one cell holding the value, as Word's repair does, unless the cells' text is the value already, and `"all"` drops the binding,
  Word's repair deleting content. Both act once, at the load (`customxml/repairs.py`, `BoundControlRepaired` on
  `package.warnings`), reading only a part that holds one; `apply_bindings` under `word` cuts one whose node came later. Section 14
  (the same day, after round `cr049-d`, passed): a table with a paragraph beside it is the same, Word keeping the last block
  (`holds_more_than_a_value`); `word` takes a `w:text` one bound by `w15:dataBinding` too (`shows_one_value`), `all` not yet; a check box is
  ticked for exactly `true` or `1` (`kinds.checked_by`); a binding that can't be evaluated is skipped, never raised, and an OpenDoPE
  `od:RptPosCon` is never a value (`wml.sdt.is_position_condition`).
  Section 15 (the same day: the portfolio's settled policy, `docs/bound_controls_round_more_than_one_value.md` there): what a control
  linked to a value is round is `customxml/places.py`'s to say (`value_link`, `shape_of`: a row, cells, a table, a nested table, other
  controls), and filling, reading, the repairs and the refusals all go by it. Round any of those it is never filled (codes `bound_row`,
  `bound_cells`, `bound_nested_table`, `bound_controls`), what is linked inside is, and it is read as stored, flagged; every other kind
  keeps one paragraph when filled. The repairs run at the load, before each `apply_bindings()` and before each save
  (`repair_bound_controls`), and where Word keeps everything cut only empty cells. `set_mapping` and every insert refuse a control inside a
  linked one (`binding.nested_control`). A node holding a whole document is never written over (0.2.0 did, both ways). The user's
  exception: one whose only inner controls state OpenDoPE's structure is read by its value, and never filled or repaired. **Rule 6 is the
  test for any change here**: the text read before a fill is the text after it. Word round `cr049-e` passed the same day (15.6);
  15.7 (built the same day, Word-checked: round `cr049-f`): Word deletes the content of an untyped `w15:dataBinding` to plain text round any of
  those without a prompt, so `all` takes that link off too, and `word` gives the value; a node that isn't there leaves it alone.
- **CR-050** (maths one author inserted and another deleted: Word's `w:del` inside the `w:ins` of an equation's run or of a structure's
  `m:ctrlPr`; docx4j `28b5a4e91` and `c8c09a13d`): decided 2027-01-01 (Q1 to Q3 as recommended); Phase A done 2027-01-01 (section 10): the math schema
  re-copied, schema patch 12 (`CTRPrChange.del_value`), the nested change listed and resolved by its own kind, in neither view. The nested classes are named in
  `codegen/names/wml_overrides.json`, or the generator renumbers `Ins1`, `Ins2` and the rest. A view's LaTeX counts a script's base as the view keeps it
  (`OmmlToLatex._there`). B, the Word check (round `cr050-b`), passed 2027-01-01: complete.
- **CR-051** (the built-in styles, a new document's styles and the list styles' lists as Word 365 writes them; the port of
  docx4j CR-103, `d517fc0d3`): proposed 2026-12-29; Phase A done 2026-12-29 (section 11): `ensure_style` never lets an
  added style join one of the document's lists (`_reconcile_style_numbering`: a List Bullet or List Number style gets a new
  list, a heading none, Subtitle's level and TOC Heading's numId 0 kept). Q6 decided 2026-12-29: a definition
  is fitted to the document's defaults as Word does (section 5.1). Q5 decided 2026-12-29: with no Normal Table,
  the cell margins go into the added table style, without its `basedOn`. Phase A2 done 2026-12-29 (section 12),
  Word-checked (round `cr051-a2`): a built-in style is the document's own by its `w:name` (any case, up to a comma) and type,
  never by its id (a German Normal is `Standard`), so a route that needs one takes the id `own_style_id`, `ensure_style` or
  `define_built_in` returns and never writes the English id itself; `fit_definition` points an added style's `basedOn`,
  `link` and `next` at the document's own; two ids of one built-in name are one style to a list (`Emulator.is_same_style`, section 12.2). Q4 decided in part 2026-12-29 (section 13): `ensure_style` adds a linked style with
  its partner (Heading 1 with Heading 1 Char), Word-checked (round `cr051-q4`). 0 (a Word round for Q6's rule), B (docx4j's three files, 17.3.9's pair kept) and
  C (the Word check) are proposed.
- **CR-052** (the text model's `original` view reads the formatting `w:pPrChange` and `w:rPrChange` recorded, joined text
  takes the style it joins, WD REQ-408; then list labels by default and struck text as `~~`, WD 0.111, docx4j
  `0a0b8e703`): Q1 to Q4 decided 2026-12-29 as recommended; Phase A (the views' formatting) done 2026-12-29 (section 10):
  a view's properties are made by `revisions/props.py`'s `rejected_p_pr` and `rejected_r_pr`, never touching the document's,
  and the agreement test compares labels and Markdown too. B (labels) done 2026-12-29 (section 11): `list_labels` on by
  default in the text model and, as a parameter, every Markdown exporter; a font bullet `•`; a paragraph whose mark is deleted
  not counted by `list_item`, and given its level's first number, as Office JS's `listString` (`Emulator.uncounted_number`,
  `is_mark_deleted`), and in the `markup` view
  shown with its number in the original, any other paragraph its accepted one, as Word prints them (`Emulator.shown_number`,
  WD 0.113, docx4j `b07c6ff2e`); a label in a
  Markdown table cell; the conformance adapter turns labels off until D. C (struck text, CR-029's Phase
  D with it) done 2027-01-01 (section 12): `TextRun.struck`, `~~` round it in plain text (`struck: asis` for none) and Markdown, never in a
  block's `text` or `get_text()`. D (the suite re-pinned at docx4j 17.3.10) is proposed, waiting for that tag.
- **CR-053** (a field's `\*` switches as Word applies them, the port of docx4j-core-ts's CR-042 sections 13 and 14): done 2027-01-02, for
  0.3.0. Every `\*` applies in order, a number format always to the field's own number (`formatting.worth_of` works a text out as a formula);
  a `\#` picture is `_format_number`'s, docx4j's writer in the document's symbols (`NumberSymbols`), never `DecimalFormat`; a text that is wholly
  a date is no number (`date_texts.is_date_text`, the user's decision), and a custom date property is its day in the package's zone;
  a date's names, punctuation and AM/PM are `word_dates.date_in_picture`'s by the field's own language, and with no picture `short_date*` by the document's (`word-date-names.tsv`,
  `windows-date-time-formats.tsv`, both by `scripts/generate_word_dates.py` from the sibling checkouts, never hand-edited; a linked date control's are the same, Word-checked, round `cr053-c`);
  capital and small letters go by the language of the field's own runs through `model/letter_case.py`, never `str.upper`. `\* Caps` keeps Word's rule for a text's
  last word (the user, 2027-01-02). Word's plain mistakes, and the accents it drops, aren't copied (the portfolio's `docs/words_mistakes_across_ports.md`; section 5
  lists ours): a new departure is the user's to decide, and goes on both lists.

`REPORT.md` is the original xsdata feasibility experiment. WordprocessingML only until CR-001 D
and CR-002 C.

## Environments and commands

Two virtual environments, neither committed:

- `.venv-fork`: Python 3.14 with the fork `docx4j-xsdata` installed editable from
  `~/git/docx4j-xsdata` (branch `docx4j`, local only, nothing pushed; its `docs/fork/CHANGES.md`
  lists every difference from upstream and `docs/fork/REBASING.md` the procedure). The generated
  bindings import `docx4j_xsdata`, so **everything except the baseline runs with this one**.
- `.venv`: upstream `xsdata[cli,lxml]==26.2`, only for the pre-Phase-B baseline in
  `baseline/docx4j_py/generated/` (`pyproject.toml` extra `baseline`).

```bash
.venv-fork/bin/python -m pytest                        # the suite
.venv-fork/bin/python -m pytest -m "not slow"          # without the corpus round trip, el regeneration and timings
.venv-fork/bin/python -m pytest tests/openpackaging    # the engine (CR-002)
.venv-fork/bin/python -m pytest tests/test_child.py::TestChildBase::test_parent_is_a_slot_not_a_field

codegen/generate.sh                                    # regenerate docx4j_py/ from schemas/
codegen/generate.sh --check                            # regenerate twice, prove the output byte identical

.venv-fork/bin/python scripts/roundtrip.py --models-module docx4j_py.wml --runtime docx4j_xsdata
.venv-fork/bin/python scripts/checks.py out/phase-b    # targeted fidelity checks over roundtrip.py's artefacts
.venv-fork/bin/python scripts/parents.py               # parent pointers over the corpus, and their cost
.venv-fork/bin/python scripts/mce_branches.py survey   # CR-012 Phase B: what a kept mc branch holds (corpus, readers)
.venv-fork/bin/python scripts/vml_census.py run --out out/x   # CR-012 Phase C: VML in every part, census and saves (then compare two runs)
.venv-fork/bin/python scripts/threads.py               # the thread-safety check
.venv-fork/bin/python scripts/bench_marshal.py         # parse and marshal, part by part (--json)
.venv-fork/bin/python scripts/acceptance.py            # writes out/acceptance/, the twelve Word checklist documents
.venv-fork/bin/python scripts/generate_fonts.py        # docx4j_py/resources/fonts/ from ../docx4j
scripts/release_check.sh                               # CR-007: build the wheel and sdist into dist/, twine check, a clean
                                                       # 3.12 venv with the wheel and the fork from PyPI, the smoke script,
                                                       # the fast suite against the wheel, out/acceptance/ from the wheel
scripts/compare_acceptance.py out/acceptance-checkout out/acceptance   # canonical, dates scrubbed

.venv/bin/python scripts/roundtrip.py                  # the baseline, upstream xsdata
python codegen/derive_names.py                         # re-derive codegen/names/ from docx4j's XJC output
```

`pyproject.toml` sets `addopts = "-q --strict-markers"` and turns `DeprecationWarning` into an
error; the only marker is `slow` (the corpus round trip, the el regeneration and, since CR-007,
`tests/test_performance.py`, whose thresholds are checkout-machine numbers). `scripts/roundtrip.py`
exits non-zero on any parse failure, any real difference or any skipped content.
`codegen/generate.sh` puts `$DOCX4J_PY_VENV/bin` (default `.venv-fork/bin`) on `PATH` itself,
because the generator shells out to `ruff` by bare name; CI sets `DOCX4J_PY_VENV` to the
interpreter's prefix. `derive_names.py` reads
`../docx4j/docx4j-generated-objects/target/generated-sources/xjc` by default
(`codegen/names/README.md`).

CI (`.github/workflows/`, CR-007 section 4.4): `test.yml` runs the fast suite on 3.12, 3.13 and
3.14 with the fork **from PyPI** and the full suite plus `generate.sh --check` on 3.14, the
regeneration held to the committed tree (the `dev` extra pins `ruff==0.16.7`, whose output the
bindings are; a new ruff is a regeneration, CR-007 section 10.5);
`publish.yml` publishes to PyPI from a GitHub release of tag `v<version>` by trusted publishing
(TestPyPI on `workflow_dispatch`). `RELEASING.md` is the procedure; never tag, push or publish
from a session --- those are the user's.

`scripts/reproduce.sh` reproduces `REPORT.md` with upstream xsdata: it regenerates the
git-ignored baseline in `baseline/docx4j_py/generated/` (running xsdata inside `baseline/`, since
xsdata writes relative to the working directory) and never touches `docx4j_py/`.

`tests/README.md` maps each test file to its CR section and holds the manual Word acceptance
checklist, with the record of each run. `tests/test_readme.py` executes every ```` ```python ````
fence of `docs/pypi-readme.md` and `README.md` in order (a README fence that is a fragment is
marked `<!-- fragment -->` on the line before it; the PyPI readme may carry no marker), so a
readme example that stops working fails the suite. After any change to marshalling, the prefix table, content
types, the zip writer, `create_package`, the markdown importer or the content API's inserts,
regenerate `out/acceptance/` and ask for a Word check: saved output must open without a repair
prompt. Markup that makes Word hang or quietly refuse an operation is logged in
`../docx4j-portfolio/docs/word-hangs.md`; add to it after any check that finds one.

## Generated and hand-written code

Almost everything under `docx4j_py/` is generated and owned by `codegen/generate.sh`. The
hand-written files are exactly those in `codegen/clean.py`'s `KEEP`, listed by path:

- `py.typed`: the PEP 561 marker, empty (CR-007)
- `child.py`: `Child`, `ChildList`, `link_parents`, `iter_children` (with the `mce` mode),
  `deep_copy`, `unchecked()`
- `namespaces.py`: docx4j's prefix table (`UNDERSTOOD` in it is re-exported from generated
  `el_index.py`)
- `runtime.py`: the shared `XmlContext`, parser and serialiser factories, `warm_up()`
- `fragments.py`: `wml(...)`, `to_xml(...)`
- `traversal.py`: `walk`, `iter_nodes`, `find`, `text_of`, `element_name`, `misplaced`
- `placement.py`: what each typed list may hold, read from `XmlMeta`, the rule and the refusal's messages
  (CR-020 Phase A)
- `validator.py`: the findings `misplaced()` reports and `save(check=True)`'s check (CR-020 Phase B)
- `mc_declarations.py`: where a save declares the prefixes an `mc` attribute names, on docx4j
  CR-052's placement (CR-011 Q11)
- `wml/builders.py`: the `p` / `r` / `t` / `tbl` / `br` / `tab` sugar (with `wml/pictures.py`
  and `wml/sdt.py` beside it)
- `model/`: CR-002 Phase B's resolution utilities — `property_catalogue.py`, `style_util.py`,
  `property_resolver.py`, `compatibility_options.py` and `table/` (CR-008: a cell's conditions and context), `listnumbering/` and `fonts/` (`RunFontSelector`, the `Mapper` family,
  `FontFallback`, `fonts_in_use`) — and CR-003's content API: `model/content/` (the `Body`,
  `Paragraph`, `Range`, `Font`,
  `Table`, `TableRow`, `TableCell`, `InlinePicture`, `ContentControl`, `Comment` and
  `TrackedChange` views, `insert_ooxml`, addresses, `Outline`, `describe()`, `ChangeReport`,
  `dry_run`, `Author`, the `ChangeTracker`), `model/customxml/` (`CustomXmlPart`,
  `CustomXmlNode`, `XmlMapping`, the typed control kinds, the bindings, `describe()` / `fill()`),
  `model/markdown/` (markdown in; markdown out is the content API's readers and their address
  comments over the text model's `markdown`) and `model/sessions.py` (`DocumentSession`). Then
  CR-010's `model/revisions/` (the tracked-changes engine: `tracked_changes`, `accept_all`,
  `reject_all`, `report`) and CR-011's text model:
  `model/text/` (`extract`, `TextOptions`, `TextResult`, `plain_text`, `markdown`, the
  commonmark-java renderer port, `link_targets.py`, docx4j's link allowlist, `field_ends.py`, which fields have no end), with Phase C's `model/chart/` (a chart as a table and a
  description), `model/math/` (OMML to LaTeX), `model/fields/` (field formatting switches, with `model/letter_case.py`, CR-053; since CR-025
  docx4j's `FieldInstruction`, `FieldContext` and the evaluators by name) and
  `model/java_text.py` (Java's `DecimalFormat` and `SimpleDateFormat`, for those two); CR-009's
  `model/color/` (`ResolvedColor`, `ThemeColors`, `WordColors`, whose `normalise` and `stated` are
  `values.py`'s; `theme_colors._slot_colour` is Phase C's seam for `DrawingMLColors`); and
  CR-018's `model/values.py` (Word's on/off, enumeration and colour readers), with CR-020's
  `model/word_integers.py` (Word's 16-bit reading of an integer, per row of CR-022's table) and CR-025's
  `model/dates.py` (the package's zone, where an instant meets a clock), and CR-027's
  `model/revisions/dates.py` (a stamp as the author's clock, docx4j's `RevisionDates`) and `model/text/ole.py` (an OLE
  compound file's one stream, an OLE 1.0 package's names)
- `resources/`: the parts `warm_up()` parses, docx4j's default styles, numbering and fontTable,
  `understood-namespaces.txt` (docx4j's published understood set, what Word was measured to understand, copied at `824565363`; CR-040) and
  `traversal-namespaces.txt` (the old list, which nothing reads), `universal-measures.json` (CR-043's table of the
  twips and half-point measures, written by `scripts/generate_universal_measures.py`),
  and `resources/fonts/` — docx4j's substitution tables as committed JSON with the three Office
  theme parts, written by `scripts/generate_fonts.py` and never hand-edited
- `docx/`: CR-003 Phase J's python-docx facade (`Document`, `Paragraph`, `Run`, `Font`, `Table`,
  `Section`, the `Length` units and the `WD_*` enums), a separate namespace with python-docx's names
  over the content API; `scripts/python_docx_subset.py` derives its member list from an installed
  python-docx 1.2.0, which is never a dependency
- `openpackaging/`: the whole engine

**Never hand-edit a generated file**: the namespace packages' `__init__.py` and `el.py`
(`wml/`, `dml/`, `math/`, `oart/`, `docprops/`, `relationships/`, `vml/` and the rest),
`docx4j_py/__init__.py` (it carries the import-order manifest and the CR-002 re-export footer) and
`docx4j_py/el_index.py`. `clean.py` deletes everything not in `KEEP` before each run. A new
hand-written file under `docx4j_py/` must be added to `KEEP`, or the next regeneration deletes it.
Change the output by changing the inputs below, regenerate, and run `generate.sh --check`.

## How regeneration works

`generate.sh` runs `codegen/clean.py`, then
`docx4j-xsdata generate -c .xsdata.phase-b.xml schemas/docx4j_python__ROOT.xsd`, then
`codegen/generate_el.py`. The inputs, and the only places a change to the model belongs:

- **The fork** (`~/git/docx4j-xsdata`). Generator options in `.xsdata.phase-b.xml`:
  `AllOptional` (every field `None | T = None`), `SchemaDefaults=metadata` (the schema default in
  field metadata, never filled on parse), `ListFactory=docx4j_py.child.ChildList`,
  `DeferredImports` (makes the one-module-per-namespace layout importable), `ClassNames`,
  `Structure=namespaces`, `UnnestClasses`, an extension that makes every class a `Child`, and a
  `Substitutions` table mapping each namespace to its `docx4j_py.*` module. The runtime adds the
  skipped-content report (`ParserConfig(skipped_report=True)`) and numeric booleans. A generator
  or runtime bug is fixed in the fork, with tests under its `tests/fork/`, and recorded in
  `docs/UPSTREAM.md` for later reporting upstream.
- **The schema copy** (`schemas/`). docx4j's `xsd/` tree copied verbatim apart from the patches in
  `schemas/PATCHES.md`, each marked in the XSD by a comment beginning `docx4j-python`
  (`grep -rn 'docx4j-python' schemas/`). `default="..."` is never stripped. Record any new patch
  in `PATCHES.md` with its marker. `PATCHES.md` names the docx4j commit the copy is from; a
  refresh re-copies the closure verbatim and re-patches by marker (CR-001 section 14.10 is the
  precedent, with the checks it made). `docx4j_python__ROOT.xsd` is ours: the single entry point that
  collects `wml/wml.xsd`, `relationships.xsd` and the `docProps/` schemas.
- **The name tables** (`codegen/names/*.json`). Schema type and element names mapped to docx4j's
  Java class names, derived mechanically by `derive_names.py`; only `wml_overrides.json` is hand
  written (the scoped `t@r` and friends, giving `RT`, `RInstrText`, `RDelInstrText`). Tables are
  matched by the `namespace` key inside each file, not by file name. `Meta.name` always stays the
  schema's name. The expected ~280 `ClassNames` warnings are explained in `codegen/names/README.md`
  and CR-001 section 13.3. `root_elements.json` (CR-012 Phase B), also `derive_names.py`'s, lists
  docx4j's root elements this model does not declare globally; `generate_el.py` writes it into
  `el_index.py` as `ROOT_ELEMENTS` and `ROOT_ELEMENT_BINDINGS`.
- **The `el` tables** (`codegen/el_tables/<namespace>.json`). Written by `generate_el.py` from the
  `XmlContext` metadata, never from the schema, and committed for review. The `overrides` object at
  the top of each file (`defaults`, `aliases`) is the only input; the rest is output. The naming
  rules are CR-001 section 14.2.

`generate_el.py` also turns each generated namespace module into a package of the same name (so
`el` is `docx4j_py.wml.el`) and writes `el_index.py`, with `WML_ELEMENTS`, every `w:` name the model holds
(CR-037). The module name never changes. This is why
`KEEP` holds paths: `clean.py` leaves `wml/` holding only `builders.py`, with no `__init__.py`.

## The object model

- Every generated dataclass is a slotted `Child`. `parent` is a slot, not a field, so equality,
  `repr` and serialisation ignore it. `link_parents` wires a parsed tree from class metadata;
  `ChildList` (the `default_factory` of every list field) sets the parent on append, insert,
  extend and assignment, as docx4j's `ArrayListDocx4j` does. Assigning a single-valued field
  (`p.p_pr = ppr`) sets no parent until the next `link_parents`.
- Since CR-020, a `ChildList` also refuses what its field cannot hold, as code adds it
  (`placement.verdict`: by class, or by element name where the holder's class has the same shape):
  `MisplacedContentError` (`target.misplaced`). A parse is never checked (`runtime.UncheckedXmlParser`
  runs it under `unchecked()`), nor a deep copy's relink. A single-valued field and a list assigned
  whole are the validator's: `misplaced()` (`traversal`, `package.misplaced()`) reports them, a cell
  not ending with a paragraph and an out-of-range measurement, and never changes anything.
  `save(check=True)` raises `SaveCheckError` for what the session introduced. The default save
  writes it and records it in `last_save.introduced`, with one WARNING line, and `check=False` skips
  the walk (CR-033 Phase A); a part's source findings are computed once per source
  (`XmlPart.source_findings`). `tests/conftest.py` makes the default refuse for the whole suite
  (`DOCX4J_PY_SAVE_CHECK=0` turns it off), so a test that saves a tree built invalid on purpose passes
  `check=False` (`tests/README.md` lists them).
- `deep_copy(obj, parent=None)` copies fields only and relinks the copy's descendants. Plain
  `copy.deepcopy` through the parent slot would copy the whole document.
- `el.<elementName>(...)` is the object factory, one function per element name per namespace. Use
  it rather than guessing a class: 72 intermediate choice classes (`RT` for `w:t` in a run) have no
  element name of their own, and some names map to several classes (`el.sdt` is `SdtBlock`,
  `el.sdt_run` is `SdtRun`). `to_xml` needs the same table to name a root.
- Importing anything under `docx4j_py` imports the whole model (about 0.6 s), because
  `docx4j_py/__init__.py` carries the import-order manifest. The engine must not import a model
  class at module level: typed parts name their class as a string (`model_class_path`), and
  `tests/openpackaging/test_threads_and_import.py` enforces it.
- Threads: one `XmlContext` per process, one `ParserConfig` (so one `XmlParser`) per parse.
  `ParserConfig.skipped` is per-parse state, and sharing a config corrupts the skipped-content
  report (CR-001 section 14.7). `runtime.parser()` returns a new one on every call.
- Don't use `XmlMeta.qname` for element names (it caches whichever parent namespace it met first);
  use `element_name`.

## The engine

`docx4j_py/openpackaging/` mirrors docx4j's `org.docx4j.openpackaging` and `io3`, layer by layer:
`PartStore` / `PartSink` (zip, directory, memory) in `stores.py`; `PartName`; `ContentTypeManager`;
`parts/` (`Part`, `BinaryPart`, `XmlPart[T]` with lazy `contents`, a read that fails kept as its
`unreadable` (CR-031), `DefaultXmlPart` as an lxml tree,
`RelationshipsPart`, `PartRegistry` mapping content type to part class, the typed WML, DML and
docProps parts --- `parts/wml/` is a package, whose `comments.py` is the part half of CR-003
Phase G); `packages/` (`OpcPackage`, `WordprocessingMLPackage`, `create_package`);
`load.py` (Load3) and `save.py` (Save); `mce.py`, the optional preprocessor; `repeated.py`, CR-039's reading of a main part's root and of a child given more than once (WD REQ-322, Word's merge rule: each copy applied in order to one object, `_read_as_one_in`), run from `XmlPart._read_root` on the main part alone (`reads_root`) and inside `repair_bytes` (in any other part on each `w:pPr` and `w:rPr` alone, CR-042 Q7), and an `mc:AlternateContent` root in eight other parts (`reads_mc_root`, `read_part_root`, WD REQ-317), which a reader that parses a part's bytes itself reaches through `XmlPart.read_xml()`; `read_through.py`, CR-037's
reading of an unknown `w:` element, WD REQ-308 to REQ-316 (what it holds stays, in the twenty hosts core-ts's
check 76 measures and the `mc:` branch Word takes; a direct run in a paragraph's `w:pPr`, the `w:pPr` under its
`w:pPrChange` or its `w:sectPr` goes to the paragraph's head, and such a `w:sectPr` goes; a held `w:p` ends its host),
run before `breaks.py` on one tree, so one repair and one reparse serve both, and each element it takes listed in
`part.skipped`; `breaks.py`, CR-030's
reading of a `w:br` outside a `w:r` (docx4j CR-073's three rules over lxml, rule 2 narrowed to Word's
reading by core-ts's check 76, section 11; run by `XmlPart._parse`
only where the fork's skipped report names one, so a clean part pays the test of an empty list; the
record is `BrOutsideRun`, `br.outside_run`, on `part.warnings` and `package.warnings`); `api.py`,
`load()` and `create_package()`. Every store keeps the first entry of a name, compared without case
as its lookup is, and counts the rest (`duplicates()`), which `load_package` refuses before reading
anything (CR-032), as it refuses more than one `officeDocument` relationship, `repair="word"` reading the last (WD REQ-206), and an `External` one beside an internal one, which Word refuses: `LoadOptions(repair="all")` reads the internal target and drops it, never fetching the URL (`package.external_main_part`). `repair` (`refuse`, `word`, `all`, WD REQ-207) acts at the load, `word` following Word's repairs (the first of two entries, the last of two main parts, a relationships part in a wrong namespace read by local name, one not well formed as far as its error, `RelationshipsCut`, CR-033 Phase D) and `all` adding this package's own repairs, and never opening the save's gate; the text model's `repaired` says which was followed (CR-032 section 11.5). Everything is synchronous. Departures from docx4j are listed in
CR-002 section 12.3.

## Round-trip and fidelity rules

- A part that is never unmarshalled is written back **byte for byte** from the source store.
  Reading `contents` marks a part for re-marshalling. There is no dirty tracking (docx4j's rule).
- A table cell ends with a paragraph, as Word reads it, after every content-API edit (CR-016
  Phase A: `ends_with_paragraph` and `end_with_paragraph`, through `table_rules.py`). A file that
  already breaks the rule is never repaired on load or save, only when an edit touches that cell.
- An unmarshalled part saved unchanged must be **canonically identical** to the source
  (`scripts/canon.py`'s prefix-insensitive normal form). The one tolerated category is
  `boolean-spelling` (`1` against `true`). Every other difference category must be zero. There are
  three exceptions. One is a load in `LoadOptions(mc_load_mode="word")` (CR-012 section 4.1 item 3): a
  part holding a block-, row- or cell-level `mc:AlternateContent` is saved as Word's own save writes
  it, the branches Word does not read gone. The default, `preserve`, keeps the rule. Another is a
  part whose parse read a `w:br` outside a `w:r`, or a text element holding elements, as Word reads
  it (CR-030 section 4.6; `part.warnings` holds `br.outside_run`): it is saved in the repaired shape,
  Word's own save's, under `normalise=False` too, and `canon.compare(..., repaired=True)` runs the
  source through the same pass first, counting it as `br-outside-run`, so every other category must
  still be zero (`scripts/roundtrip.py` does both). The third is a part whose parse read an unknown `w:`
  element through (CR-037 section 3.5; `part.skipped` lists it): it is saved in that shape, and the same
  call counts it as `read-through`. CR-039's root and repeated children are the same again, `repaired=True, main_part=True` counting `read-as-word`, and so is CR-042's `mc:AlternateContent` in run properties, the selected branch saved as plain properties under `normalise=False` too and the same call counting `mc-resolved`. Since CR-018 Phase A
  a second category is tolerated, `word-normal-form`: the parse is exact (`runtime.parser_config()`
  sets the fork's `exact_types={bool, Enum}`, so a value not exactly a lexical form is kept as its
  text and listed in `part.kept`), and a save normalises by default (`package.save(normalise=True)`,
  `LoadOptions(normalise_on_save=...)`), writing each kept value in the form Word reads as it read
  the source (an on/off value Word reads as on bare, one it reads as off `0`; since Phase B every
  enumeration and colour too: a colour as upper-case `RRGGBB`; a rejected text or underline colour,
  a missing or invalid `w:highlight`/`w:vertAlign`/`w:em` and a bare `<w:u/>` dropped; a rejected
  fill or border colour `auto`; `w:u`'s on/off words `none`; since CR-025 Phase B2 a date-only or
  offset-free `w:date` or `w:fullDate` as Word's save writes it, the nominal clock to the minute with a
  `Z`, a value with a `Z` or an offset untouched; those rows found by name in each part's
  render, `normalise.normalise_render`, so the tree keeps what was read), recorded in
  `package.last_save.normalised`. `canon.compare(..., normalise=True)` writes the same normal form
  into the source before comparing, so every other category must still be zero;
  `save(normalise=False)` keeps the source's spelling and is held to `boolean-spelling` alone. Every
  `ParserConfig` in the tree is `parser_config()`'s (`tests/test_parser_configs.py`), and every
  on/off, enumeration and colour reader goes through `docx4j_py/model/values.py` (Word's rules: off
  for exactly `false`, `off` or `0`; an enumeration value outside it unset; a colour six hex digits,
  a classic HTML name, or exactly `auto`).
- Every `w:p` and `w:tr` this package adds takes a `w14:paraId` where the part uses them (CR-038:
  `addresses.assign_para_ids` and `record_para_ids`, the override `package.assigns_para_ids`; a new header or footer asks the main
  part, the glossary takes none). In a file with no comments, one missing id makes Word renumber every id at its next open, so a new
  route that builds a block goes through it, and `tests/content/test_para_ids.py` fails until the route is listed.
- **Nothing may be dropped silently.** Loading is lenient, with a per-part report (`part.skipped`,
  `package.skipped`); `LoadOptions(strict=True)` and `wml(...)` (strict by default) raise. A save of a part
  whose contents were read goes through the gate (`openpackaging/save_gate.py`, CR-033 Phase B): what its load
  skipped and Word's own save leaves out too is written without, on `last_save.dropped`; anything else raises
  `SaveLossError` (`save.content_lost`) unless `pkg.check_loss_on_save = False` (`last_save.lost`), a `w:` attribute ISO/IEC 29500 has and the
  model lacks included (`ISO_W_ATTRIBUTES`, CR-033 section 15), and a part
  read and not changed is written from the bytes it was read from. A pass marks what it takes as Word's reading
  with `breaks.skipped_node(..., as_word=True)` (`TakenAsWord`), the default, and says `as_word=False` where no
  Word file measures it. A part the
  CR-030 pass fully repaired is not skipped content, so it loads under `strict=True`; `wml(...)` still
  refuses a misplaced `w:br`, while `insert_ooxml`'s fragment route repairs it. What rule 2 takes out
  with all it holds, an element Word doesn't know in a `w:t`, is skipped content: listed in `part.skipped`,
  refused under strict and in a fragment (CR-030 section 11). An unknown `w:` element read through keeps what
  it held and is listed and refused the same way, since the tags are lost (CR-037 Q1); `wml(...)` runs no such
  pass. A part whose XML is
  not well formed is refused when its content is read (CR-031): `Docx4JException` naming it and lxml's
  reason, never mended (`runtime.RECOVER`, the fork's `recover=False`), kept as `part.unreadable`; so is one
  with a document type declaration, any DOCTYPE, as Word reads it (CR-031 section 14, `openpackaging/dtd.py`). The
  load stays lazy and an untouched save writes its bytes; a relationships part not well formed, or in a wrong namespace, refuses
  the load, unless `repair="word"` reads it as Word's repair does (its relationships before the error, `part.not_read`; by
  local name). The text model reads around such a styles, numbering, settings or properties part with `part.not_read`,
  as it reads one absent, and counts a numbered paragraph over a numbering part absent or not well formed by Word's
  default definition (`model/listnumbering/default_definition.py`, the absent part `part.absent`; CR-034);
  the content API's resolver and list readers raise; `misplaced()` reports it as `part.not_well_formed`. A
  container holding two entries of one name is refused (`DuplicateEntryException`, WD REQ-206), unless
  `LoadOptions(repair="word")`, which reads the first of each, records a `DuplicateEntry` per name
  first on `package.warnings` and saves only the copy read (CR-033 Phase C folded the old `duplicate_entries` into
  it; `TextOptions` still accepts that name, as REQ-1001 requires). A relationships part in a wrong namespace
  refuses the load too, unless `repair="word"`, which reads every `Relationship` by local name, as Word's repair
  does (`RelationshipsNamespace`, `package.relationships_namespace`), and saves it in the right namespace. Empty is
  the norm for WordprocessingML over `samples/`. A non-empty report is a fidelity bug, usually
  fixed by a marked schema patch rather than by loosening the check.
- Booleans serialise numeric (`1`/`0`), as Word writes them; the docProps parts use
  `bool_format = "words"`. VML's `t`/`f` are a string enumeration, written as read. A parsed
  float or bytes value keeps its source spelling (the fork's `lexical_types`, stage 12;
  `runtime.LEXICAL_TYPES`): `o:spt="202"`, Word's wrapped `o:gfxdata` and a lower-case `w:color`
  are saved as read, a value set in code in the converter's spelling. On write, `XmlPart.xml`
  re-declares every prefix that `mc:Ignorable` names.
- MCE is lossless by default: every branch of `mc:AlternateContent` is kept, and traversal takes
  `mce="resolve"` (the default), `"all"` or `"none"`. Since CR-012 Phase B a branch's children are
  typed where docx4j types them: docx4j's 62 WordprocessingML root elements (`w:drawing`,
  `w:pict`, `w:t`, `w:tbl` and the rest), bound in a branch as the container holding the element
  binds them, elsewhere in a lax wildcard as their root class, through the fork's stage 11 hooks
  (`runtime.branch_child_class` and the serialiser's `element_names`); any other name stays a
  wildcard (`AnyElement`) tree. Since Phase C VML (`v:`, `o:`, `w10:`, in `docx4j_py.vml.*`) is in
  the model, typed wherever it stands: under `w:pict` and `w:object`, in a branch or not, and in
  `settings.xml`'s shape defaults. A vmlDrawing part (`VMLPart`) stays an lxml tree.
  `LoadOptions(mce_preprocess=True)` replaces each element with the branch Word would take. An element with no `mc:Choice` understood and no `mc:Fallback` selects nothing (CR-040, WD REQ-305), and the text model raises `mce.nothing_selected`. A prefix a part root's `mc:Ignorable` names with no declaration there is read as not listed, `mce.undeclared_prefix` (`UndeclaredPrefix`, `XmlPart.undeclared_ignorable`), and a save writing the part anew drops it from the list (CR-040 section 9, WD REQ-323). Since
  CR-012 Phase A (Q8),
  it and `mc_load_mode="word"` select over docx4j's published understood set
  (`resources/understood-namespaces.txt`), matched by namespace URI, so they take the branch Word
  365 takes. `UNDERSTOOD` is generated, deliberately narrower than the prefix table, and stays
  the prefix table's own list.
- Block-, row- and cell-level `mc:AlternateContent` (CR-012 Phase A): `LoadOptions(mc_load_mode=
  "preserve")`, the default, keeps the element whole. The readers read Word's branch at block
  level, and an edit inside a kept branch is refused (`address.read_only`). `"word"` replaces it
  on load with Word's branch and keeps what it took out in `part.resolved_alternate_content`.
- `mc:AlternateContent` in run properties (CR-042, WD REQ-302, docx4j CR-091): resolved on load in
  either mode, in any `w:rPr` (a run's, a mark's, a style's, the defaults', a numbering level's, a
  tracked original's), by an XML pass before the fork's parse behind a byte gate
  (`openpackaging/mc_run_properties.py`; a part whose elements are all a drawing's passes it without a
  parse): the branch Word reads, in place, innermost first, and the `w:rPr` that held one read as one
  (the later wins, `w:rFonts`, `w:sz` and `w:u` merged; a tracked original's own items too, a
  departure from docx4j). Silent: each element is a `ResolvedInRunProperties` (`level`
  `"run-properties"`) on `part.resolved_alternate_content`, nothing goes on `part.skipped`, and a
  value the merge replaced is CR-039's `TakenAsWord`. `read_xml()` and `insert_ooxml`'s fragment route
  resolve it too; `wml(...)` refuses it, the model having no place for it; `mce_preprocess` resolves it
  as before. One in `w:pPr`, `w:tblPr`, `w:trPr`, `w:tcPr` or `w:sectPr` is unmeasured and still skipped.
- `mc:AlternateContent` in a `w:lvl`, Word's form of a custom number format (CR-033 section 17, docx4j CR-088 part 3): both
  branches kept, typed, as `Lvl.alternate_content`, so `Lvl.num_fmt` is None there. Read a level's format with
  `num_fmt_of(lvl)` or `ListLevel.num_fmt` and `custom_format`, and clear `alternate_content` when setting another. Word knows a
  custom format by its whole text (`formats.CUSTOM_FORMATS`) and draws any other in decimal.
- A `w:lvl` with no `w:start` counts from 0, as Word counts it, and a count of 0 in letters or Roman numerals has no numeral
  (CR-033 section 17.2, docx4j `c107a79c3`). So a level this package makes states its `w:start`. A label's 0 is `definitions._ZERO`'s,
  not `format_value`'s, and a negative `w:start` leaves its level no label (section 17.3).
- `tests/openpackaging/test_round_trip.py` and `tests/test_roundtrip.py` hold these over the
  16-document corpus in `samples/` (docx4j fixtures, Apache-2.0). The known chart and
  spreadsheet-drawing `mc:AlternateContent` gap (CR-002 section 12.5) is pinned so that closing it
  is visible.

`out/`, `dist/`, `baseline/`, `.venv*` and `.claude/` are git-ignored; `out/` and `dist/` are rebuilt by the scripts.

## Portfolio task registry

This repository's change requests are indexed, with their dependencies on work in the other
docx4j repositories, in `../docx4j-portfolio/tasks.yaml` (ids `<repo>/<CR>[.<phase>]`; this
repository's key is `python`).

- When a CR's status changes (a phase lands; a CR is proposed, deferred or abandoned) or its
  **Depends on** changes, the matching entry in `tasks.yaml` changes in the same session
  (`status`, `depends_on`; a new entry for a new CR or phase).
- **Don't edit `tasks.yaml` directly** (the user's rule, 2026-10-17). Send the change to the
  docx4j-portfolio session, the one working in `~/git/docx4j-portfolio` (find it by that directory
  in `ListAgents`, not by its name's suffix, which changes): the entry id, the exact new
  `status`, `depends_on` and `notes` (or the whole entry), and any CR Status line to re-baseline
  in `scripts/status-snapshots.yaml`. It applies the change, runs `tasks.py check`, `graph` and
  `accept`, and commits. The same holds for `scripts/status-snapshots.yaml` and
  `docs/dependencies.md`.
- Only if no docx4j-portfolio session is running may this session edit them directly. Then commit
  only your own hunks, through a temporary index built from `HEAD` immediately before the commit
  (never the shared index, and check `HEAD` hasn't moved), and run
  `python3 ../docx4j-portfolio/scripts/tasks.py check` (then `accept`, and `graph` if dependencies
  changed).
- Before starting a CR or phase, check `python3 ../docx4j-portfolio/scripts/tasks.py blocked`: it
  may be waiting on work in another repository.
