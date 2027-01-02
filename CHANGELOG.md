# Changelog

The distribution `docx4j` (import name `docx4j_py`), on PyPI at
<https://pypi.org/project/docx4j/>. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/)
and the versions [Semantic Versioning](https://semver.org/) as far as `0.x` goes: what each
surface promises in `0.x` is the table at the end of this file. Each entry summarises what a
change request delivered and links the CR's own implementation notes, which are the record; the
CRs are under [`docs/change-requests/`](docs/change-requests/README.md).

## [Unreleased]

### Fixed

- **A field's `\* ARABIC`, `\* Roman` or `\* roman` wrote `1` for any value but a whole number** ([CR-053](docs/change-requests/CR-053-a-fields-switches-as-word-applies-them.md)), when
  text is extracted with `fields="update"`: 2.5, `1,234` and `hello` alike. Now they are `3`, `1234` and `hello`, as in Word. 0.2.0 and 0.3.0 have the fault.
- **A date picture lost its day where the same letter stood on both sides of a quoted text**: `dddd', den 'd. MMMM yyyy` gave `Montag, den . Februar 2027`. In a field and in a bound date control.

### Changed

- **A field's other switches are as Word 365 applies them** (CR-053), again with `fields="update"` only:
  - `\* Caps` leaves a word in capitals alone wherever Word does (`the NASA's`, `the 1990S`).
  - `\* Upper`, `Lower`, `Caps` and `FirstCap` go by the language of the field's text: Turkish, Azeri, Greek and German have their own rules.
  - `\* CardText`, `OrdText`, `Ordinal`, `DollarText`, `Hex`, `Alphabetic` and `ArabicDash` are computed. Those in words are in English; in any other language the field keeps
    its stored result.
  - A text of several numbers in a number format is worked out as a formula, as Word does: `12-5` is 7. But a text that is wholly a date, `2027-12-08`, is left as it is, where
    Word adds its numbers up.
  - `CREATEDATE` and the other date fields apply their `\*` switches.
  - A `\#` or `\@` picture after a `\*` gives Word's own error.
  - A `\#` number picture is written as Word writes it: one in sections such as `$#,##0.00;($#,##0.00)` is applied, a `#` with no digit is a space (`  14.55`), a half is rounded
    up, and the symbols are the document's. A text with no number is left as it is, where it gave `!Syntax Error`.
  - `DOCPROPERTY` shows a custom property that is a number or a yes or no (`14.5`, `Y`) or a date (`12/8/2027`, or in the field's own picture, `8 December 2027`), and works a text of several numbers out as the other fields do.
  - A date has Word's own month and day names for the language of the field's text, in 630 languages and regions, where they were English: `8. Dezember 2027`, `1 lutego 2027`, `1er février`.
  - A date with no picture is in the short form of the document's language, `08.12.2027 16:04:00`, or `8/12/2027 4:04:00 PM` in Australian English. It was always in the US form.
  - Some of Word's mistakes aren't copied. CR-053 section 5 lists them.
- **A date control linked to a date shows Word's own month and day names for its language** (CR-053 section 3.8), in 630 languages and regions, when `apply_bindings()` fills it and when text is read. Any language but
  English, German, French and Turkish was shown in English with the note `binding.date_language_missing`, which is now only for a language Word has no names for. German's `Sept` is `Sep`, as Word writes it.
  `docx4j_py.model.fields.date_names` is gone.
- `FieldContext.language` is the document's default language where none is given, and `FieldContext.document_language` is new.

## [0.3.0] --- 2027-01-01

Still WordprocessingML only. This release reads damaged and unusual files as Word 365 reads them, refuses what Word can't open, and gives
extracted text as Word shows it: list numbers, bound content controls, struck text and tracked equations among them.

**If you show this package's Markdown as HTML, upgrade:** 0.1.0 and 0.2.0 let a document put a script link or raw HTML into it (Security, below).

**Upgrading from 0.2.0.** These change what existing code gets. Each is described under Changed.

| What changes | To get 0.2.0's behaviour, or to go on |
|---|---|
| Extracted text and Markdown have their list numbers and bullets | `list_labels=False` |
| Text struck through by hand has `~~` round it in extracted text | `struck="asis"`. Markdown marks it as before, with one pair round neighbouring runs |
| Extracted text shows a bound date, list, check box, rich text or repeating section as Word fills it from the data | `bindings="surface"` |
| Formatting read in a table cell counts its table style; a document that states no defaults reads as Word's 12 pt | A `direct=True` read is unchanged |
| A load refuses two entries of one name, a second main part, and relationships that can't be read | `LoadOptions(repair="word")` reads them as Word's repair does |
| Reading a part that is not well formed, or that has a DOCTYPE, raises `Docx4JException`, where it was mended | Nothing: Word refuses it too. A part you don't read is saved as it was |
| A save that would lose content the load couldn't hold raises `SaveLossError` | `pkg.check_loss_on_save = False` |
| Adding content where Word doesn't allow it raises `MisplacedContentError`, and a measurement beyond Word's range `MeasureRangeError` | Nothing: Word misreads or refuses the file |
| `Paragraph.line_spacing` writes a multiple of single spacing, as Word's own does, where it wrote an exact height | Nothing |

It needs `lxml` 6.2.1 and `docx4j-xsdata` 26.2.5, which pip brings.

### Security

- **A document's values can no longer write markup into the Markdown** ([CR-015](docs/change-requests/CR-015-markdown-output-safety.md), the port of docx4j CR-056's
  Markdown half; WD REQ-703). A renderer with no URL check made a `javascript:` target a script link, and one that passes HTML through ran an author's `<script>` (CWE-79). 0.1.0 and 0.2.0
  write these: upgrade if you show this package's Markdown as HTML.
  - **Links.** A target whose scheme isn't `http`, `https`, `ftp`, `mailto`, `file`, `news` or `tel`, no scheme or a drive path, read as a browser reads it and again with its character references
    decoded (`javascript&#58;alert(1)`), is written as its text with no link, its formatting and pictures kept. One WARNING an export on `docx4j_py.model.text.markdown`, the rest DEBUG.
    In 0.1.0 a target's `)` also ended the destination, so the rest ran as raw HTML with no click.
  - **Markers.** Under `markup_detail` `author` or `author_date`, a CriticMarkup marker's author and date are text, escaped as any document text is. In a code block they stay as written.
  - **Address comments.** A `w14:paraId` is an address only as eight hex digits, or the block goes by its ordinal, and whatever could end the comment is written `%XX`, a note's id and a header's relationship id included.
  - **`Outline.to_markdown()`** escapes each entry, as `to_markdown` does. So an entry holding `` \ ` * _ [ ] < > `` gains backslashes.
  - **A picture's destination** in the readers is a part's name, held to the same rule, and refused it's `![alt]()`.

### Added

- **`link_schemes`** ([CR-015](docs/change-requests/CR-015-markdown-output-safety.md)): `to_markdown`, `markdown_budget`, `markdown()`, `markdown_blocks()` and `MarkdownExportOptions` take schemes a
  link may use beyond the defaults, an iterable or one comma-separated string. It only adds. It isn't a text option, so a tool's arguments can't reach it unless a server wires them to it.

- **`profile: word-text`** ([CR-027](docs/change-requests/CR-027-text-model-profile-dates-and-embedded-objects.md) Phase D, section
  [13](docs/change-requests/CR-027-text-model-profile-dates-and-embedded-objects.md#13-phase-d-implementation-notes-2026-11-05); WD REQ-1002, docx4j `TextOptions.Profile`): `TextOptions` gains
  `profile`, a preset of option values applied before the caller's own, so that an option set before or after it, by a
  keyword, `set`, `of`, a mapping in any order, `include` or an attribute, stands. `word-text` is Word's Save As plain
  text as the options reach it, list labels in; `TextOptions`' docstring lists what it does not reproduce. `math` stays
  `latex`, since `unicodemath` is refused. Word's own text saves are an oracle for it: six of the suite's 22 pass, the
  other 16 waiting on [CR-029](docs/change-requests/CR-029-case-mapping-drop-caps-and-superscripts-in-the-text-model.md).
- **`TextObject`** ([CR-027](docs/change-requests/CR-027-text-model-profile-dates-and-embedded-objects.md) Phase C, section
  [12](docs/change-requests/CR-027-text-model-profile-dates-and-embedded-objects.md#12-phase-c-implementation-notes-2026-11-05); WD REQ-512, docx4j CR-070): `TextRun.object`, on every `OBJECT`
  run whatever `embedded` says, with `kind` (`embed`, `link`, `control`), `relationship_id`, `prog_id`, `part`,
  `part_name`, `content_type`, `source` and, for an OLE 1.0 package, its `label`, `file_name` and `command`, read by a
  small read-only compound file reader (`model/text/ole.py`), with no new dependency. `TextRun.to_dict` writes an
  `object` member, each member left out where None.
- **`TextOptions(embedded_filter=...)`** (WD REQ-522): under `embedded: true`, a callable `(obj, address) -> bool` asked
  once per object that would be read, before the reading, so that a host can read an object itself. An object declined
  contributes nothing and keeps its run and description, and no address moves. A workbook, a presentation and an OLE 1.0
  package are asked too, though this package does not read them; admitted, they raise `content.not_read` as before. A
  filter that raises declines, with `content.not_read` at the paragraph.
- **`TrackedChange.author_local_time` and `author_offset`** ([CR-027](docs/change-requests/CR-027-text-model-profile-dates-and-embedded-objects.md) Phase B, section
  [11](docs/change-requests/CR-027-text-model-profile-dates-and-embedded-objects.md#11-phase-b-implementation-notes-2026-11-03); docx4j's `getAuthorLocalTime()` and `getAuthorOffset()`): what
  Word shows, with no zone assumed, beside `date`, the instant, which is unchanged. With both known,
  `author_local_time.replace(tzinfo=author_offset)` is `date`.

- **`pkg.bound_dates_converted_as_word`**, off by default ([CR-014](docs/change-requests/CR-014-content-control-data-binding.md) Phase 1b, section
  [10](docs/change-requests/CR-014-content-control-data-binding.md#10-phase-1b-implementation-notes-2026-11-05); the ports' date rule, point 3; docx4j's
  `OpcPackage.setBoundDatesConvertedAsWord`): a bound date's stored `Z` or offset read as an instant and shown in
  `pkg.effective_date_time_zone`, as Word converts it to the machine's, so that a server can show what Word would at
  its user's zone. Off, a bound date is the day and time its fields say, on every machine. Setting
  `pkg.date_time_zone` alone does not turn it on, and there is no process-wide setting.
- **`BindingEntry.notes`** (`BindingNote`: `code`, `message`; in `to_dict()` only where there are any): what
  `apply_bindings` did beyond a binding's value: `binding.blocks_removed`, `binding.store_item_repaired`,
  `binding.date_language_missing`, `binding.date_picture_unsupported`. Each is a warning on the pass's report too.
- **`XmlMapping.resolved_part` and `resolved_node`** ([CR-014](docs/change-requests/CR-014-content-control-data-binding.md) Phase 1c): the part and node a binding is
  evaluated against, as Word resolves a stale ID. `custom_xml_part` and `custom_xml_node` stay the part the ID names.
- **`docx4j_py.model.fields.format_word_date(picture, when, lang)`**, docx4j's `formatDate(String, Date, String)`, and
  `scripts/generate_date_names.py`, which writes `resources/date-names.json` from CLDR through Babel, a tool of the
  checkout's and no dependency of the package.

- **Two entries of one name read as Word reads them, under `LoadOptions(repair="word")`** ([CR-032](docs/change-requests/CR-032-a-package-holding-two-entries-of-one-name-is-refused.md), section
  [10](docs/change-requests/CR-032-a-package-holding-two-entries-of-one-name-is-refused.md#10-phase-a-implementation-notes-2026-11-04); WD REQ-206): a container holding two entries of one name is
  read, the first entry of each name in the zip's central directory (Word's reading after its repair), and a save
  writes only the copy read. Each name is recorded once as a **`DuplicateEntry`** (`package.duplicate_entry`:
  `entry`, the first copy's spelling, `count`, `message`, `to_dict()`), first on `package.warnings`, logged at
  `WARNING`, and carried by the text model into `TextResult.warnings`, its selector the entry and its count in the
  new **`TextWarning.detail`** (in `to_dict()` only where set). `strict=True` does not refuse it. Built first as its
  own option, `duplicate_entries="first"`, which [CR-033](docs/change-requests/CR-033-what-a-save-writes.md) Phase C
  folded into `repair="word"` before any release. `TextOptions` still accepts `duplicate_entries` (`refuse`, `first`)
  by name, as REQ-1001 requires while the WD's table lists it, `first` meaning `repair: word` to whoever loads.
  Every store answers `duplicates()`.

- **`LoadOptions(repair="refuse" | "word" | "all")`** ([CR-032](docs/change-requests/CR-032-a-package-holding-two-entries-of-one-name-is-refused.md) section 11.5; WD REQ-207): how a load
  treats a package Word reads only through a repair, or won't open. `"refuse"`, the default, keeps every refusal;
  `"word"` follows Word's repair: the first of two entries of one name, the last of two `officeDocument` relationships,
  and (CR-033 Phase C) a relationships part in a wrong namespace, its root or any `Relationship`, read by local name as
  Word's repair reads it (`rels-namespace`, `rn-*`), recorded as **`RelationshipsNamespace`**
  (`package.relationships_namespace`: `part_name`, `count`) and saved in the relationships namespace, where the load
  was refused; and (CR-033 Phase D) a relationships part not well formed read as far as its error, each whole
  `Relationship` before it kept, as Word's repair keeps them (docx4j's broken-part family, WD 0.76 (3)), recorded as
  **`RelationshipsCut`** (`part_name`, `kept`, `reason`, lxml's message; `message`, `to_dict()`) and carried by the
  text model as `part.not_read`, its selector the relationships part and its `detail` the count kept; the parts only a
  lost relationship named are absent, and a save writes neither them nor their `Override`; `"all"` adds this package's own repairs,
  that of a bound content control (CR-049 section 13, Changed below) and an `External` `officeDocument` relationship beside an internal one, which Word refuses, read as the internal
  target with the `External` relationship dropped and the URL never fetched, recorded as **`ExternalMainPart`**
  (`package.external_main_part`: `part_name`, `urls`, `message`, `to_dict()`) and carried by the text model as
  **`TextWarning.PACKAGE_EXTERNAL_MAIN_PART`**, its `detail` the URL as written. **`TextResult.metadata["repaired"]`**
  says what was followed: `"none"`, `"word"` or `"own"`. `TextOptions` accepts `repair` by name, as REQ-1001
  requires. A relationships part whose root has another local name is still refused at every setting, and so is a
  `_rels/.rels` cut before its `officeDocument` relationship, with its own parse error.

- **`TextWarning.PART_NOT_READ`** (`part.not_read`; [CR-031](docs/change-requests/CR-031-a-part-not-well-formed-is-refused.md) section 4.6, WD 0.66 REQ-801, docx4j CR-046
  section 10): a styles, numbering or settings part the text model needed and could not read, its XML not well
  formed. The reading goes on as for a package without the part, and says so once a part, where it first needs it,
  the warning's selector the part's name. Held to docx4j's `part-not-read` fixture (`tests/fixtures/part-not-read/`).
- **`XmlPart.unreadable` and `is_content_unreadable`** (docx4j's `unreadable` and `isContentUnreadable()`): the
  `Docx4JException` of the read that failed, raised again by every later read without another parse until the
  content is replaced. The validator's **`part.not_well_formed`** (`PartNotWellFormed`: the part, lxml's message,
  `line` and `column`) is what `misplaced()` reports for a part it cannot read, going on to the next.

- **`part.warnings` and `package.warnings`**, and their first kind, **`BrOutsideRun`** (`docx4j_py.openpackaging`;
  [CR-030](docs/change-requests/CR-030-br-outside-a-run-read-as-word-reads-it.md) Q2, section
  [10](docs/change-requests/CR-030-br-outside-a-run-read-as-word-reads-it.md#10-phase-a-and-phase-bs-records-implementation-notes-2026-11-03); docx4j-core-ts's
  `XmlPart.warnings` and `pkg.warnings`): what a parse read otherwise than as written, at most one record a part, set
  by every parse as `part.skipped` is and logged once at `WARNING` on `docx4j_py.openpackaging`. A `BrOutsideRun` has
  the code `br.outside_run`, `part_name`, `breaks`, `text_elements` (docx4j's counts), `message` and `to_dict()`.
  `scripts/canon.py`'s `compare(..., repaired=True)` and `scripts/roundtrip.py` hold such a part's save to its source
  run through the same pass (`br-outside-run`).

- **The package's time zone, `pkg.date_time_zone`** ([CR-025](docs/change-requests/CR-025-dates-in-the-packages-zone-and-tier-one-fields.md) Phase A, section
  [11](docs/change-requests/CR-025-dates-in-the-packages-zone-and-tier-one-fields.md#11-phase-a-implementation-notes-2026-10-28); the ports' one date rule,
  `docx4j-portfolio/docs/date_handling_across_ports.md` section 3.6, with docx4j CR-067 D12 and docx4j-core-ts
  CR-018). The client's zone for this package, a `tzinfo` or an IANA name, never saved; `pkg.effective_date_time_zone`
  is the zone used, the process's where none is set, so nothing changes until one is. A server stamps a new
  revision's and comment's `w:date` on its user's wall clock, and reads a `w:date` with no `dateUtc` there
  (`TrackedChange.date`, `tracking.date_of`, `Comment.creation_date`); `dateUtc` stays UTC. An unknown zone raises
  `ContentError` (`date_time_zone.invalid`).
- **`pkg.write_times_on_save`**, off by default (docx4j's `docx4j.dcterms.write`): a save sets `dcterms:modified` to
  its moment, and `created` for a new core part without one, in UTC to the second; `last_save.times` is the stamp.
  Off, a save leaves the core properties as they are, as before.
- **More fields under the text model's `fields: update`** ([CR-025](docs/change-requests/CR-025-dates-in-the-packages-zone-and-tier-one-fields.md) Phase B, section
  [12](docs/change-requests/CR-025-dates-in-the-packages-zone-and-tier-one-fields.md#12-phase-b-implementation-notes-2026-10-28); docx4j CR-067 phase 1, held to Word 365's F9 on its probe,
  copied in `tests/fixtures/field-probe-cr067/`): `INFO <name>` as the field it names, `SECTION`, `NOTEREF`, and
  `USERNAME`, `USERINITIALS` and `USERADDRESS` from `TextOptions(field_user=...)` (a `FieldUser`, a name or a mapping;
  without one they keep their cached result). The set computed is docx4j's text model's. `docx4j_py.model.fields` gains
  docx4j's `FieldInstruction` (`FldSimpleModel` is now its subclass), `FieldContext`, `FieldUser`, `evaluate`,
  `register`, `format_date` and `parse_w3cdtf`. 21 of the probe's 25 cases give Word's result; the 4 where Word writes
  an error text keep the cached result, as docx4j's do.

- **The validator, `misplaced()`** ([CR-020](docs/change-requests/CR-020-misplaced-content-refused.md) Phase B, section
  [11](docs/change-requests/CR-020-misplaced-content-refused.md#11-phase-b-implementation-notes-2026-10-28)): `docx4j_py.traversal.misplaced(root)`
  over a tree, a part or a package, and `package.misplaced()`, report what Word would refuse or read
  otherwise, and change or repair nothing. A part never unmarshalled is read privately, so it is
  still saved byte for byte. Each finding is plain data with `to_dict()`: a `code`, the part, a path in
  docx4j-core-ts's form (`/w:document/w:body[1]/w:p[3]/w:r[1]/w:tbl[1]`), the content API's address, a
  message and a hint.
  - `target.misplaced`: what got past the add-time check below, a list assigned whole, a single field
    given the wrong class, anything built under `unchecked()`.
  - `cell.no_end_paragraph`: a table cell whose last block, as Word reads it, is not a paragraph
    (CR-016 Phase A's rule), which Word opens as unreadable content. docx4j-core-ts and docx4j took the
    code for when they report it.
  - `value.out_of_range`: an integer measurement Word does not keep as written, with CR-022's
    per-attribute table and a model of Word's 16-bit reading (`docx4j_py.model.word_integers`), in
    docx4j-core-ts CR-017's fields (`word_reads`, `storage`, `range`, `read_as`, `rule`). Held to Word
    365's own saves of docx4j CR-066's probe: of its 660 integer cases, exactly the 413 Word's save
    changed are reported, each `word_reads` what Word wrote. An attribute the probe left unmeasured is
    not checked (docx4j-core-ts reports 19 more, from three such attributes).
- **`package.save(check=True)`** (also `save_to` and `save_package`; `openpackaging.save.checking()` for
  a block) runs the validator before anything is written and raises `SaveCheckError` (a
  `ContentError`, the first finding's code, `.findings` all of them) for misplaced content, and for a
  cell or an out-of-range value this session introduced. One the source file already held is saved as
  it is and listed on `package.last_save.findings`, never repaired. A refused save leaves the target
  untouched. The default is `check=False`; the test suite saves checked throughout.
- **`TextWarning.FIELD_NO_END`** (`field.no_end`; [CR-011](docs/change-requests/CR-011-one-text-model.md) section
  [20.6](docs/change-requests/CR-011-one-text-model.md#206-the-warning-fieldno_end-2026-12-31)): a paragraph where a field begins that never
  ends, so that its code and what follows it are read as text (Fixed, below). Its address is that paragraph's. Once a paragraph.
- **`TextWarning.PART_ABSENT`** (`part.absent`; [CR-034](docs/change-requests/CR-034-an-absent-or-unreadable-numbering-or-properties-part-read-as-word-reads-it.md) Phase B; WD REQ-801, 0.76): a part the reading needed
  that the package doesn't hold, where the reading supplies what it would have. Today that is the numbering part for a
  numbered paragraph, counted by Word's default definition (Changed, below). Raised once, at the first paragraph naming
  a list, with no address; its selector is `/word/numbering.xml`, the name the package would have held it under. One
  level down, it names the outer part, as `part.not_read` does.

### Changed

- **Extracted text and Markdown show every bound content control as Word shows it** ([CR-014](docs/change-requests/CR-014-content-control-data-binding.md) section
  14; WD REQ-509, docx4j CR-072). Word fills these controls from the document's XML when it opens the file. The text model did
  that for plain-text controls alone, and gave the old text stored in the document for any other:
  - a date is in its format and language, a drop-down list or combo box gives its item's text, a check box ☒ or ☐, and a rich-text
    control or one of no type the value;
  - a repeating section gives an item for each node of the XML, however many the document stores;
  - a rich-text control bound to a whole document (`w15:dataBinding`) gives that document's text.

  `to_markdown()` and the outline change with it. The `sdt.binding_differs` warning is raised for all of these, and for a control
  round a table row, several cells or a table of several, whose stored text is still given: see `LoadOptions(repair=...)` below.
  **`bindings="surface"` gives the stored text.**
  `Paragraph.text`, `get_text()` and `ContentControl.text` still read what the document holds, until `apply_bindings()`.
- **Formatting read in a table cell takes the table style's in** ([CR-008](docs/change-requests/CR-008-table-conditions-in-the-resolver.md) section 4.3), its
  conditional formats (the first row, a band, a corner cell) among them, as Word draws it and as docx4j reads it. In 0.2.0 such a paragraph read as though it stood outside
  the table. What changes, in a cell whose table style formats text:
  - `Font`'s reads, so a header row its table style makes bold reads `font.bold` True, and one the paragraph's style makes bold too reads False, since the two cancel;
  - `Paragraph.alignment`, its indents and spacing, `effective_p_pr` and `effective_paragraph_mark_r_pr`;
  - the size, in a document below compatibility mode 15, where the table's size stands over a 12 pt paragraph style's ([MS-DOCX]'s exception, as Word applies it).

  `Paragraph.cell_context` says which conditional formats a paragraph is under. The property resolver's three effective reads take a `cell_context`, and
  `RunFontSelector` does. A `direct=True` read is as it was, and so is every write.
- **A bound content control round more than one value's place keeps all its text**, unless you ask for Word's repair
  ([CR-049](docs/change-requests/CR-049-every-bound-control-bound-in-a-row-a-cell-a-branch-and-a-text-box.md) sections 13 to 15). That is one round a table row, several cells, a table of several, a table and a paragraph, a cell that holds a
  table, or other content controls. Such a control is bound to one value. Word reports the file as damaged, and its repair keeps the
  value alone and deletes the rest.
  - **By default** extraction gives the stored text, with `sdt.binding_differs`, and the value of each bound control inside.
    `apply_bindings()` leaves the outer control alone, with a warning, and fills in those inside it.
  - **`LoadOptions(repair="word")`** follows Word's repair: one cell or paragraph holding the value. Where the value is what the
    control holds already, which Word keeps, only empty cells and paragraphs go.
  - **`LoadOptions(repair="all")`** drops the binding and keeps everything, so that Word has nothing to repair. Several paragraphs in
    one bound control become one holding the value, as under `"word"`. A control whose link is dropped no longer follows the data.
  - Both modes treat Word 2013's rich-text link (`w15:dataBinding`) the same way where it points to plain text. Word opens such a file
    with no warning, and deletes everything but the value. A control linked to a whole document is left alone.

  The two repairs are made when the package is loaded, and again before each `apply_bindings()` and each save, by the data it holds
  then. Each is recorded as `BoundControlRepaired` (`binding.repaired`) on `package.warnings`, and says so where the package is signed,
  since a save then breaks the signature. A control round a table of one cell is filled in, which Word shows too.
- **A content control bound to a value can't be given another one inside it** (the same CR, section 15), since Word reports the file as
  damaged and deletes the inner one. `insert_content_control()`, `insert_xml()` and `insert_ooxml()` raise `BindingError`
  (`binding.nested_control`) there, and so does `set_mapping()` on a control that holds another. Bind the inner ones instead.
- **A bound list, date or check box holds one paragraph** (the same section), as a bound text control does: `apply_bindings()` leaves one,
  with a note, a write that would add a second is refused, and so is `set_mapping()` on one that holds two.
- **A plain-text content control can't be made round several table cells** (the same CR, section 12): `sdt(..., kind="PlainText")` and
  `body.insert_content_control("PlainText")` raise `BuilderError` where the content has a table of more than one cell.
  `xml_mapping.delete()` on such a control removes its plain-text type too, with a warning.
- **A content control round a table row can't be made plain text or bound** ([CR-049](docs/change-requests/CR-049-every-bound-control-bound-in-a-row-a-cell-a-branch-and-a-text-box.md) section 10), since Word reports the
  file as damaged. `set_mapping()` raises `BindingError` (`binding.bound_row`; `binding.bound_cells` for one round several cells),
  and `sdt([row], kind="PlainText")` raises `BuilderError`. Put a control in each cell instead. A repeating section round rows is
  bound as before. `xml_mapping.delete()` on such a control removes its plain-text type too, with a warning.
- **A table cell with a bound content control round it holds one paragraph** ([CR-049](docs/change-requests/CR-049-every-bound-control-bound-in-a-row-a-cell-a-branch-and-a-text-box.md) section 10), as a bound
  block control does, since Word repairs a file with more. An insert that would add a paragraph, a table or a control there is
  refused with `BindingError` (`binding.one_paragraph`), a line feed in text makes no paragraph, and `ContentControl.type` is
  `PlainText`.
- **Extracted text now has its list labels, by default** ([CR-052](docs/change-requests/CR-052-the-original-views-formatting-list-labels-and-struck-text.md) Phase B; WD REQ-510, docx4j `0a0b8e703`).
  `plain_text(extract(package))` gives `1.\tFirst item` where it gave `First item`, and Markdown gives a numbered heading its
  number, `## 4.2 Payment`. **To get 0.2.0's text back, pass `list_labels=False`**, to `extract` or `TextOptions`, or to
  `to_markdown` and `markdown_budget`, which now take it. Pass it to `to_markdown` too if you will import the Markdown again:
  the number would come back as text in a heading its style numbers as well.
  - A block's `text` never holds its label, and `get_text()` has none, so finding and replacing text is as before.
  - A bullet that is one only in its font (Symbol, Wingdings, Word's `o` in Courier New, a picture) is `•`. It was the font's own
    character, often one with no meaning outside it.
  - A numbered paragraph in a table has its number in Markdown, as a column that Word numbers does.
- **Text struck through by hand is marked in extracted text** (the same CR, Phase C; WD REQ-712 and REQ-703, docx4j `0a0b8e703`). A price struck out and typed
  again reads `~~1.316~~1.335`, where it read `1.3161.335`, a number the page doesn't show. **To get 0.2.0's text back, pass `struck="asis"`** to `extract`
  or `TextOptions`.
  - It is text struck once or twice (`w:strike`, `w:dstrike`), by the run, a character style or the paragraph's style; `TextRun.struck` says so. A tracked
    deletion is not struck text, and is out of the default view as before.
  - Markdown had `~~` for `w:strike` alone, a pair for each run, which many readers show as tildes (`~~ one ~~~~**two**~~`). Now neighbouring runs share
    one pair, with the spaces at either end outside it.
  - A block's `text` never holds the marks, and `get_text()` has none.
- **East Asian and right-to-left text in the theme's fonts reads as Word draws it**
  ([CR-047](docs/change-requests/CR-047-word-defaults-where-a-package-states-none.md), section
  [15](docs/change-requests/CR-047-word-defaults-where-a-package-states-none.md#15-the-parity-goldens-at-docx4j-1739-2026-12-29);
  docx4j 17.3.9). A package with no theme part takes the Office theme's faces for these scripts too. Where the document
  names no East Asian language, `pkg.default_east_asia_language` chooses the face: `ja-JP` unless set, `""` for none.
  Word uses its installation's there. So `fonts_in_use()` can list one more font than before, such as Yu Mincho.
  Right-to-left text whose theme names no face is in Times New Roman.
- **`get_effective_ppr(style_id)`** reads the id of a character, table or numbering style as the default paragraph style,
  as docx4j 17.3.9 does and as a paragraph's `w:pStyle` is read. `get_chain_ppr(style_id)` gives such a style's own
  paragraph properties.
- **A document that states no defaults now reads 12 pt in its theme's minor font with 8 pt after and 1.16 lines, and a
  table with no table style has 10-twip cell margins**
  ([CR-047](docs/change-requests/CR-047-word-defaults-where-a-package-states-none.md), section
  [11](docs/change-requests/CR-047-word-defaults-where-a-package-states-none.md#11-phase-a-implementation-notes-2026-12-23);
  docx4j CR-085 phases 1 and 1b, `605cf60dd` and `34b1c918b`). Word sets such a document in its own new-document
  defaults, and this package read it as Times New Roman 10 pt, single, nothing after, and gave its tables the built-in
  Normal Table's 108 twips. About 2.3% of real documents are such a form (docx4j's survey of 3.2 million).
  - **Which documents.** One with no styles part, a styles part with no `w:docDefaults`, an empty `<w:docDefaults/>`,
    or a `w:docDefaults` with no `w:rPrDefault` or no `w:pPrDefault`: each absent element takes Word's, on its own (the
    minor theme fonts, `w:kern` 2 and 12 pt for the run; 8 pt after and line 278 auto for the paragraph). An element
    that is present keeps the standard's defaults, however little it holds, as before. With no theme part the face is
    Aptos. The language stays unstated. `docx4j_py.model.document_defaults.DocumentDefaults` is the rule.
  - **What reads it.** The resolver's `get_document_default_rpr()` and `get_document_default_ppr()`, and so every
    effective read: `Font.name` and `Font.size`, the run font selector's default font, the fonts in use (the theme's
    minor font is now among them where the run defaults are Word's), and the two writes that compare effective
    formatting: a range's `font` write across paragraphs goes only where a run doesn't read the value already, and
    text carried into a paragraph of another style keeps the look it had, now 12 pt where it was 10. Nothing is added to the package by a read or a save, and `create_package()`
    states its defaults as before.
  - **Cell margins.** A table that resolves to no style, in a package with no style Word reads as its built-in Normal
    Table (or no styles part), has 10 twips left and right, as Word's save writes them.
  - **Three style rules of Word's.** Where no paragraph style is marked `w:default`, the default is the one named
    Normal, whatever its id, unless it's a custom style. A style named "Normal Table" is Word's built-in, 108 twips
    whatever it states, only where it isn't a custom style; a custom one, or "Table Normal", applies as written, and a
    table naming no style takes the default table style as written where that isn't the built-in. A `w:pStyle` naming
    a character, table or numbering style reads as the default paragraph style (`paragraph_style_id_for`); the save
    keeps the `w:pStyle`.
  - **New:** `DocumentDefaults`, `is_built_in_normal_table`, `default_paragraph_style_id_of`,
    `PropertyResolver.paragraph_style_id_for`, `get_table_style_id_of`, `states_size` and
    `WORD_CELL_MARGIN_WITHOUT_TABLE_STYLES_TWIPS`.

- **The python-docx facade's `Cell.width` is None unless the width is in twips**, as python-docx's is
  ([CR-043](docs/change-requests/CR-043-a-universal-measure-read-as-word-reads-it.md) section 16). A percentage
  (`w:type="pct"`), an `auto` width or a width with no type is None; the facade used to read a `pct` `2500` as 2500
  twips. The width is read as Word reads it first, so `3cm` is `Twips(1701)`, where python-docx raises `ValueError`.

- **Under `fields: update`, a property field whose property has no value reads as Word reads it** ([CR-034](docs/change-requests/CR-034-an-absent-or-unreadable-numbering-or-properties-part-read-as-word-reads-it.md) Phase A,
  section [12](docs/change-requests/CR-034-an-absent-or-unreadable-numbering-or-properties-part-read-as-word-reads-it.md#12-phase-a-implementation-notes-2026-11-10); the WD's NOTE of 7 November 2026 to 0.72 (4), docx4j `6e6483a0f`).
  It kept its cached result. Word goes by the property, not the part: a properties part absent, not well formed, named by no
  relationship, or present without the property, all read alike.
  - TITLE, SUBJECT, KEYWORDS, COMMENTS, LASTSAVEDBY and `INFO` of them are empty.
  - DOCPROPERTY of those, of Author, and of a name that is no property is "Error! Unknown document property name.".
  - DOCPROPERTY Company, Manager, HyperlinkBase, LastSavedTime and LastPrinted are empty; REVNUM and DOCPROPERTY
    RevisionNumber `1`; DOCPROPERTY TotalEditingTime `0`. No switch applies to Word's result.
  - AUTHOR, CREATEDATE, SAVEDATE, PRINTDATE, DOCPROPERTY CreateTime and Word's own values (Template, NameofApplication,
    the counts, Security) keep their cached result: an extractor has no user or clock (REQ-506).

  `model.fields.evaluate` still returns None for every one, so no error text reaches a document; the text model reads the
  new `PropertyAbsentError` (a `FieldValueError`, in `docx4j_py.model.fields`), whose `result` is Word's.
  `DOCPROPERTY Manager` now reads the application properties' `Manager`, where it was taken for a custom name.
- **DOCPROPERTY CreateTime, LastSavedTime or LastPrinted with a `\@` picture** reads the instant as CREATEDATE reads its own,
  to the minute in `pkg.date_time_zone`, and applies the picture ([CR-034](docs/change-requests/CR-034-an-absent-or-unreadable-numbering-or-properties-part-read-as-word-reads-it.md) Q9), as Word does; it gave the property's
  lexical form, `2001-02-03T04:05:06Z`, whatever the picture. Without a picture it is unchanged. `formats_itself()` in
  `docx4j_py.model.fields.evaluators` takes an instruction as well as a name, and `register(..., formats_itself=)` a test of
  the instruction as well as a bool.
- **A numbered paragraph with no numbering part, or one not well formed, is counted as Word counts it**
  ([CR-034](docs/change-requests/CR-034-an-absent-or-unreadable-numbering-or-properties-part-read-as-word-reads-it.md) Phase B, section [13](docs/change-requests/CR-034-an-absent-or-unreadable-numbering-or-properties-part-read-as-word-reads-it.md#13-phase-b-implementation-notes-2026-11-10); WD 0.76 REQ-510), in the text
  model. It had no label, no format and no value, and Markdown wrote its list as bullets. Now it is counted by Word's
  default definition, built in memory and never saved: nine decimal levels, `%1.` to `%9.`, each at Word's indent,
  720·(n+1) twips, hanging 720.
  - A `w:numId` a paragraph style names is one plain list. Any other restarts at its first paragraph and then shares
    the style's count, so heading, item, item, heading, item reads `1.`, `1.`, `2.`, `3.`, `4.`, as Word 365's text
    saves of docx4j's broken-part files read.
  - Under `list_labels: true` the labels are those; `TextNumbering` gives `decimal`, `%1.` and the counted value.
    Markdown writes an ordered list.
  - The absent part raises the new `part.absent`, and the unreadable one `part.not_read`, as before.
  - The content API's list readers are unchanged: an absent numbering part is no list there, and an unreadable one is
    refused.

- **Upgrading from 0.2.0: some files 0.2.0 loaded are now refused, each refusal naming its remedy.** 0.2.0 read
  these silently, some as Word doesn't. Under the default `LoadOptions(repair="refuse")` (WD REQ-207, which keeps
  `refuse` as the default for now) a load now raises for:
  - two entries of one name, `DuplicateEntryException`;
  - more than one `officeDocument` relationship, `MultipleMainPartsException`;
  - a relationships part in a wrong namespace, or not well formed.

  `LoadOptions(repair="word")` reads each as Word's repair does, with a warning on `package.warnings`. An `External`
  `officeDocument` relationship beside an internal one, `ExternalMainPartException`, which Word refuses even through
  its repair, reads only under `repair="all"`. A part with a document type declaration (DOCTYPE), bare or declaring an
  entity, which Word reads as a part not well formed, is refused when its content is read, at every value but for a
  part's relationships, which `repair="word"` reads as keeping none, as Word's repair does (Fixed, below).
- **Under `LoadOptions(repair="word")`, a relationships part in a wrong namespace is read by local name
  (`package.relationships_namespace`), and one not well formed as far as its error (`part.not_read`), where the load
  was refused** ([CR-033](docs/change-requests/CR-033-what-a-save-writes.md) Phases C and D). Each is saved as Word's
  repaired save holds it: the relationships read, in the relationships namespace, and none of the parts only a lost
  relationship named. The default still refuses both, the message naming the option.
- **A save that would lose what the load skipped is refused, unless Word's own save leaves it out too** ([CR-033](docs/change-requests/CR-033-what-a-save-writes.md) Phase B,
  the repair policy's P7 as amended for this package): a part whose contents were read is written anew, without what its load skipped
  (`part.skipped`), and that went with nothing said. Now each item is measured against Word's save, after core-ts's check 76. What Word's
  save leaves out too (ignorable content in a namespace Word doesn't understand, a foreign attribute, an unknown `w:` attribute or element
  in a host Word was measured in, what the repeated-child and read-through passes take out) is written without it and listed on the new
  **`last_save.dropped`**, with one WARNING line. Anything else (content Word understands that this model doesn't hold, a foreign element
  Word can't open, a shape no Word file measures) raises **`SaveLossError`** (`save.content_lost`, from `docx4j_py.openpackaging.save_gate`)
  before anything is written, unless **`pkg.check_loss_on_save = False`**, core-ts's switch, when it is written without and listed on
  **`last_save.lost`**. A part read and not changed is written from the bytes it was read from, so a reader is never refused. No `repair`
  value opens the gate, and `save(check=False)` doesn't skip it. None of Word 365's 373 saves in the fixtures holds anything it gates.
- **The default save records what the session introduced** ([CR-033](docs/change-requests/CR-033-what-a-save-writes.md) Phase A, the repair policy's P6): it
  runs the validator's walk over the parts it re-marshals, as `save(check=True)` does, and where it finds misplaced content, a cell that
  doesn't end with a paragraph or a measurement past what Word stores that the source didn't hold, it writes it as before, lists it in the new
  **`last_save.introduced`** and logs one WARNING line. `save(check=False)` skips the walk, for a caller saving in a loop; `check=True` still
  refuses. It costs about 14% of a save that re-marshals `Symbols.docx`'s main part.

- **An `mc:AlternateContent` with no `mc:Choice` understood and no `mc:Fallback` selects nothing, as Word reads it**
  ([CR-040](docs/change-requests/CR-040-an-element-that-selects-nothing-read-as-word-reads-it.md), WD REQ-305): it used to read the first `mc:Choice`. Such words
  are gone from every reader, with `mce.nothing_selected` on the text result naming the namespaces required. `mc_load_mode="word"` takes the element out
  where it used to keep it whole. The default load still keeps it in the tree and in a save.
- **The understood list is now what Word was measured to understand** (WD REQ-306, docx4j `824565363`): 114 URIs, nine new and thirteen gone, the old list
  kept beside it as `traversal-namespaces.txt`, which no selection reads. A `Choice` in a namespace new to the list is now read where its `Fallback` was.

- **`TextRevision.date` and `TextComment.date` are in WD REQ-702's form** ([CR-027](docs/change-requests/CR-027-text-model-profile-dates-and-embedded-objects.md) Phase B, Q2; docx4j
  `fc71f12e6`), in every view, where they were `w:date` as stored: the author's local time with its offset where
  `dateUtc` gives it (`2026-10-31T11:00:00+11:00`), with no designator where it does not (`2026-10-31T11:00:00`), `dateUtc`
  with `Z` where it is alone. The `Z` Word stores on `w:date` is never written, and under `markup_detail: author_date` a
  mark with no date writes `author: ` alone.
- **`altchunk.not_expanded`'s selector is the chunk's part name** ([CR-027](docs/change-requests/CR-027-text-model-profile-dates-and-embedded-objects.md) Phase A, section
  [10](docs/change-requests/CR-027-text-model-profile-dates-and-embedded-objects.md#10-phase-a-implementation-notes-2026-11-02); WD REQ-513, docx4j CR-070), the warning still carrying the
  content type, and `TextWarning.selector` is the branch, else the part name, else the content type.
- **A warning raised one level down names the outer part**, the embedded package's or the chunk's (WD REQ-801), the one
  the host package has, where it named the inner package's.
- **A main document part that cannot be read raises `Docx4JException` naming it** ([CR-027](docs/change-requests/CR-027-text-model-profile-dates-and-embedded-objects.md) Phase A, section 4.6;
  docx4j `4fdd80063`), where the result was empty. So does `extract(part)` for a header or footer, which raised
  `TypeError`. One level down it is `content.not_read`.

- **A bound control Word reads as plain text holds one paragraph** ([CR-014](docs/change-requests/CR-014-content-control-data-binding.md) Phase 1, section
  [9](docs/change-requests/CR-014-content-control-data-binding.md#9-phase-1-implementation-notes-2026-11-05); docx4j-core-ts CR-002 section 61 and its check 56, Word 365). Word can't
  open a file where a block control with a `w:dataBinding`, no type, `w:text` or `w:richText`, holds a second block, and
  its repair loses it; 0.1.0 and 0.2.0 wrote such files.
  - **A write that would add a block to one is refused**, before anything changes, tracked or not: `BindingError`, code
    `binding.one_paragraph`, naming Word's own error where measured (`InvalidArgument` for `insert_table`,
    `GeneralException` for `insert_ooxml` and `insert_xml`). That is every block writer of the content API, and a
    paragraph split: `insert_paragraph` beside its paragraph, a `Range`'s, `insert_table`, `insert_xml`, `insert_ooxml`,
    `insert_markdown`, `insert_break` and `insert_inline_picture` on a body, `insert_content_control` around its
    paragraph. No part is copied and no style defined first. `control.xml_mapping.delete()` frees the control.
  - **`ContentControl.insert_paragraph` at `"Start"` or `"End"`** joins the text to the paragraph of a single-line one,
    as Word's does, and that paragraph comes back; a multi-line one refuses.
  - **`set_mapping` and `set_mapping_by_node`** refuse a block control of those kinds that holds more than one
    paragraph, where they wrote a binding Word could not open.
  - **`apply_bindings`** over one that holds more writes one paragraph, as docx4j's `bind.xslt` does, keeping the
    first's `w:pPr` and removing the other blocks, what they held going with them; its entry says so.
  - **Such a control reads as Word reads it**: `ContentControl.type` is `"PlainText"` for one with no type or
    `w:richText`, and `is_multi_line` false, in `get_content_controls(types=...)`, `to_dict()`, `BindingEntry.kind` and
    `describe()` too, so `apply_bindings` drops a newline there as Word does, where it wrote a `w:br`. The file is left as
    it is, and a file holding such a control is read and saved unchanged.
  - **A bound `w:richText` block control is bound as text, both ways**, where both passes skipped it: Word refreshes one
    from its node on open, so a text written there was lost. One at run level, or bound by `w15:dataBinding`, or whose
    node holds flat OPC stays skipped.
  - `insert_text(..., "Replace")` on such a control, or its `body()`, writes in place of its text, keeping its paragraph
    and `w:pPr`, where it made a new paragraph.

- **A bound date is formatted as Word formats it** ([CR-014](docs/change-requests/CR-014-content-control-data-binding.md) Phase 1b, section
  [10](docs/change-requests/CR-014-content-control-data-binding.md#10-phase-1b-implementation-notes-2026-11-05); docx4j CR-058 phase 1, held to its `BoundDateFormatTest` on
  Word 365's probes). `w:dateFormat` is a DATE field's picture language: `format_date` and `apply_bindings` go through
  the field code's converter, so `h:mm am/pm` is `2:05 PM`, where it was `2:05 a5/p5`. Month, weekday and AM/PM names are
  the language's: `w:lid`, else the document's default language, else English (`22 Oktober 2026`, `Okt. 2026`), where they
  were English. The names come from a committed CLDR table of `en`, `en-AU`, `de`, `fr` and `tr`; a language it lacks is
  shown in English and the entry says so. A stored value is read as an `xs:dateTime` or `xs:date`, `Z` or offset read
  past: one with a space before its time is shown as stored, as anything else that is no date is.

- **A DATE field's `h` and `hh` run 1 to 12** ([CR-014](docs/change-requests/CR-014-content-control-data-binding.md) Phase 1b; docx4j `9b9d053cb`, Word 365): `h:mm am/pm` at noon
  is `12:05 PM`, where it was `0:05 PM`. Only hours 0 and 12 move.

- **A store item ID that names no part is resolved as Word repairs it** ([CR-014](docs/change-requests/CR-014-content-control-data-binding.md) Phase 1c, section
  [11](docs/change-requests/CR-014-content-control-data-binding.md#11-phase-1c-implementation-notes-2026-11-05); docx4j CR-058 phase 2, held to its `StoreItemRepairTest`). Where
  a `w:storeItemID` names no part, `apply_bindings`, `update_from_content_controls`, a control's write and the text model
  read the part whose root matches the XPath's first step, under the binding's own prefix mappings; of several, the
  first in part-name order whose XPath selects a node. `apply_bindings` writes that part's ID into the binding, as
  Word's save does, and says so in its entry; the text model writes nothing. Where no part fits, the control keeps its
  surface and its ID (`no_part`), as before.

- **A package holding two entries of one name is refused** ([CR-032](docs/change-requests/CR-032-a-package-holding-two-entries-of-one-name-is-refused.md), section
  [10](docs/change-requests/CR-032-a-package-holding-two-entries-of-one-name-is-refused.md#10-phase-a-implementation-notes-2026-11-04); WD REQ-206): OPC part names compared without case, as the
  store looks them up (a backslash folded, the leading slash dropped), over every entry, `[Content_Types].xml` and
  the relationships parts included, in a zip, a directory, a flat OPC document and a memory store's mapping alike.
  The load raises **`DuplicateEntryException`** (an `InvalidFormatException`; `code` `package.duplicate_entry`,
  `entries` each name's count) naming each entry, before it reads anything, the message naming the option. It was
  the last copy read silently, and an untouched save dropped the first; where the copy was a relationships part, the
  save lost the parts the first named. An embedded document or an `altChunk` holding one is refused by its own load
  (`content.not_read`, `altchunk.not_expanded`), and `insert_ooxml` refuses such a flat OPC fragment
  (`ooxml.no_main_part`).
- **A part whose XML is not well formed is refused when read, not mended** ([CR-031](docs/change-requests/CR-031-a-part-not-well-formed-is-refused.md), sections
  [10](docs/change-requests/CR-031-a-part-not-well-formed-is-refused.md#10-phase-a-implementation-notes-2026-11-03) and [11](docs/change-requests/CR-031-a-part-not-well-formed-is-refused.md#11-phase-a2-and-phase-b-implementation-notes-2026-11-03); docx4j CR-065 D1). `contents`, `read_contents()` and a generic XML part's `tree`
  raise `Docx4JException` naming the part and lxml's reason (`Problem with part /word/document.xml: Premature end of
  data in tag t line 2, line 2, column 351`), lxml's `XMLSyntaxError` its deepest cause. Before, lxml's recovery read
  the part up to its first error, or around it, and dropped the rest with no report, even under
  `LoadOptions(strict=True)`, and a save after any read or edit wrote the mended part. So a file that read before,
  wrongly, now raises. The load is still lazy: a part never read costs nothing and is saved byte for byte, as docx4j
  does.
  - **The text model** raises for a main part so read and gives `content.not_read` for another story part
    (CR-027). It reads as for a package without a styles, numbering or settings part so read, marked by
    `part.not_read`.
  - **The content API** raises the part's own exception where it needs such a part: the property resolver and
    every reader that resolves styles, and the list readers (`is_list_item`, `list_item`, `list`, `body.lists`, the
    `List` and `ListItem` views), which read a numbering or styles part that would not parse as absent, so that a
    numbered paragraph was no list item with nothing said. A numbering part raises only over a paragraph that
    names a list (a `w:numId` other than 0, its own or its style's). The resolver's readers raise there too
    (`left_indent`, `outline_level` and the rest), since the merge asks for the level's indent.
  - Needs docx4j-xsdata 26.2.5 (below).

- **`CREATEDATE` and `SAVEDATE` under `fields: update` show what Word shows** ([CR-025](docs/change-requests/CR-025-dates-in-the-packages-zone-and-tier-one-fields.md) Phases B and B2,
  sections 12 and [13](docs/change-requests/CR-025-dates-in-the-packages-zone-and-tier-one-fields.md#13-phase-b2-implementation-notes-2026-10-28)). They gave the core property's raw W3CDTF
  text (`2024-02-03T04:05:06Z`), with or without `\@`; now the instant, cut to the minute and shown in the package's
  zone, in Word's default short date and long time where there is no `\@` (`2/3/2024 3:05:00 PM` in Sydney). A
  core property's date alone or time with no offset is UTC, as Word 365 reads it (docx4j's date-forms probe,
  `tests/fixtures/date-forms-cr067/`). `QUOTE` with no argument gives an empty result, as Word's does.
- **Dates Word does not write are read and saved as Word reads and saves them** ([CR-025](docs/change-requests/CR-025-dates-in-the-packages-zone-and-tier-one-fields.md) Phase B2). A
  date-only `w:date` on a revision or a comment reads as local midnight in the package's zone, where it read as no
  date; a date-only `w:fullDate` as midnight. A default save writes a date-only or offset-free `w:date` or `w:fullDate`
  as Word's save does, the nominal clock to the minute with a `Z` (`2024-02-03` as `2024-02-03T00:00:00Z`), each
  rewrite on `last_save.normalised`; a value with a `Z` or an offset is never touched, and `save(normalise=False)` keeps
  the source's spelling. Word writes neither form, so a file Word wrote saves as before.

- **A typed list refuses what its element cannot hold** ([CR-020](docs/change-requests/CR-020-misplaced-content-refused.md) Phase A, section
  [10](docs/change-requests/CR-020-misplaced-content-refused.md#10-phase-a-implementation-notes-2026-10-27); the counterpart of docx4j's
  `ArrayListDocx4j.checkParent` and docx4j CR-064). Every list of the generated model checks what code
  appends, inserts, extends or sets against what the schema allows in it, by class, or by element name
  where the holder's class has the same shape (`w:hyperlink` has seven classes). An item it cannot hold
  raises `MisplacedContentError` (`target.misplaced`; an `InvalidTargetError` and a `TypeError`) at the
  line that added it, naming the holder's field and the item, with where the item goes:
  `` `R.content` can't hold a `Tbl` (`w:tbl`) `` (a table is the paragraph's sibling: put it in the
  body, a table cell or a block-level content control). Word 365 refuses to open most such files
  outright and repairs the rest (11 and 7 of docx4j-core-ts's check 72, one repair dropping text), so
  the only code this breaks wrote files Word could not read as written.
  - A load is never checked: a file is read as written, and the corpus and the test suite hold no
    parsed content the check would refuse.
  - `docx4j_py.child.unchecked()` (also from `docx4j_py.model.content`) builds a forbidden tree on
    purpose, as a test reproducing a broken file does.
  - The builders refuse the same: `sdt([p(...)], form="run")`, a paragraph in a run-level control, now
    raises. An item that would be written with an `xsi:type` (a subclass where its base belongs) is refused, except on
    the Dublin Core elements declared with no type, where OPC's core properties need
    `xsi:type="dcterms:W3CDTF"`.
  - Every generated namespace is checked, 509 list fields; a parse of `Symbols.docx` costs about 1%
    more.

- **A measurement a setter would write beyond Word's range is refused**
  ([CR-022](docs/change-requests/CR-022-integer-measurements-refused-beyond-words-range.md), sections
  [10](docs/change-requests/CR-022-integer-measurements-refused-beyond-words-range.md#10-phase-a-implementation-notes-2026-10-26)
  and [11](docs/change-requests/CR-022-integer-measurements-refused-beyond-words-range.md#11-phase-b-the-records-2026-10-27);
  the counterpart of docx4j CR-066 and docx4j-core-ts CR-002 section 65). Word 365 stores a twips or
  half-point measurement in 16 bits and keeps the low 16 bits of anything larger: 0.2.0's
  `paragraph.left_indent = 400000` wrote `w:left="8000000"`, which Word reads as -3,959 twips (docx4j
  CR-065's probe). Every setter that writes an integer measurement now raises `MeasureRangeError` (a
  `ContentError` and a `ValueError`, code `value.out_of_range`) **before it changes anything**, the
  message giving the value and Word's range in the caller's units and the hint what to pass.
  - **The content API** refuses where Word 365's own Office JS setters refuse, at their limits as
    measured ([CR-024](docs/change-requests/CR-024-office-js-setters-as-word-runs-them.md), core-ts's
    check 71b), each on the value as written: `space_before` and `space_after` 0 to 1,584 pt,
    `line_spacing` 0.75 to 1,584 pt (so `line_spacing = 0` is refused where it wrote `w:line="0"`),
    `Font.size` 1 to 1,638 pt after rounding to a half-point (0.9 is taken; 0 still removes `w:sz`
    and `w:szCs`, as documented since 0.1.0; a negative is refused), a level's text indent short of
    1,584 pt either way, a cell width that is not negative; and at the faithful range elsewhere: the indents
    (-1,638.4 to 1,638.35 pt; a first-line indent to 1,638.35, a hanging one to 1,638.4), a cell's
    width, a level's marker indent.
  - **The python-docx facade** refuses a `Length` Word would misread, where python-docx writes it:
    a section's page size and seven margins, a paragraph format's indents, spacing and line spacing
    (under the rule the write leaves), tab stops, `Font.size`, a row's height (under its rule), a
    cell's width and the column widths `add_table` and `add_column` divide out.
    `line_spacing_rule` and `height_rule` hold the value already set to the new rule's range.
  - **The builders** refuse `size=` (`r`, `p` and everything over them), `tc(width=)` and `tbl`'s
    column widths and their sum.
  - **The limits** are per attribute, measured, never assumed: 60 rows in
    `docx4j_py/resources/integer-limits.json` (`values.integer_limit`, `integer_limits()`,
    `unmeasured_attributes()`), from docx4j CR-066's probe rounds 5 and 6 (Word 365, 2026-10-26; the
    group files and Word's saves are fixtures in `tests/fixtures/integer-limits/`, and a test holds
    every row to them). An attribute the probe did not measure is not checked. The seven attributes
    Word writes 65,535 back in as `"-1"` (`w:before`, `w:after`, the five unsigned page margins) stop
    at 65,534; an exact line spacing or row height is 1 to 32,768 twips, from Word's saves; a negative
    in an attribute Word stores unsigned is refused.
  - A value already in a file is left as it is (CR-021 Q7: the wrap is never emulated); CR-020
    Phase B reports it with the same table and code. No sensible measurement is that large, so the
    only code this breaks set a value Word was already misreading.

- **An integer attribute is read exactly as written** ([CR-021](docs/change-requests/CR-021-integer-attributes-read-as-word-reads-them.md)
  phase 0; the fork's stage 14). `" 240 "`, `"1_000"` and digits from other scripts used to bind as
  integers through Python's `int()`, where Word refuses the document. They're now kept as their text
  and listed in `part.kept`. In WordprocessingML a save drops them; elsewhere it writes the integer,
  as before.

### Deprecated

- **`include: comments`** ([CR-035](docs/change-requests/CR-035-one-setting-for-comments.md)): a spelling of `comments: true`, with a
  `DeprecationWarning` naming the new form, in every form `include` takes. It stays until 1.0 or a later CR.

### Fixed

- **List numbers in words, Chinese and Thai are Word's** ([CR-033](docs/change-requests/CR-033-what-a-save-writes.md) section
  [17.4](docs/change-requests/CR-033-what-a-save-writes.md#174-letters-words-and-counting-characters-past-the-first-few-2027-01-01)). `Twenty-one` and `One hundred first`, where they
  were `Twenty-One` and `One Hundred First`; `chineseCounting` writes 10 as `十` and 100 as `一○○`; `thaiLetters` leaves out a letter Word leaves out, so every number from 4 was one letter
  behind. `chineseCountingThousand` writes 10 as `十` and 101 as `一百〇一`; `russianLower` and `russianUpper` have the letter `ы`, so every number from 26 was one letter ahead; Roman numerals go on past
  3999. `lowerLetter`, `upperLetter` and `thaiLetters` start again once each letter has been repeated 30 times, `hebrew1` and `arabicAlpha` after 392, and `chicago` after 120. A legal-style
  number keeps the zero of a `01` it takes from the level above. 0.1.0 and 0.2.0 have the defects.
- **A field's `\* FirstCap` changes the first letter alone**, as in Word (the same section; docx4j `f79d25de6`): `ONE TWO` stays as it is, where the text model's `fields: update` made it
  `One two`. **`\* Caps` leaves a word in capitals as it is**, unless it ends the text or the whole text is in capitals: `in the USA today` is `In The USA Today`, where it was `In The Usa Today`.
  And a second capitalisation switch is applied after the first (`\* Upper \* Caps`). 0.2.0 has the defects.
- **Three East Asian list formats are numbered** (the same section): `taiwaneseCountingThousand`, `ideographLegalTraditional` and `ideographDigital`, which were written in ordinary digits.
- **An equation one author inserted and another deleted is read and resolved as such**
  ([CR-050](docs/change-requests/CR-050-a-deletion-inside-an-insertion-in-an-equations-run.md); docx4j `28b5a4e91` and `c8c09a13d`). Word writes the
  deletion inside the insertion, in a run of the equation or in a fraction's, a root's or a script's own properties, and loading dropped it. The
  text then showed a deleted fraction as if it stood, `get_tracked_changes()` lacked the deletion, and saving after any edit, `accept_all()` or
  `reject_all()` raised `SaveLossError`. 0.2.0 has the defect. `CTRPrChange` gains `del_value`, and three classes are added.
- **The markup view marks a fraction, root or script that was itself inserted or deleted** (the same CR). It was written with no marker unless its
  contents were tracked too. 0.2.0 has the defect.
- **The LaTeX of a tracked equation is the same in a view as once its changes are resolved** (the same CR): `c^{2}`, where a view wrote `{c}^{2}`.
- **A field with no end no longer hides the text after it** ([CR-011](docs/change-requests/CR-011-one-text-model.md) section
  [20](docs/change-requests/CR-011-one-text-model.md#20-a-complex-field-with-no-end-is-no-field-2026-12-31); docx4j `9b5305623`). Where a complex
  field's `begin` had no `end`, the rest of the body, the header or the note was missing from the text and the Markdown, with no warning.
  Word has no field there and shows all of it as text, the field's code included, and so does this now. The field isn't computed and is no
  link. A field code outside every field, or in a field's result, is text too, as in Word. `Paragraph.text` and `Body.text` had the text
  after such a field already, and still leave its code out. 0.2.0 has the defect.
- **Text deleted inside an inserted field no longer shows in the accepted view** ([CR-011](docs/change-requests/CR-011-one-text-model.md) section
  [21](docs/change-requests/CR-011-one-text-model.md#21-what-is-tracked-inside-an-inserted-field-in-the-views-2026-12-31)). Where a field was
  inserted with changes tracked, `extract()`, its plain text and its Markdown showed text deleted beside the field's code or end, or in a text
  box or an equation in its result, as if it were still there. The original view showed text inserted in such an equation. Both views now
  give what Accept All and Reject All leave. 0.2.0 has the defect.
- **Accepting a deletion that covers only part of a field takes the whole field, as Word does**
  ([CR-010](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md) section
  [15](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md#15-a-field-deleted-in-part-is-deleted-whole-2026-12-31)). Where a
  field's `begin` or `end` was in a tracked deletion and some of the field wasn't, `accept_all()` left the rest: code such as
  `\* MERGEFORMAT`, which Word then showed as text, or the result. Now nothing of the field is left. If it runs over several paragraphs, the
  text before and after it is joined into one. The accepted view leaves the field out, the markup view shows its result as deleted, and
  `get_tracked_changes()` lists one deletion over it, as Word does, where it listed two or three. 0.2.0 has the defect. A field that begins in one
  table cell or content control and ends outside it is still resolved in part where only one of its ends is deleted.
- **Rejecting an inserted last paragraph takes it away, as Word does** (the same CR, section
  [16](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md#16-an-inserted-last-paragraph-rejected-and-a-paragraph-emptied-late-2026-12-31)).
  At the end of the document or of a text box, `reject_all()` left an empty paragraph. If only the paragraph's mark was inserted, its text
  stays and it loses its alignment, indents and other paragraph formatting. The original view follows. 0.2.0 has the defect.
- **A tracked deletion before a table or a content control no longer leaves a blank line** where another author's change emptied the paragraph (the same section).
- **A list level with no `w:start` is numbered from 0, as in Word** ([CR-033](docs/change-requests/CR-033-what-a-save-writes.md) section
  [17.2](docs/change-requests/CR-033-what-a-save-writes.md#172-a-level-with-no-wstart-counts-from-0-2026-12-31); docx4j `c107a79c3`). Word leaves the
  element out when it saves a level that starts at 0, so such a list was numbered one too high in `list_string`, the text and the Markdown. A
  count of 0 in letters or Roman numerals has no numeral: `.`, not `0.`. If your code builds a `w:lvl` and expects 1, give it a `w:start` of 1.
  0.2.0 has the defect.
- **List numbers at 0 in other alphabets, legal-style numbers and a start of -1 are as Word draws them** (the same CR, section
  [17.3](docs/change-requests/CR-033-what-a-save-writes.md#173-a-count-of-0-in-other-formats-legal-style-numbers-and-a-start-of--1-2026-12-31)).
  A list starting at 0 has no numeral for it in Russian, Hebrew, Arabic, Thai, Bulgarian or Turkish letters or in `chicago` symbols, and Chinese and Japanese
  counting have `〇` or `○`. A legal-style level (`w:isLgl`) shows its own number in decimal too, unless it is `decimalZero`. A level whose start is
  negative has no label. 0.2.0 has the defects.
- **A level that `set_level_numbering()`, `set_level_bullet()` or `set_level_indents()` adds to a list starts at 1** (the same section). It
  stated no start, so Word numbered it from 0. 0.2.0 has the defect.
- **Text a table style hides is left out, and text it shows is read** ([CR-008](docs/change-requests/CR-008-table-conditions-in-the-resolver.md) section 11.1), as Word
  reads it. A table style can hide text (`w:vanish`), its own or a header row's, a band's or a corner's, and hiding twice, by the table style and by the paragraph's, shows it. 0.2.0 left the table out,
  so it had both the wrong way round: it read text Word hides, and it left out text Word shows. What changes: `Paragraph.text` and every reader over it (`Body.text`, `Table.values`, `search`, ranges and their
  offsets), and the text model (`extract`, plain text and Markdown). `TextOptions(hidden=True)` still brings hidden text in, marked as hidden.
- **A table whose `w:tblStyle` names no table style takes the document's default table style**
  ([CR-008](docs/change-requests/CR-008-table-conditions-in-the-resolver.md) section 2.2), as Word reads it: a style the document doesn't have, or a
  paragraph, character or numbering style. `Table.style`, `effective_style_id`, `effective_table_style` and `reaches_default_table_style` follow;
  `Table.style_id` still says what is written, and a save keeps it. In 0.2.0 `style` gave the missing id's name, and a paragraph style's properties applied.
- **A document linked to a content control is no longer written over** ([CR-049](docs/change-requests/CR-049-every-bound-control-bound-in-a-row-a-cell-a-branch-and-a-text-box.md) section 15.3). Word can bind a rich-text control to a whole
  document kept in the custom XML. `apply_bindings()` put that document's raw XML in the control as text, and
  `update_from_content_controls()` replaced the document in the data with the control's plain text. Both now skip such a control
  (`rich_text`). 0.2.0 has the defect.
- **A content control bound by `w15:dataBinding` to plain text is read by its value** (the same section), as Word shows it.
- **One content control whose XPath can't be evaluated no longer stops `apply_bindings()`, `update_from_content_controls()` or `fill()`**
  ([CR-049](docs/change-requests/CR-049-every-bound-control-bound-in-a-row-a-cell-a-branch-and-a-text-box.md) section 14). It raised `BindingError`, and nothing in the document was filled in. It is now
  skipped with the reason (`bad_xpath`). An OpenDoPE `od:RptPosCon` control, whose XPath is a condition such as `position()=last()`, is
  skipped as `position_condition`, with no warning. 0.2.0 has the defect.
- **A bound check box is ticked as Word ticks it** (the same section): for exactly `true` or `1`. `apply_bindings()` ticked it for `True`,
  `on`, `yes` and ` true ` too, and Word unticked it on opening the file. Where the value is `true` with only line feeds beside it, the box is
  left as it is, as Word leaves it. 0.2.0 has the defect.
- **`fill()` writes Python's `True` and `False` as `true` and `false`** (the same section). It wrote `True`, which Word reads as unticked. 0.2.0
  has the defect.
- **`traversal.text_of()` and `str(table)` include the text of content controls round tables, rows and cells** (the same section). They
  left it out, with nothing said. 0.2.0 has the defect.
- **`apply_bindings()` shows a list item that has no display text by its value** ([CR-014](docs/change-requests/CR-014-content-control-data-binding.md) section 14.6), as docx4j does. It
  showed the control's placeholder. Word writes "Choose an item." as such an item. 0.1.0 and 0.2.0 have the defect.
- **A content control bound round a table cell or row no longer stops `apply_bindings()`** ([CR-049](docs/change-requests/CR-049-every-bound-control-bound-in-a-row-a-cell-a-branch-and-a-text-box.md)
  section 10). It raised `MisplacedContentError`, and the controls after it weren't filled in. 0.1.0 and 0.2.0 have the defect.
  - A cell shows the value in its first paragraph. Its other paragraphs go, with a note in the result, since Word repairs a file
    with more than one there.
  - **A row is left as it is**, as is a control round several cells, and the result lists it as skipped (`bound_row`,
    `bound_cells`) with a warning. Word repairs any file with one, whatever it holds. Bind a control in each cell instead.
  - `update_from_content_controls()` no longer writes such a row's text into the data.
- **Text written into a table cell with a bound content control round it now reaches the data** ([CR-049](docs/change-requests/CR-049-every-bound-control-bound-in-a-row-a-cell-a-branch-and-a-text-box.md) section 10).
  Word shows the data when it opens the file, so these edits were lost: `cell.value = ...`, `row.values`, `table.values` and
  `insert_text(..., location="Replace")` on the cell; and any text written while the control showed its prompt, which it now
  replaces. 0.1.0 and 0.2.0 have the defect.
- **Replacing or deleting text across two paragraphs of a bound control** wrote a line feed to the data in place of what was left
  (the same section). 0.2.0 has the defect.
- **`apply_bindings()` fills in every bound content control** ([CR-049](docs/change-requests/CR-049-every-bound-control-bound-in-a-row-a-cell-a-branch-and-a-text-box.md) section 11), those in text boxes and in every
  branch of an `mc:AlternateContent` included. Word refreshes them itself, but any other reader of the file saw the old text. The
  result's entry for one has `address` None and a note saying where it is. 0.1.0 and 0.2.0 have the defect.
  - A bound check box, date, list or empty value in such a branch between blocks no longer raises `address.read_only`, which
    stopped the pass in 0.2.0.
  - `fill()` finds a text box's binding whether or not the document has been read; it used to skip it once it had.
- **A list item whose paragraph mark is tracked as deleted is no longer counted** ([CR-052](docs/change-requests/CR-052-the-original-views-formatting-list-labels-and-struck-text.md) Phase B). `list_item`
  now gives what Word's `listItem` does: the deleted item has its level's first number, and the items after it the numbers they
  will have once the change is accepted. Deleting the third of four gives 1, 2, 1, 3, where it gave 1, 2, 3, 4. 0.2.0 has the
  defect.
- **The `markup` view numbers list items as Word prints them with tracked changes shown** ([CR-052](docs/change-requests/CR-052-the-original-views-formatting-list-labels-and-struck-text.md) section 11.2; WD REQ-510,
  docx4j `b07c6ff2e`). A deleted or moved-away item has its number in the original, and any other the number it will have once the
  changes are accepted. Deleting the second of three gives 1, 2, 2, where it gave 1, 2, 3. 0.2.0 has the defect.
- **A list that overrides a level has that level's bullet font and suffix in its label** (the same Phase B). They were taken from
  the level it replaces.
- **A document protection password in ISO's form is kept when the settings part is saved**
  ([CR-033](docs/change-requests/CR-033-what-a-save-writes.md), section
  [15](docs/change-requests/CR-033-what-a-save-writes.md#15-isos-password-attributes-and-the-names-76j-never-measured-2026-12-29);
  docx4j CR-088 part 1, `6ba991b67`). `w:documentProtection` and `w:writeProtection` may hold their password as
  `w:algorithmName`, `w:hashValue`, `w:saltValue` and `w:spinCount`, which this package didn't model. Once the settings
  part was read, as turning tracked changes on does, a save kept the restriction and lost its password. 0.1.0 and 0.2.0
  do this too. `CTDocProtect` and `CTWriteProtection` gain `algorithm_name`, `hash_value`, `salt_value` and
  `spin_count`.
- **A save no longer says Word would drop a `w:` attribute that Word knows** (CR-033 section 15). The save gate took any
  `w:` attribute missing from the model for one Word doesn't know, wrote the part without it and listed it on
  `last_save.dropped`. An attribute ISO/IEC 29500 declares, such as `w:objectEmbed`'s `w:drawAspect`, now counts as lost: a
  changed part holding one raises `SaveLossError`, unless `pkg.check_loss_on_save = False`.
- **The original view reads the formatting the document had** ([CR-052](docs/change-requests/CR-052-the-original-views-formatting-list-labels-and-struck-text.md)
  Phase A; WD REQ-408, docx4j `0a0b8e703`). Where formatting was changed with tracking on, `extract(view="original")`,
  `to_markdown(view="original")` and `get_text(view="original")` read it as it is now. So text hidden with tracking on was
  missing, though Reject All brings it back, and a paragraph had its new list, style and indent. They now read what the
  change recorded. 0.2.0 has the defect.
- **Text whose paragraph mark was deleted takes the style of the paragraph it joins** (the same Phase A), in the default
  view of `extract` and `to_markdown` too, as after Accept All. With a style that hides text, it was left out or shown
  wrongly. 0.2.0 has the defect.
- **A heading or list style added to a document no longer joins one of its lists**
  ([CR-051](docs/change-requests/CR-051-known-styles-as-word-365-writes-them.md) Phase A). In a document with three or more
  lists of its own and no Heading 1, `paragraph.style = "Heading 1"` made the heading the next item of the document's third
  list, and List Bullet or List Number took a later one. A heading added now has no numbering, and each List Bullet or List
  Number style gets a list of its own. This covers a Markdown import and `docx4j_py.docx` too. 0.1.0 and 0.2.0 have the
  defect. A document they saved keeps it: remove the `w:numPr` from its heading styles.
- **An edit to a document from non-English Word no longer changes the look of its other text**
  ([CR-051](docs/change-requests/CR-051-known-styles-as-word-365-writes-them.md) Phase A2). Word gives its built-in styles
  other ids in other languages: a German document's Normal is `Standard`. Adding a comment, a list, a link, a table style
  or `style_built_in` there added a second style of the same name, and Word merges the two and keeps the added one, so the
  document's own comments or lists were redrawn in it. The document's own style is now found by its name and used, and a
  style that has to be added is based on the document's own Normal, where it was based on nothing. This covers a Markdown
  import and `docx4j_py.docx` too. 0.1.0 and 0.2.0 have the defect.
  - `style` and `style_built_in` read such a style by its built-in name (`"Heading 2"`, `"Heading2"`), where they gave
    the id and `"Other"`.
  - `ensure_style` returns the id to write, which may not be the one asked for.
  - A linked style is added with its partner: Heading 1 with "Heading 1 Char", as Word's files have them. Word dropped the
    link of a heading added alone.
  - A style whose id is a built-in's but whose name isn't, such as `Heading1` named "My Heading One", is no longer taken
    for the built-in, as Word doesn't take it.
  - In a document holding one list style under two ids, a paragraph on either reads with its bullet or number, as Word
    draws it (docx4j `a7cf54ad5`). The one the list doesn't name read as having none.
- **A style set in a document with no styles part is no longer lost**
  ([CR-047](docs/change-requests/CR-047-word-defaults-where-a-package-states-none.md) Phase C, section
  [14](docs/change-requests/CR-047-word-defaults-where-a-package-states-none.md#14-phase-c-implementation-notes-2026-12-29)).
  Setting `paragraph.style = "Heading 1"` there wrote the style's name with nothing defining it, and Word read the
  paragraph as Normal and dropped the name on its next save. The document is now given a `/word/styles.xml` holding only
  the styles used, with no document defaults and no language, so everything else keeps the look Word gives it. The same
  goes for lists, comments, hyperlinks, tables, a Markdown import and `docx4j_py.docx`. `ensure_style` with an id nothing
  defines now raises `StyleError` there, as it does elsewhere.
- **A document whose tables Word formatted can be edited again, and `w:cnfStyle` keeps its twelve attributes**
  ([CR-033](docs/change-requests/CR-033-what-a-save-writes.md), section
  [16](docs/change-requests/CR-033-what-a-save-writes.md#16-wcnfstyles-twelve-attributes-2026-12-29); docx4j CR-088 part
  2, `56c8370a4`). Word writes `w:firstRow`, `w:oddHBand` and ten more beside `w:val`, in about 1.3% of real documents.
  0.1.0 and 0.2.0 drop them from a part they write anew, and since the save gate (unreleased) such a save was refused.
  `CTCnf` gains the twelve, `first_row` to `last_row_last_column`, and an effective `w:pPr` or `w:tcPr` carries either
  form whole.
- **A list can be added to a document that has a custom number format, and its labels are Word's**
  ([CR-033](docs/change-requests/CR-033-what-a-save-writes.md), section
  [17](docs/change-requests/CR-033-what-a-save-writes.md#17-a-lists-custom-number-format-2026-12-31); docx4j CR-088 part 3,
  `6ccfaaa53`). Word can number a list `001, 002, 003, ...` or in Greek numerals, which this package didn't model. Adding a list
  to such a document was refused with `SaveLossError` (the save gate is unreleased; 0.2.0 saves it with the number format
  gone), and the labels read `1.` where Word shows `001.`. The format is now kept, and `list_string`, the text and the exports
  number it as Word does. Word draws a custom format it doesn't know in decimal, and so does this.
  - `Lvl` gains `alternate_content`, where Word puts a custom format, `NumFmt` gains `format`, and `NumberFormat` gains `CUSTOM`,
    `BAHT_TEXT` and `DOLLAR_TEXT`. `Lvl.num_fmt` is None for such a level: `num_fmt_of(lvl)`, in
    `docx4j_py.model.listnumbering`, gives the format Word reads.
  - A list in the `japaneseCounting` format is numbered 一, 二, 三, as in Word. It was 1, 2, 3 (docx4j `936cc3ccb`).
- **A language written as a hex code no longer stops the fonts being read** (CR-047 section 15.3). With
  `<w:themeFontLang w:val="0409"/>`, `Font.name` and `fonts_in_use()` raised `TypeError`. 0.2.0 has the defect.
- **`fonts_in_use()` counts the default paragraph style's font where a `w:pStyle` names no paragraph style**
  ([CR-047](docs/change-requests/CR-047-word-defaults-where-a-package-states-none.md) section 11.8; docx4j
  `7fec31c53`). Such a paragraph is set in the default style, and `Font.name` read it so, but its font was missing from
  `fonts_in_use()` and the style from `styles_in_use()`, so the font mapper was never offered it.
- **`xsi:nil` is ignored as Word ignores it: a nil element was skipped**
  ([CR-046](docs/change-requests/CR-046-xsi-nil-read-as-word-reads-it.md), section
  [10](docs/change-requests/CR-046-xsi-nil-read-as-word-reads-it.md#10-phase-a-implementation-notes-2026-12-23);
  docx4j CR-089 phase 9, `5636c75d7`; WD REQ-324). Apache POI writes `<w:t xsi:nil="true"/>` for a text set to null,
  and Word ignores `xsi:nil`, whatever its value, on every element tried: the element and all it holds are read, drawn
  and saved as though the attribute weren't there. This package followed XML Schema, and since nothing in its model is
  nillable, an element carrying `xsi:nil="true"` was skipped whole. A paragraph, run, content control, table, row,
  cell, style, comment or text was missing from the content API and the text with no warning, `strict=True` refused
  the part, an edited save raised `SaveLossError`, and a nil root (a header's `w:hdr`) made the part unreadable.
  - **What a load reads.** Every typed parse hides the attribute, whatever its value or prefix: each part's, the repair
    passes' reparses, an `mc:AlternateContent` branch's children, the document properties, and a fragment's
    (`wml(...)`, `insert_ooxml`), which is a departure from docx4j, whose fragment reader doesn't. Nothing is reported.
    A part held as an lxml tree (custom XML data, a part of a type this package doesn't model) keeps its `xsi:nil`.
  - **What a save writes.** A part written anew writes no `xsi:nil`, as Word's save doesn't. A part never read is
    still written byte for byte.
  - **The cost.** A part whose bytes hold neither the XML Schema instance namespace nor a character reference pays two
    substring tests, 0.26 ms on `Symbols.docx`'s 772 KB main part. One that does pays 5 to 7% of its parse.

- **An equation holding a bookmark, a range mark, a permission mark or a proofing mark is LaTeX, not its runs' text**
  (docx4j `5f1bf4945`; no CR, on the user's word, recorded in
  [CR-011](docs/change-requests/CR-011-one-text-model.md#132-the-content-as-built) section 13.2). An equation may hold,
  among its elements and in any argument, a bookmark's, a comment's, a move's or a custom XML range's start or end, a
  `w:permStart`, a `w:permEnd` or a `w:proofErr`. Word draws nothing for them. The LaTeX converter
  (`docx4j_py.model.math.OmmlToLatex`) refused each as an unsupported element, so `extract`, `plain_text` and
  `markdown` wrote the equation as its runs' text: `$x=p+q2$` where it is `$x=p+\frac{q}{2}$`. It now skips them, as
  docx4j's does. A `w:ins`, `w:del`, `w:moveFrom` or `w:moveTo` around math elements holds content, so it is not a
  mark: the converter still refuses one, and an equation holding one is still its runs' text in a view that keeps it,
  as docx4j's was at that commit. A move comes with its range marks, so in a view that drops the move's source the
  equation is now LaTeX.

- **Under lxml 6.2 a part not well formed is read as far as it was under lxml 6.1** (no CR, on the user's word,
  recorded in [CR-031](docs/change-requests/CR-031-a-part-not-well-formed-is-refused.md#143-where-it-runs-and-the-cost)
  section 14.3 and [CR-033](docs/change-requests/CR-033-what-a-save-writes.md#13-phase-d-implementation-notes-2026-11-10)
  section 13). lxml 6.2.0 and 6.2.1 (security releases, 2026-11-27 and 2026-11-29) changed `iterparse`: when the parse
  fails, every event of the 32 KB it was reading is lost, where 6.1 gave them first. The readers that stop at a part's
  root, or read as far as its error, used it, so under lxml 6.2, with the error in a part's first 32 KB:
  - a part with a document type declaration and an entity past libxml2's amplification limit (the billion laughs) was
    refused with that limit's message, not as a DOCTYPE;
  - a custom XML properties part gave no `ds:itemID`, so its store was not registered by it;
  - a chart part was refused as not a chart space, not with its parse error;
  - under `repair="word"`, a relationships part with an error inside it, not cut at its end, kept none of the
    relationships before the error.

  Each now reads through one reader, `runtime.parse_events`, which gives every event before an error under either
  lxml, and none of the `end` events lxml 6.2's `XMLPullParser.close()` makes up for what a cut part leaves open. The
  root sniff of every part read now parses its start tag rather than its first 32 KB: 36 µs on `Symbols.docx`'s main
  part, where it was 680 µs.

- **An `mc:AlternateContent` in run properties is read as Word reads it, so a document with an emoji loads and saves**
  ([CR-042](docs/change-requests/CR-042-mc-alternate-content-in-run-properties-read-as-word-reads-it.md), sections
  [10](docs/change-requests/CR-042-mc-alternate-content-in-run-properties-read-as-word-reads-it.md#10-phase-a-implementation-notes-2026-12-22)
  and [11](docs/change-requests/CR-042-mc-alternate-content-in-run-properties-read-as-word-reads-it.md#11-phase-b-implementation-notes-2026-12-22);
  docx4j CR-091; WD REQ-302). Word writes one in the `w:rPr` of every run holding an emoji, and reads one in any run
  properties, for any property. The model has no place for it there, so the load skipped it: its properties were
  lost (a `w:vanish` in the branch Word reads, say, so hidden text was read), `strict=True` refused the document, and
  an edited save raised `SaveLossError`.
  - **What Word reads.** The branch it selects (the first `mc:Choice` it understands, else the `mc:Fallback`), in
    place, in a run's, a paragraph mark's, a style's, the defaults', a numbering level's and a tracked change's
    original's `w:rPr`. A branch nested in a branch is resolved level by level. A property given both plainly and in
    the branch, or twice in it, is read as one: the later wins, and two `w:rFonts` merge. That holds in every part.
  - **What a load says.** Nothing: each element resolved is on `part.resolved_alternate_content`, and `strict=True`
    loads. A value the merge replaced is listed as a repeated child's is (CR-039).
  - **What a save writes.** A part read is saved with the branch as plain properties, as Word's save writes it, and a
    part never read byte for byte. `insert_ooxml` resolves the element in a fragment, and `wml(...)` refuses it.
  - **A plain property given twice outside the main part** (a style, the defaults, a header, a note, a numbering
    level) is now merged as in the main part. It was read from its first copy, where Word merges (`reparts-w1`).
  - **The cost** is a byte test; a part with an element in run properties pays an lxml pass of about 6% of its
    parse, and a part whose elements are all a drawing's under 0.5%.

- **Word's emoji, `w16se:symEx`, is now in the text** (WD REQ-601 since 0.104; docx4j `e84af0b92`; no CR, on the
  user's word, recorded in [CR-042](docs/change-requests/CR-042-mc-alternate-content-in-run-properties-read-as-word-reads-it.md)
  section 10.6). Word writes an emoji as an `mc:AlternateContent` whose `Choice` holds a `w16se:symEx` and whose
  `Fallback` the character. Readers took the `Choice` and read nothing from it, so every emoji Word wrote was missing
  from `extract`, `plain_text`, `markdown`, `text_of`, `Paragraph.text`, `Body.text`, search and a tracked change's text.
  The text model, `text_of`, the revisions engine and a tracked change's `text` now give the character its
  `w16se:char` names, as Word's own text save does (the bridge's `symex1` round, `tests/fixtures/symex1/`). The content
  API's Office JS readers give what Office JS gives, `12` for each `w16se:symEx` (core-ts's CR-040 D1 and its Office
  JS round `core-ts-emoji`, Word 16.0.20326.20440): `[😀]` in Word's form reads `[12]` in `Paragraph.text`, `Body.text`,
  a range, a cell or a control, two codes in one `Choice` `1212`, and every offset counts two per code. An emoji
  written as plain text still reads as itself, and `search("😀")` finds only that one, as Office JS's does. In the
  content API the element is one item of its run, as a `w:sym` is: an edit over it deletes, replaces or formats the
  whole element. A `Range` made with an edge between its `1` and its `2` is widened when it is made, its start to the
  emoji's start and its end to its end, so `Range(p, 2, 3)` on `[12]` reads `12` (core-ts's CR-040 section 6.2, the
  user: "align all three with core-ts"). A non-empty insertion at a point inside one is refused (`range.cuts_emoji`),
  while an empty write or a font write on a collapsed range there changes nothing, as at any other point. To a search
  it is atomic (core-ts's round `core-ts-emoji-search`): `search("12")` finds an
  emoji of one code, never part of one, so `"1"`, `"2"` and `"21"` find nothing and `replace_text("1", ...)` leaves
  every emoji alone. A tracked change's `text` keeps the character where Office JS's reads `12`, as core-ts's does.
  A `Fallback` holding other text now raises `mce.branches_differ` (REQ-307), as docx4j's does.

- **A deleted emoji's text is `w:delText`, as Word writes it** (docx4j `d9ed3e000`; no CR, on the user's word,
  recorded in [CR-042](docs/change-requests/CR-042-mc-alternate-content-in-run-properties-read-as-word-reads-it.md)
  section 10.6). Word's save of a deleted emoji has its `Fallback`'s text as `w:delText`, and of a live one, moved
  ones included, as `w:t` (the bridge's `symex5` round, `tests/fixtures/symex5/`). Only a run's own `w:t` and
  `w:delText` were renamed, never those in its `mc:AlternateContent`. So a tracked deletion through the content API
  (`Range.delete`, `Paragraph.delete` and the rest) left the emoji's `Fallback` as `w:t`, and so did a broken move's
  `w:moveFrom` made a plain `w:del`. Rejecting a deletion of one (`revisions.reject_all`, a tracked change's
  `reject()`) left its `w:delText`. Each now renames in every branch of the element. A move's halves are still not
  renamed, as Word renames neither.

- **What is written at a point between two items of one run stands there** (no CR, on the user's word, recorded in
  [CR-013](docs/change-requests/CR-013-ranges-across-paragraphs.md) section 14.14; a defect 0.1.0 and 0.2.0 shared).
  A run was split only inside a `w:t`, so at a point between two of a run's other items (two tabs, two symbols, a
  `w:br`, `w:cr`, `w:noBreakHyphen`, `w:softHyphen` or `w:ptab`, or the two `w16se:symEx` that `mce_preprocess` makes
  of a two-code emoji) each writer wrote beside the whole run. Untracked, `Range.insert_text` at any location,
  `Range.text = ...`, a search hit's `Replace` and `replace_text` put the text at the run's end, and the range returned
  read the wrong character: `x` at 2 in `[\t\t\t]` gave `[\t\t\tx]`, the range reading `\t`. Tracked or not,
  `insert_ooxml`'s runs, a comment's reference and a content control at such a point went before the run, with a
  `w:t` on one side too, and a content control or a link over one of its items took the whole run. The run is now cut
  at the point for every writer, as a tracked insertion's already was, and the text takes the look it took before.

- **A cell margin given as `w:start` or `w:end` (`w:tcMar`) is kept on load**
  ([CR-044](docs/change-requests/CR-044-start-and-end-in-a-cells-margins.md); docx4j `5a2d20619`). The schema copy gave a
  cell's margins only `w:top`, `w:left`, `w:bottom` and `w:right`, so both were skipped: `strict=True` refused such a
  file, and an edited save raised `SaveLossError`. A marked schema patch (patch 8) gives `CT_TcMar` the two sides
  `w:tblCellMar` has. The property merge now follows docx4j's: at each level, `w:start` is taken over `w:left` and
  `w:end` over `w:right`, as Word reads them (docx4j's round `cr089-w2`), and the result is held as `w:left` and
  `w:right`. That applies in `w:tcMar` and `w:tblCellMar` alike.

- **A universal measure (`10mm`, `0.5in`, `36pt`) in a twips or half-point attribute is read as Word reads it**
  ([CR-043](docs/change-requests/CR-043-a-universal-measure-read-as-word-reads-it.md), section
  [10](docs/change-requests/CR-043-a-universal-measure-read-as-word-reads-it.md#10-phase-a-implementation-notes-2026-11-29);
  docx4j CR-089 class J, `8005a5dda`; Word's round `cr089-j1`). ECMA-376 allows one from its second edition, and Word
  opens it silently. It read as unset, and the default save dropped it: `<w:pgMar>` lost the margins it was given and
  `<w:sz/>` its `w:val`, so a page set in millimetres came back at the default size and margins.
  - **Word's conversion:** a millimetre is 56.7 twips, a centimetre 567, an inch 1,440, a point 20, a pica (`pc`, `pi`)
    240, truncated; a half-point measure (`w:sz`, `w:position`) a tenth of that. Word drops the minus sign of a
    twips measure, so `-0.5cm` on an indent is +283; it keeps it on a half-point measure, so `-3pt` on `w:position` is
    -6, and this package reads both as Word does.
  - **Where:** docx4j's binding set, 62 `w:` element/attribute pairs (`w:pgSz`, `w:pgMar`, `w:ind`, `w:spacing`, `w:tab`,
    `w:sz`, `w:position` and the rest).
  - **What a caller sees:** every reader gives Word's value, the default save writes Word's integer (recorded in
    `last_save.normalised`), and `save(normalise=False)` keeps `10mm`. The field holds a `MeasureText`, a `str` that
    `values.integer` reads; `values.universal_measure(text, unit)` reads one from text.
  - **Table widths** (Phase D): Word reads `CT_TblWidth/@w:w` the same way, on `w:tblW`, `w:tcW`, `w:tblInd`,
    `w:tblCellSpacing`, `w:wBefore`, `w:wAfter` and the cell margins. So `w:tblW w:w="5cm"` is 2835 twips, and its
    sign is kept: `w:tblInd w:w="-1cm"` is -567, the table left of the margin. A width given so is `dxa` whatever its
    `w:type` says, and the default save writes `w:type="dxa"` with it, as Word's does. A percentage is read as Word
    reads it (docx4j's round `cr089-w1`): under any type, as `pct`, the save writing the type; in whole percents,
    so `50%` is 2500 fiftieths and `33.3%` 1650; `+50%`, `.5%` and `5.%` too; and ignored on `w:tblInd`. `values.table_width(node)` reads a width and its type as Word does, and
    `TableCell.width` reads through it.
  - **A negative font size** (`w:sz`, `w:szCs`, `w:kern`) counts as absent when run properties are merged, so the
    inherited size stands and `Font.size` reads it, as docx4j 17.3.8 does
    ([CR-043](docs/change-requests/CR-043-a-universal-measure-read-as-word-reads-it.md) section 19); it read -12.0 for
    `w:sz w:val="-24"`. Word draws such a run at its largest size. `w:position` keeps its sign.
  - **Unchanged:** a form that isn't a universal measure (`10px`, `10 mm`, `10MM`, a unit on a decimal number such as
    `w:numId`) is dropped as before.

- **The source distribution carries the licence of the fonts a test fixture embeds**: `tests/fixtures/text-extraction/phase0/extraction-probe-inspect.docx`, docx4j's, embeds ten fonts cut from Liberation Sans, under the SIL Open Font License 1.1, which asks every copy to carry its notice. 0.2.0's sdist shipped the fixture without it. docx4j's `OFL.txt` and its README for those fonts are now copied beside the suite, in `tests/fixtures/text-extraction/support/inspect-fonts/`, as docx4j keeps them.

- **A properties part not well formed is reported** ([CR-034](docs/change-requests/CR-034-an-absent-or-unreadable-numbering-or-properties-part-read-as-word-reads-it.md) Phase A; WD REQ-801): a core, application or custom
  part whose XML isn't well formed now raises `part.not_read` once, naming it, where a field under `fields: update` read it
  or `metadata` is on, and is read as absent. A property field over it kept its stale cached result with nothing said, and
  the metadata left the part out silently.

- **A part with a document type declaration is refused, as Word reads it** ([CR-031](docs/change-requests/CR-031-a-part-not-well-formed-is-refused.md) section
  [14](docs/change-requests/CR-031-a-part-not-well-formed-is-refused.md#14-an-entity-declared-in-a-parts-dtd-2026-11-10); WD REQ-801): the typed parse expanded each entity, so docx4j's
  broken-part case 112 read `ENTITY_EXPANDED` with no warning and saved the text expanded without its DOCTYPE, and a relationships part's `Target` could be an entity's value. Word reads a part
  with any DOCTYPE, bare included, as one not well formed (the `dtd-word-check` round, `tests/fixtures/dtd/`). Now the read raises `Docx4JException` ("Problem with part
  /word/document.xml: it has a document type declaration (DOCTYPE), which Word reads as a part not well formed"), as for a part not well formed: kept as `unreadable`, an untouched save
  writing the bytes, the text model refusing the main part and reading around a styles, numbering or settings part with `part.not_read`, `part.not_well_formed` in `misplaced()`. A part's
  relationships with one refuse the load, and under `repair="word"` keep none, as Word's repair keeps none. The generic XML parts, `[Content_Types].xml` and a flat OPC package are refused
  the same way.

- **A document carrying a validator finding no longer parses its source again on every checked save**
  ([CR-033](docs/change-requests/CR-033-what-a-save-writes.md) D2): a part's source findings are read once per source (`XmlPart.source_findings`),
  and again only after a save over the file the package was read from. Such a document's checked save of `Symbols.docx` took twice as long.

- **A package with more than one `officeDocument` relationship is refused** ([CR-032](docs/change-requests/CR-032-a-package-holding-two-entries-of-one-name-is-refused.md), section
  [11](docs/change-requests/CR-032-a-package-holding-two-entries-of-one-name-is-refused.md#11-two-main-parts-wd-0100s-amendment-implementation-notes-2026-11-07); WD REQ-206): the load took the first and said nothing, a different part from a fresh Word's.
  `MultipleMainPartsException` (`package.multiple_main_parts`) names the targets. Under `LoadOptions(repair="word")` the **last** relationship's target is read, as a fresh Word reads it, a
  `MultipleMainParts` is recorded and the text model raises the warning once, and a save holds one main part. An `External` relationship isn't counted as one,
  and beside an internal one it refuses the package, `ExternalMainPartException` naming the URL, as Word refuses it, unless `LoadOptions(repair="all")` (above).
- **A relationships part in a wrong namespace is refused** ([CR-031](docs/change-requests/CR-031-a-part-not-well-formed-is-refused.md) section 13): a part's `.rels` read as no relationships with nothing said, and a save lost every part it named.
- **An `mc:AlternateContent` root in a header, footer, footnotes, endnotes, comments, styles, numbering or settings part is the branch Word takes** ([CR-039](docs/change-requests/CR-039-a-repeated-child-and-an-mc-root-read-as-word-reads-them.md) section 9.8; WD REQ-317): such a part read as nothing, so its words went unread. Each gets one `part.read_as_word`, and an untouched one is saved byte for byte.
- **A main part with another root, or a child given more than once, is read as Word reads it**
  ([CR-039](docs/change-requests/CR-039-a-repeated-child-and-an-mc-root-read-as-word-reads-them.md), after the Word bridge's measurements):
  an `mc:AlternateContent` root takes Word's branch, a `w:body`, `w:p`, `w:sdtContent` or unknown `w:` root is read through, and two `w:document` or `w:body`
  are joined, as is a `w:body` in a `w:body`. `w:sdtContent` joins in a control at any level. Copies of `w:pPr`, `w:rPr`, `w:sectPr` and `w:tblPr`, and of `w:ind`, `w:spacing`,
  `w:rFonts`, `w:pgSz`, `w:pgMar`, `w:cols`, `w:numPr`, `w:jc` and `w:sz` in them, are applied in order to one object, what a copy states winning and what it doesn't state staying, joined
  bodies' final sections included; of `w:b` and `w:vanish` the last element decides, and a later copy's `w:headerReference` or `w:footerReference` is ignored (WD REQ-322). The roots Word refuses are refused when read, as a part not well formed is, and `misplaced()` reports `part.root_refused`.
  Any other root yields no text and raises `part.unexpected_root`, on `part.warnings` and the text result. `extract` and `body_of` refuse a package with no main part.
  A part read this way is saved in that shape, with one `part.read_as_word` warning.
  Since WD 0.103 (CR-039 section 9.10, docx4j's `cr079-root-questions`): a `w:txbxContent` root, a `w:sdtContent` one holding a row, and an unknown one holding a run-level
  `w:sdt` are refused, where three of them read as empty with nothing said; a block `w:sdt` root, and an unknown root holding `mc:AlternateContent`, are read as Word reads them,
  where each gave no text. Under `mc_load_mode="word"` an `mc:AlternateContent` an unknown element held is now Word's branch too, where it was kept whole.
  Since the `unmeasured-repeats` round (CR-039 section 9.13, CR-033 Phase 0): copies of `w:tcPr`, `w:trPr`, `w:sdtPr` and `w:u` are applied to one object
  too, the tab stops of two `w:tabs` are joined in position order, and of `w:tcW`, `w:shd`, `w:color`, `w:pStyle` and `w:rStyle` given twice the later copy stands
  whole, where the first was kept (`w:shd` and `w:color` across two copies were read so already). A child replaced keeps the earlier copy's place.
- **A prefix `mc:Ignorable` names with no declaration on a part's root** ([CR-040](docs/change-requests/CR-040-an-element-that-selects-nothing-read-as-word-reads-it.md) section 9; WD REQ-323):
  read as not listed, as before, and now said: **`UndeclaredPrefix`** (`mce.undeclared_prefix`) on `part.warnings`, **`TextWarning.MCE_UNDECLARED_PREFIX`** once a part the
  text model reads, its `detail` the prefixes, and **`XmlPart.undeclared_ignorable`**. A save that writes the part anew drops the prefix from the list, unless the part now
  declares it, where an unknown one was left undeclared, the shape Word repairs; one that writes the source bytes keeps it.

- **A caller's `comments=False` holds under `profile: word-text`** ([CR-035](docs/change-requests/CR-035-one-setting-for-comments.md),
  WD 0.91; docx4j-core-ts's CR-012 section 29): comments had two switches, `comments` and `include`, and the preset set both, so
  turning one off left them on with no warning. `comments` is now the only one, and `include` no longer speaks for it, so `to_dict()`
  never lists it there. One call or mapping saying `comments` false and `include` naming comments contradicts itself and is refused
  with `TextOptionError`, the message naming the fix: 0.2.0's `to_dict()` wrote that shape after `include=["comments"]`, where it
  meant comments on. Sequential calls aren't a contradiction, and the last one stands.
- **Every paragraph and table row this package adds holds a `w14:paraId`, where the document uses them**
  ([CR-038](docs/change-requests/CR-038-a-paraid-on-every-paragraph-and-row-added.md), the port of docx4j-core-ts's CR-002 section 66):
  in a file with no comments, one paragraph or row with no id makes Word renumber every id in the file at its next open, and 29 of 80
  routes added one: every table route, anything nested in a fragment, a new header or footer. So a `w14:` address now outlasts Word.
  New paragraphs in a table therefore answer with a `w14:` address, and `ChangeReport.created_para_ids` lists rows' ids too. An id a
  copy or a fragment brings is replaced where the part already holds it, as Word gives the later of two a new id, and
  `Body.ensure_para_ids` now reaches rows and text boxes. A glossary stays without, as Word writes it.
- **An unknown `w:` element is read as Word 365 reads it**
  ([CR-037](docs/change-requests/CR-037-an-unknown-element-in-a-content-host-read-as-word-reads-it.md), the port of docx4j-core-ts's
  CR-026 D7 to D11, on its Word check 76; WD REQ-308 to REQ-316): where such an element, `w:madeUp` say, stood in a `w:p`, a
  `w:tc` or any of the twenty hosts measured, it went with all it held, and every reader lacked the words Word shows. Now its
  tags go and what it held stays, at any depth, in the `mc:` branch Word takes too, and tracked content stays tracked. A `w:r` it
  holds directly in a paragraph's `w:pPr`, the `w:pPr` under its `w:pPrChange` or its `w:sectPr` goes to the head of the paragraph,
  and such a `w:sectPr` goes, section break and all, as Word reads it. A `w:p` it holds, last in a `w:p` with a run before it, ends
  that paragraph and an empty one with its properties follows, as Word reads it. Each element is listed in `part.skipped`, though no words go, so `strict=True` still refuses and
  `insert_ooxml` refuses such a fragment unless `lenient`. A part that was read saves in that shape, as Word's own save writes
  it; an unread part stays byte for byte. A property in `w:pPr` or `w:rPr`, anything in a `w:t` and every host not measured
  stay as they were. `canon.compare(..., repaired=True)` and `scripts/roundtrip.py` run the pass, counted as `read-through`.
  docx4j still drops the element until its CR-076 is built (DI-024).
- **`w:numId 0` clears every inherited left, hanging and first-line indent, as Word does**
  ([CR-036](docs/change-requests/CR-036-numid-0-clears-inherited-indents.md), docx4j `9e3100351`): a style's own and a base
  style's too, where only what equalled the level's went. The right indent stays, and only a `w:ind` stated with the
  `w:numId 0`, or below it, counts. It applies where the inherited `w:numPr` names a list that exists. For such a
  paragraph `Paragraph.left_indent` and the other indent getters, the text model's `indent` and Markdown's style indent
  change; nothing saved does.

- **Footnotes, endnotes, comments, a header, a footer or the glossary that cannot be read raise `content.not_read`**
  ([CR-027](docs/change-requests/CR-027-text-model-profile-dates-and-embedded-objects.md) Phase A, section 4.6; WD REQ-801), naming the part, where they were left out silently. The body is
  still read.

- **`update_from_content_controls` keeps a date node's form while the date is the same** ([CR-014](docs/change-requests/CR-014-content-control-data-binding.md) section 13.3, O10). It wrote
  `2026-10-22T15:05:00Z` back as `2026-10-22T15:05:00`, which Word reads as local time. A changed date is written in Word's form, as before.
- **`describe()` and `fill()` read a stale `w:storeItemID` as the binding pass does** ([CR-014](docs/change-requests/CR-014-content-control-data-binding.md) section 13.3, O1): the value comes from the part
  the XPath fits, and `fill` writes that node, where it skipped the key as `no_part`. `no_part` stays where no part fits.

- **A write into a bound control reaches its node by every route** ([CR-014](docs/change-requests/CR-014-content-control-data-binding.md) section
  [9.6](docs/change-requests/CR-014-content-control-data-binding.md#96-found-and-fixed-here)): `Paragraph.text = ...` untracked and one `w:p` merged by
  `insert_xml`, `insert_ooxml` or `insert_markdown` wrote none, so Word put the old value back on open, and a `Range`'s
  `insert_ooxml` of one `w:p` emptied the node. A tracked `ContentControl.insert_text(..., "Replace")` gave the control a
  second paragraph.

- **A relationships part that is not well formed refuses the load** ([CR-031](docs/change-requests/CR-031-a-part-not-well-formed-is-refused.md) section 4.5), the package's or
  a part's, naming it. Before, the relationships after its first error were lost, and an untouched save dropped the
  parts they named, with nothing said. `LoadOptions(repair="word")` reads the relationships before the error, as
  Word's repair does, and says so ([CR-033](docs/change-requests/CR-033-what-a-save-writes.md) Phase D). `LoadOptions(mce_preprocess=True)` and `mc_load_mode="word"` raise `Docx4JException` naming the
  part, where they raised lxml's `XMLSyntaxError`, and Word mode no longer mends a part that holds no
  `mc:AlternateContent`.

- **`accept_all`, `reject_all` and a single tracked change's `accept()` or `reject()` refuse a package with a story
  part, or a comment's extended, ids or extensible part, not well formed** ([CR-031](docs/change-requests/CR-031-a-part-not-well-formed-is-refused.md) section 4.6b,
  Phase A3), before changing anything, raising that part's refusal, its `unreadable`; so do `Body.accept_all()` and
  `reject_all()` and the content API's `TrackedChange`. They removed a comment or a note such a part still
  referenced, reading it as holding nothing, and saved the part as read; over a notes part so cut they raised after
  the body had changed. The check parses each story part nobody has read once a package and unmarshals none, so a
  well-formed part is still saved byte for byte.
- **A content API deletion keeps what such a part might reference**: where a story part, or a comment's extension
  part, cannot be read, a delete, a
  replace or a block removed takes no comment and no note with it, and changes nothing in that part or in an
  unreadable comments or notes part, which are saved as read. Before, it removed them, or raised after the edit.
- **`Paragraph.is_list_item` reads `w:numId` as Word does**, a decimal truncated, as `list_item` does, and `w:ilvl`
  the same: a paragraph with `w:numId w:val="1.0"` is a list item to both.

- **A `w:br` outside a `w:r` is read as Word 365 reads it** ([CR-030](docs/change-requests/CR-030-br-outside-a-run-read-as-word-reads-it.md), the port of docx4j CR-073 at
  `95c6b42d3`, 17.3.6; a defect 0.1.0 and 0.2.0 shared). docx4j's load survey found one in 206,351 of 3.7 million
  documents, most of them a web-to-docx generator's blank line, `<w:p><w:br/></w:p>`: a break directly in a
  paragraph, a hyperlink or another run container, inside a `w:t`, `w:instrText`, `w:delText` or `w:delInstrText`,
  or directly in `w:body`. The parse skipped it and listed it in `part.skipped`, so every reader ran the text either
  side together, a save after unmarshalling dropped the break, a `w:t` lost the text after its break and a `w:t`
  nested in a `w:t` all its text, a field code was cut, and `strict=True` refused the file. Now such a part is read
  as Word reads it, with docx4j's three rules:
  - the break goes in a run of its own, with the paragraph mark's run properties while no run precedes it in its
    paragraph and none after one;
  - a text element holding breaks is split round them, its text kept, a nested `w:t` giving its text. Any other `w:`
    element in it, and one in a namespace Word doesn't know, goes with all it holds, as Word 365 reads it, and is listed
    in `part.skipped`, where it was first read as text (CR-030 section 11, core-ts's Word check 76). `strict=True` refuses
    such a part, and `insert_ooxml` such a fragment;
  - a break directly in `w:body` becomes the next paragraph's first run.

  Each of docx4j's thirteen probes reads as Word 365's save of it (`tests/fixtures/br-placement/`), `strict=True`
  loads them, and a save writes the repaired shape, which is Word's. The rules run only where the fork's skipped
  report names the shape, so a normal part pays nothing measurable and an affected one is parsed twice. The part's
  `warnings` says what was read so. `insert_ooxml` reads a fragment the same way and says so in its report's
  `warnings`; `wml()` still refuses one. A `w:instrText` with no field round it stays a field code, as in docx4j
  (Word shows it as text: CR-030 Q6).

- **`tables: grid` sizes its columns in code points**, not UTF-16 units, so a cell holding an emoji or another
  character beyond the BMP no longer pads one short (WD 0.48 REQ-605, REQ-205; docx4j `1a0b5315c`;
  [CR-011](docs/change-requests/CR-011-one-text-model.md) section 19).
- **`DOCPROPERTY LastPrinted` resolves**, to `cp:lastPrinted`'s lexical form as docx4j's resolver gives it; it never
  found the value, a bare date-time where the other core dates are W3CDTF, so the field kept its cached result.
  `evaluate("PRINTDATE", ...)` reads `cp:lastPrinted`, as Word's F9 does (docx4j's D14), not the clock; the text model
  keeps `PRINTDATE` cached as before ([CR-025](docs/change-requests/CR-025-dates-in-the-packages-zone-and-tier-one-fields.md) section 13.11).
- **The python-docx facade's core dates are aware in UTC in every form**, as python-docx 1.2.0 gives them:
  `core_properties.created`, `modified` and `last_printed` were naive for a date alone or a time with no offset
  ([CR-025](docs/change-requests/CR-025-dates-in-the-packages-zone-and-tier-one-fields.md) section 13.11).

- **`Paragraph.line_spacing` writes a multiple of single spacing, as Word does**
  ([CR-024](docs/change-requests/CR-024-office-js-setters-as-word-runs-them.md); a defect 0.1.0 and
  0.2.0 shared, the port of docx4j-core-ts CR-002 section 65.9). It wrote `w:lineRule="exact"`, a
  fixed height, where Word 365's own `lineSpacing` setter writes `w:line` as 20 x the points under
  `w:lineRule="auto"` (core-ts's check 71b): 12 is single spacing, 24 double, whatever the font.
  It now writes Word's, replacing an exact or at-least rule already there, and reads back as set.
  `to_api_script` expresses an auto rule, stated or the default, and falls back to `insert_xml` for
  an exact or at-least one. The python-docx facade's `ParagraphFormat.line_spacing` is unchanged.

- **`List.set_level_indents` writes what Word writes**
  ([CR-023](docs/change-requests/CR-023-set-level-indents-as-word-writes-them.md); a defect 0.1.0
  and 0.2.0 shared, the port of docx4j-core-ts CR-002 section 65.5). Its second indent, Office JS's
  `bulletNumberPictureIndent`, is the marker's place relative to the text: a first-line indent,
  written `w:firstLine` when zero or more and `w:hanging` of its magnitude when negative, as Word
  365 writes it (core-ts's check 71). It was written to `w:hanging` as given, so the usual list,
  `set_level_indents(0, 36, -18)`, wrote `w:hanging="-360"`, and `(0, 36, 18)` wrote a hanging
  indent where Word writes a first-line one. `to_api_script` scripts a level's indents the same way.

- **Integer attributes are read and saved as Word 365 reads them**
  ([CR-021](docs/change-requests/CR-021-integer-attributes-read-as-word-reads-them.md), section
  [10](docs/change-requests/CR-021-integer-attributes-read-as-word-reads-them.md#10-phases-a-and-b-implementation-notes-2026-10-26);
  a defect 0.1.0 and 0.2.0 shared). A decimal where WordprocessingML wants an integer (Google Docs'
  `w:tblW w:w="10206.0"` and `w:pgSz w:w="11907.0"`, pandoc 2.2.1's `tblW`, the
  `w:hanging="141.99999999999994"` family) or an empty one (SQL Server Reporting Services 2012's
  `w:pgMar w:header=""`) was kept as its text and written back after an edit. The readers then
  disagreed: `Paragraph.left_indent` read "720.5" as 36.025 pt, and the python-docx facade's
  `section.page_width`, `header_distance` and table column widths raised `ValueError`.
  - **Reading:** `docx4j_py.model.values.integer` reads Word's form, `[+-]?[0-9]*(\.[0-9]*)?` or the
    empty string, truncated toward zero, the empty string 0. Every reader of an integer attribute
    goes through it, held by a census.
  - **Saving:** a save writes Word's integer and drops a form Word refuses (`"abc"`, `"1e3"`,
    surrounding whitespace). It drops an empty `w:rsid*` too, as Word does. Each change is recorded
    in `last_save.normalised`, and `save(normalise=False)` keeps the source.
  - **Scope:** WordprocessingML (`w`, `w14`, `w15`), where Word was measured. Elsewhere a save writes
    what 0.2.0 wrote.
  - **The rule** is Word's, from docx4j CR-065's shared probe (four rounds, Word 365, 2026-10-26).

- **The PyPI page's figures** ([`docs/pypi-readme.md`](docs/pypi-readme.md)): 0.2.0's page still
  described 0.1.0 ("What is and is not in 0.1", 45 parity goldens, a 1 MB wheel of 238 modules,
  6 MB installed, a 0.6 s import, and 148,000 lines of generated code, which was the whole
  package's source at 0.1.0). It now gives 0.3.0's: 46 goldens, a 1.8 MB wheel of 340 modules,
  8.6 MB installed, a 0.7 s import and 113,000 lines of generated code (the files outside
  `codegen/clean.py`'s `KEEP`), under "What is and is not in 0.x".

### Dependencies

- `lxml >=6.2.1` (new, a direct dependency; the user's decision, 2026-12-22): lxml's security releases, 6.2.0
  (2026-11-27: GHSA-59qx-3jjv-x996 and GHSA-27mw-m39x-fm32, crashes and memory corruption in `iterparse()` and
  `XMLPullParser` on a document's entities and DTD subsets) and 6.2.1 (2026-11-29), whose fix for the first covers a
  parser with `resolve_entities=False`, which every reader of `runtime.parse_events` is. The fork's `lxml` extra allows
  `>=5.0.0`. Under 6.2 this package reads a part not well formed as it did under 6.1 (Fixed, above;
  [CR-031](docs/change-requests/CR-031-a-part-not-well-formed-is-refused.md#143-where-it-runs-and-the-cost) section 14.3).
- `ruff ==0.16.7` in the `dev` extra only: the generator formats its output with ruff, and the committed bindings
  are 0.16.7's; 0.17 formats an aliased import differently ([CR-007](docs/change-requests/CR-007-pypi-release.md)
  section 10.5, amended 2026-12-23). An installed package doesn't use ruff.
- `docx4j-xsdata[lxml] >=26.2.5,<26.3`: the fork's
  [docx4j-xsdata 26.2.5](https://pypi.org/project/docx4j-xsdata/26.2.5/), published 2026-11-03 (its
  `docs/fork/CHANGES.md` stage 15, item 33: `ParserConfig(recover=)`, which the engine sets False,
  `runtime.RECOVER`, so that its lxml handler refuses XML that is not well formed, lxml's error the
  `ParserError`'s cause; CR-031). It carries 26.2.4's stage 14 (item 32: `ParserConfig(exact_types=)` takes
  `int`; CR-021 phase 0), published 2026-10-26.

## [0.2.0] --- 2026-10-25

Still WordprocessingML only; PresentationML and SpreadsheetML remain CR-001 Phase D and CR-002
Phase C. Seven change requests are new and complete, each Word-checked:

- [CR-010](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md): tracked changes
  listed, accepted and rejected as Word 365 resolves them (`docx4j_py.model.revisions`).
- [CR-011](docs/change-requests/CR-011-one-text-model.md): one text model under every reader of
  text, with Markdown, charts, equations and field switches as docx4j reads them
  (`docx4j_py.model.text`). The Office JS readers (`Paragraph.text`, `get_text`, `search`) read the
  branch Word shows, as Office JS does (Phase F).
- [CR-012](docs/change-requests/CR-012-type-kept-mc-branches.md): `mc:AlternateContent` kept at
  every level, with its branches typed, VML among them.
- [CR-013](docs/change-requests/CR-013-ranges-across-paragraphs.md): Office JS's own characters,
  which every text writer takes back (Phase A), and a `Range` that reads and writes across
  paragraphs as Office JS's does (Phases B and C).
- [CR-018](docs/change-requests/CR-018-run-properties-as-word-reads-them.md): every on/off value,
  enumeration and colour of the run properties read as Word 365 reads it, kept as written, and
  written on save as Word reads it. This closes a save 0.1.0 shared that changed meaning
  (`w:b w:val=" false"`, bold in Word, written `0`). It needs docx4j-xsdata 26.2.3.
- [CR-016](docs/change-requests/CR-016-cell-ends-fonts-placeholders-and-wildcards.md): Word's table
  rule, a cell ends with a paragraph, kept through every edit. This closes a defect 0.1.0 shared:
  eleven edits left a cell Word opens as unreadable content. `Font`, a control showing its
  placeholder and a deleted paragraph mark read as Office JS reads them. Word's wildcards match
  across a paragraph mark, and no hit cuts a grapheme cluster.
- [CR-019](docs/change-requests/CR-019-writing-into-a-placeholder.md): every write into a content
  control showing its placeholder replaces it as Word 365 does, by every route, and placeholders
  are written in Word's own form, naming a glossary entry, the glossary written on save where a
  file has none. This closes a defect 0.1.0 shared: a value written into a control showing its
  placeholder, by any route, left the control a placeholder. A write at a paragraph's end goes
  after everything the paragraph holds, as Word 365 writes it, which closes another: 0.1.0 wrote it
  into a trailing control, field result or tracked insertion (Phase D).

[CR-009](docs/change-requests/CR-009-theme-colours.md)'s Phase B resolves theme colours as Word
draws them, so `Font.color` reads a theme colour in the theme's colour rather than the cache written
beside it. With these come CR-003's `Range.hyperlink`, CR-009 Phase A's colour merge rules, CR-002
section 16's single parse of a part, docx4j 17.3.5's `DOCPROPERTY` changes (a name matched in any
case, `Keywords` a core property), and a fix to a defect 0.1.0 shipped: an embedded object would
not open in Word after a save.

### Added

- **Theme colours as Word draws them: `docx4j_py.model.color`**
  ([CR-009](docs/change-requests/CR-009-theme-colours.md) Phase B, section
  [12](docs/change-requests/CR-009-theme-colours.md#12-phase-b-implementation-notes-2026-10-24)),
  the WordprocessingML half of docx4j's `org.docx4j.model.color` (its CR-034, at `a9e0303ff`) as
  docx4j-core-ts ports it (`76fb45d`): `ResolvedColor` (red, green, blue and OOXML's alpha),
  `ThemeColors` (a docx's theme part, or the bundled theme `pkg.default_theme` names where it has
  none, with the settings' `w:clrSchemeMapping`) and `WordColors` (`resolve`, `of` for a
  `w:color`, a border or a `w:u`, `fill` and `pattern`; `normalise` and `stated` are
  `docx4j_py.model.values`' colour reader). A theme reference wins over the value beside it,
  `w:themeTint` and `w:themeShade` change the HSL luminance (the tint where both are given), and
  Word's written value is kept where it is within one unit of the computation. The
  `PropertyResolver` gains `theme_colors` (made once, read again on `refresh()`),
  `resolve_color`, `resolve_fill` and `resolve_pattern_color`. Held to docx4j's vectors, copied
  into `tests/fixtures/theme-colors/`: the 117 tint and shade triples of four corpora within one
  unit (76 exact), and every case of the P1 and P2 probes through a resolver at docx4j's own
  tallies. DrawingML and SpreadsheetML colours are Phase C's.

- **Word's table rule: `ends_with_paragraph` and `end_with_paragraph`**
  ([CR-016](docs/change-requests/CR-016-cell-ends-fonts-placeholders-and-wildcards.md) Phase A,
  section [10](docs/change-requests/CR-016-cell-ends-fonts-placeholders-and-wildcards.md#10-phase-a-implementation-notes-2026-10-24)),
  exported from `docx4j_py.model.content` (`model/content/table_rules.py`), docx4j's
  `TableRules` (`18a3a31f4`) as docx4j-core-ts ports it (`222cc20`): whether a cell's last block,
  as Word reads it (past range markup, through block-level controls, custom XML and the branch
  Word reads of a kept `mc:AlternateContent`), is a paragraph, for a `w:tc` or its list; and
  Word's repair, an empty `w:p` appended after any wrapper, returned (None where the rule held).
- **On/off values read as Word 365 reads them: `docx4j_py.model.values`**
  ([CR-018](docs/change-requests/CR-018-run-properties-as-word-reads-them.md) Phase A, section
  [10](docs/change-requests/CR-018-run-properties-as-word-reads-them.md#10-phase-a-and-c-implementation-notes-2026-10-24)),
  against the user's six rounds of Word 365 probes (2026-10-24), copied into
  `tests/fixtures/onoff-fun/`. `on_off(value, default=True)`: an ST_OnOff value is **off for
  exactly `false`, `off` or `0`**, case-sensitive and untrimmed, and **on for anything else**
  (`on`, `""`, `" false"`, `TRUE`, `yes`, ...); `is_on(element)` for a `w:b`-like element;
  `xsd_boolean` for DrawingML's `xsd:boolean`. Every reader of an on/off value goes through them:
  the resolver's toggles and `StyleUtil.toggle`, `Font`, the text model and Markdown, hidden
  text, the font selector, content controls, table header rows, `w:trackRevisions`, numbering,
  OMML, the custom XML kinds and the python-docx facade. Held to Word's own saves of the 28
  probes: over 376 markers, every reader's reading of the eleven measured toggles equals its
  reading of Word's save. Public, for a caller who reads the typed tree (Q13).
- **The enumerations and colour read as Word 365 reads them** (CR-018 Phase B, section
  [11](docs/change-requests/CR-018-run-properties-as-word-reads-them.md#11-phase-b-and-d-implementation-notes-2026-10-24)),
  in `docx4j_py.model.values`: `in_enumeration` and `underline`, `highlight`,
  `vertical_alignment`, `emphasis_mark` (a member only for exactly a member's value, so `SINGLE`,
  `YELLOW` and `bogus` are unset; `w:u`'s six on/off words read as `none`), and `colour(value)`
  (six hex digits in any case, trimmed, one `#` allowed, or one of the 140 classic HTML colour
  names, `NETSCAPE_COLOURS`, as `RRGGBB`; exactly `auto` as `AUTO`; anything else None, which
  is as if absent in a text or underline colour and an automatic that overrides a style's in a
  fill or a border). They are in the resolver's merge, so an invalid direct value lets the
  style's through, and under `Font.underline`, `highlight_color` and `color`, the facade's
  `underline`, `highlight_color`, `superscript`, `subscript` and `ColorFormat`. A character
  style's `w:highlight` is never drawn, as in Word. Held to Word's saves of the 33 probes (seven
  rounds; round seven's from docx4j `5163c2986`): every reader agrees at all 388 markers.
- **`effective(obj, name)`** (CR-018 Phase C, section 4.4): the one reader of a value the file
  leaves out, the stated value else the schema default typed (the fork's
  `XmlVar.schema_default_value`), in the namespaces whose defaults are audited (`w`, `w14`,
  `w15`; `LookupError` elsewhere). The model's fields never change. `w:fldLock`,
  `w:documentProtection/@w:enforcement`, `customMarkFollows`, `w:style/@w:default`,
  `w:customStyle`, `w:multiLine` and `w14:checked` read through it.
- **`part.kept` and `package.kept`** (CR-018 Q16): the values the parse kept as their text, the
  fork's `KeptValue`s, `"exact"` (kept on purpose, `w:val=" false"`) or `"invalid"` (`"off"`,
  `"Yellow"`); `describe()` counts them by reason (`"kept"`). Not skipped content:
  `LoadOptions(strict=True)` does not raise on them.
- **Placeholders in Word's form: `ContentControl.placeholder_entry`, `show_placeholder()`,
  `default_placeholder_entry` and `shows_words_form_placeholder`**
  ([CR-019](docs/change-requests/CR-019-writing-into-a-placeholder.md) Phase B, section
  [12](docs/change-requests/CR-019-writing-into-a-placeholder.md#12-phase-b-implementation-notes-2026-10-25);
  extensions, core-ts's `placeholderEntry`, `showPlaceholder`, `defaultPlaceholderEntry` and
  `showsWordsFormPlaceholder` at `aefc41f` and `b12e0c5`): `placeholder_entry` is the entry
  `w:placeholder/w:docPart/@w:val` names (`""` for a `w:placeholder` naming none, None without one),
  which decides the control's form; `show_placeholder()` shows a copy of that entry's content as the
  glossary holds it (core-ts check 68), with `w:showingPlcHdr`, a control naming none, or an entry
  the glossary lacks, made to name its kind's default (core-ts section 63.18, docx4j CR-063's D8);
  `default_placeholder_entry` is Word's default entry for the control's kind, a `DefaultEntry` (its
  name and text), None for a picture, a check box or a repeating section;
  `shows_words_form_placeholder` is whether an empty control shows a placeholder in Word's form, as
  the binding pass asks. With them, from Phase A, `shows_placeholder_content`: whether a text write
  replaces the placeholder (a block or run control showing it).
- **`package.glossary_entries`** (CR-019 section 4.9, D9; core-ts's `pkg.glossaryEntries`): the
  glossary's entries, read privately (`GlossaryEntries`: `text_of`, `body_of`, `has`, `pending`),
  and the entries the writes name, kept until the save writes them in Word's form; a `dry_run` has
  its own, dropped with it. `docx4j_py.model.content.placeholders` holds it, with
  `DEFAULT_ENTRIES`, `default_entry_for` and `DEFAULT_PLACEHOLDER_ENTRY`.
- **`OpcPackage.save_hooks` and `package.last_save.added`** (CR-019 section 12.5 item 4): callables
  the save runs before it writes anything, each given the package and returning the names of the
  parts it added, which `last_save.added` lists. The content API registers the glossary's there;
  the engine imports no model class.
- **Word 365's runs of core-ts's checks 63 to 70, and Word's default placeholders**
  (`tests/office_js/`, Apache-2.0 here; CR-019 sections 10.3, 11.4.1, 12.1, 12.10 and 15.1): each
  check's file, Word's JSONs and Word's saves, check 63's run 2 (Design Mode off) beside its first
  run, kept as the record of what Design Mode did; `tests/office_js/checks.py`'s ports of the eight
  Script Lab snippets (`run_check_63` to `run_check_70`); and `placeholders-word365.docx`, the user's
  Word 365 file of one control of each kind, the oracle of each kind's default entry.

- **Tracked changes listed, accepted and rejected as Word resolves them**
  ([CR-010](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md), Phases A to C,
  sections [10](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md#10-phase-a-implementation-notes-2026-10-16)
  to [12](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md#12-phase-c-implementation-notes-2026-10-18)):
  `docx4j_py.model.revisions`, the port of docx4j 17.3.3's `org.docx4j.model.revisions` (its
  CR-043), with `tracked_changes(pkg)`, `accept_all(pkg)` and `reject_all(pkg)` over **every
  story** --- the main document, footnotes, endnotes, comments, headers and footers --- and inside
  them content controls, text boxes in both branches of `mc:AlternateContent` (made typed for the
  resolution and written back in place, the rest of the branch untouched) and equations. The
  content API's `get_tracked_changes()`, `accept()`, `reject()`, `accept_all()` and
  `reject_all()` are views over it. Every kind listed is resolved, a table's property records
  among them (`w:tblPrChange`, `w:tblGridChange`, `w:tblPrExChange`, `w:trPrChange`,
  `w:tcPrChange`: one change per table when they change anything, accepted by dropping them and
  rejected by restoring the table, grid, rows and cells wholesale, a merged grid collapsed as
  Word's save collapses it), a section's `w:sectPrChange` (rejected, merged over the section) and
  `w:cellIns` / `w:cellDel` (a cell removed and its neighbour widened); records that change
  nothing, `w:cellMerge`, `w:numberingChange` and `w:numPr/w:ins`, which nothing lists, are swept.
  `TrackedChangeFilter` (authors, types, kinds, a date range, parts, a content control's content
  or a bookmark's extent) is taken by `revisions.accept_all`, `reject_all` and
  `tracked_changes(pkg, filter)`, and applies to single changes, so a group partly matched has
  only its matching pieces resolved; a plain callable is a filter too. `revisions.report(pkg)`
  counts by kind, author and part, with `to_dict()`. Held to Word 365's own Accept All and Reject
  All saves: against the eleven fixtures of docx4j's agreement run, copied into
  `tests/fixtures/revisions/`, no line of the structural comparison differs, the table, row, cell
  and section properties included, by this package's port of docx4j's `DocumentDescription` and
  by docx4j's own.
- **`Range.hyperlink`** ([CR-003](docs/change-requests/CR-003-content-api.md), section
  [21](docs/change-requests/CR-003-content-api.md#21-rangehyperlink-2026-10-12)): Office JS's read
  and write of a link, the one member docx4j-core-ts added to the Office JS subset the content API
  promises (`tests/office_js_subset.json`, now 231 members). The value is `address#location`: the
  address becomes an external relationship of the range's own part (a header's paragraph relates
  from the header) and the `r:id`, the location the `w:anchor`; reading gives the link the range is
  in, or `""`. Setting follows what docx4j-core-ts measured in Word: the runs are split at the
  span's boundaries and wrapped in one `w:hyperlink` with `w:history`, each taking the `Hyperlink`
  character style in place of its own and losing its direct colour (the style defined in
  `styles.xml` when the document lacks it); a span over another link's edge takes that link in,
  one inside a link replaces it; `""` or None unlinks, the runs staying; a caret, or a span across a
  content control, a field or a tracked change, is refused with `SpanError` before anything
  changes. Under change tracking the restyle is a `w:rPrChange`, and a link over a tracked
  insertion holds the `w:ins`. The call records a `"hyperlink"` `ChangeReport` naming the `.rels`
  it wrote, and a `dry_run` now takes back a relationship added with no part behind it.
  `docs/user/hyperlinks.md` is brought up to date; `get_hyperlink_ranges`, an `insert_hyperlink`
  sugar, the facade's `add_hyperlink` and the fix for text appended after a link joining it remain
  proposals.
- **One text model: `docx4j_py.model.text`**
  ([CR-011](docs/change-requests/CR-011-one-text-model.md), Phases B and C, sections
  [12](docs/change-requests/CR-011-one-text-model.md#12-phase-b-implementation-notes-2026-10-21)
  and [13](docs/change-requests/CR-011-one-text-model.md#13-phase-c-implementation-notes-2026-10-21)):
  the port of docx4j's `org.docx4j.model.text` (its CR-046 phase 1), after docx4j-core-ts's
  CR-012. `extract(pkg, view=, **options)` gives the block model (`TextResult`: `TextBlock`s with
  their runs, fields, numbering, addresses and flags; comments; warnings), and
  `plain_text(result)` its text. The views are `accepted`, `original` and `markup` (`current` a
  synonym): the first two the text of the document Accept All or Reject All leaves, worked out
  without resolving anything and held equal to CR-010's resolved copy over 159 fixtures in two
  scopes; `markup` every run as stored, written as CriticMarkup. The scope is the specification's:
  text boxes after their anchoring paragraph (`body/3/textbox:0/0`), notes in reference order as
  `[n]`, headers and footers by section under `include`, comments in `markup`, field codes under
  `field_codes`, hidden text left out through the styles, placeholders, list labels under
  `list_labels`, the table of contents only under `toc: true`; the options are the specification's
  26 names verbatim. A reading never changes the package. Phase C (its CR-046 phase 2) reads the
  rest of the document: the document properties in the result's metadata and, under `metadata:
  true`, before the body; each picture an `IMAGE` run described by the options' describer (the
  author's alt text, `[image: ...]` under `alt_text: true`; `image_describer=` a host's hook) and
  each object an `OBJECT` run; legacy WordArt; a chart as a `CHART` block with docx4j CR-047's
  note, its title and its table; SmartArt's lines in reading order; a bound plain-text control's
  bound value (`sdt.binding_differs`); a plain-text, WordprocessingML or Flat OPC `w:altChunk`
  expanded where it is (HTML, XHTML, MHT and RTF raising `altchunk.not_expanded`: there is no HTML
  reader); an embedded WordprocessingML package under `embedded: true`; the glossary under
  `include: glossary`; equations as LaTeX; REQ-605's listed and grid tables; `[page n]` under
  `page_markers`; `layout: indent`; and under `fields: update` the fields that need neither
  layout nor fetching computed (`DOCPROPERTY`, `DOCVARIABLE`, the core-property fields, `SEQ`,
  `REF`, `QUOTE`, with the `\@`, `\#` and `\*` switches) and FORMTEXT as Word's update leaves
  it. Embedded workbooks and presentations and OLE 1.0 packages are deferred and raise
  `content.not_read`. Against docx4j's text-extraction suite, 1,284 checks pass, 7 fail and 293
  pend of 1,584 (941, 410 and 233 at Phase A; 1,146, 205 and 233 at B), the 7 Markdown's (Phase
  D), the 293 docx4j's 19, the inspector's 214 and the 60 of the deferred content; 9 of the 12
  goldens are exact, every plain-text one.
- **Markdown from the text model: `docx4j_py.model.text.markdown`**
  ([CR-011](docs/change-requests/CR-011-one-text-model.md), Phase D, section
  [14](docs/change-requests/CR-011-one-text-model.md#14-phase-d-implementation-notes-2026-10-21)):
  `markdown(result, package=None, *, image_destination=None)` writes a reading as docx4j-markdown's
  `MarkdownExporter` writes it (WD REQ-703, REQ-704), the port of its `WmlToMarkdown` with a port
  of commonmark-java 0.30.0's Markdown renderer (`docx4j_py.model.text.commonmark`, BSD-2-Clause,
  named in `NOTICE`), so the escaping, the list markers and the block separators are docx4j's:
  over 277 documents in five readings each, 1,385 of 1,385 exports are docx4j's byte for byte,
  pictures' data URIs included. `markdown_blocks(...)` gives each block's Markdown, joining to the
  whole; `MarkdownExporter` and `MarkdownExportOptions` are docx4j's classes, `image_destination`
  (a callable given the image, its bytes and docx4j's file name) standing for docx4j's
  `imageDirPath`. With it the text-extraction suite gives 1,291 checks passed, none failed and 293
  pending of 1,584, and 12 of 12 goldens.
- **Charts, equations and field switches as docx4j reads them**
  ([CR-011](docs/change-requests/CR-011-one-text-model.md#13-phase-c-implementation-notes-2026-10-21)
  section 13): `docx4j_py.model.chart` (`ChartModel`, `ChartExModel`, `ChartTable`,
  `ChartDescription`: a chart's title, its data as Excel formats it, its kind in Excel's names,
  its axes and secondary series; held to docx4j's 33 JSON goldens), `docx4j_py.model.math`
  (`OmmlToLatex`, docx4j's OMML to LaTeX for its subset) and `docx4j_py.model.fields`
  (`FldSimpleModel`, `apply_formatting_switch`, the `DOCPROPERTY` and `DOCVARIABLE` resolvers;
  docx4j's 138 switch cases), each imported on first use.
- **`mc:AlternateContent` at block, row and cell level, and the load mode that says what to do with it**
  ([CR-012](docs/change-requests/CR-012-type-kept-mc-branches.md) Phase A, section
  [9](docs/change-requests/CR-012-type-kept-mc-branches.md#9-phase-a-implementation-notes-2026-10-21),
  the port of docx4j's CR-051 phase 1): the schema copy, refreshed to docx4j `2853b7280`, admits the
  element in every block container (the body, a header or footer, a cell, a note, a comment, a
  text box, a block-level content control or custom XML element), among a table's rows and among a
  row's cells, as Word 365 reads it there. `LoadOptions(mc_load_mode=...)`, and
  `pkg.mc_load_mode` over it for one package, read when each part is first parsed:
  `"preserve"` (the default) keeps each such element whole with every branch, as at run and
  paragraph level, so a part saved unchanged is canonically identical to its source; `"word"`
  replaces each on load by the branch Word reads (the first Choice whose `Requires` namespaces are
  all in docx4j's published understood list, else the Fallback; one with no understood Choice and
  no Fallback kept whole, WD REQ-305; one with no branch removed), adds the selected Choice's
  prefixes to the root's `mc:Ignorable`, and records each element taken out with its address in
  `part.resolved_alternate_content` (`ResolvedAlternateContent`), so a save writes what Word's
  save writes, text boxes apart. A part without the element pays one substring test. Readers of
  text and structure read Word's branch at block level in `preserve` mode: the text model and
  Markdown (with `mce.branches_differ`, raised in `word` mode from the record), `outline()`,
  `Body.paragraphs`, `element_at` and `traversal`; a view over content in a kept branch is
  read-only, and every mutating verb refuses it with `address.read_only`. The python-docx facade
  and `describe()` pass the element by; at row and cell level so did the content API, the text
  model and the revisions engine, as docx4j's CR-051 phase 1 does, until Phase A2 (under Changed). Held to docx4j's
  19 `mc-fun` probes and Word 365's saves of 14 of them, copied into `tests/fixtures/mc-fun/`.

### Changed

- **A `DOCPROPERTY` name is matched in any case, and `Keywords` is a core property**, as docx4j
  `VERSION_17_3_5` reads them (its `ea5461ee9`, #244, measured in Word 365; and `f15bce627`, #277):
  `DocPropertyResolver` takes a custom property's name exactly first, else in any case, and
  the built-in names in any case. So under `fields: update` the text model computes
  `DOCPROPERTY client` from a property named `Client`, and `DOCPROPERTY title` from the title,
  where 0.1.0 kept the cached result. docx4j's probe and Word's save of it are in
  `tests/fixtures/docprop-case/`: every result Word's but a missing property's, which keeps its
  cached result where Word writes its error text, as docx4j keeps the old one
  (CR-011 section 17).
- **`Font.color` reads a theme colour as Word draws it** (CR-009 Phase B, question 2): where the
  effective `w:color` has a `w:themeColor`, the effective read reports the theme's colour with its
  tint or shade, through the document's theme and `w:clrSchemeMapping`, where 0.1.0 reported the
  `w:val` beside it, a cache that can be stale. So a Heading 1 in docx4j's default styles (written
  `365F91`, Office 2010's, under `accent1` shaded `BF`) reads `#0F4761` in a new document's Office
  2023 theme, as Word 365 reads it (Office JS check 53). The direct read
  (`get_font(direct=True)`) keeps `w:val`; an automatic or unstated colour still reads `"auto"`
  or `""`. `Font.to_dict()` gains `theme_color`, `theme_tint` and `theme_shade`, as written. Over
  the 728 documents of `samples/` and `out/cr012-b-corpus/`, 119 of 58,555 effective answers move,
  every one a theme reference meeting a stale cache (or `auto`) beside it; no direct answer
  moves. The python-docx facade's `ColorFormat` keeps python-docx's semantics (question 3). A
  `w:themeColor` or `w:themeFill` outside `ST_ThemeColor` (`Accent1`) is no reference, as docx4j
  reads it, so a style's colour beneath shows (CR-009 section 12.10 item 1).
- **A table cell ends with a paragraph, as Word reads it, after every edit** (CR-016 Phase A,
  core-ts CR-002 section 55, held to Word 365 in check 52's cases 86 to 95). `Paragraph.delete()`,
  `Body.clear()`, `ContentControl.delete(keep_content=False)` and `Body.insert_ooxml(...,
  location="Replace")` keep the paragraph a cell ends with, emptied, its `w:pPr` kept, where
  removing it would leave the cell without one (a control's in the control's place, outside it);
  tracked, its text is deleted and its mark never marked deleted, as Word does. A table put after
  that paragraph (`insert_table`, `insert_xml`, `insert_ooxml`, `insert_markdown`,
  `insert_element` at `"End"`, or `"After"` it) splits it at its end: it keeps its text, with a
  new mark in its last run's formatting (inserted, tracked), and its old `w:pPr` goes on an empty
  paragraph after the table. Anywhere else an insert leaves a cell ending in a table, docx4j's
  repair (an empty paragraph after any wrapper, plain under tracking); the cells of what goes in
  are repaired before it goes in. A file that already breaks the rule is left as read until an
  edit touches that cell; nothing is repaired on load. No reader moves.
- **`Font` reads every run in scope** (CR-016 Phase B, section
  [11](docs/change-requests/CR-016-cell-ends-fonts-placeholders-and-wildcards.md#11-phase-b-implementation-notes-2026-10-24);
  core-ts CR-002 section 59, held to Word 365 by Office JS checks 52 and 53): `Paragraph.font` and
  `Range.font` within one paragraph report each run's effective formatting, `None` where the runs
  differ (`""` for `name`, `color`, `highlight_color` and `style`, `"Mixed"` for `underline`), where
  0.1.0 reported the first run's, so `font.size + 2` can raise; the getters are typed `bool | None`
  and `float | None`. A paragraph's font reads the runs of its text (`get_range("Content").runs`: no
  deleted run, no hidden run, no field-code run), else a placeholder's runs, else its mark's run
  properties (`w:pPr/w:rPr`), where it read the first run or the paragraph style; a range holding
  its mark and no run reads the mark; a collapsed range its paragraph's style, as before. A font
  write's `ChangeReport` gives the runs' direct value before the write, `None` where they differ.
  A range across paragraphs (`MixedFont`) reads as before. Over the 418 documents of
  `out/cr012-b-corpus/`, 680 of 85,407 paragraph and cell font answers move to `None`, `""` or
  `"Mixed"`, 68 to an empty paragraph's mark and 15 to the text's runs (CR-016 section 11.4). The
  python-docx facade's `Font` keeps python-docx's semantics.
- **An automatic colour reads `#000000`** (CR-016 Phase B; the user's decision of 2026-10-24, CR-009
  section 12.9): the effective `Font.color` of a run whose colour is `w:val="auto"`, unstated or a
  value Word rejects reads `#000000`, as Office JS reads it, where 0.1.0 read `"auto"` or `""`;
  `get_font(direct=True).color` keeps `"auto"` and `""`. **`Font.to_dict()["color"]` follows the
  effective reading**, so it is `#000000` for most paragraphs, and `repr()` shows it. It is the
  API's answer, not the drawn pixel: Word draws automatic text white over a dark shading. 9,349
  corpus font answers move.
- **A control showing its placeholder reads as no text** (CR-016 Phase B; core-ts CR-012 section
  18, held to Word 365 by check 53 cases 34 and 35 and check 58 cases 11 and 12): the runs of a
  content control whose `w:showingPlcHdr` is on, at any level, are left out of `Paragraph.text`,
  `Body.text`, `get_text` in both views, `ContentControl.text`, a range's text and offsets,
  `TableCell.value`, `Table.values` and a comment's content, as hidden text is, and `search` and
  `find` find nothing in them (K3: Word finds hits reading `""`). `ContentControl.placeholder_text`
  reads the glossary entry since CR-019 (below). The text model is
  unchanged: it reads a placeholder as text, flagged, as docx4j does; its runs there have no
  `office_offset`, and the runs after them stand where `Paragraph.text` has them. In the corpus
  14 documents move.
- **Every text write into a control showing its placeholder writes in its place, as Word 365 does**
  (CR-016 Phase B for `ContentControl.insert_text`, check 58 cases 20 to 22;
  [CR-019](docs/change-requests/CR-019-writing-into-a-placeholder.md) Phases A and A2, sections
  [10](docs/change-requests/CR-019-writing-into-a-placeholder.md#10-phase-a-implementation-notes-2026-10-25)
  and [11.4](docs/change-requests/CR-019-writing-into-a-placeholder.md#114-phase-a2-implementation-notes-2026-10-25),
  for every route; the port of docx4j-core-ts CR-002 section 63 at `020c039` and `d84f3da`, held to
  Word 365 by core-ts's checks 63 (run 2, Design Mode off), 64 and 67): the control's `insert_text`
  at any location, its `"Content"` range's `insert_text`, and a block control's paragraph's
  `insert_text`, `text = ...` and `splice` take the placeholder's runs out, clear `w:showingPlcHdr`
  and write the text in one paragraph, in either form (a `w:placeholder` naming a glossary entry,
  Word's, or none, the bare form docx4j's binder writes). The text takes a copy of the control's own
  `w:sdtPr/w:rPr` and nothing of the placeholder run's, plain where the control has none (D11,
  core-ts check 68 and `c275a2a`). Tracked, only the insertion is recorded. The control's
  `insert_paragraph("Start" | "End")` empties the placeholder's paragraph, clears the flag and puts
  the new paragraph after it. 0.1.0 left the flag on in every route, and wrote beside the prompt at
  `"Start"` and `"End"` (under "Fixed").
- **A Replace or delete over a whole control showing its placeholder takes it** (CR-019 D3, check 63
  cases 12, 18 to 20, 26, 38, 44 to 46 and 52): `paragraph.text = ...`, a paragraph's
  `insert_text(..., "Replace")` or `"Content"` delete holding a run-level placeholder control, that
  control's `"Whole"` Replace or delete, and a paragraph's `"Content"` delete over a block control's
  only paragraph. Untracked the control goes, a block control leaving its paragraph emptied;
  tracked it is marked deleted between Word's `w:customXmlDelRange` markers, nothing inside it
  marked and its flag cleared, a Replace's insertion first, and the revisions engine resolves it as
  Word does. 0.1.0's `paragraph.text = ...` took the control too, reading its prompt as text; its
  span edits kept the control, emptied, as they still do for a run-level control holding text.
  With it **a tracked `Paragraph.insert_text(..., "Replace")` over an equation goes ahead**, the
  equation deleted in Word's form, where CR-013 kept that one refusal (`tracking.equation`; core-ts
  dropped it at `020c039`).
- **A content control's own ranges are inside it** (CR-019 D4 and Q4; core-ts's F2, check 64 cases 21
  and 42): a run-level control's `get_range("Content")` writes inside the control at every
  location, at `"Start"` with text showing too, where 0.1.0 wrote into the run before it; an empty
  run-level control's range stands where the control does, not at offset 0. A range made from one
  (`expand_to`, `get_range(...)`) is an ordinary range.
- **A paragraph inserted beside a block control's only paragraph goes outside the control** (CR-019
  D6 (b), check 63 cases 10, 11, 36 and 37): `Paragraph.insert_paragraph(..., "Before" | "After")`
  on the only paragraph of a block control showing its placeholder puts the new paragraph beside
  the control, which stays block-level (Word's save makes it run-level, which no reader here
  needs). 0.1.0 put it inside.
- **Every write into a bound control writes its node** (CR-019 D7; checks 63's run 2 and 64, where
  Word's writes reached the node in both forms): `Paragraph.splice`, and so every text writer,
  writes the custom XML node of each bound control around the span, after the edit and outside the
  tracked branch, where only a run-level control's `insert_text` did (`write_through`); a block
  control's `insert_text` writes it too. About 0.1 ms more a write into a bound control (CR-019
  section 10.8).
- **A `"Content"` delete of a bare-form control showing its placeholder shows Word's filler**
  (CR-019 D10 (a), check 63's run 2 cases 6, 17, 32 and 43; Word's filler of check 52's cases 13 and
  26): five spaces in one run, in a copy of the control's `w:sdtPr/w:rPr`, under the flag, tracked
  or not, nothing marked; so does an untracked `"Content"` delete that empties a bare-form control
  holding text. The Office JS readers read it as no text, the text model as the placeholder run it
  is. In Word's form the delete changes nothing, and a control holding text, emptied untracked,
  shows its entry again (check 66 case 3). 0.1.0 left a run-level control an empty `w:sdtContent`
  under the flag (under "Fixed").
- **`ContentControl.placeholder_text` reads the glossary entry, and is `str | None`** (CR-019 Q2,
  section
  [12](docs/change-requests/CR-019-writing-into-a-placeholder.md#12-phase-b-implementation-notes-2026-10-25);
  core-ts `aefc41f`'s D8, held to Word 365 by check 65): the text of the entry `w:placeholder`
  names, its paragraphs `\r` apart, the glossary read privately so it is saved byte for byte; None
  in the bare form or where the glossary lacks the entry, as Office JS reads it. 0.1.0 read the
  control's runs while the flag was on, else `""`, so a caller testing for `""`, or reading docx4j's
  prompt from a bound control, now reads None. **Setting it names an entry**: the kind's default
  text, or `""`, names Word's default entry for the kind, any other text a new entry of 32
  upper-case hex digits, written into the glossary on save; a control showing its placeholder, or
  holding nothing, shows the text in `PlaceholderText` with the flag, and one holding content keeps
  it. **`BindingError` `binding.holds_content`, which 0.1.0's setter raised over content, is gone**:
  the setter no longer refuses.
- **The binding pass gives an empty value Word's placeholder** (CR-019 Q3; core-ts `aefc41f` and
  `b12e0c5`, docx4j CR-063's D8, from the user's Word 365 file of one control of each kind,
  `tests/office_js/placeholders-word365.docx`): `apply_bindings` over an empty node shows the
  control's placeholder in Word's form (`show_placeholder()`), the entry it names where the glossary
  holds it, else Word's default entry for its kind: `DefaultPlaceholder_-1854013440` "Click or tap
  here to enter text." for rich and plain text, `-1854013437` "Click or tap to enter a date." for a
  date picker, `-1854013438` "Choose an item." for a drop-down list or a combo box, and a building
  block gallery's and a repeating section item's. A kind with none (a picture, a check box) keeps
  docx4j's run, whose words are Word 365's now: `bindings.PLACEHOLDER_TEXT` is "Click or tap here to
  enter text." (docx4j's D5; it was "Click here to enter text."). 0.1.0 wrote docx4j's run, in the
  bare form, for every kind; docx4j's binder still does, until its CR-063 lands.
- **A control made on an empty paragraph, or at a point, shows its kind's placeholder** (CR-019 D8,
  check 64 cases 15 to 21 and 36 to 42): `Paragraph.insert_content_control` on a paragraph holding
  nothing, and `Range.insert_content_control` on a collapsed range, make a rich text, plain text,
  date picker, drop-down list or combo box control showing Word's default entry for it, as Word's
  made controls do. `Body.insert_content_control` and a range across paragraphs make controls as
  before. 0.1.0 made an empty control on an empty paragraph, and wrapped the run at a point (under
  "Fixed").
- **A file that comes to show a placeholder gains a glossary** (CR-019 D9 (a), check 66; section 7's
  risk 3): where a control comes to name an entry the file lacks, the save writes the entry into the
  glossary in Word's form, making the glossary document part (`/word/glossary/document.xml`, its
  relationship from the main document part and its content type) where the file has none, and the
  glossary's styles part, with Default Paragraph Font and Placeholder Text, where those are missing
  (`package.last_save.added` lists the parts made). The main document's styles part gains Placeholder
  Text, Word 365's definition, where a placeholder is shown and it lacks the style, as a hyperlink's
  style is added (core-ts's `requireStyles`; CR-019 section 12.5 item 3). Entry names and `w:guid`s
  come from the package's seeded generator. An untouched glossary is saved byte for byte, and a file
  that shows no new placeholder is unchanged. Acceptance artefact 9's control, made at a point,
  gives that file a glossary.
- **A write at a paragraph's end goes after everything the paragraph holds, as Word 365 writes it**
  (CR-019 Phase D, section
  [15](docs/change-requests/CR-019-writing-into-a-placeholder.md#15-phase-d-implementation-notes-2026-10-25);
  the port of docx4j-core-ts CR-002 sections 63.24 to 63.27 at `09dc3d2`, held to Word 365 by
  core-ts's checks 69 and 70, the user's D12 to D14): `Paragraph.insert_text(..., "End")`, a
  paragraph's `get_range("End")` at any location and its `get_range("Content")` at `"End"` and
  `"After"`, and through them `Body.insert_text(..., "End")` and a cell's, write after the
  paragraph's last item, into none of the items: not a trailing run-level content control (one
  showing its placeholder keeps its prompt and flag), a hyperlink, a tracked insertion or deletion,
  a field, a bookmark's or a comment's markers, or a text box (D12). The text takes the last item's
  run properties only where that item is a run holding text, extending it, so after a hidden run it
  is hidden and the range returned reads `""`; after anything else it is a run with no properties,
  whatever runs are around a control (D13; Word's `w:noProof` after a text box is left out). The
  End range's `"After"`, and the Content range's, write a run with no properties (D14). Tracked, the
  text is a `w:ins` after everything, or joins this author's own insertion that ends the paragraph;
  a paragraph break in it makes paragraphs, written visible after a hidden run. A search hit or a
  `"Whole"` range ending at the paragraph's end writes as before. 0.1.0 extended the last run
  holding text: into a trailing control, a field's result or another author's insertion, inside a
  bookmark or a comment's range, before a point bookmark, a deletion, a text box or a picture
  (under "Fixed"), and into a trailing hidden run, hidden, as Word does, which CR-013 (below, never
  released) had made visible.
- **A deleted paragraph mark reads as nothing in Word's default view** (CR-016 Phase B; core-ts
  CR-012 section 19, held to Word 365 by check 58 cases 6 to 10): `Body.text`, `get_text()`, a
  range's text across paragraphs, a `"Whole"` range's text and a block control's, a cell's and a
  comment's text write no `\r` after a paragraph whose mark is tracked as deleted, and
  `get_text(view="original")` none after an inserted one, the marks each view's resolution keeps;
  a cell's last paragraph keeps the cell's `\t`. `Paragraph.mark_text` is `""` for a deleted mark,
  so `search("^p")` no longer matches one. The paragraphs, their offsets and `body.paragraphs` do
  not change, nor does `TrackedChange.text`. In the corpus `get_text()` moves in the 78 documents
  holding a deleted mark and the original view in the 81 holding an inserted one.
- **Word's wildcards match a paragraph mark where `^p` does** (CR-016 Phase C, section
  [12](docs/change-requests/CR-016-cell-ends-fonts-placeholders-and-wildcards.md#12-phase-c-implementation-notes-2026-10-24);
  core-ts CR-002 section 32's K7, held to Word 365 by Office JS check 59): with
  `match_wildcards=True`, `?`, `*` and a class cross a paragraph's own mark and `^13` is one, never
  a cell's or a row's end, a deleted mark, nor anything across a table's edge. `Paragraph.search`
  searches its `"Whole"` range, its mark included (`?` over `Q` finds `Q` and `\r`);
  `Body.search`, and so a block control's and a cell's body's, its `"Content"` range, without the
  last mark; a range across paragraphs, or holding its mark, its paragraphs' marks, a hit ending
  with one holding it. Before, no wildcard matched a mark and `^13` was three characters; inside a
  paragraph it now matches a `w:cr`, and a wildcard pattern is `re.DOTALL`, so `?` takes a line
  feed held in a `w:t`. `find` still reads a paragraph at a time. In the corpus no reader of the
  audit moves; its new wildcard reader finds 4,221 hits in 288 documents, each holding a mark.
- **`replace_text` with wildcards refuses a hit holding a mark** (CR-016 Phase C, Q9):
  `SpanError` `range.replaces_mark`, before anything changes, where any hit `search` finds holds a
  paragraph's mark (`body.replace_text("Q?Z", "X", match_wildcards=True)` over the paragraphs `Q`
  and `Z`; a paragraph's `replace_text("?", ...)`, whose hits now include its mark), as a plain
  `^p` query is refused. A body's replacement reads its `"Content"` range, so over a body of one
  paragraph `?` is replaced where that paragraph's own `replace_text("?", ...)` refuses (core-ts's
  rule). 0.1.0 replaced each paragraph's hits. So a query whose `?`, `*` or negated class can reach
  a paragraph's end is now refused where 0.1.0 replaced: `e?` over a paragraph ending in `e`,
  `[!a-z]` over any two paragraphs. Search for the hits and edit their ranges instead.
- **No search hit cuts a grapheme cluster** (CR-016 Phase C, Q8; core-ts `ebb218e`): `search`,
  `find` and `replace_text`, plain or wildcard, drop a hit whose start or end falls inside a
  cluster (`is_grapheme_boundary`): `cafe` no longer matches inside `cafe` + U+0301, nor `?` an
  Arabic letter without its fatha, so `?` and `[!a-z ]` over an Arabic word find what Word's do.
  Text with no code point at or above U+0300 is never filtered, and pays nothing. In the corpus no
  plain search moves; `?` and `[!a-z ]` lose 4 hits, in one Arabic phrase. A class still matches
  an emoji whole (a code point), where Word's matches nothing (CR-016 section 4.9).
- **A save writes Word's reading of a kept value, in a plain normal form** (CR-018 section 4.7,
  Q5 and Q17, the user: "they are entitled to assume we don't write dodgy content"): an on/off
  value the parse kept as its text is written bare where Word reads it as on (`"1"` where the
  attribute's absence is off), and `0` where Word reads it as off. Only the parts a save
  re-marshals, only kept values, each listed in `package.last_save.normalised`; the tree keeps
  what was read. `package.save(normalise=False)`, or `LoadOptions(normalise_on_save=False)`,
  keeps the source's spelling. `scripts/canon.py` tolerates a second category,
  `word-normal-form`, by writing the same normal form into the source before it compares, and
  `scripts/roundtrip.py` runs both ways (`--normalise`, `--no-normalise`). Phase B adds the
  enumerations' and colours' rows, found in each part's render so the tree is never touched: a
  colour Word reads is written `RRGGBB` (`red`, `ff0000`, `#FF0000`); a text or underline colour
  it rejects is dropped (`auto` beside a theme colour); a fill or border colour it rejects is
  written `auto`; a `w:highlight`, `w:vertAlign` or `w:em` with a missing or invalid value, and a
  bare `<w:u/>`, are dropped, as Word's repair and save drop them; `w:u`'s on/off words are
  written `none`; a `w:background` whose colour Word rejects is dropped (no page colour). A colour
  or an enumeration set in code is written in the form too.
- **`Font.color` reads a colour as Word draws it** (CR-018 Phase B): a classic HTML name or any
  hex spelling as `"#RRGGBB"`, and `""` for a value Word rejects (`Auto`, `F00`, `grey`), where
  it returned the string; `Font.underline` reads an invalid `w:u` as `"None"` (it read
  `"Mixed"`); setting `Font.color = "red"` writes `FF0000`. The facade's `color.type` is None for
  a rejected value, as for no `w:color`.
- **Booleans and enumerations are parsed exactly as written** (CR-018 section 4.1a): every parse
  is `runtime.parser_config()`'s, which sets the fork's `exact_types={bool, Enum}`
  (`runtime.EXACT_TYPES`), so `" false"` and `" yellow"` are kept as their text instead of
  trimmed; `tests/test_parser_configs.py` holds every `ParserConfig` in the tree to it.
- **`wml.xsd` refreshed from docx4j `46c727bf8`** (CR-018 section 4.5): docx4j's #697 and CR-059
  corrected the on/off attribute defaults (36 field defaults `true` to `false`, 10 gone, in the
  `schema_default` metadata only; `schemas/PATCHES.md`).

- **`to_markdown` is the text model's** ([CR-011](docs/change-requests/CR-011-one-text-model.md)
  section [14](docs/change-requests/CR-011-one-text-model.md#14-phase-d-implementation-notes-2026-10-21),
  REQ-202): `pkg.to_markdown`, `Body.to_markdown`, `Paragraph.to_markdown`, `Table.to_markdown`
  and `markdown_budget` are `markdown()` over the text model's reading, every keyword kept
  (`addresses=`, `view=`, `max_chars=`). The Markdown is docx4j's, which moves what 0.1.0 wrote:
  each text box's paragraphs after its anchor; endnotes `[^e1]` beside footnotes `[^1]`; hidden
  text left out; fields' results, bound values, charts (their note, title and table), SmartArt
  and equations as LaTeX; the table of contents left out (REQ-520); a heading by its effective
  outline level through the styles (a `HeadingN` style id that names no style with one is body
  text, as in docx4j); a GFM table with no padding
  inside the pipes (`|A|B|` and `|---|---|`) and a header row from `w:tblHeader`; lists by their
  numbering, a list interrupted by a paragraph going on at Word's count and an adjacent list
  taking the other delimiter (`1)`), a paragraph indented to an item's text a follow-on paragraph
  of it; a run code by its font through its styles (a `CodeChar` that the package does not
  define marks nothing); commonmark-java's escaping (`1\. not a list`); the document's Markdown
  ending with a line end. `view` takes `original` (Reject All's text) and `current`; `markup` is
  CriticMarkup written flat. `addresses=True` still writes the content API's address (paraId,
  else the ordinal) for a block of the body's story; a text box's, a note's or a chart's block
  has the text model's (`body/3/textbox:0/0`), which `element_at` refuses as `address.read_only`.
  Pictures still point at their parts (`media/image1.png`), where `markdown()` writes docx4j's
  data URI. A paragraph is written as its story writes it (`3. Plums`, `4. 2. Quince`).
- **`to_markdown` is slower on large documents**: on CR-003 section 16.4's 200-page document,
  `pkg.to_markdown()` is about 48 ms where 0.1.0's was 8 ms with the body parsed, and about 90 ms
  where it was 53 ms read fresh from a file, the main part's parse included (CR-011 section 14.9).
  A first `pkg.body` after it no longer parses the main part again (CR-002 section 16, below).
- **`Paragraph.text`, `get_text`, `search` and `find` read the branch Word shows of a run- or
  paragraph-level `mc:AlternateContent`, as Office JS does**
  ([CR-011](docs/change-requests/CR-011-one-text-model.md) Phase F, sections
  [15](docs/change-requests/CR-011-one-text-model.md#15-phase-f-the-office-js-readers-read-words-branch-q4-revised-2026-10-22-implemented-2026-10-22-section-16)
  and [16](docs/change-requests/CR-011-one-text-model.md#16-phase-f-implementation-notes-2026-10-22);
  Q4 revised 2026-10-22). Word 365's `paragraph.text` gives the selected branch's words, never a
  Fallback's and never nothing, and `body.search` finds a word only a Choice holds and none only a
  Fallback holds (docx4j-core-ts check 49). 0.1.0 passed the element by: `"I prefer "` where Word
  shows `I prefer w14`, and nothing for a paragraph whose text is all in a branch. The branch is
  the one `text_of`, the text model and docx4j's TEXT purpose take, so `Paragraph.text`,
  `Body.text`, `Range.text`, a block control's text, `get_text` in `accepted` and `original`,
  `search`, `find` and `replace_text`'s matches now agree with a cell's text and with the text
  model; a branch's insertions and deletions are filtered as the paragraph's own, and a text box
  in a branch still gives nothing (check 42). A break reads U+000B, as Office JS gives it, since
  CR-013 Phase A (below); until then it read `\n`.
  **An edit through that text is refused** with `address.read_only` before anything changes (an
  edit there would change Word's branch alone): an insertion strictly inside it, and any span
  holding it --- `insert_text`, `delete`, `font` and `style` writes through a `Range`, a
  paragraph's `font` writes, `insert_content_control`, `insert_comment`, `hyperlink` and
  `insert_ooxml` through a range, `replace_text` (every match checked first) and, with change
  tracking on, `Paragraph.text = ...`, `delete`, `Body.clear` and a row's or a table's deletion.
  An insertion at either end of the element's text goes beside the element, and an edit
  elsewhere in the paragraph works as before. **Offsets in such a paragraph count the branch's
  text**, so a stored `Range` or `SearchHit` offset after the element moves by its length, and
  each text model run read from a branch has its `office_offset`. Text model runs either side of
  a branch's boundary with the same formatting are now one run in `TextBlock.runs`, as docx4j
  writes them; their text is unchanged. The python-docx facade's readers are unchanged, and its
  `add_comment` on a run whose only text is a branch's is refused, where 0.1.0 anchored the
  comment at the paragraph's start.
- **The Office JS readers read Office JS's characters, and every text writer takes them back**
  ([CR-013](docs/change-requests/CR-013-ranges-across-paragraphs.md) Phase A, section
  [10](docs/change-requests/CR-013-ranges-across-paragraphs.md#10-phase-a-implementation-notes-2026-10-23);
  decided 2026-10-23, Q1 and Q2). The text is Word's own character stream, as docx4j-core-ts
  measured it in Word 365 (its checks 48, 48b and 51) and as `tests/office_js/` holds it to Word's
  answers paragraph for paragraph:
  - **`Body.text`** (and `get_text`, `text_budget`) ends each paragraph with `\r`, the last one's
    left out, and writes a table as Word does: a row's cells a `\t` apart, a cell's last mark not
    written, each row ended `\r\n`. 0.1.0 wrote a paragraph per line. `body.text.split("\n")` now
    gives one string; split paragraphs with `split("\r")`, not `splitlines()`, which also splits
    at U+000B, U+000C and U+001E.
  - **A cell's `value`** (so `TableRow.values` and `Table.values`), **a block control's `text`** and
    **a comment's `content`** are their content's `Body.text`, paragraphs `\r` apart; a run-level
    control's `text` is its span of `Paragraph.text`. `Table.text` and `Block.text` stay docx4j's,
    a line per paragraph, so `Table.text` and `Table.values` part company, as in core-ts.
  - **In a paragraph** (`Paragraph.text`, `get_text`, `Range.text`, `search`, `find`, `SearchHit`'s
    context, `paragraph_at(contains=)`, `to_dict`, a `ChangeReport`'s texts): a line break is
    U+000B, a page break U+000C, a column break U+000E, a `w:cr` U+000D, a `w:ptab` `0`, the
    non-breaking and optional hyphens U+001E and U+001F, any `w:sym` `(`, a footnote or endnote
    reference and a note's own mark U+0002, and an equation Word's text of it (Unicode's
    mathematical alphabets, U+2212 for a minus, each structure `,`-args-`.`). **Hidden text is left
    out**, a run's own `w:vanish` or its styles', so a hidden word is not found and
    `paragraph.text = paragraph.text` drops the hidden runs. `paragraph.text == "a\nb"` is false
    where it was true for a break.
  - **A paragraph's `'Whole'` range** (`get_range()`'s default) ends with its mark, `\r`, or `\t`
    for a cell's last paragraph; `'Content'` does not.
  - **`search`** takes Word's Find codes (`^f ^e ^l ^m ^t ^~ ^- ^g ^^`, so a literal `^` is `^^`),
    matches a picture's place with `^g` and not across it otherwise, passes over an optional hyphen
    unless the query names it, and lets a plain `-` match a non-breaking hyphen.
  - **Stored offsets move** in a paragraph holding a note reference, a `w:ptab`, hidden text or an
    equation; addresses do not. The text model's `office_offset` agrees with `Paragraph.text` under
    the character map (Q11), its segmentation unchanged.
  - **The writers** (`Paragraph.text = ...`, `insert_text`, `replace_text`, `insert_paragraph`,
    `Body.insert_text`, `TableCell.value = ...`, `values`, `insert_table` and `add_rows` values,
    `insert_comment`, `Comment.content = ...`, `reply`, a content control's `insert_text` and
    `insert_paragraph`) follow Word's own writers, as docx4j-core-ts's Word checks 55 and 55b
    measured them (CR-013 section
    [11](docs/change-requests/CR-013-ranges-across-paragraphs.md#11-phase-as-amendment-words-own-writers-decided-2026-10-23),
    decided 2026-10-23). U+000B is a `w:br`, U+000C and U+000E a page and a column break, U+001E
    and U+001F the hyphens and `\t` a `w:tab`, so a text read and written back reads as it did.
    0.1.0's `Paragraph.text = ...`, `insert_text` and `replace_text` wrote `\t` and `\n` raw into
    the `w:t` (the paragraph, cell, table and comment writers mapped them), and the six that are
    not XML characters failed only at the save.
    - **`insert_text` and `replace_text` make a new paragraph of each `\n` and each `\r`, `\r\n`
      one**, as Word's `insertText` does: on a paragraph, a range, the body, a cell and a block
      content control. Both paragraphs keep the paragraph's properties; the new one goes in front
      with a mark of its own, and the `w:p` keeps the last piece, its mark, its section break and
      its `w14:paraId`, so a `Paragraph` view goes on reading the last of them. The returned `Range`
      spans the paragraphs the text made, as Office JS's does (`x\ry`; CR-013 Phase B, below). With
      change tracking on, the new mark is marked inserted. A hyperlink,
      a tracked change or a smart tag the break falls in is cut in two; a text that would go into a
      run-level content control or a field, or a break inside an equation or text read from a kept
      `mc:AlternateContent`, is refused before anything changes (`SpanError`
      `range.splits_control`, `range.splits_field`, `range.cuts_equation`; `address.read_only`).
      Inside a `w:text` content control, bound or not, block or run, and a bound block control of
      no type or `w:richText` (Word can't open one holding a second block, and reads every one as
      plain text), a break makes no paragraph: it is a `w:br` where the control is a multi-line
      `w:text`, and nothing in any other, where a line, page or column break is dropped too and a
      bound control's node follows (docx4j-core-ts CR-002 sections 60 and 61, its Word checks 55b
      and 56). In a run-level control a `\n` or `\r` is refused (`range.splits_control`). 0.1.0
      wrote `\n` and `\r` raw into the `w:t`.
    - **Text written into a paragraph whose text is hidden** takes no hidden run's look, so it reads
      as text and its characters reach the map, and `"Start"` puts it before the leading hidden runs.
      At the paragraph's end, since CR-019 Phase D (above), text after a trailing hidden run is in
      that run's look, hidden, as Word 365 writes it, and as 0.1.0 wrote it into the hidden run's own
      `w:t`; its characters reach the map, and a paragraph break in it is written visible.
    - **A bound control's custom XML node** takes a non-breaking hyphen as `-`, as Word writes it;
      an optional hyphen stays U+00AD.
    - **`insert_paragraph` and `Paragraph.text = ...` write one paragraph**: `\n` and `\r\n` a
      `w:br`, `\r` a `w:cr`; so do a cell's `value`, a table's values and a comment's paragraphs.
      Word's `insertParagraph` writes the escapes as text instead, which this does not follow.
    - **U+0002 and the other characters XML 1.0 excludes are dropped**, with no error, as Word
      drops them; lxml's refusal at save stays behind that. So `paragraph.text = paragraph.text`
      on a paragraph holding a note reference loses the reference.
    - **In a comment** `\r`, `\n` and `\r\n` (one) are paragraph marks, where 0.1.0 split on `\n`
      and saved a `\r` as `&#13;`.
    - **New**: `get_content_controls(types=...)` on `Body`, `Paragraph`, `Range` and
      `ContentControl` (Office JS `getContentControls`, WordApi 1.5), filtering by a control's
      `type` as Word does; `content_controls` keeps listing every kind, where Word's lists rich-text
      controls only. Extensions: `Paragraph.refuse_paragraph_breaks`, `text_since` and
      `holds_objects`; `controls.is_bound_block_control`, `plain_text_lines_of`, `block_control_of`
      and `paragraph_lines_of`; `bindings.bound_value_of`; `text_model.drop_unwritable`,
      `for_writer`, `PARAGRAPH_BREAKS` and `LINE_CHARACTERS`; and `model/content/split.py`'s
      `split_paragraph` (core-ts's `splitParagraph`). `to_api_script` writes a run's line break as
      U+000B in an `insert_text` line.
  - **A deletion takes the pictures in its span**, as docx4j-core-ts's CR-002 section 48 has it
    (CR-013 section 11): a picture strictly inside a deleted or replaced span goes with it, and a
    paragraph's whole content holds those at its edges too (`insert_text("Replace")`,
    `Paragraph.text = ...`, a `'Whole'` range, a tracked `Paragraph.delete()`, which now takes a
    paragraph holding only a picture); with change tracking on, the picture's run goes into the
    `w:del`. A search hit beside a picture leaves it. `Range.get_xml` trims the pictures outside
    its span. 0.1.0 left every picture in place. The image part stays in the package, as it does
    when `InlinePicture.delete()` removes one.
  - **Equations in an edit**: an edit takes an equation whole, untracked, and never part of it
    (`SpanError` `range.cuts_equation`); with change tracking on, a deletion that would take one ---
    `Paragraph.delete()`, `Body.clear()`, a row's or a table's deletion, a replacement --- is
    refused with `TrackedChangeError` `tracking.equation`, as core-ts refuses it. 0.1.0's tracked
    deletion left the equation undeleted.
  - **Unchanged**: `traversal.text_of`, `TrackedChange.text` (docx4j's characters, as the
    revisions goldens hold them), the text model with its plain text and Markdown, `outline()` and
    `describe()`; and a bound content control's write-back into its custom XML, which keeps
    docx4j's characters (a break `\n`, paragraphs a `\n` apart). **The python-docx facade's
    readers are python-docx's, unchanged**, and its writers follow python-docx 1.2.0 as measured:
    a carriage return in `add_run`, `Run.text = ...`, `Paragraph.text = ...` and `cell.text = ...`
    is a `w:br` (0.1.0 wrote it raw), a comment's `\n` starts a paragraph and its `\r` is a `w:br`,
    any other control character is refused with `ValueError`, and `Comment.text` stays
    python-docx's, paragraphs a `\n` apart.
  - **`dry_run`** copies a part the real package has not read from its private reading, so a
    trial's first look at it leaves it unread: every `Paragraph.text` now asks the styles which
    runs they hide.
- **Ranges across paragraphs: the reads** ([CR-013](docs/change-requests/CR-013-ranges-across-paragraphs.md)
  Phase B, section [12](docs/change-requests/CR-013-ranges-across-paragraphs.md#12-phase-b-implementation-notes-2026-10-23);
  the port of docx4j-core-ts CR-014 phase 1, `ef57729`). A `Range` has two ends: `paragraph` and
  `start`, and `end_paragraph` holding `end`, the same paragraph for a range within one, which
  reads as it did. Held to Word 365 by core-ts's checks 52 and 53, run here through a Python port
  of their Script Lab snippets (`tests/office_js/checks.py`) on the files Word read and Word's
  saves:
  - **Across paragraphs** a range's `text` is `Body.text`'s form between its ends (a mark `\r`, a
    table's cells `\t` apart and its rows ended `\r\n`); `paragraphs` is every paragraph it
    touches, a table's cells' among them; `font` is a `MixedFont`, a property where the runs
    differ `None`, `""` for the name, the colour and the highlight, `"Mixed"` for the underline;
    `search` and `find` go a paragraph at a time; `get_tracked_changes()` lists the story's
    changes it overlaps; `hyperlink` reads the first link among its paragraphs.
  - **New members** (the Office JS subset, `tests/office_js_subset.json`, is 247 members, derived
    from core-ts's committed `test/office-js-subset.ts`): `ContentControl.showing_placeholder_text`
    (CR-003 section 24; `is_showing_placeholder` now reads `w:showingPlcHdr w:val="0"` as off);
    `Range.expand_to`, `is_empty`, `tables`
    and `content_controls`; `Table.get_range` (`'Whole'` ending `\r\n`, `'Start'`, `'End'`,
    `'After'`); `Paragraph.table_nesting_level`; `Range.get_range("After")`. Extensions:
    `Range.end_paragraph`, `spans_paragraphs`, `holds_end_mark`, `whole`, `end_mark`,
    `parent_table_cell`, `parent_table` and `require_one_paragraph`; `model/content/story.py`'s
    `story_of`; `RangeLocationName`, `TableRangeLocation` and `BodyRangeLocation`.
  - **The views give one range**: a block, row or cell content control's `get_range()` runs from its
    first paragraph to its last (0.1.0's was the first paragraph's, so `get_range().delete()`
    emptied that one paragraph); `Body.get_range()` from the body's first paragraph to its last
    (0.1.0's was the first paragraph's); a tracked change's from its first piece to its last, a
    deletion collapsed where it starts, an inserted mark `\r`, a deleted one collapsed at its
    paragraph's end (0.1.0's was its part in its first paragraph).
  - **`Comment.get_range()` is one `Range`, or None** with no markers in the body, as Office JS's
    (`BODY1B\rLIST1A` across paragraphs; D2). **Breaking for 0.x**: 0.1.0 returned a list, a range
    per paragraph, which is `Comment.get_ranges()` now; `comment.get_range()[0]` becomes
    `comment.get_range()`, or `comment.get_ranges()[0]`.
  - **`Body.get_range()` on a body with no paragraph** raises `ContentError` `body.no_paragraph`,
    where 0.1.0 inserted a paragraph (a read that wrote); on a notes or comments part's body, whose
    first and last paragraphs are in two notes, `SpanError` `range.other_story`.
  - **`Range.style` and `style_built_in`** read Word's rule, within one paragraph too: a range
    holding its paragraphs whole reads their shared paragraph style, else `Normal`; any other range
    its runs' shared character style (`Emphasis`), `""` (`Other`) where they differ. 0.1.0 read the
    paragraph's style. A paragraph after a nested table in a cell reads its own style, where Word
    reads `Other` (core-ts CR-002 section 57's departure, taken here).
  - **`Range.get_comments()`** reads each comment's extent over the story, so a range on any of a
    comment's paragraphs lists it; 0.1.0 read only the range's own paragraph's markers, so a range
    on a comment's last paragraph listed nothing.
  - **A row content control's `text`** is its cells a `\t` apart, the row end left out, and its
    `'Whole'` range ends `\t\t`, as Word's; a block control whose content ends with a table leaves
    the row end out too. A content control's level (`form`) is read past the markers its content
    opens with (a comment's, a bookmark's): Word's save of check 52 opens a block control with a
    `w:commentRangeStart`, which 0.1.0 read as a run-level control.
  - **A deletion or replacement starting or ending inside a table** is refused with `SpanError`
    `range.partial_table`, as Word refuses it, before anything changes. A `Range` made across
    stories, or with its end before its start, is refused (`range.other_story`, `range.order`). The
    writes across paragraphs are Phase C's (below).
- **Ranges across paragraphs: the writes** ([CR-013](docs/change-requests/CR-013-ranges-across-paragraphs.md)
  Phase C, section [14](docs/change-requests/CR-013-ranges-across-paragraphs.md#14-phase-c-implementation-notes-2026-10-23);
  the port of docx4j-core-ts CR-014 phases 2 and 3, `53db5bc`, `87bbb38` and `202a01d`). Every write
  of a `Range` works across paragraphs, untracked and tracked, as Word 365 makes it in core-ts's checks
  52 and 54 (run here through `tests/office_js/checks.py`), with the range a write leaves as Office
  JS's, and one `ChangeReport` a write, its `moved` each shifted block's ordinal before the call
  against its ordinal after, however many blocks the write removed:
  - **`delete()` and `insert_text(..., "Replace")`** join the paragraphs in the last one's
    properties; a paragraph mark the range holds goes, whatever ends the range, its emptied paragraph
    with it where no paragraph follows (a cell's last and a story's last kept); into or out of a block
    content control nothing joins, and the start's paragraph takes the end's properties. Tracked, the
    text is a `w:del` and every mark the range holds is deleted, with no `w:pPrChange`; a whole content
    control goes between Word's `w:customXmlDelRangeStart` and `End` markers, which the revisions engine
    lists as `Deleted` and resolves as Word does. An untracked replacement takes the first replaced
    character's look. Replacing a range that ends with a whole table is refused
    (`range.replaces_table`), as Word refuses it.
  - **`font`** writes each property only where a run or a held paragraph mark doesn't read it
    already, a mark's change tracked as Word's `w:rPrChange`; **`style`**, **`style_id`** and
    **`style_built_in`** set each paragraph's, tracked with a `w:pPrChange` each.
  - **`insert_paragraph`** splits the paragraph at the range's start (`"Before"`) or end (`"After"`)
    for every range, within one paragraph too (see below); `insert_text` at `"Start"` and `"End"`;
    `replace_text` a paragraph at a time, every match checked first; `insert_ooxml`, one paragraph's
    runs in place of the range.
  - **`insert_comment`** across paragraphs and across a table: the start before the range's first
    character, the end and the reference after its last.
  - **`insert_content_control`** wraps paragraphs held whole in one block control (tracked, Word's
    `w:customXmlInsRange*` markers); any other range across paragraphs is refused
    (`range.partial_paragraph`), as Word refuses it.
  - **`^p` in `search`** matches a paragraph's mark (never a cell's or a row's end); `replace_text`
    with `^p` is refused (`range.replaces_mark`).
  - **`get_xml` and `to_api_script`** of a range across paragraphs give the blocks a deletion would
    take, trimmed at the ends.
  - **A deletion takes a comment's reference with it**, within one paragraph too: the comment goes,
    at once untracked and on Accept All tracked, as Word's does. What a deletion takes (a note, a
    comment, a relationship nothing references any more) is settled once, when the write ends.
  - Still refused: a hyperlink across paragraphs (`range.spans_paragraphs`; Word writes a field),
    several blocks in place of a range, `Replace` across a control's edge, and under tracking a range
    holding an `w:altChunk` or a kept `mc:AlternateContent` (`range.not_trackable`).
- **A tracked replacement is the insertion first, then the deletion** (CR-013 section 13.1 item 7,
  as Word writes it, core-ts check 54 case 4), within one paragraph too; 0.1.0 wrote the `w:del` first.
  `Range.insert_paragraph` splits its paragraph for every range, within one paragraph too (check 54
  cases 1 to 3), where 0.1.0 put the new paragraph before or after the whole paragraph;
  `Paragraph.insert_paragraph` is unchanged.
- **A paragraph break inside a field's result splits the field** (CR-013 section 13.7, D1; core-ts
  check 57 cases 1 to 4), its begin, instruction and separator in the first paragraph and its end in
  the next; a `w:fldSimple` is first written as Word's complex field. Until now any break inside a
  field was refused (`range.splits_field`), which stays for a field's instruction.
- **A tracked deletion taking an equation whole is made in Word's form** (D2, check 57 cases 7 to 10):
  a `w:del` in each `m:r` and each structure's `m:ctrlPr`; it was refused (`tracking.equation`),
  and since CR-019 a tracked `Paragraph.insert_text(..., "Replace")` taking one is not refused
  either (above). Accept All drops an
  `m:oMath` it empties and an `m:oMathPara` left with none, docx4j's rule since its `ebb21c990` (F1),
  Reject All of a whole inserted equation too; the readers leave out a structure whose own revision
  the view hides (F2).
- **A read leaves every part as it was**: `pkg.to_markdown()` and `pkg.markdown_budget()` read the
  package with nothing unmarshalled, so a save afterwards writes `word/document.xml`, and
  `word/footnotes.xml` in a document with a footnote reference, from the source bytes, where
  0.1.0 unmarshalled both (through `pkg.body` and for the note definitions) and re-marshalled
  them, canonically identical. A first `pkg.body` afterwards adopts the tree the reading parsed.
  `outline()` still unmarshals the notes parts, through the package's bodies.
- **A read followed by an edit parses a part once**
  ([CR-002](docs/change-requests/CR-002-engine.md) section
  [16](docs/change-requests/CR-002-engine.md#165-implementation-notes-2026-10-21)): a part's
  `contents` adopts the tree `read_contents()` already parsed, instead of parsing the part's bytes
  again. The readers that leave such a tree are `pkg.to_markdown()`, the text model, the property
  resolver, the numbering emulator's styles and the font selector. A tree is adopted only where the
  load options (`strict`, `mce_preprocess`) are the ones it was parsed under. On CR-003
  section 16.4's 200-page document, `pkg.to_markdown()` then the first `pkg.body` takes 88 to
  92 ms, down from 131 to 136 ms, which is what body first costs. A resolver read then
  `style_definitions_part.contents` costs one parse of the styles part, not two. Saved output does
  not change. A resolver built before the styles part is unmarshalled now holds the live styles
  rather than a copy; `refresh()` after a style edit is still the rule.
- **`outline()` reads the text model** (CR-011 section 14, REQ-706): each entry's text, its
  heading level (the effective outline level, through the styles: a `HeadingN` style id without
  an outline level is body text, a style with one a heading whatever its name) and a table's
  preview are the text model's accepted view, and `stats.paragraphs`, `tables`, `words` and
  `chars` count its blocks (a hidden or a table-of-contents paragraph none, a joined pair one).
  Each text box's paragraphs are entries after their anchor (after the table, for one in a cell)
  at their `textbox:` addresses, with `OutlineEntry.textbox` (Q9). The entries are still one per
  block of the tree. `stats.tracked_changes` is unchanged. On the 200-page document `outline()`
  takes about 50 ms, where it took 16.
- **Dates are written and read as Word 365 writes them**
  ([CR-010](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md) section 12.9):
  every revision the tracker writes carries `w:date` on the process's **local wall clock** with a
  `Z` that does not mean UTC, and the true UTC in `w16du:dateUtc`, with `w16du` added to the
  part's `mc:Ignorable`. "Now" is to the minute, as Word stamps it. 0.1.0 wrote the UTC in
  `w:date`, to the second, so Word showed this package's revisions and comments shifted by the
  reader's UTC offset. A new comment's `w:date` takes the same local form, to the minute, and its
  `w16cex:dateUtc` (where the document has that part) the UTC. Reading follows docx4j:
  `TrackedChange.date` is `w16du:dateUtc` where present, else `w:date` read as local time in the
  process's zone; `Comment.creation_date` is the document's `w16cex:dateUtc` where it has one,
  else `w:date` read as local time. Both are returned in UTC. A date this package writes reads
  back as the same instant. A naive `pkg.tracked_change_date` is still UTC; the `w:date` bytes of
  a fixed date now depend on the time zone.
- **A comment whose range a resolution empties goes whole, wherever its markers were, as Word 365
  removes it** ([CR-010](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md)
  section [12.8](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md#128-the-word-check-2026-10-21),
  fix 2, the port of docx4j `d18693760`, its CR-043 section 15): rejecting an insertion or
  accepting a deletion removes a comment whose range start was inside it **or whose markers lie
  either side of it**, once nothing with text is left in its range --- markers, reference run,
  entry, its extended entries and its replies. 0.1.0 removed only such a comment's range markers,
  as Word 2010 and Word 15 do; a comment written by 0.1.0's tracker on inserted text now goes with
  its rejection, as in Word 365. With the last comment the resolution takes away, the `comments`,
  `commentsExtended`, `commentsIds` and `commentsExtensible` parts go too, with their
  relationships and content types, and `people.xml` once no tracked change is left. A dry run's
  body removes no part. **A comment whose range spans paragraphs goes too** (section
  [12.9](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md#129-words-date-convention-2026-10-21),
  the port of docx4j `a8bc6cda9`), as Word 365's Reject All of two inserted paragraphs commented
  whole removes it: such a comment is judged once the resolution has joined the paragraphs whose
  marks it took away, and goes whole when its start and end then stand in one paragraph with
  nothing with text between. One whose range still crosses a paragraph mark stays.
- **Accept All where a paragraph mark taken away has no paragraph to join is Word 365's**
  ([CR-010](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md) sections 13 and
  [14](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md#14-section-13s-implementation-notes-2026-10-23),
  the port of docx4j `29dbf5964` and `e55a83b8e`, its CR-043 section 17, from docx4j-core-ts's
  check 54 and docx4j's text-left probe): an emptied paragraph before a table or a block content
  control goes; with text left, before a table its content joins the front of the table's first
  cell's first paragraph, which keeps its own properties, and before a control it takes the
  control's first paragraph's properties; a control's last paragraph keeps a bare mark, text left or
  not. 0.1.0 dropped the mark and kept the paragraph as it was in each. A kept block-level
  `mc:AlternateContent` next is read as the branch Word takes, but takes no content. Whichever
  resolution takes the mark away, Accept All or Reject All, as docx4j's. The text model's
  `accepted` and `original` views follow, and also read a content control deleted whole (Word's
  `w:customXmlDelRange*` form) as gone when accepted and kept when rejected, and a table whose
  every row is deleted as gone.
- **A comment on tracked-inserted text is written as Word writes it**
  ([CR-010](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md) section
  [12.8](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md#128-the-word-check-2026-10-21)):
  `insert_comment` on text in a `w:ins` puts the range start inside the `w:ins`, and the range end
  and the reference run after it. When the comment ends inside the insertion, the `w:ins` is closed
  there and the rest becomes a second `w:ins` with the same author and date and a new id. This is
  the form Word 2010 and Word 15 wrote (docx4j's `measure-word15.docx`), and docx4j-core-ts's since
  0.3.1. 0.1.0 put both range markers outside the `w:ins`, which widened a comment on part of an
  insertion to the whole of it. The reference run is still never inside a `w:ins`. Accepting the
  insertion leaves the comment on its text. Rejecting it now removes the comment, its entries and
  its replies, as Word 16's Reject All does; 0.1.0's form kept it. Tracking on or off makes no
  difference. A `w:del` or a move keeps the markers outside it.
- **What one tracked change is, and the counts** ([CR-010](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md)
  section 10): `get_tracked_changes()` groups as Office JS and Word's Review pane do --- touching
  insertions, deletions or formatting changes by one author are **one** change, a paragraph's
  mark a piece whose text is `\r` (so a deleted paragraph is one change, `"Two.\r"`), rows that
  touch one change, a row's text its cells a tab apart then `\r\n` --- where 0.1.0 listed every
  piece of markup apart; `accept_all()` and `reject_all()` count the same way. `kind` is docx4j's
  finer kind (`"run_insertion"`, `"paragraph_mark_deletion"`, `"move"`, `"insertion"`, ...) where
  it was `"run"`, `"mark"`, `"row"`; `to_dict()` gains `"part"`, and a change gains `part` and
  `pieces`. **`pkg.get_tracked_changes()` lists every story**, not only the main document's. **A
  view is valid until the next accept or reject on its package**, as Office JS's is: a stale
  one's `accept()` / `reject()` raises `TrackedChangeError` (`tracking.gone`); list again. A
  paragraph join keeps the **next** paragraph's properties and `w14:paraId` in both directions,
  as Word's does (docx4j CR-043's C10 and C10b), where 0.1.0 kept the first one's id on an accept
  and the original paragraph on a reject; so rejecting a paragraph this package appended at the
  end of a body leaves the appended paragraph's element, with the properties it records (below:
  a heading's, since Phase C). A date is `w16du:dateUtc` where the markup has it, else `w:date`
  read as Word's local wall-clock time (below). `OutlineStats.tracked_changes` counts the same
  grouped listing, over the stories the outline shows (the body's, and the package outline's
  headers and footers too), and is 0 once `accept_all` has run; `describe()`'s `tracking_on` is
  unchanged, since accepting and rejecting never change `w:trackRevisions`.
- **The colour merge rules are docx4j 17.3.3's** ([CR-009](docs/change-requests/CR-009-theme-colours.md),
  Phase A, section [10](docs/change-requests/CR-009-theme-colours.md#10-phase-a-implementation-notes-2026-10-12)):
  in the property catalogue a `w:color` or `w:u` stating only a theme colour is no longer empty,
  so it is inherited, and a colour inherits **as one** --- where a layer states a value or a theme
  reference, its value, reference, tint and shade replace the ones beneath together (`w:color`,
  `w:u`'s colour, `w:shd`'s pattern colour and fill, each its own, and every border edge), where
  0.1.0 merged them attribute by attribute. Effective properties --- the `PropertyResolver`'s, and
  the content API's reads through it --- change only where a colour carries a theme reference, and
  both towards what Word draws and towards docx4j 17.3.3 (its CR-034): a run's own
  `w:color w:val="auto"` under a theme-coloured style is `auto`, no longer the style's reference,
  and a character style's theme colour no longer keeps a paragraph style's tint or shade. Over the
  64 documents of `samples/` and `tests/fixtures/` two effective answers change and no content-API
  answer does. The parity goldens, regenerated by docx4j-core-ts at docx4j `2e381ef26` the same
  day, agree in both places.
- **A paragraph mark's character style is resolved**, as docx4j 17.3.2 resolves it (its
  `fb2a764f7`; CR-002 section 15.1 item 8): `PropertyResolver.get_effective_paragraph_mark_rpr`
  applies the mark's `w:pPr/w:rPr/w:rStyle` as a style level, then the mark's direct formatting,
  where 0.1.0 copied the `w:rStyle` and never read it. It sizes an empty paragraph and starts a
  list label's run properties, so both follow the mark's character style, as Word draws them.
- **`mce="resolve"` reads the branch a reader of text takes**
  ([CR-011](docs/change-requests/CR-011-one-text-model.md) sections 3.3 and
  [12.2](docs/change-requests/CR-011-one-text-model.md#122-resolve-and-the-save-q3-q11), its Q2
  and Q3): the first `mc:Choice` whose `Requires` namespaces are all in docx4j's published
  understood list (118 URIs, now `docx4j_py/resources/understood-namespaces.txt`), matched by
  **namespace URI** through the declarations in scope where the Choice was parsed (a `wps` Choice
  under the prefix `shape2010` is understood); else the `mc:Fallback`; else, where there is none,
  the first Choice (before, nothing). An empty `Requires` is no longer understood. `text_of`,
  `walk`, `find` and the content API read through it. `mce_preprocess` keeps what the model can
  type (`UNDERSTOOD`). Each Choice's `Requires`, `mc:Ignorable` and `mc:MustUnderstand` carry the
  bindings they were parsed with (`child.source_bindings`); the fork's parser gives them
  (`docx4j-xsdata` stage 10, in 26.2.2).
- **`get_text(view="markup")` is the text model's markup view**
  ([CR-011](docs/change-requests/CR-011-one-text-model.md) section
  [12.6](docs/change-requests/CR-011-one-text-model.md#126-the-readers-q4-q10)): on a body or a
  paragraph, and their `text_budget`s, the runs as stored with each revision as CriticMarkup and
  each comment at its reference; a range refuses it with `SpanError` (`range.no_markup_view`), as
  it refuses `original`. `current` is read as `accepted`. The other views, and every other Office
  JS reader, keep Office JS's text. Since Phase C (section 13) the markup view of a body has the
  text model's other content too: equations as LaTeX, charts, SmartArt, WordArt, bound values,
  expanded `w:altChunk`s and the table forms.
- **A numbering level belongs to one paragraph style**
  ([CR-011](docs/change-requests/CR-011-one-text-model.md) section
  [12.7](docs/change-requests/CR-011-one-text-model.md#127-req-510-and-the-parity-goldens-risk-3),
  WD REQ-510): the one its `w:lvl/w:pStyle` names, else the first paragraph style in `styles.xml`
  whose own `w:numPr` names a `w:num` on the same `w:abstractNum` at that level
  (`Emulator.level_style_id`, docx4j's `levelStyleId`). A paragraph numbered through any other
  style gets no label and is not counted, as in Word: the three documents of docx4j's
  `LevelOwnerTest` are numbered as Word numbers them, where 27 of 61 paragraphs differed. A
  paragraph naming no style is in the default paragraph style, and one with no `w:pPr` is resolved
  as one with an empty one (docx4j `c283dffdb`).
- **`mce_preprocess` selects over docx4j's published understood list**
  ([CR-012](docs/change-requests/CR-012-type-kept-mc-branches.md) Q8, section
  [9](docs/change-requests/CR-012-type-kept-mc-branches.md#9-phase-a-implementation-notes-2026-10-21)),
  as a reader of text and the `word` mode do, where it selected over the namespaces the generated
  model types (`UNDERSTOOD`, which stays the prefix table's own list). It now takes the branch Word
  365 takes: `w16sdtfl` where it took `w16cid` on Choices written newest first, and a chart's
  chartex Choice (`cx1`) where it took the Fallback picture (`waterfall.docx`). No other document of
  `samples/`, `tests/fixtures/` or docx4j-core-ts's fixtures selects differently.
- **Tracked changes inside a block- or paragraph-level `mc:AlternateContent` are listed, accepted
  and rejected** ([CR-012](docs/change-requests/CR-012-type-kept-mc-branches.md) section 4.1 item 6,
  docx4j's `TrackedChangesAlternateContentTest`): the changes of the branch Word reads are listed
  once, where the element stands, each with the other branches' change of its kind at its position
  as a twin that resolves with it; `accept_all` and `reject_all` resolve every branch. Until now
  such an element was read as holding nothing. The revisions engine's trees answer the element
  with Word's branch; a row- or cell-level one too since Phase A2 (below).
- **A view over content in a kept `mc:AlternateContent` branch is read-only**
  ([CR-012](docs/change-requests/CR-012-type-kept-mc-branches.md) section 4.1 item 5): an edit there,
  at any level, would change one branch alone, so the content API raises `AddressError`
  (`address.read_only`), as for a text box's address (CR-011 Q9). Load with
  `LoadOptions(mc_load_mode="word")` to edit Word's branch of a block-level element in place.
- **A row- or cell-level `mc:AlternateContent` is read as Word reads it, in `preserve` mode too**
  ([CR-012](docs/change-requests/CR-012-type-kept-mc-branches.md) Phase A2, section
  [10](docs/change-requests/CR-012-type-kept-mc-branches.md#10-phase-a2-implementation-notes-2026-10-21),
  the port of docx4j's CR-051 phase 2): Phase A kept such an element whole and its readers passed it
  by, so a row's or a cell's content in its branches was missing. Now:
  - the rows and cells in its branches are typed (`Tr`, `Tc`, where a branch's `w:tc` was a
    wildcard tree) and written back as `w:tr` and `w:tc`. Code that looked for an `AnyElement`
    `w:tc` in an `mc:Choice` among a row's cells now finds a `Tc`;
  - the text model and Markdown read Word's branch in the element's place, with
    `mce.branches_differ` at its address, the same in both modes. So do `Table.rows`,
    `TableRow.cells`, `Body.paragraphs`, `outline()` and the addresses (`body/1/1/0`, a row in the
    element's branch);
  - the views over that branch are read-only: every edit raises `address.read_only`, and so does a
    table's verb that would edit one of them, refused before anything changes;
  - a tracked deletion of a table, a row or a body that would mark content in a kept element is
    refused; untracked, the element goes whole;
  - the revisions engine lists Word's branch's row and cell changes once, the other branches' as
    twins that resolve with them, and removes a table left with no rows only when no branch has
    one;
  - a `w:cellDel` accepted, or a `w:cellIns` rejected, in a branch Word does not read is removed
    from its own branch with the change it twins, and that branch's neighbour widened; it was
    listed as a twin but kept its cell and its marker (section
    [10.10](docs/change-requests/CR-012-type-kept-mc-branches.md#1010-the-cell-twin-port-2026-10-22),
    the port of docx4j `60bd4b9ad`);
  - a table's property record, a `w:tcPrChange` or a `w:trPrChange`, in a branch Word does not
    read is listed and resolved with the table's one change, and a grid restored by a reject is
    collapsed along each branch's reading of a row. Such a record was not listed when only that
    branch held one, and was kept after accepting or rejecting (section
    [10.11](docs/change-requests/CR-012-type-kept-mc-branches.md#1011-the-table-records-port-2026-10-22),
    the port of docx4j `901a922a3`);
  - a table's change's text is the rows of the branch Word reads, where it held every branch's;
    and a grid restored by a reject, over a row with a cell-level element, counts every branch's
    spans from the old ones before writing any, so a cell in Word's branch no longer loses its
    span beside a cell outside the element (section
    [10.12](docs/change-requests/CR-012-type-kept-mc-branches.md#1012-the-change-text-and-grid-port-2026-10-22),
    the port of docx4j `84b202c5a`);
  - `outline()` gives a cell's blocks under the table at their full paths through any wrapper, so
    a row-level content control's rows no longer come out as `tc` entries.
- **A kept `mc:AlternateContent` branch's WordprocessingML children are typed**
  ([CR-012](docs/change-requests/CR-012-type-kept-mc-branches.md) Phase B, section
  [11](docs/change-requests/CR-012-type-kept-mc-branches.md#11-phase-b-implementation-notes-2026-10-22)):
  docx4j's 61 WordprocessingML root elements that this model does not declare globally
  (`w:drawing`, `w:pict`, `w:t`, `w:tbl`, `w:hyperlink`, `w:bookmarkStart` and the rest, derived from
  docx4j's own classes into `codegen/names/root_elements.json`) are typed in a branch as the
  container holding the element binds them, and in any other lax wildcard as their root class, as
  JAXB binds an `@XmlRootElement`. **Code that looked for an `AnyElement` `w:drawing` in
  `any_element` now finds a `Drawing`**, and a `Pict`, an `RT` or a `Tbl` where it found a
  wildcard `w:pict`, `w:t` or `w:tbl`; a DrawingML text box in a Choice is a typed `TxbxContent`,
  while below a `Pict` the VML stays a wildcard tree (Phase C). A branch's `w:moveFrom`,
  `w:moveTo`, `w:instrText` and `w:customXml` stay wildcard trees. The typed children are written
  back under their element names, with no `xsi:type`: over 2,746 parts of 422 documents every save
  is canonically what it was, and 25 parts, each holding a branch, differ in bytes, in attribute
  order or in a boolean written `0` for `false`. `LoadOptions(mce_preprocess=True)` is no longer
  the only way to a typed `Drawing` in a choice. With it:
  - the walks (`walk`, `walk_all`, `iter_nodes`, `find`, `text_of`, `child.iter_children`) give a
    branch's typed child its element name, where they gave the field's, `any_element`: `text_of`
    reads a branch's `w:t`, and a paragraph-level branch's `w:r`, as it reads them elsewhere, and a
    paragraph in a block-level branch as one line, where it read each run as a line;
  - `Body.tables` reads a table in Word's branch of a block-level element, read-only, and
    `Body.paragraphs`, `outline()`, `find` and `get_text` read its paragraphs;
  - the python-docx facade's `inline_shapes` keeps a `w:drawing` straight in a branch out, as
    python-docx's `//w:p/w:r/w:drawing/wp:inline` does;
  - the text model reads a typed `cx:chart` as it read a wildcard one (`waterfall.docx`'s, in its
    Choice).
- **VML is typed** ([CR-012](docs/change-requests/CR-012-type-kept-mc-branches.md) Phase C,
  section [12](docs/change-requests/CR-012-type-kept-mc-branches.md#12-phase-c-implementation-notes-2026-10-22)):
  docx4j's five VML schemas (`v:`, `o:`, `w10:`, Excel's `x:` and PowerPoint's `pvml:`, at the
  schema copy's commit) are in the model, as `docx4j_py.vml.main`, `.officedrawing`,
  `.wordprocessing_drawing`, `.spreadsheet_drawing` and `.presentation_drawing`, each with its
  `el`. VML is typed wherever it stands, in a branch or not: below every `w:pict` and `w:object`,
  a header's watermark, a numbering picture bullet, and `settings.xml`'s `o:shapedefaults` and
  `o:shapelayout`, which nearly every Word document has. **Code that looked for an `AnyElement`
  `v:shape`, `v:imagedata`, `o:OLEObject` or a VML text box's `w:txbxContent` now finds a
  `Shape` (`CTShape`), a `CTImageData`, an `Oleobject` (`CTOLEObject`) or a `TxbxContent`**;
  `v:imagedata`'s `r:id` is the field
  `schemas_openxmlformats_org_office_document_2006_relationships_id`, beside VML's own `id`. VML's
  booleans (`ST_TrueFalse`, `t`/`f`/`true`/`false`) are a string enumeration and are written as
  read, and an `xsd:float` or base64 value keeps the spelling it was read with (the fork's
  `ParserConfig(lexical_types=)`), so `o:spt="202"` is not saved `202.0` nor Word's wrapped
  `o:gfxdata` on one line; a value set in code takes the converter's spelling. Over 2,746 parts of
  422 documents nothing is newly skipped, no save gains a canonical difference, and 57 parts
  differ in bytes, each in attribute order alone; `pandoc-code.docx`'s `styles.xml`, whose
  lower-case `w:color` values were written in upper case, is canonically identical to its source
  now. With it:
  - the text model reads legacy WordArt, a VML picture's description and an object's ProgID from
    the typed tree, as it read them from the wildcard one;
  - `insert_ooxml` rewrites every relationships-namespace attribute of a typed node, so a VML
    picture's `r:id` is rewritten;
  - a VML text box's runs count in `styles_in_use()` and `fonts_in_use()`, as docx4j's traversal
    counts them (`DefaultParagraphFont` joins `vml/textbox.docx`'s styles);
  - no text box is made a typed island any more over the corpus; one below a wildcard node (in an
    element no class binds) still is;
  - `docx4j_py.namespaces.UNDERSTOOD` names `v`, `o`, `w10`, `xvml` and `pvml`;
  - `import docx4j_py` takes about 100 ms longer (640 to 745 ms here), for the five modules;
  - **`Pict`, `CTObject` and `CTBackground` (`w:pict`, `w:object`, `w:background`) hold their
    VML and `o:` children in one list, `any_and_any`** (docx4j's `getAnyAndAny()`), in document
    order, where they had two, `schemas_microsoft_com_vml_element` and
    `schemas_microsoft_com_office_office_element` (CR-012 section
    [12.16](docs/change-requests/CR-012-type-kept-mc-branches.md#1216-the-wobject-order-fix-implementation-notes-2026-10-22),
    `schemas/PATCHES.md` patch 6; under "Fixed", what the two lists did to a save). inkml's
    `TraceGroupType` likewise holds its five kinds of child in one list, `content` (patch 7).

### Fixed

- **Edits left cells Word repairs** (CR-016 section 2.1, a defect 0.1.0 shared): eleven edits left
  a cell ending in a table (`insert_table(..., location="End")` in a cell, `insert_xml`,
  `insert_ooxml` and `insert_markdown` of a table at a cell's end) or holding no block at all
  (`Paragraph.delete()` of a cell's only paragraph, `body.clear()`, a control's delete), which
  Word 365 opens as unreadable content; tracked, a cell's last mark was marked deleted, which Word
  never writes. Over the 422 documents of `out/cr012-b-corpus/` and their 2,435 main-part cells,
  every cell nine writes edited, untracked and tracked, now ends with a paragraph, and so does
  every cell after Accept All and Reject All of them (CR-016 section 10.4). Word 365 repairs the Word
  check's edits as written before the fix, adding a paragraph to exactly the 16 cells this release
  ends with one, and opens them as written now without a repair prompt (CR-016 section 13).
- **A value written into a control showing its placeholder stayed a placeholder** (CR-016 section
  2.4 and CR-019 section 3, a defect 0.1.0 shared): every write left `w:showingPlcHdr` on, so the
  control stayed a placeholder: `update_from_content_controls()` skipped a bound one as holding no
  value, and this release's readers, which read a placeholder as no text, would not read the text
  at all. `ContentControl.insert_text` also left the `PlaceholderText` style on its runs and wrote
  beside the prompt at `"Start"` and `"End"`, and a block control's paragraph wrote into the
  prompt's own run. Every route now writes in the prompt's place and clears the flag (CR-016 Phase
  B for `insert_text`, CR-019 for the rest; under "Changed").
- **A collapsed range's `insert_content_control` wrapped the run around its point** (CR-019 section
  10.9 item 1, a defect 0.1.0 shared): a control made at the point after `ONE` in a paragraph
  `ONE TWO` held `ONE TWO`. It is now made empty at the point, the run split there, showing its
  kind's placeholder (check 64 cases 19 to 21 and 40 to 42), and two controls made at one point
  keep their order.
- **A run-level control's `"Content"` range wrote outside it at `"Start"`** (CR-019 D4 and Q4, a
  defect 0.1.0 shared): its `"Start"` wrote into the run before the control, whether the control
  held text or showed its placeholder. Its writes now land inside at every location (under
  "Changed").
- **A `"Content"` delete left an empty run-level placeholder that Word won't leave Design Mode over**
  (CR-019 section 11.1, core-ts check 63's run 2, control 53; a defect 0.1.0 shared): the delete
  left a run-level control showing its placeholder over an empty `w:sdtContent`, over which Word 365
  refused to switch Developer > Design Mode off. It now shows Word's own five-space filler (D10 (a),
  under "Changed").
- **A write at a paragraph's end before a trailing control showing its placeholder went into the
  control** (CR-019 section 13.4 item 1, fixed by Phase D, section
  [15](docs/change-requests/CR-019-writing-into-a-placeholder.md#15-phase-d-implementation-notes-2026-10-25);
  core-ts's check 69 cases 9 to 24 and 41 to 49, and check 70's 65 to 72; a defect 0.1.0 shared):
  `insert_text(..., "End")`, the paragraph's End range at any location and
  `Body.insert_text(..., "End")` extended the prompt's own run, so 0.1.0 wrote the text grey, in
  Placeholder Text, inside a control still flagged as showing its placeholder (`X Click here.Y`),
  and this release's readers, which read a placeholder as no text, would not have read it at all.
  It now goes after the control, outside it, plain, and the control keeps its prompt (under
  "Changed").
- **A write at a paragraph's end went into a trailing control holding text** (CR-019 Phase D;
  core-ts's check 69 cases 33 to 40, check 70's 73 to 88; a defect 0.1.0 shared): the text joined
  the control's value (`X VALY`). It went into a trailing field's result too, which a field update
  replaces (check 70's cases 41 to 56), and into another author's tracked insertion, untracked,
  where it read as theirs (check 70's 33 to 40). It now goes after each, outside it (under
  "Changed").
- **A `Range.font` read split runs** (CR-016 Q12, found 2026-10-24): reading
  `paragraph.search("TWO")[0].font.bold` split the paragraph's run at the hit's edges, so the next
  save wrote three runs where the source had one. A read now splits nothing; only a write does.
- **A replacement of a hit inside a grapheme cluster split the character** (CR-016 Phase C, Q8;
  found building its Word-check file): `replace_text("cafe", "tea")` over `cafe` + U+0301 left the
  accent on the replacement's last letter (`teá`), and tracked it inserted `tea` before the
  cluster and deleted nothing, the deletion's split having snapped back to the cluster's start.
  Such a hit is no longer found (under "Changed").
- **A tracked `TableCell.value` lost the cell's old content untracked** (CR-016 Q11): it is now a
  tracked deletion, the new paragraph inserted after it, so Reject All gives the cell back
  (`Table.values` and `TableRow.values` with it). The python-docx facade's `_Cell.add_table`
  keeps python-docx 1.2.0's result exactly (Q13): the cell's paragraph untouched, the table, one
  plain `<w:p/>`.
- **On/off values as Word reads them** (CR-018 Phase A, section 1.2's findings): `w:b
  w:val=" false"` and `"false "` (bold in Word) were trimmed, read off and **saved `0`**, the one
  save over Word's probes that changed meaning; they are kept, read on and saved bare. `"off"`
  read on in every reader (CharBold with a direct `"off"` read bold), so `w:vanish w:val="off"`
  hid text Word shows (from `Paragraph.text`, `search`, the text model and Markdown), and
  `range.font.bold = True` across paragraphs left an `"off"` run unbold; it reads off now. The
  facade read `w:val=""` off; `describe()` and the change tracker read `w:trackRevisions
  w:val="off"` on; `w:temporary` and `w:multiLine` read `"FALSE"` off. A bare `<w14:checked/>`
  read unchecked though its schema default is true (Phase C). `w15:done` read through the
  extractor never matched its enumeration member, so a typed comment's `resolved` was false.
- **Colours, underlines and highlights as Word reads them** (CR-018 Phase B, section 1.2 finding
  5): a colour name Word draws (`red`, `DarkRed`) came back from `Font.color` as the name and
  from the facade as None; the facade read five or seven hex digits as `FF0000`, as python-docx's
  slicing does, where Word draws automatic; `highlight_color` returned `"YELLOW"` and `"bogus"`
  raw; an invalid direct `w:u`, `w:highlight`, `w:vertAlign`, `w:em` or `w:color` overrode the
  style's value beneath, which Word shows; `w:u w:val="true"` over an underlining style read as
  the style's underline, where Word removes it; a character style's highlight was drawn.
- **The text model's numbering, document dates and table content**
  ([CR-011](docs/change-requests/CR-011-one-text-model.md) section 14, found by the byte check
  against docx4j): a block's `TextNumbering` has its level's `levelText` and `start` (they were
  None and 1 for every list, an attribute misnamed); the core properties' dates are as the part
  writes them, `lastPrinted` among them (it was left out, and `created` had nine fractional
  digits for seven); a table given to `extract` as content is one `TABLE` block, as docx4j reads
  it (it was its cells' paragraphs). A dry run reads the styles it added, through a property
  resolver of its own.
- **A save declares every prefix an `mc:Choice` names**
  ([CR-011](docs/change-requests/CR-011-one-text-model.md) section
  [12.2](docs/change-requests/CR-011-one-text-model.md#122-resolve-and-the-save-q3-q11), its Q11,
  by docx4j CR-052's rule): a part re-marshalled after it was read left a prefix only a Choice's
  `Requires` named undeclared (docx4j's probe's `zz9` and `shape2010`, Word's own `cx1` on a
  chartex chart), which Word 365 repairs. Now each is declared where Word 365 puts it: a prefix
  bound as docx4j's table binds it on the root, any other on the `mc:Choice` that names it, ahead
  of `Requires`, with the binding the source gave it, which travels with the Choice when it is
  moved or copied; a Choice's own `mc:Ignorable` and `mc:MustUnderstand` likewise. `to_xml`
  follows the same rule. The root's `mc:Ignorable` prefixes take the source's binding before the
  table's.
- **`get_text(view="markup")` raises instead of returning neither view**
  ([CR-011](docs/change-requests/CR-011-one-text-model.md) section
  [11.5](docs/change-requests/CR-011-one-text-model.md#115-q10), its Q10). 0.1.0 took the value
  and answered with the text outside every tracked change on a body or a paragraph (5,093
  characters on docx4j's probe, against 5,166 accepted and 5,148 original), and with the accepted
  text on a range. `Body.get_text`, `Paragraph.get_text`, both `text_budget`s and `Range.get_text`
  now raise `ContentError` with the code `text.no_markup_view`, whose hint names the views they
  take and `to_markdown(view="markup")` for the changes as CriticMarkup. CR-011 Phase B gives
  `get_text` the text model's markup view (under "Changed"). Any other view name raises
  `text.view_invalid`, for the same reason.
- **A comment's range is read right when its markers are inside a `w:ins` or a hyperlink**
  ([CR-010](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md) section 12.8).
  A marker's offset was counted from the start of the holder it sat in, not the paragraph's. So a
  range starting in an insertion or a link that does not open the paragraph read from the
  paragraph's start. Word writes the range start there for a comment on inserted text.
- **The tracked-change listing no longer reports a document clean when it is not**
  ([CR-010](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md); CR-003
  section 22.3): after `accept_all()` 0.1.0 listed no change while revisions Word still shows
  remained in text boxes, on moved and formatted paragraph marks, in table, row, cell, grid and
  section records, at content-control markers and in equations. Each is now listed and resolved,
  and `OutlineStats.tracked_changes` counts the same listing.
- **Rejecting an inserted field takes the whole field** (docx4j CR-043's C01, C16), where 0.1.0
  left a lone `w:fldChar` separator and its result with no begin and no end.
- **Equations' tracked changes are listed and resolved**, in all three of Word's forms: inside
  `m:r`, an equation structure's `m:ctrlPr` (rejected, the structure goes whole) and `w:ins` /
  `w:del` holding math. The equations fixture lists the 12 changes Word counts, where 0.1.0
  listed none.
- **Moves Word wrote with range markers are resolved** (C15, check 18): the halves are paired by
  `w:name` on their range starts, the four range markers and the moved paragraph marks go, and
  edited and broken moves resolve as Word's check 20 saves do.
- **Rejecting a list change restores the list as Word does** (check 25): a restored `w:ind` equal
  to the list level's own is dropped, and a `w:numPr` with no `w:ilvl` gets `w:ilvl` 0.
- **A note goes with its reference** (C12; the editor's review file), **a bookmark touching
  removed content goes whole** (C11, C11b), **a comment range emptied by a change goes**, and a
  comment whose anchor goes takes its `commentsExtended`, `commentsIds` and `commentsExtensible`
  entries and its replies with it; an image, a dropped section's headers and footers or a
  hyperlink's relationship goes when nothing references it any more.
- **Rejecting a paragraph appended after a heading gives the heading back**
  ([CR-010](docs/change-requests/CR-010-tracked-changes-as-word-resolves-them.md) section 12;
  docx4j-core-ts's check 29). With tracking on, a paragraph appended at the end of a body or a cell
  takes the old final mark (CR-003 section 16.10), as Word's Enter at the end of a paragraph does;
  when its properties differ from the paragraph before it --- a Normal paragraph after a Heading 1
  --- it now records that paragraph's in a `w:pPrChange`, the markup Word writes, and a style set
  on it afterwards (`insert_paragraph(style=...)`, the facade's `add_heading`) is recorded against
  them. 0.1.0 wrote none, so Reject All, in Word as here, left the heading a Normal paragraph.
- **Headers, footers, notes and comments are resolved too**, by
  `docx4j_py.model.revisions.accept_all(pkg)` / `reject_all(pkg)`, as Word's Accept All covers
  them; `Body.accept_all()` resolves its own story, with Word's side effects in other parts.
- **`Range.insert_content_control` keeps what lies between the runs it wraps**
  ([CR-003](docs/change-requests/CR-003-content-api.md) section 21.9): the control takes the whole
  slice from the span's first run to its last, so a bookmark or a comment's range markers between
  them go inside in their place, where 0.1.0 moved the runs alone and left the rest after the
  control; and a tracked deletion or move between the runs is refused (`range.crosses_holder`)
  before anything changes, as `Range.hyperlink` refuses it. docx4j-core-ts found and fixed the same
  slice in its `insertContentControl`.
- **The chartex binding reads a histogram's bins**
  ([CR-001](docs/change-requests/CR-001-object-model.md) section 14.12). Excel writes them as
  `<cx:binSize val="10"/>` and `<cx:binCount val="6"/>`. `docx4j_py.oart.chartex_2014` typed them
  as element text, as [MS-ODRAWXML] does, so it read `""` and could not write the object back.
  - `CTBinning.bin_size_or_bin_count` is now a `CTBinSize` or a `CTBinCount`, each with a `val`.
  - The schema file is docx4j CR-040's (`28bdf831c`), copied verbatim.
  - Loading and saving a package was never affected: the engine keeps a chartex part as an XML tree.
- **The chartex binding reads `cx:externalData`'s `cx:autoUpdate`**
  ([CR-001](docs/change-requests/CR-001-object-model.md) section 14.12). Word and PowerPoint write
  it in the chartex namespace, `cx:autoUpdate="0"`, where [MS-ODRAWXML] declares it unqualified.
  So `CTExternalData.auto_update` read `None`, the skipped-content report named the attribute,
  and writing the object back left it out. It now reads `False` and is written back qualified.
  - The schema file is docx4j CR-040 phase 2's (`14fcb2f4e`), copied verbatim.
  - Loading and saving a package was never affected.
- **A block-, row- or cell-level `mc:AlternateContent` is no longer lost**
  ([CR-012](docs/change-requests/CR-012-type-kept-mc-branches.md) section 1.1 item 1): the parser
  skipped it (`part.skipped`, and `strict=True` raised), and a part read and saved lost it whole,
  every branch. It is kept whole by default, or resolved as Word reads it in `word` mode.
- **A loop of `insert_paragraph` is no longer quadratic in the body's length**
  ([CR-012](docs/change-requests/CR-012-type-kept-mc-branches.md) section 9.10): the view each insert
  returns was found by scanning the body's content for the new paragraph; `Body.view_for` now takes
  the list the caller knows, as `insert_*`, `body[i]` and iterating the body do.
- **`ContentControl.form` of a block-level control whose content begins with a kept
  `mc:AlternateContent`** ([CR-012](docs/change-requests/CR-012-type-kept-mc-branches.md) section
  10.3) read `"run"`; it reads Word's branch and gives `"block"`.
- **A tracked `Body.clear()` over a kept block-level `mc:AlternateContent`**
  ([CR-012](docs/change-requests/CR-012-type-kept-mc-branches.md) section 10.6) raised
  `address.read_only` part-way, the paragraphs before the element already marked deleted; it is
  refused before anything changes.
- **A content control straight in an `mc:Choice` or `mc:Fallback` keeps its content**
  ([CR-012](docs/change-requests/CR-012-type-kept-mc-branches.md) section 1.1 item 2): every
  `w:sdt` there was typed as a block-level control, so a run-level one's runs were skipped and lost
  on save, and `wml(...)` refused it. It is now bound as its container binds it (`SdtBlock`,
  `SdtRun`, `CTSdtRow`, `CTSdtCell`) and written back as `w:sdt`, through the fork's stage 11
  (`docx4j-xsdata` 26.2.2).
- **A comment's markers and a `Range.font` write within one paragraph stay inside the range**
  (CR-013 section 14.6): beside a run holding a tab or a break they took the whole run (a comment on
  `b\tc` in a run `a\tb\tc` covered all of it; bold on `b` made the whole run bold). The run is split
  around the range now, as core-ts's `splitRunsAround` splits it.
- **A tracked document's `Range.get_xml()` no longer gives the range's paragraph's other words as
  deleted** (CR-013 section 14.6): the copy was trimmed through a tracked splice. It is trimmed
  untracked now.
- **Text typed inside another author's tracked insertion splits it** (CR-013 section 14.2), the new
  `w:ins` between the halves, where it went after the whole insertion and the range returned read the
  wrong characters; and a tracked insertion between a tab and the text after it in one run stands
  there, where it went after the run.
- **An embedded object opens again after a save**
  ([CR-012](docs/change-requests/CR-012-type-kept-mc-branches.md) section
  [12.16](docs/change-requests/CR-012-type-kept-mc-branches.md#1216-the-wobject-order-fix-implementation-notes-2026-10-22)).
  Since 0.1.0, saving a document whose main part had been unmarshalled (any edit of the body)
  wrote each `w:object`'s `o:OLEObject` before its `v:shape`, and Word showed the object's icon but
  would not open the embedded object on a double-click. `CT_PictureBase`, the content model of
  `w:pict`, `w:object` and `w:background`, was a repeating sequence of a VML wildcard and an `o:`
  wildcard, bound as two lists that were written interleaved, one item of each in turn; a marked
  schema patch makes it one wildcard over both namespaces, which accepts the same documents and
  keeps the children in document order, as docx4j's JAXB binding does (`schemas/PATCHES.md`
  patch 6). A `w:pict` mixing VML and `o:` children was reordered the same way and is kept as
  read too. Over 2,746 parts of 422 documents, the 17 main parts whose `w:object`s were reordered
  are canonically identical to their sources now.

### Dependencies

- `docx4j-xsdata[lxml] >=26.2.3,<26.3`: the fork's release 3,
  [docx4j-xsdata 26.2.3](https://pypi.org/project/docx4j-xsdata/26.2.3/), published 2026-10-24
  (its `docs/fork/CHANGES.md` stage 13, items 29 to 31): `ParserConfig(exact_types=)`,
  `SkippedReport.kept` and `XmlVar.schema_default_value`, which CR-018 Phases A and C need.
- Before it, `docx4j-xsdata[lxml] >=26.2.2,<26.3` (was `>=26.2.1`): the fork's release 2,
  [docx4j-xsdata 26.2.2](https://pypi.org/project/docx4j-xsdata/26.2.2/), published 2026-10-22
  (its `docs/fork/CHANGES.md` stages 9 to 12, items 22 to 28). This release needs all four: stage 9's
  unknown attribute on a simple-typed element in the skipped report, stage 10's namespaces in
  scope for the text model (CR-011), stage 11's branch typing hooks (CR-012 Phases A to B) and
  stage 12's `lexical_types` (CR-012 Phase C). The `dev` extra's floor moves with it.

## [0.1.0] --- 2026-09-20

The first release: WordprocessingML only. `.pptx` and `.xlsx` load and save through the generic
OPC path with every part byte for byte, but nothing in them is typed; PresentationML and
SpreadsheetML are CR-001 Phase D and CR-002 Phase C, for `0.2` and `0.3`.

### Added

- **The object model** ([CR-001](docs/change-requests/CR-001-object-model.md), Phases A to C,
  sections [12](docs/change-requests/CR-001-object-model.md#12-phase-a-implementation-notes-2026-09-12),
  [13](docs/change-requests/CR-001-object-model.md#13-phase-b-implementation-notes-2026-09-12) and
  [14](docs/change-requests/CR-001-object-model.md#14-phase-c-implementation-notes-2026-09-12)):
  the whole of WordprocessingML and what it embeds (DrawingML, OMML, VML, `w14` to `w16`, the
  relationships and `docProps` schemas) as slotted dataclasses generated from docx4j's own schema
  tree by the xsdata fork, one package per namespace under docx4j's class names; every object a
  `Child` with a parent pointer and `deep_copy`; the `el` object factory (2,061 element names over
  63 namespaces), the `p` / `r` / `t` / `tbl` sugar, `wml(...)` fragments and `to_xml`, `walk`,
  `find`, `text_of` and the rest of the traversal; lenient parsing with a per-part skipped-content
  report; `warm_up()`; docx4j's prefix table. Refreshed to docx4j `c363a969f` on 2026-09-20
  ([14.10](docs/change-requests/CR-001-object-model.md#1410-schema-refresh-2026-09-20) and
  [14.11](docs/change-requests/CR-001-object-model.md#1411-follow-up-refresh-to-docx4j-c363a969f-2026-09-20)).
- **The Open Packaging engine** ([CR-002](docs/change-requests/CR-002-engine.md), Phases A and B,
  sections [12](docs/change-requests/CR-002-engine.md#12-phase-a-implementation-notes-2026-09-12)
  and [15](docs/change-requests/CR-002-engine.md#15-phase-b-implementation-notes-2026-09-19)):
  `PartStore` and `PartSink` (zip, directory, memory, flat OPC), `PartName`, content types,
  relationships, typed parts with lazy `contents`, `load` and `save` with every untouched part
  written back byte for byte and every re-marshalled one canonically identical to its source,
  lossless `mc:AlternateContent` with a resolving traversal, `mc:Ignorable` on write,
  `create_package` (Word 2013+ compatibility mode, a theme part); and docx4j's resolution
  utilities --- `PropertyResolver` and `StyleUtil` over a property catalogue, the numbering
  emulator, and `org.docx4j.fonts`' decision half --- with zero differences on all 45 of docx4j's
  parity goldens. Departures from docx4j are section 12.3.
- **The content API** ([CR-003](docs/change-requests/CR-003-content-api.md), every phase,
  sections [10](docs/change-requests/CR-003-content-api.md#10-phase-a-implementation-notes-2026-09-16)
  to [20](docs/change-requests/CR-003-content-api.md#20-phase-j-implementation-notes-2026-09-18)):
  `Body`, `Paragraph`, `Range`, `Font`, `Table`, `TableRow`, `TableCell`, `InlinePicture`,
  `ContentControl`, `Comment`, `TrackedChange`, `List` and `ListItem` in Office JS's vocabulary;
  the agent surface --- paraId-first addresses, `outline()`, `find()`, `describe()`, a
  `ChangeReport` on every mutating call, `dry_run`, `DocumentSession`, errors with a `code` and a
  `hint`; markdown out and in with addresses; tracked changes and comments as the audit trail, with
  `accept_all()` and `reject_all()`; custom XML parts, XML mapping and the typed content-control
  kinds with `describe()` / `fill()` for templates; `insert_ooxml` from a flat OPC package;
  `to_api_script`, the reveal codes; and the **python-docx facade** `docx4j_py.docx` (305 of
  python-docx 1.2.0's 312 members, a parity test with python-docx as the judge).
- **Packaging** ([CR-007](docs/change-requests/CR-007-pypi-release.md), Phase B, section 10):
  the distribution `docx4j` with `py.typed`, `NOTICE`, this changelog, `RELEASING.md`, a short PyPI
  readme whose every example the suite executes (`tests/test_readme.py`), CI on Python 3.12 to
  3.14, and `scripts/release_check.sh`, which builds the wheel and gates it in a clean environment.

### Dependencies

- `docx4j-xsdata[lxml] >=26.2.1,<26.3` --- the xsdata fork the generated modules import, published
  as [docx4j-xsdata 26.2.1](https://pypi.org/project/docx4j-xsdata/26.2.1/) by CR-007 Phase A
  (section 9). The upper bound is where the fork's upstream base moves and the bindings are
  regenerated.
- `markdown-it-py >=3.0`, imported on the first `insert_markdown`.
- Python 3.12 or later.

### Notes

- **One generated field name is not what an earlier checkout had**: the `w:rPr` of `m:ctrlPr`
  (`math.CTCtrlPr`) was `schemas_openxmlformats_org_wordprocessingml_2006_main_r_pr` and is
  `r_pr_1`, with the `a:rPr` docx4j CR-025 admitted as `r_pr_2` (CR-001 section 14.11). Nothing
  released carried the old name, so this is a note, not a breaking change.
- `from docx4j_py.wml import sdt` is the content-control builder until something imports the
  module `docx4j_py.wml.sdt`, after which it is the module (CR-003 section 11.5); write
  `from docx4j_py.wml.sdt import sdt`, which is unambiguous.

### What `0.x` promises

| Surface | Stability in `0.x` |
|---|---|
| `docx4j_py.load`, `create_package`, `WordprocessingMLPackage`, the parts, `PartStore` / `PartSink` | Stable: docx4j's names and behaviour; departures are recorded in CR-002 section 12.3 |
| The content API (`Body`, `Paragraph`, `Range`, `Table`, ..., the agent surface, markdown) | Stable in shape: Office JS's vocabulary is borrowed, not invented; a member may be added in a minor, none renamed |
| `docx4j_py.docx`, the python-docx facade | Stable: its promise is `tests/python_docx_subset.json`, 305 of 312 members |
| The generated model (`docx4j_py.wml` and the rest, `el`) | Regenerates with the schema; class and field names are docx4j's and do not move, but a schema refresh adds fields and classes in a minor |
| `docx4j_py.model` (resolver, `StyleUtil`, fonts, numbering) | Stable: docx4j's, zero differences on the goldens |
| Anything under `codegen/`, `scripts/`, `baseline/` | Not shipped in the wheel; in the source distribution for the suite |

[Unreleased]: https://github.com/plutext/docx4j-python/compare/v0.3.0...HEAD
[0.3.0]: https://github.com/plutext/docx4j-python/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/plutext/docx4j-python/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/plutext/docx4j-python/releases/tag/v0.1.0
