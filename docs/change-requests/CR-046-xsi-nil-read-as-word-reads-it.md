# CR-046: `xsi:nil` read as Word reads it, ignored on every element (WD REQ-324; docx4j CR-089 phase 9, `5636c75d7`)

**Status:** Proposed 2026-12-13, on the user's "yes" to writing it, after docx4j CR-089 phase 9's hand-off (relayed by
the portfolio, 2026-11-30). Q1 to Q4 (section 7) were the user's. **Decided 2026-12-22** (the user: "CR-046, CR-047: as
recommended"; section 7): the fix in this package's parser, gated per parse (Q1 (a)); every parse, a fragment's too
(Q2 (a)); no warning (Q3 (a)); Phase B's Word check (Q4 (a)).
**Phase A done 2026-12-23** (`9d35ba8`, `784cc1b` and the records' commit; section 10), on the user's "build: - CR-046,
xsi:nil read as Word reads it": the hiding `start` in `runtime.UncheckedXmlParser`, behind the byte gate; `canon`;
the three rounds' 15 inputs and Word's saves as fixtures. Each input now reads as Word's save does, with nothing
skipped, under `strict=True` too, and an edited save writes no `xsi:nil`. **Phase B done 2026-12-23, Word-checked**
(round `cr046-b`, section 11), on the user's "push and do the Word checks": all 32 jobs silent, Word's saves holding no
`xsi:nil`, and each PDF's text Word's own round's, marker for marker. **Complete.**

**Depends on:** nothing to build. docx4j `5636c75d7` (17.3.8, CR-089 phase 9) is the reference: `org.docx4j.jaxb.XsiNil`
hides every `xsi:nil` attribute as a part is read. The oracle is Word, in three rounds: `cr089-p9`, `xsinil-w1` and
`cr089-nil1` (Word 16.0.20326.20318, every job silent). The text-extraction WD states the rule as REQ-324, section 3.4
(0.107, portfolio `12264ea`). REQ-324's one open point, a warning, is Jason's in the WD (D8).

## 0. Summary

Word ignores `xsi:nil`, whatever its value, on every element tried. The element and everything it holds are read, drawn
and saved as though the attribute weren't there, and Word's save writes no `xsi:nil`. Apache POI writes
`<w:t xsi:nil="true"/>` for an empty text, so the attribute is found in real documents.

This package honours `xsi:nil="true"` as XML Schema says, and since no element in the schema copy is nillable, it does
so by skipping the element whole. A nil `w:p`, `w:r`, `w:sdt`, `w:tbl`, `w:tr`, `w:tc`, `w:t`, style or comment, and
everything inside it, is missing from the model, the content API and the text, which gives no warning. Strict loading
refuses the part, and an edited save raises `SaveLossError`. A nil root (`w:hdr`) makes the part unreadable. The values
`"1"` and `"false"` already read as Word reads them, by accident: the fork tests for the literal `"true"`.

The change hides the attribute from the parse in this package's one parser class, `runtime.UncheckedXmlParser`, so every
typed parse reads each element as Word does. It's gated on the part's bytes holding the XML Schema instance namespace,
so a part from Word costs nothing. A part written anew writes no `xsi:nil`, as Word's save doesn't; an untouched part is
still copied byte for byte. Phase B is a Word check of the saves.

## 1. What Word does (measured)

Three rounds, each file twice, the runs agreeing, every file opened silently (docx4j CR-089 section 8, U19 and U20; WD
REQ-324's NOTE):

| Round | Shape | Word |
|---|---|---|
| `cr089-p9` (r00, r01) | an empty `<w:t xsi:nil="true"/>` (POI's), mid-paragraph and at a paragraph's end | read as `<w:t/>`: an empty text; the save and PDF are the control's |
| `xsinil-w1` (xn0 control, xn2, xn3, xn4) | a `w:t` holding text, `xsi:nil` `"true"`, `"1"` and `"false"` | the text drawn and saved in each |
| `cr089-nil1` (n00 control, n01 to n09) | `xsi:nil="true"` on one element still holding its content, a marker in it: `w:p`, `w:r`, a block `w:sdt`, `w:tbl`, `w:tr`, `w:tc`, a paragraph style's `w:style`, a `w:comment`, the `w:hdr` root | every PDF's text the control's, word for word (52 words, each at the control's place and size; the style's paragraph at its 20 pt); every marker in the PDF and the save |

Word's save writes no `xsi:nil` anywhere. **Not measured:** the value `"0"`, a value that's no boolean, `" true "` with
spaces, and elements outside these nine (the main part's `w:document` root, DrawingML, the docProps parts). REQ-324
covers them on Jason's ruling ("xsi:nil on every element", 2026-11-30), not on measurement.

The rounds' inputs and Word's saves and PDFs are on the bridge share, `portfolio/cr089-nil1-*`, `portfolio/xsinil-w1-*`
and `portfolio/cr089-p9-r01-nil-*`, each with its `result.json`.

## 2. What docx4j does (`5636c75d7`)

- **Before 17.3.8**, docx4j honoured `xsi:nil` where its model is a `JAXBElement` (`w:t`, `w:tbl`, `w:tc`, a comment, a
  style), so that element's content was lost at load, and a nil `w:tbl` or style lost the whole PDF (n04, n07). On
  `w:p`, `w:r`, `w:sdt`, `w:tr` and the `w:hdr` root it was already ignored. Its save wrote a nil `w:t` empty, so a
  load and save deleted the text.
- **Since 17.3.8**, `org.docx4j.jaxb.XsiNil` hides every `xsi:nil` attribute, whatever its value and prefix (matched by
  namespace and local name):
  - `XsiNil.hide`: a `StreamReaderDelegate` in `JaxbXmlPart.inputStreamToXSR`, under `McBranchSdt.wrap`, serving the
    direct unmarshal and the mc preprocessor's;
  - `XsiNil.strip`: the binder route's DOM (`JaxbXmlPartXPathAware`), and a caller's DOM given to
    `JaxbXmlPart.unmarshal(Element)`, put back afterwards (`restore`).
- **Scope:** every `JaxbXmlPart`, so the docProps and DrawingML parts too. `XmlUtils.unmarshalString` (a fragment) isn't
  filtered.
- **Tests:** `docx4j-core-tests` `org.docx4j.jaxb.XsiNilTest`: the ten `cr089-nil1` shapes (`NILS`: none, `p`, `r`,
  `sdt`, `tbl`, `tr`, `tc`, `style`, `comment`, `hdr`, `t`) on the StAX, binder and mc preprocessor routes, each read
  with its markers and saved with no `xsi:nil`. POI's empty nil `w:t` reads as an empty text, not null.
  `PdfNotLostTest.arXsiNilAsWordReadsIt` loads it complete under strict.
- **No warning.** The filter logs nothing.

## 3. What this package does today (measured 2026-12-13, main `261a646`)

The rounds' 15 inputs (copied from the bridge share), loaded, read, extracted and saved:

| Input | `part.skipped` | text model | `strict=True`, contents read | edited save |
|---|---|---|---|---|
| n00, xn0 (controls) | empty | whole | loads | writes |
| n01 to n06 (`w:p`, `w:r`, `w:sdt`, `w:tbl`, `w:tr`, `w:tc`) | the element, in `/word/document.xml` | the element's text missing, no warning | refused | `SaveLossError`, "1 item (w:p)" and so on |
| n07 (`w:style`) | the style, in `/word/styles.xml` | the paragraph read without its style ("Style definition not found: NilStyle") | refused | `SaveLossError` once the styles part changes |
| n08 (`w:comment`) | the comment, in `/word/comments.xml` | the comment's text missing under `comments=True`, no warning | refused | `SaveLossError` once the comments part changes |
| n09 (`w:hdr` root) | none: the part is unreadable, "Failed to create target class `Hdr`" | `content.not_read` for `/word/header1.xml` | refused | can't edit the header; the rest saves |
| xn2, r01 (`w:t`, `"true"`) | each `w:t` | its text missing, no warning | refused | `SaveLossError`, "2 items (w:t)" |
| xn3, xn4 (`w:t`, `"1"`, `"false"`) | empty | whole | loads | writes, with no `xsi:nil` |

A save that writes a nil part from its source bytes keeps everything, as the gate's Q8 does: a part read and not changed
is copied. With `pkg.check_loss_on_save = False`, an edited save writes the part without the element.

**The cause** is the fork's parser, following XML Schema, over a schema copy in which nothing is nillable (`grep
nillable schemas/` finds nothing, nor does `docx4j_py/`):
- `ParserUtils.xsi_nil` (`~/git/docx4j-xsdata/docx4j_xsdata/formats/dataclass/parsers/utils.py:97-107`) returns
  `value == "true"`, so `"1"` is False, `"false"` False, and only the literal `"true"` is True;
- `ElementNode.build_element_node` (`parsers/nodes/element.py:768-771`) returns no node where `nillable != xsi_nil`, so
  a `"true"` element no field is nillable for matches nothing and is skipped (a `SkipNode`, reported). The fast path
  (`element.py:499-501`) already sends any element carrying `xsi:nil` down that route;
- at the root (`parsers/bases.py:140-152`), the node is built with `xsi_nil=True` and `ElementNode.bind`
  (`element.py:111`) makes no object, so the parse raises `ParserError`, and the part is kept as `part.unreadable`
  (CR-031).

`bind_attrs` (`element.py:181-213`) drops any attribute in the XML Schema instance namespace without reporting it, which
is why `"1"` and `"false"` write no `xsi:nil` on save.

## 4. Design

- **D1, where: this package's parser, not the fork.** `runtime.UncheckedXmlParser` (`docx4j_py/runtime.py:201`), the one
  parser class every typed parse goes through (`runtime.parser()`; `tests/test_parser_configs.py` holds every config to
  `parser_config()`'s), overrides `start` and passes the fork an attribute map without
  `{http://www.w3.org/2001/XMLSchema-instance}nil` (`QNames.XSI_NIL`). The lxml handler takes `parser.start` once per
  parse (`handlers/lxml.py:70`), so the override is the one hook every element, root included, passes. Q1 asks the user.
  - **Why here:** the fork's behaviour is XML Schema's. Ignoring `xsi:nil` is Word's reading, and this package is where
    Word's readings live (CR-030's breaks, CR-037's read-through, CR-043's measures). It ships with no fork stage,
    release or pin bump, and CI's fork from PyPI needs nothing.
  - **The fork route** would be a `ParserConfig` option making `ParserUtils.xsi_nil` give None, which costs nothing per
    element, but it needs a stage 17, a release (with stage 16's `remove_pis`, unreleased) and `pyproject.toml`'s pin
    raised. It's the alternative if the gate below ever measures badly.
  - **The gate.** Measured on `samples/Symbols.docx`'s main part (790,857 bytes, best of five, a prototype in the
    scratchpad): 201.9 and 206.4 ms without the override, 212.7 and 211.3 ms with it on every element, 3 to 5%. So
    `parse` installs the hiding `start` for one parse only, as an instance attribute (the parser has a `__dict__`, and
    one is never shared), where the source's bytes hold the namespace URI
    `http://www.w3.org/2001/XMLSchema-instance`: a `re.search` over the `BytesIO`'s buffer, 0.23 ms on the same part. An
    `xsi:nil` needs that namespace declared in its part, and a DOCTYPE (an entity) is refused (CR-031 section 14), so
    the search misses one only where a declaration spells the URI with character references
    (`XMLSchema&#45;instance`). So the gate also opens where the bytes hold `&#` at all (one more search). A part that
    slipped past it would be read as today: the element skipped and listed in `part.skipped`, never silently. A part not in UTF-8 (a UTF-16 byte order mark), or a source that isn't a `BytesIO`, gets
    the hiding `start` unconditionally. In `samples/`, only `docProps/core.xml` declares the namespace (12 of 13
    documents, for `xsi:type`), so a Word main part pays the search alone.
- **D2, every value.** The attribute is hidden whatever it holds (`"true"`, `"1"`, `"false"`, `"0"`, spaces, anything
  else), as REQ-324 says and docx4j does. Its prefix doesn't matter: it's matched by expanded name.
- **D3, every typed parse.** The hook is the parser's, so every part the typed model reads is covered: WordprocessingML,
  DrawingML, VML, docProps, an `mc:AlternateContent` branch's typed children (CR-012), the repair passes' reparses
  (CR-030, CR-037, CR-039, CR-043), and a wildcard (`AnyElement`) tree. That's docx4j's scope, every `JaxbXmlPart`.
  A fragment (`wml(...)`, `insert_ooxml`, a Reject's recorded properties) goes through the same parser, which docx4j's
  `XmlUtils.unmarshalString` doesn't; Q2 asks whether fragments should keep that.
- **D4, lxml-held parts are untouched.** `DefaultXmlPart`, `VMLPart`, the custom XML data and properties parts, and a
  part a reader parses itself with lxml (`XmlPart.read_xml()`) aren't typed parses. Their `xsi:nil` stays in the tree,
  where nothing reads it as nil. A custom XML data part's `xsi:nil` is the bound data's own, and a binding's reading of
  it is out of scope (unmeasured in Word).
- **D5, no nillable fields.** The schema copy declares no `nillable="true"`, so hiding the attribute changes no binding
  the model meant. If a refresh ever brings one, the hidden attribute means the element binds as a value, as Word reads
  it; a test pins that nothing in `docx4j_py/` is nillable, so a refresh that adds one is seen.
- **D6, the save.**
  - **An untouched part** is copied byte for byte, `xsi:nil` included (the engine rule). Word reads it the same.
  - **A part read and not changed** is written anew, nothing having been skipped, and writes no `xsi:nil`.
  - **An edited part**, the same.
  - That holds under `normalise=False` too: it's the read, not the normal form, as CR-030's repaired shape is. The
    model never held the attribute, as it never held `"1"` or `"false"` before.
  - **The gate** has nothing lost to report, since nothing is skipped. `last_save` records nothing, as for any other
    `xsi:` attribute the parse drops today (section 3, `bind_attrs`).
- **D7, `canon.compare`.** A part written anew loses its `xsi:nil`, which `scripts/canon.py` would count as
  `attribute-dropped`. `compare` removes every `xsi:nil` from the source before diffing, counting each as `read-as-word`
  ("an xsi:nil, ignored as Word reads it"), whatever the flags, so every other category must still be zero.
  `scripts/roundtrip.py` needs no change: `samples/` holds none.
- **D8, no warning.** The text result and the package carry no warning, and nothing is logged. That's REQ-324's open
  point (0.107, owner Jason): the WD recommends none, since a file read as Word reads it has lost nothing, as for
  REQ-308 and REQ-322's join, and docx4j's filter logs nothing. If Jason rules for a warning, it's added where the
  hiding `start` sees the attribute, which is one place. Q3.
- **D9, the readers after.** The content API, `Outline`, `describe()`, the text model (REQ-324) and the resolver see the
  element and its content: n07's paragraph has its style, n08's comment its text, n09's header its paragraph. POI's
  empty nil `w:t` is an `RT` with value `""`, written `<w:t/>`, as Word reads it (U19) and docx4j's test asserts. In
  the prototype, all 15 inputs parse with `part.skipped` empty, every marker in the model and none of the attribute
  in the output.

## 5. Tests and fixtures

- **Fixtures:** `tests/fixtures/xsi-nil/`, unedited, with `SHA1SUMS` and a `README.md` naming the rounds:
  - `cr089-nil1`'s n00 to n09, with Word's a-run saves;
  - `xsinil-w1`'s xn0 and xn2 to xn4, with Word's a-run saves;
  - `cr089-p9`'s r01, with Word's a-run save.

  Each Word save is checked against its `result.json`'s SHA-256. They're probes built for the rounds, not corpus
  documents.
- **Each input:**
  - it loads with `part.skipped` empty and no part unreadable, and `strict=True` reads every part;
  - every marker Word's PDF and save hold is in the text model, under `comments=True` and headers included where the
    marker is there;
  - an edited default save, and one under `normalise=False`, raises nothing and writes no `xsi:nil`;
  - an untouched save is byte for byte;
  - `canon.compare` of the source and a save, whatever the flags, is identical with only `read-as-word` counted;
  - each element's text, in document order, equals Word's save's.
- **The values:** `"true"`, `"1"`, `"false"`, `"0"`, `" true "` and `"maybe"`, each on a `w:t` holding text (built in the
  test, unmeasured beyond the first three, D2): each reads whole.
- **Scope:** a nil element in a fragment (`wml(...)`, `insert_ooxml`), as Q2 decides; in a typed `mc:Choice`; in
  `docProps/core.xml`; on the main part's `w:document` root (built, unmeasured, D3). And a `DefaultXmlPart`'s
  attribute kept (D4).
- **The gate:** a part with no `xsi` namespace isn't filtered, and a UTF-16 part is.
- **D5's pin:** nothing in `docx4j_py/` is nillable.
- **The gates:**
  - the fast and slow suites (one at a time);
  - `scripts/roundtrip.py`, unchanged;
  - `tests/test_performance.py`;
  - `scripts/bench_marshal.py` on `Symbols.docx`, the parse within noise of today's.

## 6. Phases

- **A** (½ day): D1 to D9 and section 5; `tests/README.md`'s map; CHANGELOG ("`xsi:nil` is ignored as Word ignores it:
  a nil element was skipped").
- **B, the Word check:** round `cr046-b`, staged with the user's go, with the control set (`cr043-c-control`'s two jobs,
  renamed, as `cr044-b` did). It's this package's saves of the 15 inputs, each twice:
  - an edited save of each (a paragraph appended to the body, the part's contents read);
  - for n07, n08 and n09, the styles, comments or header part's contents read too.

  Each should open silently. Its PDF's text should be Word's own round's, marker for marker, and its save Word's, with no
  `xsi:nil`.

## 7. Questions (decided 2026-12-22, as recommended)

The user, 2026-12-22: "CR-046, CR-047: as recommended". Each question below is decided as its recommendation.

- **Q1. Where the fix goes.** (a) This package's parser (`UncheckedXmlParser.start`, gated per parse, D1); (b) a fork
  `ParserConfig` option (stage 17, a docx4j-xsdata release and a pin bump). **Recommended: (a).** It's Word's reading,
  not XML Schema's, so it belongs with this package's other readings. It ships without a release, and the gate makes it
  free on Word's own parts. (b) stays the fallback if the gate measures badly.
- **Q2. Fragments.** (a) Hide the attribute in every parse, a fragment's too (`wml(...)`, `insert_ooxml`, recorded
  properties); (b) part reads only, as docx4j (whose `XmlUtils.unmarshalString` doesn't filter). **Recommended: (a).**
  It's one rule for one parser, and Word's reader is one reader. Under (b), a caller's fragment with `xsi:nil="true"`
  stays refused by `wml(...)` (strict) and loses the element in `insert_ooxml`. It's recorded as a departure from
  docx4j either way, and Word's `insertOoxml` with `xsi:nil` is unmeasured.
- **Q3. A warning.** (a) None, and nothing logged (D8); (b) a warning or a count naming the part. **Recommended: (a)**,
  as the WD recommends and docx4j does, following Jason's ruling on REQ-324's open point if it comes.
- **Q4. The Word check.** (a) Phase B, round `cr046-b`; (b) none, the saves writing only elements Word already reads.
  **Recommended: (a).** Re-marshalled parts change, and CLAUDE.md asks for a Word check when saved output changes.

## 8. Risks

- **Performance.** An `xsi`-declaring part (POI's, a docProps part) pays 3 to 5% of its parse, and a Word part pays the
  0.23 ms search. `bench_marshal.py` and `test_performance.py` hold it.
- **A meant `nil`.** OOXML declares no nillable element, and Word ignores the attribute, so no reading of a nil as null is
  lost. A producer that meant "empty" by POI's empty nil `w:t` gets an empty text, as from Word.
- **The fork's behaviour stays XML Schema's.** A caller using the fork directly, outside `runtime.parser()`, keeps
  today's skip. `test_parser_configs.py` already holds every parser in the package to `parser()`.
- **Values beyond Word's measurement** (D2, D3) follow REQ-324's ruling, not a measurement. The tests mark them so.

## 9. Sources

- docx4j `5636c75d7`: `docx4j-core/src/main/java/org/docx4j/jaxb/XsiNil.java`, `JaxbXmlPart.inputStreamToXSR`,
  `JaxbXmlPartXPathAware`; `docx4j-core-tests` `XsiNilTest`, `PdfNotLostTest.arXsiNilAsWordReadsIt`;
  `docs/developer/change-requests/CR-089-pdf-output-not-lost.md` section 4 (phase 9, AR), section 8 (U19, U20),
  section 11.
- The WD: `../docx4j-portfolio/docs/text_extraction_specification_wd.md` section 3.4, REQ-324 and its NOTEs and OPEN
  (0.107, `12264ea`); `repair_policy_across_ports.md` section 5 (what a save writes).
- The rounds: the bridge share's `portfolio/cr089-nil1-*`, `portfolio/xsinil-w1-*`, `portfolio/cr089-p9-r01-nil-*`.
- The fork: `docx4j_xsdata/formats/dataclass/parsers/utils.py` (`xsi_nil`), `nodes/element.py` (`bind`,
  `bind_attrs`, the fast path, `build_element_node`), `bases.py` (the root), `handlers/lxml.py` (`process_context`).
- This package: `docx4j_py/runtime.py` (`UncheckedXmlParser`), `openpackaging/parts/xml_part.py` (`_parse`),
  `openpackaging/save_gate.py`, `scripts/canon.py`.
- Apache POI still writes the attribute: <https://github.com/apache/poi/issues/1711> (posted 2026-12-21).
  - In 6.0.1 (the latest release, 13 December 2026) and 5.5.1, `XWPFRun.setText(null)`, `setText(null, pos)` and
    `XWPFTableCell.setText(null)` each write `<w:t xsi:nil="true"/>`; `setText("")` writes `<w:t/>`.
  - The cause is that `XWPFRun.setText(String, int)` passes the value to XMLBeans' `setStringValue`, which marks the
    element nil for `null`.
  - Files already written keep it whatever POI does next, so this CR doesn't wait on a fix.

## 10. Phase A implementation notes (2026-12-23)

Phase A as built, D1 to D9 and section 5, every question decided as recommended (section 7), on the user's "build: -
CR-046, xsi:nil read as Word reads it; - CR-047, Word's defaults where a package states none; - the equation fix docx4j
already made (5f1bf4945)". Phase B (the Word check) is not started: no round is staged and nothing is on the bridge
share. docx4j `5636c75d7` (`XsiNil`, `XsiNilTest`, `PdfNotLostTest.arXsiNilAsWordReadsIt`) was read for its behaviour;
the fork (`parsers/utils.py`'s `xsi_nil`, `nodes/element.py`, `bases.py`, `handlers/lxml.py`) for why the element was
skipped, and is unchanged.

**Commits.**
- `9d35ba8`: the fixtures, `tests/fixtures/xsi-nil/` (10.3).
- `784cc1b`: the parser, `canon`, and `tests/openpackaging/test_xsi_nil.py`.
- the commit after `784cc1b`: one more test (the mc routes) and the records: this section, the Status line, the index
  row, CLAUDE.md, the CHANGELOG and `tests/README.md`.

### 10.1 What landed

| piece | where | what |
|---|---|---|
| the gate (D1) | `docx4j_py/runtime.py`, `may_hold_xsi_nil(source)` | True where a `BytesIO`'s bytes hold `http://www.w3.org/2001/XMLSchema-instance` or `&#`; True for a source that isn't a `BytesIO`, and for bytes that start with a UTF-16 byte order mark or hold a NUL in the first four (UTF-16 without one, UTF-32). `getvalue()` hands back the `BytesIO`'s own bytes, not a copy (22 ns) |
| the hook (D1, D2) | `runtime.UncheckedXmlParser.parse`, `_start_hiding_xsi_nil` | where the gate opens, `parse` sets `self.start = self._start_hiding_xsi_nil`, an instance attribute the fork's handler takes once a parse (`process_context`'s `start = parser.start`), and deletes it in a `finally`; the hiding `start` passes the fork a dict of the element's attributes without `XSI_NIL` (`{http://www.w3.org/2001/XMLSchema-instance}nil`) where it has one, the lxml attribute map as it is where it hasn't |
| the names | `runtime.XSI_URI`, `XSI_NIL`, `may_hold_xsi_nil` | in `__all__` |
| the canon (D7) | `scripts/canon.py`, `compare` | every `xsi:nil` taken out of the source's normal form first, whatever the flags, each counted `read-as-word` ("an xsi:nil, ignored as Word reads it"); a save that kept one is still `attribute-added` |
| the tests | `tests/openpackaging/test_xsi_nil.py` | 10.4 |

Nothing else changed: no fork stage, no pin, no generated file, no `KEEP` entry (no new file under `docx4j_py/`).
`scripts/roundtrip.py` is unchanged (D7: `samples/` holds no `xsi:nil`).

**Every typed parse is covered (D3)**, because `runtime.parser()` is the one parser factory and `from_bytes` and
`from_string` reach `parse` with a `BytesIO`: a part's parse and the repair passes' reparse of it (`XmlPart._parse`),
`mce_preprocess` and `mc_load_mode="word"` (each rewrites the bytes, then the parse hides), `wml(...)` (which parses
with lxml and hands the fork `etree.tostring(node)`, so the URI is literal in the bytes the gate reads), `insert_ooxml`,
a Reject's recorded properties (`revisions/props.py`), a text box island (`revisions/islands.py`), the extractor's
private parses and `warm_up`. An lxml-held part (`DefaultXmlPart`, `VMLPart`, custom XML data and properties) is no
typed parse, and keeps its `xsi:nil` (D4).

### 10.2 The numbers

**Before and after, the 15 inputs** (a scratch script outside the fixtures, `-I`; "before" is `05b9ff6`): every part
read, the text under `comments=True` with headers and footers, `strict=True` with every part read, and an edited save (a
paragraph appended to the body, every part read).

| Input | Before: `part.skipped` / unreadable / `strict=True` / edited save | After |
|---|---|---|
| n00, xn0 (controls) | none / none / loads / writes | the same |
| n01 to n06 | 1 in `/word/document.xml` / none / refused / `SaveLossError` | none / none / loads / writes, no `xsi:nil` |
| n07 | 1 in `/word/styles.xml` / none / refused / writes (the styles part copied) | the same as n01 |
| n08 | 1 in `/word/comments.xml` / none / refused / writes (the comments part copied) | the same |
| n09 | none / `/word/header1.xml`, "Failed to create target class `Hdr`" / refused / writes | the same |
| xn2, r01 (`"true"`) | 2 `w:t` in `/word/document.xml` / none / refused / `SaveLossError` | the same |
| xn3, xn4 (`"1"`, `"false"`) | none / none / loads / writes | the same |

That is section 3's table, measured again. Each input's text (`extract`, `comments=True`, headers and footers) is now
Word's save's exactly, all 15. Before, 9 differed: n01 to n06, n08 and n09 lacked the nil element's markers (n04 and n05
two each, the rest one) and xn2 its two `w:t`s' text. n07's text was whole but read without its style (bold, red,
20 pt), and r01's empty texts had nothing to lose.

**The cost (D1).** `scripts/bench_marshal.py --runs 7`, three runs each, `Symbols.docx`'s main part (790,857 bytes;
neither the URI nor `&#` is in it):

| | parse, `Symbols.docx` | parse, the 14 main parts | marshal, `Symbols.docx` |
|---|---|---|---|
| before (`05b9ff6`'s `runtime.py`) | 204, 203, 199 ms | 250, 249, 246 ms | 250, 247, 252 ms |
| after | 203, 201, 202 ms | 249, 247, 247 ms | 250, 246, 248 ms |

Within noise. The gate's two tests on that part: 0.09 ms (the URI) and 0.17 ms (`&#`). With the gate forced open on
the same part (the hiding `start` on all 24,758 elements), the parse is 4.8% and 6.8% dearer on two runs (199.7 against
209.3 ms, 199.8 against 213.3 ms): what a part that declares the namespace pays, such as `docProps/core.xml` (12 of the
13 documents in `samples/` declare it there, for `xsi:type`) or a part from Apache POI. The CR's prototype measured 3 to
5%.

### 10.3 The fixtures

`tests/fixtures/xsi-nil/`: 15 inputs and Word's 15 saves, from the a runs, in three folders, one per round
(`cr089-nil1/`, `xsinil-w1/`, `cr089-p9/`), copied unedited on 2026-12-23 from the bridge share's
`portfolio/<round>-<case>-a/`, with docx4j-76's leave for docx4j's rounds and docx4j-portfolio-9e's for the portfolio's.

- Every Word save is the bytes its job's `result.json` names: its SHA-256 and size, checked before the copy and again
  after; the test holds the 15 SHA-256 values too.
- Every a input is the same bytes as its b run's.
- Every job's `result.json` gives Word 16.0.20326.20318, `"opened": "silent"`, no dialog, no problem, `"complete": true`,
  and both opens `"silent"`.
- **The document properties.** The 15 inputs have no `docProps` part. Each of Word's 15 saves has `docProps/core.xml`
  with `cp:lastModifiedBy` "Author A" (the bridge's neutral name) and no `dc:creator`, and `docProps/app.xml` with
  `Template` "Normal.dotm" and an empty `Company`: no person's name, no path. A search of every part of the 30 files
  for authors, people and paths found only the probe's own comment author, "Probe" (initials "P"), in `cr089-nil1`'s
  comments part.
- Not copied: the PDFs (they embed subsets of Word's fonts), the b runs, the `mu-control` jobs, `result.json`,
  `job.json`, `taken.json` and `bridge.log`. Nothing was read from any `__tmp` folder.

`README.md` names the rounds, each job's Word version from its own `result.json`, docx4j CR-089 section 8 (U19, U20),
the cases with what Word's save did, each save's SHA-256, and what is unmeasured. `SHA1SUMS` lists the 30 files.

### 10.4 The tests

`tests/openpackaging/test_xsi_nil.py`, 177 tests, section 5 bullet by bullet:

- **The fixtures**: `SHA1SUMS`, Word's saves' SHA-256, and each input's `xsi:nil` count by part, parsed (Word's saves
  hold none).
- **Each input** (15 each): every part read with `part.skipped` empty and none unreadable, and under `strict=True`;
  the text Word's save's, and every marker in it, by name; every paragraph's text in document order, tables and
  controls descended into, and each comment's and the header's, Word's save's; the same by `mce_preprocess` and by
  `mc_load_mode="word"` (docx4j's `theMcPreprocessorRoute`); an edited save, the default (its check on, as the suite
  has it) and `normalise=False`, raising nothing, with nothing on `last_save.lost` or `dropped`, and no `xsi:nil` in any
  part; an untouched save, and one after the text model's private read, byte for byte; `canon.compare` of every
  `word/` part against both saves, `repaired` or not, identical, each `xsi:nil` counted `read-as-word`.
- **D9**: n07's paragraph in `NilStyle` (bold, 20 pt, `#FF0000`), n08's comment, n09's header through the facade,
  n04's three tables in the `Outline`; POI's empty nil `w:t` (r01) an `RT` whose value is the control's `<w:t/>`'s,
  written `<w:t/>` with no attribute.
- **D8**: nothing on `pkg.warnings`, nothing about the attribute in the text's warnings or the log.
- **D2**: `"true"`, `"1"`, `"false"`, and, marked unmeasured, `"0"`, `" true "` and `"maybe"`, each on a `w:t` holding
  text, read whole and saved without; a prefix other than `xsi`.
- **D3**: `wml(...)`, strict, reading a nil `w:p`, `w:r` and `w:t` (Q2 (a)); `insert_ooxml` inserting a nil `w:tbl`;
  a nil `w:r` in an `mc:Choice` bound as `R` and read as Word's branch; CR-030's reparse (a nil `w:p` holding a `w:br`
  outside a run); and, unmeasured, the main part's `w:document` root (which was unreadable) and a `dc:title` in
  `docProps/core.xml`.
- **D4**: a `DefaultXmlPart` and a custom XML data part keep the attribute, in the tree and the save.
- **D1**: the gate's answers (`Symbols.docx`'s main part and a part with no namespace False; the URI, `&#`, UTF-16 with
  and without a byte order mark, a path True); a part with no namespace never reaching the hiding `start`; one with it
  reaching it once an element, for that parse alone, the parser's `start` its class's again after a parse that returns
  and one that raises; a UTF-16 part through the parser and through a load; a URI spelled with `&#45;`.
- **D5**: no `nillable = True` or `"nillable": True` in `docx4j_py/`, no `nillable="true"` in `schemas/`, and `RT`'s
  metadata nillable nowhere.
- **D7**: also, `compare` of a source holding one against a save that kept it is `attribute-added`, under every flag.

With `05b9ff6`'s `runtime.py` (the names the test imports stubbed in, the gate always shut), 101 of the 177 fail: every
test of a nil element, and the gate's. The rest are the controls, the values the fork already read (`"1"`, `"false"`,
and the unmeasured three), the byte-for-byte saves and the lxml-held parts.

### 10.5 Departures

1. **The canon counts `word-normal-form` beside `read-as-word`.** Section 5 says `canon.compare` is "identical with only
   `read-as-word` counted". The `xsinil-w1` probes and r01 spell their run's bold `w:b w:val="on"`, which a normalising
   save writes in Word's form (CR-018), so under `normalise=True` those two are counted `word-normal-form` too, as any
   such value is. The test allows that category under `normalise=True` alone.
2. **The PDF half of "every marker Word's PDF and save hold"** is held through Word's save: the PDFs aren't copied, and
   docx4j CR-089 section 8 (U20) records that every case's PDF text is the control's, word for word. The test holds
   each input's text to Word's save's, all of it, and names every marker.
3. **The gate opens on a NUL in the first four bytes** as well as on a UTF-16 byte order mark (D1 names the mark): a
   UTF-16 part without one, or a UTF-32 part, is no more readable by the substring tests than one with it.

Nothing else departs from D1 to D9. The fragments' reading is a departure from docx4j, as Q2 (a) recorded: docx4j's
`XmlUtils.unmarshalString` doesn't filter.

### 10.6 Found, and not done

1. **A one-test gate.** An attribute's name can't be written with a character reference or an entity, so every
   `xsi:nil` in an ASCII-compatible encoding has `:nil` literally in its part's bytes, whatever its prefix and however its
   namespace is declared. `b":nil" in data` (0.19 ms on `Symbols.docx`) would be one test where D1 has two, would never
   miss one, and wouldn't open on a part that declares the namespace for `xsi:type` alone (`docProps/core.xml`) or holds
   a character reference. Phase A built D1's gate as written; the swap is a line, if wanted.
2. **REQ-324's open point**, a warning, stays the WD's (D8, Q3): if it's ruled for one, it goes where the hiding `start`
   finds the attribute.
3. **Phase B**, the Word check (round `cr046-b`), waits for the user's go. Nothing is staged.
4. **The portfolio's registry.** Phase A's status change belongs in `../docx4j-portfolio/tasks.yaml`, through the
   docx4j-portfolio session; it isn't edited here.

### 10.7 The gates

Run one at a time.

- The fast suite (`-m "not slow"`), at `784cc1b`: 11,674 passed, 8 skipped, 6 xfailed, 1 failed: the known
  `test_office_js_subset.py::test_the_script_would_write_what_is_committed` (core-ts section 67's `shadingColor`). The
  baseline was 11,527 passed with the same failure; the 147 more are this file's tests at that commit. With the mc routes'
  30 added, the file is 177 passed, and the suite, run again with the records in place: 11,704 passed, 8 skipped,
  6 xfailed, the same 1 failed (11,527 and the file's 177).
- The slow suite (`-m slow`): 2,120 passed, 1 skipped, 0 failed. `tests/test_performance.py` alone: 7 passed,
  `Symbols.docx`'s parse 202.0 ms against its 211.2 ms limit.
- `scripts/roundtrip.py --models-module docx4j_py.wml --runtime docx4j_xsdata`: "ROUND TRIP CLEAN: 50/50 parts
  canonically identical, 0 differences, 0 skipped (34 benign respellings)", unchanged.
- `scripts/bench_marshal.py`: 10.2, the parse within noise.

## 11. Phase B, the Word check: round `cr046-b` (2026-12-23): passed

The user: "push and do the Word checks". The round was to-vm 1081, staged with its controls (`cr046-b-control`,
`cr043-c-control`'s two jobs renamed, as `cr044-b` did) and handed to the VM by the portfolio. It ran on bridge
`958f35f`, Word 16.0.20326.20440, from 09:09:37 to 09:22:44 AEDT.
- **The inputs:** this package's edited saves of the 15 inputs in `tests/fixtures/xsi-nil/`. Each was loaded, given a
  paragraph `CR046B` at the end of the body (so the main part is read and written anew), and saved by default. For n07,
  n08 and n09, the styles, comments or header part's contents were read too, so the part holding the nil element is
  written anew. Each was run a and b, with docx and PDF: 30 jobs and the two controls. Built by
  `out/cr046-b/build.py`, read by `out/cr046-b/read_results.py`.
- **Before staging, each save** read as Word's own round's save does (the text model with comments and headers), held
  no `xsi:nil`, kept every part of its input, and dropped, lost and introduced nothing. n07's save keeps `NilStyle`,
  and its paragraph still names it.
- **All 32 jobs opened silently,** with no dialog, `complete` true, and the inputs the bytes built here.
- **Word's save of each holds no `xsi:nil`.**
- **Each PDF's text equals the PDF of Word's own round of the original input,** line for line and marker for marker
  (`pdftotext -layout`, the `CR046B` line taken out), in both runs. For example, n04's 21 markers (`N04_CELL1` to
  `N04_CELL12` and the rest) are all there. Those rounds ran on Word 16.0.20326.20318, so the text is the same across
  the two builds. A mismatched pair (n01's save against n00's round) compares unequal, so the check isn't vacuous.

So Word reads, saves and draws each of this package's saves as it read the input: the element that held `xsi:nil`, and
everything in it, kept, and the attribute gone. **CR-046 is complete.**
