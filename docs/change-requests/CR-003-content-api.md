# CR-003: A content API for Python, for agents and MCP, in the vocabulary of Office JS

**Status: every phase implemented.** Proposed 2026-09-16; revised the same day to follow
Python conventions throughout and to be designed for AI projects and MCP servers first; open
questions decided 2026-09-16 (section 9). The eleven phases, in the order they landed:
**A 2026-09-16** (section 10, the tree-layer builders); **B 2026-09-16** (section 11, `Body`,
`Paragraph`, `Range`, `Font`); **D 2026-09-16** (section 12, the agent surface);
**K 2026-09-17** (section 13, markdown); **C 2026-09-17** (section 14, tables, pictures,
`insert_ooxml`, content controls); **G 2026-09-17** (section 15, comments); **F 2026-09-17**
(section 16, change tracking); **E 2026-09-17** (section 17, custom XML and the typed controls),
with which every one of the 200 non-extension members of `tests/office_js_subset.json` is
implemented, plus two follow-ups the same day from the Word check of artefact 9 (sections 17.10
and 17.11: a repeat's list in `fill()`, and `pkg.compatibility_mode`); **H 2026-09-17**
(section 18, lists, with the numbering `Emulator` CR-002 section 6.2 promised for its Phase B
--- CR-002 section 12.11); **I 2026-09-17** (section 19, `to_api_script`); and
**J 2026-09-18** (section 20, the python-docx facade), whose own committed member list
`tests/python_docx_subset.json` has 305 of python-docx 1.2.0's 312 members implemented (`ParagraphFormat.tab_stops` joined on 2026-09-18) and
eight refused with a reason each. What the CR leaves open is section 20.8.
**Section 21, 2026-10-12: `Range.hyperlink`**, the member docx4j-core-ts added to the subset on
2026-09-25 (its `d64ab67`), get and set with core-ts's Word-measured rules at its HEAD; the
re-derived `tests/office_js_subset.json` has 231 members, 229 implemented and the two null-object
members omitted as before. The Word check of acceptance artefact 6 passed on 2026-10-12 (section 21.7); the rest of
`docs/user/hyperlinks.md`'s proposal stays open (21.8).
**Section 23, 2026-10-23: Office JS parity with docx4j-core-ts is kept** (the user: "for now let's
aim to maintain parity with core-ts and see how that goes"), after the question of how useful Office
JS's vocabulary is in Python, which section 23 answers. core-ts's CR-014 phase 1 (`ef57729`) added
ten members to the subset (231 to 241), six of which this package lacks; their port, ranges across
paragraphs, is owed and is proposed as its own change request.
**Depends on:** CR-001 Phases A to C (the model, `el`, the builders, `wml(...)`, `text_of`,
`walk`, `find`) and CR-002 Phase A (packages, parts, load and save), both implemented. Effective
formatting needs CR-002 Phase B (`PropertyResolver`); until it lands the views read direct
formatting and say so. **List labels no longer wait for it**: Phase H brought the numbering
`Emulator` forward into `docx4j_py/model/listnumbering/` (section 18, CR-002 section 12.11).
**Counterpart:** docx4j-core-ts [CR-002](../../../docx4j-core-ts/docs/change-requests/CR-002-content-api.md)
(phases B, C, D, E, F, G and I implemented 2026-09-10 to 2026-09-16; H proposed), whose object
model and rules this CR keeps so the two engines stay one design, and whose implementation
notes are folded into section 4 as rules; `plutext/docx4j-mcp` (`CR-mcp-server.md`: coarse
tools, markdown in and out, path policy, inline caps) for what an MCP server needs; python-docx
for what Python code written by people and by models already looks like; docx4j
`MainDocumentPart.addParagraphOfText` / `addObject` / `getContent`, `TextUtils`,
`BindingHandler`, `AcceptTrackedChanges`.

## 1. Why

CR-001's Hello World is honest and low-level:

```python
body.content.append(el.p(content=[el.r(content=[el.t("Hello World")])]))
```

The sugar removes the typing, but the tree is still the whole API: there is no "add a paragraph
after the one that says X", no "make this range bold" that splits runs at the boundaries, no
address an agent can hold across tool calls, no way to read a 200-page document into a context
window that holds twenty. Three consumers are in view, and the third is new to this CR:

- A **developer** who knows Word documents and wants the common operations to read the way
  they do in python-docx, docx4j or Office JS.
- An **agent writing Python** against this package: Claude Code, or code an LLM emits at run
  time. It writes what it has seen most, which is python-docx, and it recovers from errors by
  reading them, so the error text has to say what to do instead.
- An **agent behind an MCP server**, which never sees the API. It sees tools with JSON
  arguments and JSON results, a finite context window, and a human who will open the result in
  Word and wants to know what the agent changed. docx4j-mcp's position is that such tools should
  be few and coarse: a document in, a document out, markdown as the exchange format. That is
  right for creating and converting documents. Editing a document that exists needs one more
  thing, an *address*, so that "change the third paragraph of section 2" is one deterministic
  call and not a round trip through markdown. Both tool shapes rest on the same API; this CR
  makes sure the API serves both.

And a fourth reason: docx4j-core-ts and docx4j-python are one design in two languages. Where
the TypeScript content API has settled a shape or a rule, this CR uses it, so the documentation,
the MCP tool surface and the agents' training material read across, and a fix in one is a fix
for both. Where Python has a convention, the convention wins over the TypeScript spelling.

## 2. What others do

| Library | Building | Reading and editing | What an agent gets |
|---|---|---|---|
| python-docx | `Document()`, `doc.add_paragraph("x", style="Heading 1")`, `p.add_run("bold").bold = True`, `doc.add_table(rows, cols)`, `doc.add_picture(path, width=Inches(2))`, `doc.save(path)` | `doc.paragraphs`, `p.text`, `p.runs`, `p.style.name`, `table.cell(r, c).text` | the API models already know by heart; a thin typed slice over lxml; nothing outside it |
| docx4j (Java) | `mdp.addParagraphOfText`, `addStyledParagraphOfText`, `addObject`; `XmlUtils.unmarshalString` | `getContent()`, `TraversalUtil`, `TextUtils.extractText` | the whole schema; no addresses |
| Office JS | `body.insertParagraph(text, "End")`, `insertText`, `insertOoxml`, `insertTable` | `body.paragraphs`, `body.text`, `body.search(text, options)` returning ranges | the most documented Word API there is; insert locations `Start` / `End` / `Before` / `After` / `Replace` |
| docx4j-core-ts | Office JS's shapes over the docx4j tree; `insertXml`; `el.p()` | `search` across runs, `Range.font`, `outline()`, addresses, comments, tracked changes, XML mapping | addresses and `outline()` for agents; a `Word` shim so add-in code runs in Node |
| docx4j-mcp (Java) | `markdown_to_docx`, `html_to_docx`, `fill_template` | `docx_to_markdown`, `extract_text`, `describe_template` | few coarse tools, path allow-list, inline caps, `overwrite: true`; deliberately no fine-grained editing |
| Office-Word-MCP-Server | `add_paragraph(file, text, style)`, `add_heading`, `add_table`, `insert_line_or_paragraph_near_text` | `get_document_outline`, `get_paragraph_text_from_document(file, index)`, `find_text_in_document`, `search_and_replace`, `format_text(paragraph_index, start, end, ...)` | flat tools over python-docx; a paragraph index as the address, which shifts on every insert |

Two observations. Every developer library converges on the same verbs, and Office JS's insert
locations are the cleanest spelling of them. Every agent-facing server converges on addresses
and string payloads, and the ones built on python-docx use a paragraph index that breaks the
moment something is inserted. The API below takes Office JS's verbs, python-docx's habits, and
gives agents addresses that survive edits.

## 3. Design

### 3.1 Python conventions, the rules

These hold across every class in this CR and are what "follows Python conventions" means here.

- **Names**: `snake_case` members in Office JS's vocabulary (`insert_paragraph`, `style_built_in`,
  `parent_table_cell`). The *values* Office JS defines stay its strings, since they are data that
  cross into tool arguments: `"Start"`, `"End"`, `"Before"`, `"After"`, `"Replace"`, `"Centered"`,
  `"Single"`, `"TrackAll"`, `"Heading1"`. Each is a `typing.Literal` in the signature and a
  `StrEnum` for those who prefer a name (`InsertLocation.END == "End"`), so both spellings work
  and neither is second class.
- **The common call is short.** Every location and option has a default, and options are
  keyword-only: `body.insert_paragraph("Hello")` appends; `body.insert_paragraph("Hello",
  location="Start")` prepends; `search("fox", match_case=True)`. Positional arguments are for
  what is always given.
- **Properties for cheap reads and writes, methods for work.** `paragraph.text`, `font.bold`,
  `table.row_count` are properties; anything that takes an argument, allocates, or touches
  another part is a method. No `get_` prefix on a property; `get_text(view=...)` exists because
  it takes an argument.
- **Collections are sequences and views are values.** `body.paragraphs` is a `list[Paragraph]`
  in document order; `Body` itself is a `Sequence` of its block-level children (`len(body)`,
  `body[3]`, `for block in body`), and `"Chapter 2" in body` is a text search. A view holds the
  element and its container, is created on access, compares equal to another view of the same
  element, hashes, and has a `repr` that shows its address and a text preview:
  `<Paragraph body/3 'Chapter 2: The …'>`. `str(paragraph)` is its text.
- **Results are frozen dataclasses with `to_dict()`**, never tuples or ad-hoc dicts: `Outline`,
  `OutlineEntry`, `SearchHit`, `ChangeReport`, `SkippedEntry`. `to_dict()` gives JSON-ready
  primitives, which is what a tool result is; `dataclasses.asdict` works too. `to_json()` on
  `Outline` and `ChangeReport` because they are what servers return whole.
- **Errors are one hierarchy, and every message says what to do instead.** `Docx4JError` (from
  CR-002) with `ContentError`, `AddressError`, `InvalidTargetError`, `TrackedChangeError`,
  `BindingError`; each carries `code` (a stable string such as `"address.not_found"`), the
  human message, and `hint`, a sentence an agent can act on (`"call outline() to list current
  addresses"`). No bare `ValueError` for a document-model problem.
- **Paths are `str | os.PathLike`**, bytes are `bytes`, base64 is a `str` and never the only
  way in: every `..._from_base64` has a `..._from_bytes` twin, because Python callers have bytes.
- **Iteration is lazy where the document is large**: `body.iter_paragraphs()`,
  `body.iter_blocks()` and `search(..., limit=)` exist beside the list forms, for a
  thousand-page document read in a loop.
- **Type-complete and docstring-complete**, because that is what a model writing code against
  this API reads: `Literal` and `Self` in signatures, `__all__` in every module, a one-line
  docstring per public member saying what it does and what Office JS calls it, a
  `py.typed` marker.
- **No proxies, no magic.** A view is a plain object over the tree; `paragraph.element` is the
  `P`; `body.content` is the live `ChildList`. `__getattr__` tricks that make an unknown member
  raise something clever are not wanted; `AttributeError` is Python's message for that.

### 3.2 The surface (`docx4j_py/model/content/`)

```python
Location = Literal["Start", "End", "Before", "After", "Replace"]

class Body(Sequence[Paragraph | Table | ContentControl]):   # Word.Body: pkg.body, and on any part or
                                                            # container whose root has a content list
    paragraphs: list[Paragraph]                             # document order; tables and controls descended
    tables: list[Table]
    content_controls: list[ContentControl]
    inline_pictures: list[InlinePicture]
    text: str                                               # a paragraph per line; the accepted view; no text boxes
    def get_text(self, *, view: Literal["accepted", "original"] = "accepted", max_chars: int | None = None) -> str
    def iter_paragraphs(self) -> Iterator[Paragraph];  def iter_blocks(self) -> Iterator[Paragraph | Table | ContentControl]

    def insert_paragraph(self, text: str = "", *, location: Literal["Start", "End"] = "End", style: str | None = None) -> Paragraph
    def insert_text(self, text: str, *, location: Literal["Start", "End", "Replace"] = "End") -> Range
    def insert_table(self, row_count: int, column_count: int, *, location: Literal["Start", "End"] = "End", values: list[list[str]] | None = None, style: str | None = None) -> Table
    def insert_break(self, type: Literal["Page", "Line", "SectionNext", "SectionContinuous"] = "Page", *, location: Literal["Start", "End"] = "End") -> None
    def insert_inline_picture(self, data: bytes, *, location: Literal["Start", "End"] = "End", width: float | None = None, height: float | None = None, alt_text_description: str = "", alt_text_title: str | None = None) -> InlinePicture
    def insert_inline_picture_from_base64(self, base64: str, *, location="End", **options) -> InlinePicture
    def insert_ooxml(self, ooxml: str, *, location: Literal["Start", "End", "Replace"] = "End") -> list[Paragraph | Table]   # pkg:package, as Word; or a bare fragment
    def insert_xml(self, xml: str, *, location: Literal["Start", "End"] = "End") -> list[Paragraph | Table]                 # a w:p / w:tbl fragment, prefixes supplied
    def insert_markdown(self, markdown: str, *, location: Literal["Start", "End"] = "End") -> list[Paragraph | Table]       # 3.5
    def insert_element(self, element: Child, *, location: Location = "End", target: Paragraph | Table | None = None) -> None   # docx4j addObject; rejects what a body cannot hold
    def insert_content_control(self, kind: ContentControlType = "RichText") -> ContentControl
    def search(self, text: str, *, match_case: bool = False, match_whole_word: bool = False, match_wildcards: bool = False, limit: int | None = None) -> list[Range]
    def find(self, text: str, *, context: int = 40, limit: int = 20, **search_options) -> list[SearchHit]   # 3.4: hits with addresses and snippets
    def replace_text(self, find: str, replace: str, **search_options) -> int
    def clear(self) -> None
    def get_range(self, location: Literal["Whole", "Start", "End", "Content"] = "Whole") -> Range
    def get_comments(self) -> list[Comment]
    def get_tracked_changes(self) -> list[TrackedChange]
    def accept_all(self) -> None;  def reject_all(self) -> None
    def to_markdown(self, *, max_chars: int | None = None) -> str
    def get_xml(self) -> str
    # addresses (3.4)
    def outline(self, *, depth: int | None = None, max_chars: int = 80, headings_only: bool = False) -> Outline
    def element_at(self, address: str) -> Paragraph | Table | ContentControl
    def paragraph_at(self, address: str | None = None, *, contains: str | None = None, para_id: str | None = None) -> Paragraph
    def address_of(self, view) -> str
    # the tree
    content: ChildList;  part: XmlPart
    # docx4j aliases
    add_paragraph_of_text, add_styled_paragraph_of_text, add_object, get_content

class Paragraph:                  # Word.Paragraph
    text: str                                              # read: runs joined; write: one run replaces them
    style: str                                             # display name ("Heading 1"), section 4
    style_built_in: str                                    # Word.Style value ("Heading1") or "Other"
    style_id: str | None                                   # w:pStyle, docx4j's view
    alignment: Literal["Left", "Centered", "Right", "Justified", "Unknown"]
    font: Font                                             # over the runs
    left_indent: float; right_indent: float; first_line_indent: float
    space_after: float; space_before: float; line_spacing: float          # points, as Office JS
    outline_level: int
    is_list_item: bool;  list_item: ListItem | None;  list: List | None  # phase H
    parent_body: Body;  parent_table_cell: TableCell | None;  parent_content_control: ContentControl | None
    inline_pictures: list[InlinePicture];  content_controls: list[ContentControl]
    address: str;  para_id: str | None                     # the two stable handles (3.4)
    runs: list[R];  element: P
    def insert_text(self, text, *, location: Literal["Start", "End", "Replace"] = "End") -> Range
    def insert_paragraph(self, text="", *, location: Literal["Before", "After"] = "After", style=None) -> Paragraph
    def insert_break(self, type="Page", *, location: Literal["Before", "After", "Start", "End"] = "End") -> None
    def insert_inline_picture(self, data: bytes, *, location: Literal["Start", "End", "Replace"] = "End", **options) -> InlinePicture
    def insert_ooxml(self, ooxml, *, location=...) -> list[...];  def insert_xml(self, xml, *, location=...) -> list[...];  def insert_markdown(...)
    def insert_content_control(self, kind="RichText") -> ContentControl
    def insert_comment(self, text: str) -> Comment
    def search(self, text, **options) -> list[Range];  def find(self, text, **options) -> list[SearchHit]
    def replace_text(self, find, replace, **options) -> int
    def get_range(self, location="Whole") -> Range
    def get_text(self, *, view="accepted") -> str
    def get_comments(self) -> list[Comment];  def get_tracked_changes(self) -> list[TrackedChange]
    def start_new_list(self) -> List;  def attach_to_list(self, list_id: int, level: int = 0) -> None;  def detach_from_list(self) -> None
    def to_markdown(self) -> str;  def get_xml(self) -> str;  def to_dict(self) -> dict
    def delete(self) -> None

class Range:                      # Word.Range: a span within one paragraph, or a whole paragraph
    text: str;  font: Font;  paragraphs: list[Paragraph];  style: str;  style_built_in: str;  style_id: str | None
    start: int;  end: int                                  # code-point offsets within the paragraph's accepted text
    def insert_text(self, text, *, location: Location = "Replace") -> Range
    def insert_paragraph(self, text="", *, location: Literal["Before", "After"] = "After") -> Paragraph
    def insert_ooxml(self, ooxml, *, location: Literal["Before", "After", "Replace"] = "Replace") -> list[...]
    def insert_content_control(self, kind="RichText") -> ContentControl
    def insert_comment(self, text) -> Comment
    def search(self, text, **options) -> list[Range];  def replace_text(self, find, replace, **options) -> int
    def get_comments(self) -> list[Comment];  def get_tracked_changes(self) -> list[TrackedChange]
    def get_xml(self) -> str;  def delete(self) -> None
    runs: list[R]

class Font:                       # Word.Font, backed by w:rPr
    bold: bool; italic: bool; strike_through: bool; subscript: bool; superscript: bool
    underline: Literal["None", "Single", "Double", "Dotted", "Wave", "Thick", ...]
    name: str;  size: float;  color: str;  highlight_color: str | None
    def to_dict(self) -> dict

class Table:                      # Word.Table, backed by w:tbl
    row_count: int;  rows: list[TableRow];  values: list[list[str]]
    style: str;  style_built_in: str;  style_id: str | None;  header_row_count: int
    text: str;  address: str;  parent_table_cell: TableCell | None;  element: Tbl
    def cell(self, row_index: int, cell_index: int) -> TableCell           # Office JS getCell; python-docx's name
    def add_rows(self, row_count: int = 1, *, location: Literal["Start", "End"] = "End", values=None) -> list[TableRow]
    def delete_rows(self, row_index: int, row_count: int = 1) -> None
    def column_widths(self) -> list[float]
    def to_markdown(self) -> str;  def to_dict(self) -> dict;  def delete(self) -> None
class TableRow:   row_index, cell_count, cells, values, is_header, insert_rows(count=1, *, location="After", values=None), delete()
class TableCell:  body: Body, paragraphs, tables, text, value, insert_paragraph, insert_text, row_index, cell_index, parent_row, parent_table, width, column_width

class InlinePicture:              # Word.InlinePicture
    width: float;  height: float;  alt_text_description: str;  alt_text_title: str | None;  image_format: str
    def get_bytes(self) -> bytes;  def get_base64(self) -> str;  def delete(self) -> None
    paragraph: Paragraph;  rel_id: str;  inline: Inline;  image_part: ImagePart

class ContentControl:             # Word.ContentControl, backed by w:sdt in all four forms
    type: ContentControlType;  form: Literal["block", "run", "row", "cell"]
    tag: str;  title: str;  id: int;  text: str;  placeholder_text: str
    appearance: Literal["BoundingBox", "Tags", "Hidden"];  color: str;  cannot_delete: bool;  cannot_edit: bool;  remove_when_edited: bool
    xml_mapping: XmlMapping;  address: str
    paragraphs, tables, content_controls, inline_pictures
    checkbox_content_control, date_picker_content_control, drop_down_list_content_control, combo_box_content_control, picture_content_control, repeating_section_content_control, group_content_control
    def insert_text(...);  def insert_paragraph(...);  def search(...);  def get_range(...);  def get_xml(self) -> str;  def to_dict(self) -> dict
    def delete(self, *, keep_content: bool = True) -> None
    element: SdtBlock | SdtRun | CTSdtRow | CTSdtCell
```

`WordprocessingMLPackage` gains `body`, `outline()`, `paragraph_at`, `element_at`, `author`,
`change_tracking_mode`, `tracked_change_date`, `get_tracked_changes()`, `custom_xml_parts`,
`to_markdown()`, `describe()` (3.4); `MainDocumentPart`, `HeaderPart`, `FooterPart`,
`FootnotesPart`, `EndnotesPart` and `CommentsPart` gain `body`.

The Hello World:

```python
from docx4j_py import create_package

pkg = create_package()
pkg.body.insert_paragraph("Hello World")
pkg.save("hello.docx")
```

Editing what is there:

```python
body = pkg.body
title = body.insert_paragraph("Report", location="Start", style="Heading1")
title.alignment = "Centered"
hit = body.search("quick brown fox")[0]           # across runs
hit.font.italic = True                            # runs split at the boundaries
hit.insert_text("slow red fox")                   # Replace is a Range's default location
body.paragraphs[-1].insert_paragraph("The end.")  # After is a Paragraph's
body.text                                         # a paragraph per line
```

### 3.3 Tree layer additions (CR-001's `docx4j_py.wml.builders`)

The TypeScript objects package found, a phase at a time, that the content API wrote builders it
should have had from the tree. They are Phase A here, and live with `p`, `r`, `t` and `tbl`:

- `tr(cells, *, widths=None)` and `tc(blocks, *, width=None)`.
- `inline_picture(rel_id, *, cx, cy, id, name, descr="", title=None)`: the `w:drawing` /
  `wp:inline` exactly as docx4j's `BinaryPartAbstractImage.createImageInline` writes it.
- `sdt(content, *, kind, tag=None, title=None, id=None, form=None)`, `sdt_pr(**options)`,
  `next_sdt_id(root)`, `sdt_property(sdt_pr, local_name, namespace=W)` (looks in `w:` and
  `w15:`, because Word writes `w15:dataBinding` on a repeating section), `sdt_kind_of(sdt_pr)`.
- `rpr_to_elements(rpr)` and `rpr_from_elements(elements)`: `w:rPrChange/w:rPr` is a base-type
  element list where `w:rPr` has named properties; `EG_RPrBase` order, w14 effects included.
- `deep_copy_as(obj, cls)`: a copy typed as a base class (`PPrBase` for `w:pPrChange/w:pPr`).
  xsdata writes `xsi:type` when an instance's class differs from the declared field type, which
  is valid but not what Word writes.
- `walk_all(root, visitor, wildcard_visitor)`: `walk` that also enters wildcard content, for
  anything that rewrites references.
- `run_items_of(holder)`: the run list of a `w:p`, `w:hyperlink`, `w:ins`, `w:del`, `w:moveFrom`,
  `w:moveTo`, `w:smartTag`, `w:customXml` or run-form `w:sdtContent`, by the model's field names.

### 3.4 The agent surface

This is the section the revision adds. It is what an MCP server, or an agent writing Python,
needs beyond the views, and each item is in the library rather than the server so that every
server (and every notebook) gets the same behaviour.

**Addresses that survive edits.** Three forms, accepted wherever a `Paragraph | Table` target is
and reported everywhere a view is:

- **paraId first.** `"w14:5A2B1C3D"`, the `w14:paraId` Word writes on every paragraph it saves.
  Stable across every edit, including inserts before it. `Paragraph.address` reports it when the
  paragraph has one; new paragraphs get one when the document already uses them (and always in
  a created document, from a per-package generator that a test can seed).
- **Ordinal second.** `"body/3"`, `"body/4/0/1/0"` (a paragraph in a cell), `"header:rId3/0"`;
  the fallback for documents without paraIds and the form `outline()` uses to show structure.
  Stable until an insert or delete before it; `ChangeReport` (below) says which ordinals moved.
- **Text third.** `paragraph_at(contains="Chapter 1")`, first match; what the MCP servers'
  `near_text` tools do. Every `AddressError` names the nearest surviving address and says to
  call `outline()`.

**`outline()` with a budget.** A document is read into a context window that cannot hold it, so
the outline is what an agent reads first and it must be small, structured and enough to choose
an address from. `Outline` is a frozen dataclass: `entries` (one `OutlineEntry` per block:
`address`, `para_id`, `kind` (`paragraph` / `table` / `control`), `style_id`, `level` for
headings, `text` truncated to `max_chars` with an ellipsis, `chars` the untruncated length,
`rows` and `cols` for a table), `headers`, `footers`, `stats` (paragraphs, tables, words,
comments, tracked changes), and `to_dict()` / `to_json()`. `depth=` limits nesting into tables
and controls; `headings_only=True` gives the table of contents view; `to_markdown()` on the
outline renders it as a nested list, which is the cheapest thing to show a model.

**`find()` returns hits with context.** `search()` returns `Range`s for code; `find()` returns
`SearchHit(address, para_id, start, end, snippet, before, after)` for tools, so a server can
show an agent *where* the matches are without a second call per hit, with `limit` and
`context` (characters each side) as the budget.

**`describe()` tells an agent what it can use.** `pkg.describe()` returns the styles the
document defines (id, display name, kind, whether built in), the page setup, the parts present
(headers, footers, comments, custom XML with their namespaces), the authors of comments and
revisions, whether tracking is on, and the `skipped` report; as a dataclass with `to_dict()`.
It is docx4j-mcp's `describe_template` widened to any document, and the answer to "which style
should I use for a heading here".

**Every mutation returns what it did.** A `ChangeReport` (frozen, `to_dict()`, `to_json()`) is
available after any content-API call as `pkg.last_change` and accumulates in `pkg.changes` until
`pkg.changes.clear()`: the operation, the addresses touched, the addresses that moved (old to
new ordinal), the paraIds created, the text before and after for a text edit, the parts that
will be re-marshalled. A server returns it as the tool result so the agent verifies without
re-reading the document, and a human can be shown a summary of what the agent did.

**`dry_run`.** A `with pkg.dry_run() as trial:` block applies calls to a deep copy of the affected
part (`deep_copy` from CR-001) and reports the `ChangeReport` without touching the document; the
context manager discards the copy. It is how a server offers a preview, and how an agent checks
a `replace_text` count before committing to it.

**The audit trail is Word's own.** `pkg.author = Author("Claude", initials="C")`,
`pkg.change_tracking_mode = "TrackAll"` and every edit thereafter is a tracked change a human
reviews in Word with accept and reject, and `range.insert_comment("Changed because …")` is how
the agent explains itself in the document rather than in a chat log. This is the single most
useful thing the API does for an AI workflow and it costs nothing beyond phases F and G; the
README leads with it.

**Which Word the document is for** (*added 2026-09-17*). `pkg.compatibility_mode` is the third of
the package-level settings, beside `author` and `change_tracking_mode`, and reads and writes
Word's `w:compatSetting compatibilityMode`: an `int`, 11 for Word 2003, 12 for Word 2007, 14 for
Word 2010 and 15 for Word 2013 — which is also what Word 2016, 2019 and 365 write, there being no
16 — and **12 when the document declares nothing**, which is what Word assumes and why it shows
*Compatibility Mode* in the title bar for such a document. Reading it unmarshals nothing (lxml,
cached, as `change_tracking_mode` is read); writing it unmarshals the settings part and records a
`ChangeReport`. A document from `create_package()` declares 15. Nothing is ever downgraded or
upgraded silently: a verb that writes a feature the document's mode is below — a resolved comment,
a repeating section, a `w15:dataBinding`, `w15:color`, `w15:appearance` — writes it and adds a
line to that call's `ChangeReport.warnings` naming the feature and the fix. `describe()` reports
the mode. Section 17.11 has the implementation notes.

**Long-lived process, many documents.** CR-002 accepted a one-second import on the condition
that a process serves many documents. An MCP server therefore holds packages open across tool
calls: `docx4j_py.model.sessions.DocumentSession` is a small registry (`open(path) -> handle`,
`get(handle)`, `save(handle, path=None)`, `close(handle)`, an idle timeout, one `ParserConfig`
per thread as CR-001 section 14 requires), so that "open, edit, edit, save" is four cheap calls
and not four loads. It is in the library because every server would otherwise write it.

**Budgets everywhere.** `get_text(max_chars=)`, `to_markdown(max_chars=)`, `outline(max_chars=)`,
`find(limit=, context=)`, `iter_paragraphs()`; when a result is cut, the dataclass says so
(`truncated=True`, `chars=`) rather than silently ending. docx4j-mcp's inline cap and
`output_path` spill are the server's; the library gives it the numbers.

**Determinism.** Same document, same calls, same bytes: relationship ids, image part names,
`w:id`s and paraIds are allocated from the document's own state, and the paraId generator is
seedable (`pkg.id_seed`) for tests and for reproducible agent runs.

**Errors an agent can act on.** Every `ContentError` has `code` and `hint` (3.1). Inserting an
element a container cannot hold names what was passed and what the container takes; an address
that no longer exists names the nearest one; a style that does not exist lists the five closest
by name; a `Range` that crosses a run holder says where to split. The server passes the message
through; the agent's next call is usually right.

**The tool surface it implies.** The MCP tools are not this CR, but the API is designed so that
each is a few lines and the two shapes docx4j-mcp distinguishes both fit: the coarse tools
(`docx_to_markdown` is `pkg.to_markdown()`, `markdown_to_docx` is `create_package()` plus
`insert_markdown`, `extract_text` is `body.text`, `describe` is `pkg.describe()`) and the
in-place ones (`outline`, `find`, `get`, `insert`, `replace`, `format`, `delete`, `comment`,
`accept_changes`, each taking an address and returning a `ChangeReport`).

### 3.5 Markdown in and out

Markdown is what models write and read best, and docx4j-mcp made it the exchange format for
that reason (its `markdown_to_docx` and `docx_to_markdown` are the docx4j-markdown module,
Java). The Python engine needs its own, small and honest:

- `body.to_markdown()`, `paragraph.to_markdown()`, `table.to_markdown()`, `pkg.to_markdown()`:
  headings from outline level (style or `w:outlineLvl`), bold, italic, strike, code (`w:rStyle`
  of a code style, or a monospace font), links (`w:hyperlink` with its relationship), lists
  (through phase H's `List`, before it as `- ` and `1. ` from `w:numPr`), tables as GFM pipe
  tables, images as `![alt](media/imageN.png)` with the bytes reachable through the outline,
  footnotes as GFM footnotes, comments and tracked changes as `{==...==}` / `{++...++}` /
  `{--...--}` CriticMarkup when `view="markup"` and the accepted view otherwise; the paragraph's
  address as an HTML comment (`<!-- body/3 -->`) when `addresses=True`, so a model can read a
  document as markdown and then edit it by address.
- `body.insert_markdown(markdown)`: CommonMark plus GFM tables through `markdown-it-py`
  (the one dependency this CR adds; pure Python, permissive licence), producing paragraphs with
  the document's own heading, list and table styles (`describe()`'s style list is what it
  chooses from, with docx4j's default names as fallbacks and the numbering part created when
  a list needs one).

Round trip is not a goal (markdown cannot hold a docx); a document read as markdown, edited as
markdown and written back through `insert_markdown` is a coarse workflow that loses formatting
the markdown could not carry, and `to_markdown(addresses=True)` plus in-place edits is the fine
one. The README says which to use when.

**Superseded for the export by [CR-011](CR-011-one-text-model.md) (2026-10-21).** Since its Phase D
(its section 14) the four `to_markdown`s are the text model's: `docx4j_py.model.text.markdown`
over `extract`, docx4j-markdown's `MarkdownExporter` ported with commonmark-java's renderer, so
the Markdown is docx4j's byte for byte, with REQ-703's rules for lists, code, tables and links, an
`original` view, CriticMarkup written flat, text boxes after their anchors and endnotes `[^e1]`;
`outline()` reads the same model. The keywords, the address comments and the budgets are as this
section has them; the import half (`insert_markdown`) is unchanged.

### 3.6 A python-docx facade, so existing code and model memory keep working

*Implemented 2026-09-18, section 20.*

docx4j-core-ts built a `Word` shim so that add-in code runs unchanged in Node. The Python
analogue is not Office JS, it is **python-docx**: the API in every tutorial, in every model's
memory, and in every "write me a script that makes a Word document" answer. `docx4j_py.docx`
offers a structural subset of python-docx's public API over this engine:

```python
from docx4j_py.docx import Document, Pt, Inches

doc = Document("in.docx")                                  # or Document() for a new one
doc.add_heading("Report", level=1)
p = doc.add_paragraph("Plain, ")
p.add_run("bold").bold = True
p.style = "Heading 2"                                      # display name, as python-docx
doc.add_table(rows=2, cols=2).cell(0, 0).text = "a"
doc.add_picture("logo.png", width=Inches(2))
for paragraph in doc.paragraphs: print(paragraph.style.name, paragraph.text)
doc.save("out.docx")
```

`Document`, `Paragraph`, `Run`, `Font`, `Table`, `_Row`, `_Cell`, `Section`, the `Length`
units (`Pt`, `Inches`, `Cm`, `Emu`, `Twips`), `WD_ALIGN_PARAGRAPH` and the other enums
python-docx code uses, with `python-docx`'s semantics where they differ from Office JS's
(`paragraph.style` is a style object with `.name`; `run.font.size` is a `Length`;
`add_paragraph(text, style)` returns the paragraph). What python-docx code gets from underneath
that python-docx does not have: the whole schema (`paragraph._p` is the typed `P`, not lxml),
byte-for-byte untouched parts, tracked changes and comments, addresses. The subset is a
committed member list (`tests/python_docx_subset.json`, from python-docx's documented API at a
pinned version) and a test asserts it; python-docx's own test suite is not run.

The Office JS vocabulary remains the primary API and the one the MCP tools are written over;
the facade exists so that code already written, by people or by models, runs.

### 3.7 Custom XML parts, XML mapping and typed content controls

The same surface as docx4j-core-ts section 3.5: WordApiDesktop 1.3's `CustomXmlPart`,
`CustomXmlNode`, `XmlMapping` and the typed content-control kinds, over the parts CR-002 holds as
lxml trees. Simpler here in one respect that removes a design section: **XPath is lxml's**,
XPath 1.0 complete with a namespace map, so there is no `XPathEngine`, no optional dependency,
no `load()` to warm and nothing asynchronous. `select_nodes(xpath, namespace_mappings=None)`
takes Word's `xmlns:ns0='...'` prefix-mapping string or the part's namespace manager.

```python
part = pkg.custom_xml_parts.get_item("{6C3C8BC8-F283-45AE-878A-BAB7291924A1}")
part.select_single_node("/ns0:invoice/ns0:customer/ns0:name", "xmlns:ns0='urn:invoice'").text = "Acme"
control.xml_mapping.set_mapping("/ns0:invoice/ns0:total", "xmlns:ns0='urn:invoice'", part)
pkg.custom_xml_parts.apply_bindings()             # docx4j BindingHandler.applyBindings, what Word does on open
pkg.custom_xml_parts.update_from_content_controls()
```

For agents this is the template story docx4j-mcp's `describe_template` and `fill_template`
tell: `pkg.custom_xml_parts.describe()` returns the skeleton (the XPaths the document binds,
their types and repeats) as a dataclass, and `fill(data: dict | str)` sets the nodes and applies
the bindings. Reading a custom XML part does not mark it for re-marshalling; a mutation through a
node view does.

### 3.8 Change tracking and find-and-replace

`pkg.change_tracking_mode` (`"Off"` | `"TrackAll"` | `"TrackMineOnly"`) over `w:trackRevisions`,
`pkg.author`, `pkg.tracked_change_date`. While the mode is on, every mutation writes Word's
revision markup in the paragraph-level primitives, so `Range`, `Body`, `Table` and later phases
inherit it: `w:ins`, `w:del` with `w:delText`, a replacement as `w:del` then `w:ins`, paragraph
marks, `w:rPrChange` and `w:pPrChange` recorded once on the first write, row insertions and
deletions on `w:trPr`. `TrackedChange` (`type`, `author`, `date`, `text`, `accept()`,
`reject()`, `get_range()`, `to_dict()`) from `get_tracked_changes()` on body, paragraph and
range; `accept_all()` / `reject_all()` on the body, accepting as docx4j's
`AcceptTrackedChanges` does. The text model reads the accepted view throughout;
`get_text(view="original")` gives the other. `replace_text` is `search` then `insert_text` from
the last match to the first, tracked when the mode is on. Reading or writing the mode
unmarshals the settings part, which round-trips canonically (CR-002 section 12.4).

### 3.9 Comments

`get_comments()` on body, paragraph and range; `insert_comment(text)` on paragraph and range;
`Comment` with `author_name`, `author_email`, `initials`, `content`, `creation_date`
(`datetime | None`), `resolved` (`w15:done`), `replies`, `reply(text)`, `delete()`,
`get_range()`, `to_dict()`, over `w:comments`, `w15:commentsEx`, `w16cid:commentsIds`,
`w:people`, and `w16cex:commentsExtensible` kept in step when present. Any of the first four the
document lacks is created with its relationship, content type and the two comment styles.
Reads unmarshal three parts, writes five; a document whose comments are not read keeps all of
them byte for byte.

### 3.10 Lists

`List` over a `w:num` and its `w:abstractNum`, `ListItem` (`level`, `list_string`,
`sibling_index`), and on `Paragraph`: `is_list_item`, `list`, `list_item`, `start_new_list()`
(docx4j's default definitions, creating the numbering part when absent), `attach_to_list`,
`detach_from_list`. `list_string` needs CR-002 Phase B's `Emulator`; until then `None`, and
`to_markdown` numbers lists itself.

*Implemented 2026-09-17, section 18 --- and the last sentence is no longer true: rather than wait,
Phase H **brought the `Emulator` forward** (CR-002 section 6.2, now
`docx4j_py/model/listnumbering/`), so `list_string` is the label Word paints and `to_markdown`
takes its markers from it.*

### 3.11 `to_api_script`

docx4j-core-ts's phase I is a `Word` shim plus `toApiScript`. The shim has no Python counterpart
worth building (3.6 is Python's version of "existing code runs"). `to_api_script(target)` does
carry over: the content-API calls, as Python source against `body`, that produce a body, a
paragraph, a range or an element, falling back to `body.insert_xml(...)` for what the verbs
cannot express, decided per paragraph so a paragraph comes out whole either way. For an agent it
is reveal codes: shown a document, it learns the calls that would make it.

*Implemented 2026-09-17, section 19.*

### 3.12 Scripts and directionality

Offsets are code points. A split (`Paragraph.split_at`, behind `Range.font`, `insert_text` at a
boundary, `insert_comment`, `insert_content_control`) never falls inside a grapheme cluster:
`unicodedata` combining classes plus the ZWJ and variation selectors, and the `regex` module's
`\X` when installed. `match_whole_word` uses Unicode word boundaries; `match_case=False` uses
`re.IGNORECASE`. The run mapping writes `w:bCs`, `w:iCs` and `w:szCs` with their Latin twins;
`alignment` maps `start` / `end` as well as `left` / `right`; the indents read both the
transitional and the strict attribute names and write whichever the paragraph uses; `bidi` on
`Paragraph`, `rtl` on `Font`.

### 3.13 What stays as it is

- `contents` remains the typed tree and `content` lists remain `ChildList`s. Nothing is wrapped;
  a user who appends to `body.content` keeps working.
- The packaging layer keeps docx4j's names; only the content API takes Office JS's, and the
  facade python-docx's. Extensions beyond Office JS are marked in the docstring.
- Everything mutates the tree in place, marks the part for re-marshalling, links parents, and
  rejects an element a container cannot hold, naming what was passed.
- `text_of` (CR-001) is docx4j's `TextUtils` over any subtree and decides its own text-box rule
  under CR-002 question 7; `Body.text` is Word's main story, the accepted view, no text boxes.
- **The text model is [CR-011](CR-011-one-text-model.md)'s** (decided 2026-10-21): `text`,
  `get_text` in `accepted` and `original`, `search`, `find`, `Comment.content`,
  `TrackedChange.text`, `text_of` and the python-docx facade keep the text this CR gives them
  (Office JS's, or python-docx's), documented as not the text model, under CR-011's Q4, Q5 and Q6;
  `get_text(view="markup")`, `to_markdown` and `outline()` are the text model's
  (`docx4j_py.model.text.extract`), CR-011 sections 12.6 and 14.

## 4. What the TypeScript implementation learned, adopted here from the start

Each item cost docx4j-core-ts a correction or a departure note (its CR-002 sections 7 to 15).
They are rules here.

- **`style` is the display name, `style_built_in` the `Word.Style` value.** `style` reads the
  styles part's `w:name` when that part is unmarshalled (nothing is unmarshalled for it), with
  Word's stored lower-case built-in names (`heading 1`, `toc 1`, `annotation text`) mapped to
  display names through docx4j's `KnownStyles.xml`; otherwise the id with spaces inserted.
  Setting accepts a display name, a stored name or an id. `style_built_in` reads `"Other"` for a
  style that is not built in and refuses to be set to it. `style_id` is the docx4j-named
  extension; `outline()` reports ids. `BUILT_IN_STYLES` is one committed list.
- **`insert_xml`, `insert_ooxml`, `insert_markdown` and `insert_element` return the inserted
  views**, since a fragment may bring several blocks. At paragraph and range level a fragment of
  exactly one `w:p` has its runs merged into the paragraph, as Word's paste does.
- **`Body.tables` returns `Table` views** from the first phase, never elements.
- **Rows and cells descend into row- and cell-level content controls** (an OpenDoPE repeat wraps
  its `w:tr` in a `w:sdt`), so `rows` is what Word shows; `add_rows` puts new rows in the table's
  own content. Children of every `w:sdt` form are visible to `Body.paragraphs` and to addresses,
  and the four `sdtContent` levels are skipped in paths.
- **`header_row_count` counts leading rows** carrying `w:tblHeader`; `insert_table` sets no
  style unless `style=` is given, so a new table is borderless until `style_built_in = "TableGrid"`.
- **Pictures**: `/word/media/imageN.<ext>` with N free for that extension (docx4j's
  `getNewPartName`); a relationship from the part the body belongs to; the `wp:inline` from
  `inline_picture`; PNG, JPEG, GIF and BMP headers read for size and density, 96 dpi default,
  EMU as `px / dpi * 914400`, an image wider than the text area scaled down as `CxCy.scale`
  does. No Pillow dependency: the four header readers are a hundred lines.
- **`insert_ooxml` from a `pkg:package`**: every part the content references is copied under a
  free name with a fresh relationship id, its own relationships copied recursively keeping their
  ids; references in the inserted content are rewritten by attribute name and only when the
  incoming package really has a relationship of that id, so numeric ids are never touched; the
  walk enters wildcard content (`walk_all`). Styles and numbering are not merged.
- **`ContentControl.get_range()`** is exact for a run-level control and the first paragraph's
  range for the block, row and cell forms. `type` is `"RichText"` when `w:sdtPr` names no kind,
  `w:text` is `"PlainText"`. A row- or cell-level control refuses `insert_paragraph` at
  `"Start"` / `"End"` and `insert_text(..., location="Replace")`, naming what it holds.
  `insert_content_control` at range level refuses a span that crosses a run holder;
  `RepeatingSection` is refused at run level.
- **Comments**: one `Comment` type for comments and replies (`parent` is an extension); `id` is
  the OOXML `w:id`, an `int`; `creation_date` may be `None`; `get_range()` is a `Range` per
  paragraph and a comment whose markers sit at block level gets none; an empty range gets a
  reference run only; no `w16cex` part is created, only kept in step; the styles part is
  unmarshalled only when it lacks the two comment styles.
- **Tracking rules, Word's not just the markup**: a run already inside a `w:ins` by the same
  author is extended rather than nested; deleting text that author inserted takes it back;
  `w:del` before `w:ins` on a replacement; `w:t` becomes `w:delText` and `w:instrText`
  `w:delInstrText`; runs split at the span's boundaries. Revision ids come from a per-package
  counter above the highest `w:id` on any `CTMarkup` in the parts unmarshalled, **excluding**
  `w:comment/@w:id`, a separate space with its own allocator. A comment is not a revision: its
  markers are hoisted out of a `w:ins` or `w:del` the anchor run sits in. Deleting a content
  control is not tracked. `TrackMineOnly` is stored as `TrackAll`. An inserted paragraph carries
  its own mark. A deleted row stays in the tree until accepted. `accept_all()` and
  `reject_all()` are one pass in reverse document order and, unlike docx4j's conversion
  preprocessor, accepting also drops `w:rPrChange` and `w:pPrChange`. Editing deleted text
  raises, naming the author.
- **Bindings**: a bound control's `insert_text` writes through to the custom XML node, because
  Word refreshes a bound control from the data on open; containers are never bound; pictures and
  explicit rich text are counted as skipped; dates are formatted with `w:dateFormat` in the
  `w:lid` locale and `w:fullDate` set, a checkbox gets `w14:checked` and the glyph run from
  `w14:checkedState` / `uncheckedState`, a list shows the `display_text` whose `value` matches;
  the reverse writes `true` / `false`, the entry's value and the stored `w:fullDate`. Content
  goes into the **first paragraph** of a block, row or cell control; `w:placeholder` is kept;
  bindings are read from `w:dataBinding` **and** `w15:dataBinding`; the three well-known
  docProps store item ids are not special-cased; `placeholder_text` refuses to overwrite
  content; `add()` follows docx4j's `addPropertiesPart`, with the relationship **from the main
  document part**.
- **`Paragraph.font` is over the runs**, not the paragraph mark; `alignment` is `"Unknown"` when
  `w:jc` is absent; `outline_level` is `w:outlineLvl + 1`, 10 when absent.
- **A `Range`'s original view is not offered** (`get_text(view="original")` raises on a range),
  and `search` has no `view` option.
- **`to_api_script` fidelity**: a `w:tab` is `insert_text("\t")`; `w:proofErr`,
  `w:lastRenderedPageBreak` and bookmarks are dropped; a `w:br` is a run of its own; anything a
  verb cannot express falls back to `insert_xml`.

## 5. Where each piece lives

| Piece | Package | Why |
|---|---|---|
| `tr`, `tc`, `inline_picture`, the `sdt` family, `rpr_to_elements`, `deep_copy_as`, `walk_all`, `run_items_of` | `docx4j_py.wml.builders`, `docx4j_py.child`, `docx4j_py.traversal` | tree only |
| `Body`, `Paragraph`, `Range`, `Font`, `Table`, `TableRow`, `TableCell`, `InlinePicture`, `ContentControl`, the aliases, `insert_xml`, `insert_ooxml`, the text model | `docx4j_py.model.content` | needs parts |
| addresses, `Outline`, `SearchHit`, `describe()`, `ChangeReport`, `dry_run`, the error hierarchy | `docx4j_py.model.content.addresses`, `.reports`, `.errors` | the agent surface, over the views |
| `DocumentSession` | `docx4j_py.model.sessions` | every server would write it |
| markdown out and in | `docx4j_py.model.markdown` | over the views; `markdown-it-py` for parsing |
| the python-docx facade | `docx4j_py.docx` | a separate namespace with python-docx's names |
| `CustomXmlPart`, `CustomXmlNode`, `XmlMapping`, the typed kinds, bindings, `describe()` / `fill()` | `docx4j_py.model.customxml` | needs parts |
| `ChangeTracker`, `TrackedChange` | `docx4j_py.model.content.tracking` | the primitives call it |
| `Comment` and the comment parts | `docx4j_py.model.content.comments`, `docx4j_py.openpackaging.parts.wml.comments` | half view, half part |
| `List`, `ListItem` | `docx4j_py.model.content.lists` | needs the numbering part |
| `to_api_script` | `docx4j_py.model.content.api_script` | over the views |
| the two subset lists and their tests | `tests/office_js_subset.json`, `tests/python_docx_subset.json` | the compatibility promises live with the implementation |
| MCP tools | a `docx4j-mcp-py` product | product, not library; 3.4 says what it is a few lines over |

Import cycles: the parts layer never imports the content API statically. `XmlPart.body` is
provided through a registration the content module performs on import; the content module
imports the parts, never the reverse.

## 6. What CR-002 Phase B supplies, and what this CR does without it

~~`Font` reads report direct formatting of the first run in scope until `PropertyResolver` lands,
then effective formatting as Office JS reports it; documented as such, with a test marked to
flip.~~ **Done 2026-09-19, CR-002 Phase B (its section 15.1).** `Font` reads report the
**effective** formatting of the first run in scope, as Office JS does --- the document defaults,
the paragraph style's run properties, the run's character style, then its direct formatting ---
and `Paragraph.alignment`, the indent, spacing and outline-level getters read the effective
`w:pPr`; `Table.style` and `style_built_in` report the style the table resolves to, so a table
naming none reads *Normal Table*. `Font.name` is the resolved face, the theme reference followed.
Writes are unchanged and still direct; `paragraph.get_font(direct=True)` and
`range.get_font(direct=True)` are the direct reads, and `paragraph.effective_p_pr` /
`effective_paragraph_mark_r_pr` the resolved objects themselves. `tests/content/test_font.py`'s
`xfail` flipped, as it was written to. The **python-docx facade is deliberately not switched**:
python-docx's `Font` booleans are tri-state, `None` means *inherited*, and python-docx does not
report effective values either (section 20.3). ~~`ListItem.list_string` is `None` until the `Emulator`, and `to_markdown` numbers lists
itself.~~ **Settled 2026-09-17 (section 18): Phase H wrote the `Emulator` rather than wait for
it**, so `list_string` is the label Word paints and the markdown exporter's markers come from it;
what a list still owes Phase B is resolution through `PropertyResolver` (section 18.2 item 16).
`insert_table` sizes the grid from `w:sectPr`, which needs nothing from Phase B.

## 7. Tests

- **Fixtures:** the 16 documents in `samples/` (`invoice2013.docx` already covers w15 repeating
  sections, a checkbox, a date, a picture control and twenty bindings), plus, copied from
  docx4j's samples as each phase needs them, a document with comments and replies, one with
  tracked changes, one with lists, one with text boxes, one with a hyperlink and a field.
- **Per phase**, in `tests/content/`: reads against known values; every mutation followed by
  save, reload and read back; untouched parts still byte-identical through the content API;
  `to_api_script` output executed against a fresh body and compared to the source.
- **Agent scenarios**, in `tests/agent/`: scripted sessions of tool-shaped calls (`outline`,
  `find`, edit by address, `ChangeReport` checked, `dry_run` then commit, tracked and commented
  edits accepted in a reload) over the corpus, and a token-budget test that every `to_dict()`
  result for a 200-page document stays under a stated size at the default budgets.
- **The two subset tests** (3.6 and the Office JS list of section 5).
- **Parity with docx4j-core-ts:** the same fixture, the same call sequence, the same saved
  `document.xml` canonically, run when the sibling checkout and Node are present; a difference
  is a bug in one engine or a departure to record in both CRs.
- **Word acceptance**, manual, per phase in `tests/README.md`: a content edit, an inserted
  picture, a comment thread, a tracked change accepted in Word, a bound control refreshed from
  its data, a markdown-built document.

## 8. Phasing and effort

| Phase | Content | Effort |
|---|---|---|
| A | Tree layer additions (3.3) — **implemented 2026-09-16, section 10** | 2 days |
| B | `Body`, `Paragraph`, `Range`, `Font`: the verbs, `style` per section 4, `search` across runs with grapheme-safe splitting, `insert_xml`, `insert_element`; the error hierarchy; the Office JS subset list — **implemented 2026-09-16, section 11** | 4 days |
| D | The agent surface (3.4): addresses, `Outline` with budgets, `find()`, `describe()`, `ChangeReport`, `dry_run`, `DocumentSession`, determinism; the agent scenario tests — **implemented 2026-09-16, section 12** | 4 days |
| K | Markdown out, with addresses, then in (3.5) --- **implemented 2026-09-17, section 13** | 3 days |
| C | `Table`, `TableRow`, `TableCell`, `InlinePicture` with the header readers, `insert_ooxml`, `ContentControl` reads and `delete` --- **implemented 2026-09-17, section 14** | 4 days |
| G | Comments (3.9) --- **implemented 2026-09-17, section 15** | 3 days |
| F | Change tracking and `replace_text` (3.8); the README's audit-trail example --- **implemented 2026-09-17, section 16** | 4 days |
| E | Custom XML, mapping, typed controls, `describe()` / `fill()` (3.7) --- **implemented 2026-09-17, section 17** | 4 days |
| J | The python-docx facade (3.6) and its subset test --- **implemented 2026-09-18, section 20** | 3 days |
| H | Lists (3.10) --- **implemented 2026-09-17, section 18**, with CR-002 section 6.2's numbering `Emulator` under them | 3 days |
| I | `to_api_script` (3.11) --- **implemented 2026-09-17, section 19** | 2 days |

B, D and K first: after them an agent can read any document within a budget, address any block,
edit it and see what changed, which is the MCP server's whole first release. G before F, as the
TypeScript engine found (tracking has to hoist comment markers). J after E so the facade sits on
a complete core, which since 2026-09-17 it does. Each phase ships as a minor version. J landed
last, on 2026-09-18, which completes the CR.

## 9. Open questions (decided 2026-09-16)

All eleven recommendations below were accepted on 2026-09-16 and are now decisions.

1. **`snake_case` with Office JS values, or camelCase members for literal parity.** Recommendation:
   `snake_case`, Office JS string values, `StrEnum`s beside them; no camelCase aliases.
2. **Default locations** (`"End"` on a body and a paragraph's `insert_text`, `"After"` on a
   paragraph's `insert_paragraph`, `"Replace"` on a range). Recommendation: yes; Office JS has
   no defaults only because JavaScript positional arguments made them awkward, and the short
   call is what a model writes correctly.
3. **Code-point offsets.** Recommendation: yes; only `Range` carries offsets.
4. **`ChangeReport` on every call, or opt in.** Recommendation: always recorded, cheap (a few
   fields per call), cleared by the caller; the server needs it on every call anyway.
5. **`DocumentSession` in the library or in the server.** Recommendation: the library, since
   the thread rule and the idle-close logic are the library's knowledge and every server needs
   them.
6. **`markdown-it-py` as a dependency.** Recommendation: yes, for `insert_markdown` only,
   imported lazily; `to_markdown` needs nothing. (Done in Phase K, and no second one:
   `mdit-py-plugins` and `linkify-it-py` were both declined, which is what puts GFM footnote
   import out of scope --- section 13.4.)
7. **The python-docx facade: subset test against a pinned python-docx version, or run
   python-docx's own tests.** Recommendation: the subset list; python-docx's tests exercise its
   lxml internals, which are not the promise.
8. **`Body.text` and text boxes.** Recommendation: Word's main story, no text boxes, the accepted
   view; `text_of` decides its own rule under CR-002 question 7.
9. **A `Word` shim.** Recommendation: no; `to_api_script` only, and the python-docx facade is
   Python's "existing code runs".
10. **Grapheme clusters without a dependency.** Recommendation: `unicodedata` plus the ZWJ and
    variation-selector list, `regex`'s `\X` when installed.
11. **The Python MCP server.** Recommendation: a separate product repository once Phase K lands,
    with docx4j-mcp's tool names for the coarse tools, its path policy and inline caps, and the
    in-place tools of 3.4 as its second release; not this CR.

## 10. Phase A implementation notes (2026-09-16)

Phase A is done: the tree-layer additions of section 3.3, their tests, the acceptance artefact
and the README. The suite is **696 tests** (687 of them fast), against 581 at the end of CR-002
Phase A; **115** of the new ones are `tests/test_builders_phase_a.py`. One schema patch and one
regeneration were needed (10.2); nothing in `~/git/docx4j-xsdata` changed, so the fork is still
at CR-002 Phase A's commit.

```python
from docx4j_py.wml import (tr, tc, inline_picture, image_size, emu_for,
                           sdt, sdt_pr, sdt_property, sdt_kind_of, next_sdt_id,
                           rpr_to_elements, rpr_from_elements,
                           deep_copy_as, walk_all, run_items_of)
```

### 10.1 What landed

| Piece | Where | Signature |
|---|---|---|
| rows and cells | `docx4j_py.wml.builders` | `tr(cells, *, widths=None, header=False)`, `tc(blocks="", *, width=None, span=None)` |
| the picture | `docx4j_py.wml.pictures` (new) | `inline_picture(rel_id, *, cx, cy, id=1, name=None, descr="", title=None, pic_id=0, pic_name=None, link=False) -> Drawing` |
| the image headers | same | `image_size(data) -> ImageInfo(width_px, height_px, dpi_x, dpi_y, format, has_density)`, `emu_for(info, *, max_width_emu=None) -> EmuSize(cx, cy, scaled)` |
| content controls | `docx4j_py.wml.sdt` (new) | `sdt(content, *, kind="RichText", tag=None, title=None, id=None, form=None, alias=None, lock=None, placeholder=None)`, `sdt_pr(**the same options)`, `sdt_property(sdt_pr, local_name, namespace=W_AND_W15)`, `sdt_kind_of(sdt_pr) -> str`, `next_sdt_id(root) -> int` |
| run properties as elements | `docx4j_py.wml.builders` | `rpr_to_elements(rpr) -> list[RPrElement]`, `rpr_from_elements(elements, *, cls=RPr)` |
| the re-typing copy | `docx4j_py.child` | `deep_copy_as(obj, cls, parent=None)` |
| the wildcard walk | `docx4j_py.traversal` | `walk_all(root, visitor, wildcard_visitor=None, *, context=None, mce="all")` |
| the run list | `docx4j_py.traversal` | `run_items_of(holder) -> list | None` |

`builders.py` grew to 730 lines, so the picture and the content control went into sibling modules
as section 3.3's deliverable allows; every public name is on `docx4j_py.wml` all the same, because
the generator's package footer now re-exports the `__all__` of **every** hand-written module in a
namespace package rather than of `builders.py` alone (`codegen/generate_el.py`'s `HAND_WRITTEN` is
the one list of what the generator does not own, and `codegen/clean.py` keeps the same files).

`BuilderError(ValueError)` carries the `code` and `hint` section 3.1 asks of every error
(`sdt.form_mismatch`, `picture.empty_extent`, `image.unsupported_format`, `rpr.unknown_property`,
…). **Phase B must re-root it** under `Docx4JError` / `ContentError` when that hierarchy exists;
deriving from `ValueError` is what keeps the existing `pytest.raises(ValueError)` call sites
working until then, and the `code` strings are meant not to change.

### 10.2 What the generated model turned out to be

Three of the five things section 3.3 describes are shaped differently here from the TypeScript
model, and two of the five helpers are therefore thinner than the CR expected.

**`w:sdtPr` is one choice list, as the CR says.** `SdtPr` has a single compound `content`
field of 30 alternatives (`rPr`, `alias`, `lock`, `placeholder`, `showingPlcHdr`, `dataBinding`,
`temporary`, `id`, `tag`, the ten kind elements, and the w14/w15 ones: `w14:checkbox`,
`w14:entityPicker`, `w15:appearance`, `w15:color`, `w15:dataBinding`, `w15:repeatingSection`,
`w15:repeatingSectionItem`, `w15:webExtensionCreated`, `w15:webExtensionLinked`). It is docx4j's
`getRPrOrAliasOrLock()` in Python, so `sdt_property` and `sdt_kind_of` are the accessors the CR
called for. They are written over `iter_children`, which reads the qualified name of each
alternative out of the field's `choices` metadata, so the two `dataBinding` entries — `w:` is
`CTDataBinding`, `w15:` is `W15CtdataBinding` — are told apart by the model rather than by a
list here. The four container classes are `SdtBlock`, `SdtRun`, `CTSdtRow` and `CTSdtCell`, each
with `sdt_pr`, `sdt_end_pr` and `sdt_content`, and the four content classes are
`SdtContentBlock`, `CTSdtContentRun`, `CTSdtContentRow` and `CTSdtContentCell`. Only `SdtBlock` is
a global element declaration, so only it has an element name of its own: `to_xml` on the other
three needs `name="{…}sdt"`, which the tests do.

**`w:rPrChange/w:rPr` is *not* an element list here.** Section 3.3 expected the base-type element
list the TypeScript model has (`CTRPrChange.RPr.egrPrBase`). xsdata generated
`CtRprChangeRPr` — and `CTParaRPrOriginal`, for `w:pPr/w:rPr/w:rPrChange/w:rPr` — with **named
fields in `EG_RPrBase` order, each one a list**, because the group is unbounded there; `RPr` and
`ParaRPr` have the same names as single values. So:

- **`rpr_to_elements` and `rpr_from_elements` are thin**, as the deliverable allowed for: a
  field-by-field copy, with the single/list difference absorbed. `RPR_BASE_FIELDS` is computed
  from the model (the fields `RPr` and `CtRprChangeRPr` share, in `RPr`'s declaration order) and
  is 51 pairs, the twelve w14 text effects included and `w:rPrChange` excluded.
- **Order is not this code's problem.** Because they are named fields, xsdata writes them in
  declaration order, which is the schema's, whatever order the caller supplies. The TypeScript
  has to sort; Python cannot get it wrong.
- `rpr_to_elements` returns `RPrElement(name, qname, value)` rather than bare property objects,
  because the value alone does not identify the element: `w:b`, `w:i`, `w:caps` and fifteen more
  are all a `BooleanDefaultTrue`. `rpr_from_elements` also accepts `(name, value)` pairs and a
  whole `w:rPr` object of any of the four shapes.

**Every run holder keeps its children under the same field name, `content`.** The TypeScript has
to know three property names (`content`, `customXmlOrSmartTagOrSdt` for `w:ins`/`w:del`,
`accOrBarOrBox` for `w:moveFrom`/`w:moveTo`), and CR-001 section 14 warned this would differ per
holder. It does not: `P`, `PHyperlink`, `RunIns`, `RunDel`, `MoveFrom2`, `MoveTo2`,
`CTSmartTagRun`, `CTCustomXmlRun`, `CTSimpleField`, `CtDir`, `CtBdo` and the four
`w:sdtContent` classes all use `content`. `run_items_of` is therefore one element-name test
(`RUN_HOLDERS`) plus a reach through `sdt_content` for a `w:sdt`, and it is keyed on element
names rather than classes so that it costs `traversal.py` no import of the model.

**`deep_copy_as` has real work to do.** `CTPPrChange.p_pr` is declared `PPrBase` and `PPr`
extends it, so `pPrChange.p_pr = deep_copy(ppr)` marshals `<w:pPr xsi:type="w:CT_PPr">`, which is
valid and is not what Word writes. `deep_copy_as(ppr, PPrBase)` copies only the fields `PPrBase`
declares — dropping `w:rPr`, `w:sectPr` and `w:pPrChange`, which a `w:pPrChange` must not hold
anyway — and the `xsi:type` and the `xsi` declaration both go. A test asserts both halves.

### 10.3 Departures from section 3.3

1. **`inline_picture` takes `title`, and that needed a schema patch.** `CT_NonVisualDrawingProps`
   in this repository's schema copy had no `title` attribute. docx4j's own `xsd/` has carried it
   since docx4j's CR-018 item 2 (ECMA-376 4th edition Part 1 20.1.2.2.8, Transitional), and it
   was the *only* difference `diff -r schemas/dml ~/git/docx4j/xsd/dml` reported, so the patch
   copies it across rather than inventing anything (`schemas/PATCHES.md` 5). The regeneration it
   caused is seven lines, `codegen/generate.sh --check` passes, and no element name moved.
2. **`inline_picture` takes `pic_id` and `pic_name` as well.** docx4j's `createImageInline` has
   two ids (`id1` for `wp:docPr`, `id2` for `pic:cNvPr`) and one `filenameHint` for both names;
   Word writes `0` for the second id and puts the file name in `pic:cNvPr/@name` while
   `wp:docPr/@name` says "Picture 1". The defaults are docx4j's behaviour (`pic_id=0`,
   `pic_name` following `name`); the keywords exist so that a caller can write exactly what Word
   writes, which is what makes the comparison against `samples/Images.docx` an exact one. `link=`
   is docx4j's `link` argument, `r:link` instead of `r:embed`.
3. **`sdt(id=None)` writes no `w:id`.** The TypeScript gives a control a random 31-bit id. That
   would make `to_xml` non-deterministic, which section 3.4 forbids ("same document, same calls,
   same bytes"), so the id is omitted unless one is given and `next_sdt_id(root)` is the way to
   get one. `next_sdt_id` is likewise deterministic — one above the highest `w:id` in the tree,
   and the lowest free id if that would overflow `ST_DecimalNumber` — where the TypeScript
   randomises until it misses. Word assigns an id of its own to a control that has none.
4. **`sdt_property`'s default namespace is `w:` *and* `w15:`** (`W_AND_W15`), where the
   TypeScript defaults to `w:` alone and makes the caller ask for both. Section 3.3 asks for the
   two, and the reason is in section 4: 3 of the 20 bindings in `samples/invoice2013.docx` are
   `w15:dataBinding`. `W_NS`, `W14_NS`, `W15_NS` and `ANY_NS` are exported for the other cases.
5. **`sdt` and `sdt_pr` also take `lock` and `placeholder`**, written between the `w:id` and the
   kind element; and `alias` is accepted as a spelling of `title`, since the element is `w:alias`
   and Word's dialog says "Title" (giving both different values raises).
6. **`tr` takes `header=`** (`w:trPr/w:tblHeader`), which section 3.3 does not mention and
   `Table.header_row_count` in section 4 needs something to have written.
7. **`tc` gives an empty cell a `w:p`.** `tbl` used not to: `tbl([[[]]])` produced a `w:tc` with
   no paragraph, which makes Word repair the document. Every existing `tbl` test passes
   unchanged; this is the one output difference and it is a fix.
8. **`walk_all` defaults to `mce="all"`** where `walk` defaults to `"resolve"`, because a caller
   that rewrites references has to reach the branch a consumer would ignore: it is written back
   on save. `wildcard_visitor` is optional, so `walk_all(root, visitor)` is "`walk` that descends
   through wildcards".
9. **`emu_for` returns `EmuSize(cx, cy, scaled)`**, a frozen dataclass with `to_dict()`, not a
   tuple (section 3.1), and takes `max_width_emu` rather than docx4j's `PageDimensions`: the
   text-column width is the caller's knowledge, and the tree layer has no `w:sectPr`. The
   arithmetic is `CxCy.scale`'s: `px / dpi * 914400` per axis, the natural size when it fits, and
   otherwise the maximum width with the height in proportion.
10. **`image_size` reports `has_density`**, so a caller can tell a real `pHYs`/JFIF density from
    the 96 dpi default rather than guessing. JPEG density is read from the `JFIF` `APP0` segment
    only (units 1 dpi, 2 dots per cm), not from EXIF, which is what docx4j's reader does too.

### 10.4 What Phase B must know

- **The error hierarchy.** Re-root `BuilderError` under `Docx4JError` / `ContentError` and keep
  its `code` strings; `hint` is already the sentence section 3.1 wants.
- **Nothing here knows about parts.** `inline_picture` takes a relationship id as a string;
  making the `ImagePart`, finding a free `/word/media/imageN.<ext>` and adding the relationship
  are Phase C's, and `scripts/acceptance.py`'s `created_with_image` is the worked example of the
  three steps in order.
- **The text column.** `emu_for(..., max_width_emu=)` needs a number Phase B can compute from
  `w:sectPr` (`pgSz/@w` minus `pgMar/@left` and `@right`, twips × 635 EMU); the acceptance
  script hard-codes A4's 5,731,510 EMU until it can.
- **Parents of single-valued fields.** A constructor cannot link them (only `ChildList` adopts),
  so every builder here calls `link_parents` on what it returns. A view that assigns
  `paragraph.p_pr = …` must do the same, or call `link_parents` afterwards.
- **`run_items_of` is structural**: it returns the live list with nothing filtered, `w:del` and
  `w:moveFrom` included, because the original view of a revision needs them. The filtering stays
  in `text_of`.
- **`sdt_kind_of` returns `"RichText"` for an untyped control** and never `"Unknown"`, which is
  section 4's rule and what `ContentControl.type` should report.
- **`to_xml` on a run-, row- or cell-form `w:sdt` needs `name=`** (only `SdtBlock` is a global
  element declaration); `wml(xml, wrapper=…)` resolves the same ambiguity on the way in —
  `"p"` gives `SdtRun`, `"tbl"` gives `CTSdtRow`, `"tr"` gives `CTSdtCell`.
- **`DelText` is still not a `Text`** (CR-001 section 14.8 point 6), so a run-level filter that
  wants both must name both.

## 11. Phase B implementation notes (2026-09-16)

Phase B is done: `Body`, `Paragraph`, `Range` and `Font` (section 3.2), the style semantics and
the other rules of section 4 that they touch, search across runs with the grapheme-safe splitting
of section 3.12, `insert_xml` and `insert_element`, the error hierarchy of section 3.1, the
Office JS subset list of section 5, the tests of section 7 and the README. The suite is **776
tests** (775 fast plus one `xfail`, 45 s without the corpus round trip, 52 s with it), against
696 at the end of Phase A; **80** of the new ones are `tests/content/`. Nothing in
`~/git/docx4j-xsdata` changed, no schema patch was needed and the model was not regenerated;
`codegen/generate_el.py` changed only in its engine footer (11.5), and the footer it now writes is
byte-identical to what is committed.

```python
from docx4j_py import create_package

pkg = create_package()
pkg.body.insert_paragraph("Hello World")
pkg.save("hello.docx")
```

### 11.1 What landed

| Piece | Where | Notes |
|---|---|---|
| the error hierarchy | `docx4j_py/model/content/errors.py` | `Docx4JError` (CR-002's `Docx4JException`, the same class) → `ContentError(code, message, hint)` → `AddressError`, `InvalidTargetError`, `StyleError`, `SpanError`, `BuilderError`; each has `to_dict()` |
| the text model | `.text_model` | `Segment`, `segments_of`, `text_of_view`, `runs_of`, `split_at`, `set_text`, `block_list_of` / `block_children_of`, `search_pattern` / `find_all`, `is_grapheme_boundary` / `snap_back` / `snap_forward` / `grapheme_clusters` |
| the styles | `.styles` | `BUILT_IN_STYLES` (171 `BuiltInStyle(style_id, name, built_in, type, stored_name)`), `WORD_STYLE_VALUES` (the 50 `Word.Style` values, equal to the TypeScript engine's list), `built_in_of`, `id_of_built_in`, `display_name_of`, `style_name_of`, `style_id_of` |
| the values | `.enums` | `Location`, `BodyLocation`, `TextLocation`, `ParagraphLocation`, `RangeLocation`, `TextView`, `AlignmentValue`, `UnderlineValue`, `BreakTypeValue` as `Literal`s, and `InsertLocation`, `Alignment`, `UnderlineType`, `BreakType` as `StrEnum`s beside them |
| the views | `.body`, `.paragraph`, `.range`, `.font` | section 3.2's members that Phase B owns, plus `Block` for a block-level child that is not a paragraph (a `Table` view is Phase C) |
| the registration | `.__init__` | `XmlPart.body` and `WordprocessingMLPackage.body`, installed on import; the parts layer imports nothing from here |
| determinism | `OpcPackage.id_seed`, `.id_generator()` | section 3.4's seedable per-package generator; a new paragraph gets a `w14:paraId` from it when the document already uses them |
| the subset list | `scripts/office_js_subset.py`, `tests/office_js_subset.json` | 24 interfaces, 203 members, derived from docx4j-core-ts's `test/office-js-subset.ts` |

`Body` is one class over **any** container with a block-level list, because in this model a
`w:body`, a `w:hdr`, a `w:ftr`, a `w:tc`, a `w:tr`, a `w:tbl` and all four `w:sdtContent` classes
keep their children under the same field name, `content` (Phase A's finding, section 10.2,
turned out to reach further than the run holders). `block_children_of` is therefore the whole of
the descent: `Body.paragraphs` walks into tables, rows, cells and every `w:sdt` form with one
three-line visitor and no per-class code, and `Body.sub(container, prefix)` is a constructor call.
The three notes parts are the exception and they cost one rule: `w:footnotes` keeps its notes in
`footnote` and `w:comments` its comments in `comment`, so a container with no `content` list
answers with its single repeated element field **when the items of that field are themselves
block containers** — which is what tells `w:footnotes` (whose `w:footnote` has a `content` list)
apart from `w:styles` (whose `w:style` has not), and is why `styles_part.body` raises
`ContentError("body.no_content")` rather than handing out a body of style definitions.

`insert_element` validates against the `XmlContext` metadata rather than a list written here: the
container's block field is looked up, its compound `elements` (30 alternatives for a `w:body`)
are the accepted element names, and the message names both halves —

```
w:body cannot hold w:r (R); it takes w:customXml, w:sdt, w:p, w:tbl, w:proofErr, w:permStart,
w:permEnd, w:bookmarkStart and 22 more (wrap a run in a w:p, or insert it into a paragraph
with paragraph.insert_xml())
```

so a container this code has never heard of validates correctly, and the accepted list cannot go
stale against the schema.

### 11.2 Departures from section 3.2 and section 4, all deliberate

1. **`MainDocumentPart.body` is now the view; the element is `body_element`.** CR-002 gave the
   part a `body` property returning the typed `w:body`. Section 3.2 wants `part.body` to be the
   `Body` view, and section 5 wants it registered from the content module, so the element kept the
   longer name and `part.contents.body` is the same object. Nothing in the repository used the old
   name.
2. **`Body.tables`, `content_controls`, `inline_pictures`, `insert_table` and the picture verbs
   are not here.** Section 4 says `Body.tables` returns `Table` views "from the first phase", and
   it does — `Table` is Phase C, so Phase B offers none rather than the elements the TypeScript
   engine handed out and had to correct. `body[3]` for a table gives a `Block(element, container)`,
   which Phase C replaces with a `Table` without changing what `body.paragraphs` reports.
3. **`Font` keeps `double_strike_through` and `style`**, which Office JS's `Word.Font` has (the
   first) and does not (the second, `w:rStyle`); both were already in CR-001's
   `apply_run_options` / `read_run_options` vocabulary, so leaving them off `Font` would have made
   the one mapping two. They are marked as extensions in the docstrings.
4. **`Font.size = 0` removes `w:sz` and `w:szCs`.** Section 3.2 does not say, but `read_run_options`
   reports `0` for a run that sets no size, and writing back what was read must not ask Word for a
   zero-point font. `apply_run_options` grew the rule (the one change to Phase A's code beyond the
   error re-rooting), which also means `r(text, size=0)` now clears rather than writes.
5. **`insert_text` on a `Body` with no paragraphs makes one.** Office JS raises; CR-003 section 3.1
   says the common call is short, and "insert text into an empty document" is the commonest call
   an agent makes first.
6. **`Range.font` splits and does not merge**, as the deliverable allows: two adjacent runs whose
   `w:rPr` ends up identical stay two runs. Word tolerates it and a `to_api_script` phase can tidy.
7. **A `Range`'s error type is `SpanError`, not `RangeError`.** Python has no builtin of that name
   and `Range` here is the view, so the error is named for what it is about. The TypeScript name is
   in its docstring.
8. **`get_text(max_chars=)` truncates and does not say so.** The dataclass that reports
   `truncated=True` (section 3.4) is Phase D's `Outline`; `get_text` returns a `str` and there is
   nowhere to put the flag until then.
9. **`paragraph.insert_xml` defaults to `location="After"`**, matching `insert_paragraph`; the
   merging behaviour section 4 asks for is on `"Start"` and `"End"`, which have to be asked for.
10. **Setting a style unmarshals the styles part; reading one never does.** Section 4 requires the
    display name to come from `w:name` "when that part is unmarshalled", and separately requires a
    `StyleError` listing the five closest names for a style the document does not define. The
    second cannot be done without reading the part, so `style_id_of(..., validate=True)` unmarshals
    it and the setter uses that; every read path passes `validate=False` and a test asserts that
    reading `paragraph.style` leaves `styles.xml` untouched. A name that resolves to a **built-in**
    style id is written as it stands whether the document defines it or not, because Word creates
    the definition when it opens the file.
    **Corrected 2026-09-17:** Word does *not* create the definition --- it renders the paragraph
    as Normal --- so a built-in style the document does not define is now defined by the setter.
    See section 14.9.
11. **`w:delText` is read, in one place.** Section 3.2's text model excludes it, and it is excluded
    — except inside the `w:del` or `w:moveFrom` that removed it, which is the only thing
    `get_text(view="original")` can be made of. A `w:delText` outside a revision still contributes
    nothing.
12. **`read_run_options` reported a parsed `w:color` wrongly**, and Phase B fixed it: `ST_HexColor`
    is a union of `auto` and `xsd:hexBinary`, so a parsed `w:color/@w:val` is `bytes` and a built
    one is the `str` the builder wrote. Both now read back as `"#RRGGBB"`. This was a CR-001 defect
    that only a view over a *loaded* document could find.

### 11.3 Grapheme clusters without a dependency (section 3.12, decided question 10)

`is_grapheme_boundary(text, index)` is `unicodedata`'s general categories and combining classes
plus the five cases they do not cover: the zero-width joiner binds both ways (which is what holds
`U+1F468 ZWJ U+1F469 ZWJ U+1F467` together), a variation selector and an emoji skin-tone modifier
never begin a cluster, two regional indicators make one flag so only every second one is a
boundary, a virama (canonical combining class 9) binds the consonant after it so `स्ते` is one
cluster, and `CR LF` is one cluster. `grapheme_clusters` uses the `regex` module's `\X` when that
module happens to be installed and this function otherwise; `regex` is **not** installed in
`.venv-fork`, so the committed tests exercise the dependency-free path.

`split_at(offset, prefer="back"|"forward")` snaps before it splits and **returns the offset it
used**, which is the piece the CR did not specify and every caller needs: `Range.font` snaps its
start backwards and its end forwards, so formatting a span always covers whole clusters.
`Paragraph.splice` deliberately does *not* snap, so `replace_text` replaces exactly what `search`
matched.

### 11.4 The Office JS subset list, and how the mapping works

`scripts/office_js_subset.py` parses `docx4j-core-ts/test/office-js-subset.ts` — the TypeScript
engine's own compile-time assignability check — rather than restating it, so the two engines
cannot drift apart in silence. It writes `tests/office_js_subset.json`: 24 interfaces, 203
members, each with its Office JS name, its Python name, `property` or `method`, `readonly`, the
CR-003 phase that owns it, whether it is an extension, and the doc comment. `--check` fails if the
committed file is out of date, and a test runs it when the sibling checkout is present.

The mapping is mechanical `snake_case` (`styleBuiltIn` → `style_built_in`, `getRange` →
`get_range`, `insertInlinePictureFromBase64` → `insert_inline_picture_from_base64`) with exactly
**two** exceptions, both of them section 3.2's and both recorded in the JSON's own `aliases`:

| Office JS | Here | Why |
|---|---|---|
| `Table.getCell(rowIndex, cellIndex)` | `cell(row_index, cell_index)` | python-docx's name for the same thing (section 3.2), and section 3.1's "no `get_` prefix" for what is a lookup |
| `InlinePicture.getBase64ImageSrc()` | `get_base64()` | its `get_bytes()` twin is what a Python caller wants (section 3.1: bytes are never only reachable through base64) |

Three further shape differences are in the JSON as data rather than as aliases. Office JS's
`SearchOptions` is an *object*; here the three options are keyword arguments of `search`, so the
test asserts they are keyword-only parameters of `search_pattern` instead of members of a class.
Office JS's collections are proxies with `items`; here they are `list`s. And Office JS's
`load`/`sync`/`context` have no counterpart at all, which is why the TypeScript file removed them
before this script ever saw it.

The test asserts that every non-extension member Phase B owns exists on `Body`, `Paragraph`,
`Range` or `Font` with the right kind, and its assertion message lists the members of later phases
still missing — **157 of them, C: 52, E: 79, F: 13, G: 13** — so a phase that lands without
touching its members is caught by the message rather than by a failure.

### 11.5 The import direction, and the one place the two layers meet

Section 5 says the parts layer never imports the content API and that `XmlPart.body` is provided
by a registration the content module performs on import. Both halves hold, and the second needed
somewhere for the registration to be triggered from: `docx4j_py/__init__.py`, which is neither
layer and has just finished importing the model both rest on, now ends with
`import docx4j_py.model.content`. It costs the engine's import — milliseconds on top of the
model's second — and `codegen/generate_el.py`'s engine footer writes it, so a regeneration keeps
it. `docx4j_py/model/content/__init__.py` imports only `errors` eagerly and reaches `body_of`
through a lazy property getter, so registering costs nothing and `docx4j_py.wml.builders` can take
`BuilderError` from `docx4j_py.model.content.errors` (whose only import is
`docx4j_py.openpackaging.exceptions`) without the views importing the builders back.

Four names joined the top-level lazy exports: `ContentError`, `Paragraph`, `Range` and `Font`.
**`Body` did not**, because `docx4j_py.__all__` already promises that name for the model's
`w:body` class, and a body is reached as `pkg.body` rather than imported.

One wart found on the way, recorded rather than fixed: `docx4j_py.wml.sdt` is both a module and
the builder that module exports, so `from docx4j_py.wml import sdt` gives whichever was bound
first — the lazy re-export if nothing has imported the module, the module if something has. It is
CR-003 Phase A's and it is not new; `from docx4j_py.wml.sdt import sdt` is unambiguous. A later
phase should decide whether the generator's package footer ought to rename such a collision.

### 11.6 What Phase D must know

- **The prefix plumbing is in.** `Body.prefix` is the address prefix (`"body"`, `"header:rId8"`,
  `"footnote:rId5"`, and whatever `sub()` is given), `Body.sub(container, prefix)` carries it into
  a cell or a control, and `Paragraph.__repr__` already prints `<Paragraph body/3 '…'>` from it.
  Phase D adds `address`, `element_at`, `paragraph_at`, `address_of` and `outline()`; it does not
  have to thread anything new through the views.
- **The ordinal path is `block_children_of` all the way down**, and the four `w:sdtContent` levels
  are already invisible to it, which is section 4's "the four `sdtContent` levels are skipped in
  paths". A path is therefore the index in each successive `block_children_of`, with no special
  case for a table, a row, a cell or a content control.
- **The id generator is on the package, not on the body.** `pkg.id_seed = 1234` fixes the sequence;
  with no seed the generator is seeded from the paragraph ids the document already carries, so two
  runs over the same document give the same new ids. Phase D's revision ids and Phase C's control
  ids should come from `pkg.id_generator()` too, and the note of section 4 stands: comment ids are
  a separate space.
- **`Paragraph.parent_table_cell` is wired and returns None** until Phase C; `Range.paragraphs`,
  `Body.view_for` and `Body.paragraph_for` are the three places a Phase C `Table` view has to be
  slotted into, and none of them is on a hot path.
- **Every mutating verb already returns what it made** (`insert_paragraph` a `Paragraph`,
  `insert_text` a `Range`, `insert_xml` and `insert_element` the views), so `ChangeReport` has
  something to report about without any signature changing.
- **`Body.get_text(max_chars=)` and `search(limit=)` are the budgets that exist**; `iter_paragraphs`
  and `iter_blocks` are lazy, so `outline(max_chars=)` and `find(limit=, context=)` can be written
  over them without materialising a list per call.

## 12. Phase D implementation notes (2026-09-16)

Phase D is done: the agent surface of section 3.4 — the three address forms, `outline()` under a
budget, `find()` with context, `describe()`, a `ChangeReport` on every mutating call, `dry_run`,
`DocumentSession`, determinism, the errors an agent can act on — with the agent scenario tests
and the token-budget test of section 7 and the README's "For agents" section. The suite is **866
tests** (865 passing plus one `xfail`; 857 of them fast, 45 s), against 776 at the end of Phase
B; **89** of the new ones are `tests/agent/`. Nothing in `~/git/docx4j-xsdata` changed, no schema
patch was needed and the model was not regenerated; `codegen/generate_el.py` changed only in its
engine footer (one name, `DocumentSession`), and the footer it writes is byte-identical to what
is committed.

```python
from docx4j_py import load

pkg = load("in.docx")
pkg.outline().to_markdown()                              # read it into a context window
hit = pkg.find("quick brown fox")[0]                     # address, offsets, snippet
pkg.paragraph_at(hit.address).insert_paragraph("New")    # edit by address
pkg.last_change.to_json()                                # what that call did
```

### 12.1 What landed

| Piece | Where | Signature |
|---|---|---|
| the three address forms | `docx4j_py/model/content/addresses.py` (610 lines) | `path_of(body, element)`, `ordinal_of(body, element)`, `address_of(body, target)`, `resolve_path`, `element_at(body, address)`, `paragraph_at(body, address=None, *, contains=None, para_id=None)`, `nearest_address`, `package_bodies`, `prefix_for_part`, `assign_para_id`, `ensure_para_ids` |
| on the views | `.body`, `.paragraph` | `Paragraph.address`, `Paragraph.ordinal`, `Block.address` / `.ordinal` (which is what `Table.address` and `ContentControl.address` are until Phase C), `Body.address_of`, `Body.element_at`, `Body.paragraph_at`, `Body.outline`, `Body.find`, `Body.range_of`, `Body.text_budget`, `Body.ensure_para_ids` |
| the results | `.reports` (1,022 lines) | `Outline(entries, headers, footers, stats, truncated)`, `OutlineEntry(address, para_id, ordinal, kind, style_id, level, text, chars, truncated, rows, cols, children)`, `OutlineSection(prefix, part_name, entries)`, `OutlineStats(paragraphs, tables, words, chars, comments, tracked_changes, skipped)`, `SearchHit(address, para_id, ordinal, start, end, match, snippet, before, after)`, `ChangeReport(operation, addresses, moved, created_para_ids, text_before, text_after, parts_touched, at)`, `TextExcerpt(text, chars, truncated)` |
| the recorder | `.reports` | `recording(body, operation)`, `ChangeRecorder`, `NULL_RECORDER`, `moved_by_insert`, `moved_by_delete`, `container_prefix` |
| `describe()` | `.describe` (452 lines) | `Description(styles, page, parts, headers, footers, custom_xml, authors, tracking_on, skipped, application, created, modified)`, `StyleInfo(id, name, kind, built_in, in_use)`, `PageSetup(width_pt, height_pt, orientation, margins)`, `PartInfo(name, content_type, kind, unmarshalled)` |
| `dry_run` | `.trial` (296 lines) | `dry_run(package)`, `TrialPackage`, `TrialPart` |
| the package's half | `.__init__`'s `register()` | `pkg.outline()`, `pkg.describe()`, `pkg.element_at()`, `pkg.paragraph_at()`, `pkg.find()`, `pkg.bodies()`, `pkg.dry_run()`; `pkg.changes`, `pkg.last_change` and `pkg.assigns_para_ids` are on `OpcPackage` itself, because they are state rather than behaviour and need no import from this layer |
| the session | `docx4j_py/model/sessions.py` (362 lines) | `DocumentSession(*, idle_timeout=900, max_open=32)` with `open`, `add`, `get`, `use`, `lock_for`, `save`, `close`, `close_all`, `handles`, `documents`, `sweep`, `__enter__`/`__exit__`, `__len__`, `__contains__`; `OpenDocument(handle, package, source, lock, last_used)` |
| the top-level name | `codegen/generate_el.py`'s `ENGINE_EXPORTS` | `from docx4j_py import DocumentSession` — the one name a server imports rather than reaches through a package |

The **prefix plumbing of section 11.6 was enough**, as it promised: `Body` gained addresses
without threading anything new through the views, and `path_of` is `block_children_of` walked
*upwards* through the parent pointers, so an address costs the nesting depth rather than the
document. A level whose block list does not hold the child contributes no index, which is how the
four `w:sdtContent` classes stay invisible to a path without being named anywhere — the same
trick that made Phase B's descent one visitor.

### 12.2 Departures from section 3.4, all deliberate

1. **`outline()` takes a `limit`, default 300, and section 3.4 does not mention one.** It had to:
   section 7 asks for a stated size at the default budgets, and a 200-page document has 2,200
   blocks, which is 380 KB of JSON at any per-entry size worth having. `limit=None` asks for all
   of them and `stats` counts the whole body either way, so an agent reading a truncated outline
   still knows how big the document is and can ask for more. `DEFAULT_ENTRY_LIMIT` is one
   constant and a test pins it.
2. **The notes parts' address prefixes lost their relationship id.** Phase B's `_prefix_for` gave
   a footnotes part `footnote:rId5`; section 3.4's own examples are `footnotes/1/0` and
   `comments/2/0`, and there is at most one of each part, so the id said nothing. Headers and
   footers keep theirs (`header:rId3`, `footer:rId5`) because there may be several. One Phase B
   test changed.
3. **A created document always stamps `w14:paraId`; a loaded one decides for itself.** Section
   3.4 asks for exactly this ("and always in a created document"), and it needed somewhere to
   put the decision: `pkg.assigns_para_ids` is `None` for "as the document does", and
   `create_package` sets it True. Phase B's test that a new document's paragraphs have no paraId
   became two tests, one per half of the rule.
4. **The "document already uses them" test is per body, not per package.** Looking at every part
   to collect the ids in use would unmarshal the headers, the footers and the notes of a document
   that only ever had its body edited, and CR-002's promise is that an untouched part is written
   back byte for byte. The ids in use are cached on the package per address prefix, which also
   stops a loop of inserts being quadratic. Two parts of one document colliding on a 31-bit id is
   not a risk worth the promise.
5. **`describe()` reads bytes with lxml and unmarshals nothing**, which is the choice section 3.4
   offered and preferred. Every part it reads — styles, settings, `docProps`, the comments part,
   the custom XML parts — goes through `part.xml` (the source bytes for a part nobody has
   touched) and `etree.fromstring`. The **one** exception is the main document part, whose tree
   is used when it is already unmarshalled: a caller with a `body` has unmarshalled it anyway,
   and re-marshalling two thousand paragraphs to count their style references would be absurd.
   A test asserts that describing a document leaves every part byte for byte and marks nothing
   for re-marshalling.
6. **`StyleInfo.name` is the display name, not the stored `w:name`.** Word stores `heading 1` and
   shows `Heading 1`; `paragraph.style` takes and reports the display name (section 4), so
   `describe()`'s list is in the same vocabulary as the setter an agent will call next.
7. **`Description`, `StyleInfo`, `PageSetup` and `PartInfo` live in `.describe`, and `dry_run` in
   `.trial`**, where section 5 puts the whole agent surface in `.addresses` and `.reports`. Two
   more modules of 450 and 300 lines rather than one of 1,800; every name is exported from
   `docx4j_py.model.content` all the same, as Phase A did when `builders.py` grew (section 10.1).
8. **`SearchHit` carries `ordinal` and `match` as well as section 3.4's list.** `address` is the
   paraId when there is one, so without `ordinal` a tool result would not say *where* the hit is
   in a document Word has not stamped; and `match` saves a server slicing `snippet` to find out
   what actually matched. `hit.range(body)` and `body.range_of(hit)` both convert back, and the
   conversion goes through the **address**, so a hit that has been through JSON and a tool call
   still works.
9. **`find()` is on `Range` too**, not only on `Body` and `Paragraph`, because `search` is.
10. **`DocumentSession.save` requires `overwrite=True` to write over the file the document was
    opened from.** Section 3.4 says `save(handle, path=None)`; the first version took None to
    mean "the source", and the first test written against it overwrote a corpus sample. That is
    docx4j-mcp's `overwrite: true` and the reason it exists, so it is the rule here: no target is
    the bytes, a target is that path, and the source needs asking for.
11. **`DocumentSession.use(handle)` is the way to hold the lock**, beside `get(handle)`, which
    section 3.4 does not mention. `get` returns the package and releases the lock, which is right
    for a read; an edit that must be atomic against another tool call needs the lock for its
    whole length, and a context manager is how Python says that.
12. **`SpanError`'s "where to split" is a method nothing calls yet.**
    `Range.holder_boundaries()` returns the offsets at which a span enters or leaves a
    `w:hyperlink`, a run-level `w:sdt`, a `w:ins` or another run holder, and
    `Range.require_one_holder(operation)` raises naming them. Phase D has no operation that needs
    a single holder; Phase C's range-level `insert_content_control` and Phase G's
    `insert_comment` do, and section 3.4 asks for the error now. It is tested directly rather
    than through a caller.

### 12.3 The budgets, measured

The token-budget test builds section 7's 200-page document with the Phase A builders — 2,000
paragraphs (a `Heading1` every fortieth), 20 three-by-three tables, 2,180 paragraphs and 2,200
blocks in all (2,020 of them the body's own), built in 0.05 s — and measures the JSON a tool would return:

| call | bytes of UTF-8 JSON | budget |
|---|---:|---:|
| `outline().to_json()`, defaults | **53,352** | 64 KB |
| the same, every paragraph carrying a `w14:paraId` | **60,804** | 64 KB |
| `outline(headings_only=True).to_json()` | **6,469** (7,698 with paraIds) | 8 KB |
| `outline(headings_only=True).to_markdown()` | 640 | — |
| `find(limit=20)`, `to_dict()` each, at `context=40` | **4,143** | 8 KB |
| `outline(limit=None).to_json()` | 389,778 | — (the honest whole) |

Three things make the default fit. `to_dict()` leaves out what is None or empty, which is worth
about 25% on a body of plain paragraphs. A table's `text` is its **first row** rather than its
whole content (`"Region | Quarter | Total"`), which is the preview an agent chooses an address
from and costs one row. And `limit` cuts the entries while `stats` still counts everything, so
the result says `paragraphs: 2180, truncated: true` over 300 entries rather than lying by
omission. The margin is thinnest on `headings_only` with paraIds — 7,698 of 8,192 — which is
what a 50-heading document costs; a document with a hundred headings needs `limit=`.

### 12.4 What a `ChangeReport` costs, measured

Recorded on every mutating call, as decided question 4 requires, and measured against the same
call with the recorder switched off:

| | |
|---|---:|
| `insert_paragraph` on a loaded document | **38.8 µs** |
| the same, with the report | **43.0 µs** |
| the report's share | **≈ 4 µs, 11%** |
| the recorder alone (construct, three notes, `finish`) | 2.0 µs |
| one stored `ChangeReport` | 96 bytes plus its tuples |

The first version cost **47 µs**, not 4, and the reason is worth recording: `change.touched(view)`
asked `address_of` for the address, which for a paragraph with no paraId scans its container for
the element's index — so a loop of two thousand inserts was quadratic. An insert already **knows**
the index it chose, so `ChangeRecorder.active` now lets a verb that can build the address cheaply do so, and `container_prefix(body, container)` gives it the prefix (free for the body's own list,
the container's own ordinal otherwise). A test asserts that the last five hundred of two thousand
inserts take no more than four times what the first five hundred took.

`moved` is the one field that is not a few values: it lists every ordinal in the **touched
container** that shifted, so inserting at the start of a 200-block body reports 207 pairs.
Appending — the default location, and the common call — reports none at all, and the cost is
`O(blocks after the insertion point)` in one container rather than anything document-wide. A test
pins both halves.

### 12.5 `dry_run`, and what it cannot undo

`pkg.dry_run()` yields a `TrialPackage`: a package-like object that copies a part's tree with
CR-001's `deep_copy` the first time the trial asks for that part's body, and answers `body`,
`outline`, `describe`, `element_at`, `paragraph_at`, `find`, `bodies` and `dry_run` over the
copies. Those seven have to be spelled out rather than left to `__getattr__`, because the real
package has them too and delegating would answer about the real document — the one wart in an
otherwise mechanical wrapper. `TrialPart` keeps the original as `_wrapped`, which is why a trial
header still reports `header:rId8`: `prefix_for_part` reads the wrapped part's class.

The limits, in the module's docstring and in the README:

- A part the real package has **not** read is unmarshalled by the trial's first look at it, and
  that marks it for re-marshalling on the *real* package. A dry run over `pkg.body` after
  `pkg.body` has been read costs a `deepcopy` of `w:document` and nothing else.
- **Parts added during a trial are discarded with it, and cannot be un-added.** Phase D adds
  none; Phase C's `insert_inline_picture` would add an `ImagePart` to the real package's part map
  — the trial shares it — and the docstring of anything that adds a part must say so.
- `trial.save()` is refused, with a hint saying to leave the block and make the calls again.
- The trial's id generator is seeded from the real package's, so the paraIds a trial allocates
  are the ones the commit that follows will allocate. A test asserts it.

### 12.6 Determinism, and what "the same bytes" needed

`test_the_same_seed_and_the_same_calls_give_the_same_bytes` runs eleven calls over
`2010-sample1.docx` twice and compares the saved bytes; it also compares the `ChangeReport`s,
minus their timestamps. Two things had to hold that did not follow from Phase B. The ids in use
are cached per body, so the generator is derived from the same material on both runs whatever
order the calls come in; and `ensure_para_ids` walks in document order, so a legacy document
stamped twice gets the same ids. A created document is **not** byte-reproducible across runs and
this test does not pretend otherwise: `create_package` writes `dcterms:created` and
`dcterms:modified` as the current time (CR-002 section 12.8), which is a property of the
document, not of the agent surface.

### 12.7 What Phase K (markdown with addresses) needs

- **`to_markdown(addresses=True)` has its address already.** `paragraph.address` is the paraId
  when there is one and the ordinal otherwise, which is exactly what section 3.5 wants in the
  `<!-- body/3 -->` comment, and `Body.element_at` accepts it back. Emit `paragraph.address`
  rather than `paragraph.ordinal`, so that a model editing markdown and writing back by address
  is not defeated by an insert.
- **`Outline.to_markdown()` is not `Body.to_markdown()`** and should not grow into it. The
  outline's markdown is a nested list of *entries* under a budget; section 3.5's is the document's
  content with its runs' formatting. `heading_level_of(element)` — `w:outlineLvl + 1`, else a
  `HeadingN` style — is the one piece worth sharing, and it is exported.
- **`max_chars=` on `to_markdown` should return a `TextExcerpt`-shaped answer** or say in its
  docstring that it truncates silently, as `get_text` does. `TextExcerpt(text, chars, truncated)`
  is there for the first.
- **`insert_markdown` chooses styles from `describe()`**, as section 3.5 says, and
  `Description.style_names(kind="paragraph", in_use=True)` is the call: it is over the styles the
  document *defines*, with `in_use` from docx4j's `stylesInUse`, and it costs no unmarshalling.
- Every `insert_markdown` must open one `recording(body, "insert_markdown")`, so that a fragment
  of twenty blocks is one `ChangeReport` and not twenty. The nested verbs are no-ops inside it
  already.

### 12.8 What Phase C needs

- **`Table.address` and `ContentControl.address` are the ordinal**, which is what `Block.address`
  already returns; when the views land, `Body.view_for` is the one place to change and the
  addresses do not move, because a path is `block_children_of` all the way down and a table's
  rows and cells are already indices in it (`body/4/0/1/0` is table, row, cell, block).
- **`outline()` already reports `rows`, `cols` and a first-row preview** by walking the tree; a
  `Table` view should be slotted into `_table_shape` rather than duplicated beside it.
  `_is_row` accepts a `w:tr` wrapped in a row-level `w:sdt` or `w:customXml`, which is the
  OpenDoPE repeat of section 4.
- **Anything that adds a part must say what a `dry_run` does with it** (12.5), and take its ids
  from `pkg.id_generator()` so that section 3.4's determinism holds for image part names and
  relationship ids as it now does for paraIds.
- **Every new mutating verb opens one `recording(...)`** and, if it inserts at a known index,
  reports the address from that index rather than through `address_of` (12.4).
- `Range.require_one_holder("insert_content_control")` is written and tested; call it.

## 13. Phase K implementation notes (2026-09-17)

Phase K is done: markdown out with addresses and markdown in (section 3.5), the tests of section
7, acceptance artefact 5 and the README's "Markdown, coarse and fine". The suite is **941 tests**
(940 passing plus one `xfail`; 931 of them fast, 49 s, and 59 s for the whole), against 866 at the
end of Phase D; **75** of the new ones are `tests/content/test_markdown.py` (59),
`tests/agent/test_markdown_workflows.py` (14) and the two `KEEP` tests in `tests/test_codegen_el.py`.
Nothing in `~/git/docx4j-xsdata` changed, no schema patch was needed and the model was not
regenerated. One dependency joined `pyproject.toml`: `markdown-it-py>=3.0`, for `insert_markdown`
only, imported on the first call (decided question 6).

```python
from docx4j_py import load

pkg = load("in.docx")
markdown = pkg.to_markdown(addresses=True)          # read it, with a handle on every block
pkg.paragraph_at("body/11").insert_paragraph("Two tables follow.", location="After")
pkg.body.insert_markdown("## Appendix\n\n- one\n- two\n")   # or write whole blocks
```

### 13.1 What landed

| Piece | Where | Signature |
|---|---|---|
| markdown out | `docx4j_py/model/markdown/export.py` (1,037 lines) | `body_markdown(body, *, addresses=False, view="accepted", max_chars=None, footnotes=True)`, `markdown_budget_of(body, max_chars=None, ...) -> TextExcerpt`, `paragraph_markdown(paragraph, *, addresses=False, view="accepted")`, `table_markdown(element, context=None, **options)`, `address_comment(address, indent="")`, `escape(text)`; `ADDRESS_COMMENT`, `MarkdownViewValue` / `MarkdownView`, `CODE_STYLE_IDS`, `MONOSPACE_FONTS` |
| markdown in | `docx4j_py/model/markdown/importer.py` (912 lines) | `blocks_for(body, markdown, recorder) -> (elements, parts touched)`, `ensure_style(package, style_id, *, touched=None, defined=None)`, `style_ids_of(part) -> set[str]`, `parser()`; `STYLE_IDS`, `CUSTOM_STYLE_XML` |
| the one verb | `docx4j_py/model/markdown/__init__.py` (111 lines) | `insert_markdown_into(body, markdown, *, location="End", target=None) -> list[Paragraph \| Block]`, and every public name re-exported |
| on the views | `.body`, `.paragraph` | `Body.to_markdown`, `Body.markdown_budget`, `Body.insert_markdown`, `Paragraph.to_markdown`, `Paragraph.insert_markdown` |
| on the package | `.content.__init__`'s `register()` | `pkg.to_markdown()`, `pkg.markdown_budget()`, `pkg.insert_markdown()` |
| on a trial | `.trial` | `TrialPackage.to_markdown` / `markdown_budget` / `insert_markdown`, and its own `style_definitions_part` and `numbering_definitions_part` |
| nothing dropped silently | `.reports` | `ChangeReport.warnings`, `ChangeRecorder.warn(message)` |
| the regeneration guard | `codegen/clean.py`, `tests/test_codegen_el.py` | `KEEP` gains `"model"`; two tests assert that every tracked hand-written path under `docx4j_py/` is covered by `KEEP` and that nothing `KEEP` names is missing |

The behavioural oracle is Java docx4j's `docx4j-markdown`. `WmlToMarkdown`'s decisions are kept:
headings from the effective outline level and **before** the numbering test (a built-in `Heading`
style can carry a legacy `w:numPr`); emphasis wrapped round a *run* of equally formatted text
rather than round each `w:r`; a header row's bold is convention, not markup; `w:gridSpan` padded
with empty cells and a `w:vMerge` continuation left empty, because GFM has no spans; a field's
cached result kept and its instruction dropped; a code block from consecutive `SourceCode`
paragraphs. `MarkdownToWmlVisitor`'s are kept too: the same style ids, the nine-level
`w:abstractNum` built from a scanned per-depth signature, a bullet-only signature shared and any
ordered list given its own `w:num` so it restarts, `w:contextualSpacing` for tightness, a
follow-on paragraph in a list item indented rather than numbered, and a quote winning over a list.

### 13.2 Departures from section 3.5, each deliberate

1. **`view="markup"` is CriticMarkup, where Java's `MARKUP` policy is `~~strikethrough~~`.**
   Section 3.5 asks for `{++...++}` / `{--...--}` and `{>>...<<}`, and it is right to: Java's
   deletion markup is indistinguishable from a real `w:strike`, so a model reading it cannot tell
   an author's formatting from a reviewer's edit. Insertions are `{++...++}`, deletions and
   `w:moveFrom` are `{--...--}`, and a `w:commentReference` becomes `{>>the comment text<<}` after
   the run that carries it. `{==...==}` (CriticMarkup's highlight) is **not** written: a comment
   range's start and end are separate elements and pairing them is Phase G's job, so the comment
   is attached at its reference and the highlight is left for that phase.
2. **The address comment is on its own line before the block, at the block's own indentation.**
   Section 3.5 shows `<!-- body/3 -->` without saying where, and the two candidates are not
   equal. A trailing comment is cheaper in tokens but cannot be put on a table without adding a
   cell; an own-line comment is uniform across every block kind, which is what was asked for. The
   cost is recorded rather than hidden: **an addressed export is for reading and addressing, not
   for feeding back through `insert_markdown`**, because in CommonMark an HTML-comment line
   between two list items ends the list. That is fine, because the two workflows are separate ---
   the coarse one never asks for addresses. `ADDRESS_COMMENT` is the committed regex
   (`^[ \t]*<!--\s(?P<address>\S+)\s-->$`, multiline) and a test asserts that `Body.element_at`
   accepts everything it yields.
3. **An empty paragraph keeps its comment and nothing else.** Markdown has no empty paragraph and
   Java drops them; but dropping one under `addresses=True` would make a block unaddressable from
   the markdown, so the comment line stays on its own.
4. **Formatting is read direct, not effective.** CR-002 Phase B's `PropertyResolver` does not
   exist, so where Java compares a run's *effective* `w:rPr` against its paragraph style's
   baseline, this reads the run's own `w:rPr`. Section 6 allows exactly this. The visible
   difference is that a `Heading 1` whose style is bold does **not** come out as `# **Title**`
   here either (its runs carry no `w:b`), but a document that sets `w:b` directly on a heading's
   runs will, where Java would cancel it against the baseline. A test to flip belongs with the
   `PropertyResolver`.
5. **`in_use=True` is *not* the filter on `describe()`'s style list.** Section 12.7 suggested
   `Description.style_names(kind="paragraph", in_use=True)`. That is wrong for the job: a styles
   template defines `Heading 1` without ever having used it, and `in_use` is docx4j's
   `stylesInUse`, which reads the main document part's references. The choice is over every style
   the document **defines** — read from the styles part's bytes with lxml by `style_ids_of`, so a
   fragment whose styles are all there unmarshals nothing — falling back to `describe()`'s
   display names when an id does not match, and to `ensure_style` when neither does.
6. **`Paragraph.insert_markdown` accepts `"Start"` and `"End"` as well as `"Before"` and
   `"After"`.** Section 3.5's signature lists only the last two, but section 4's paragraph-level
   merge rule ("a fragment of exactly one `w:p` has its runs merged into the paragraph, as Word's
   paste does") has nowhere to live otherwise. `"After"` stays the default, so the short call is
   unchanged, and the merge behaviour is `insert_xml`'s, verbatim: it must be asked for.
7. **An image is never fetched, and becomes a link rather than its bare alt text.** docx4j-mcp's
   posture (and Java's `DefaultMarkdownImageHandler`, which declines a remote URL): an agent must
   not be able to make the library open a socket. The alt text becomes the link's text and the
   destination its target, so nothing in the markdown is lost, and the report's `warnings` say so
   for every image. Embedding a *local* file is Phase C's `insert_inline_picture`, and this should
   call it when it exists.
8. **`ChangeReport` gained a `warnings` field.** Section 3.5 says "nothing may be dropped
   silently" but the report had nowhere to say what was. A field on the frozen dataclass, left out
   of `to_dict()` when empty, was cheaper than a second result type and is what a tool returns
   anyway. `ChangeRecorder.warn` is its one writer.
9. **The content layer reaches the markdown module through a function-level import.** Section 5's
   rule is that `docx4j_py.model.markdown` imports the content layer and never the reverse, and at
   *module* level that holds exactly. But `body.to_markdown()` has to work without the caller
   having imported anything, and the registration trick that gives `XmlPart` its `body` cannot be
   used here because `Body` is itself lazily imported. So `Body.to_markdown`, `Body.markdown_budget`,
   `Body.insert_markdown`, `Paragraph.to_markdown` and `Paragraph.insert_markdown` are five
   two-line methods whose bodies import `docx4j_py.model.markdown`. No module-level cycle exists in
   either direction, `tests/openpackaging/test_threads_and_import.py` still passes, and
   `import docx4j_py` does not import the markdown package at all.
10. **The trial got two more spelled-out parts.** `insert_markdown` *writes* to `styles.xml` and
    `numbering.xml`, so `TrialPackage.style_definitions_part` and `.numbering_definitions_part`
    now return the trial's copies, as `main_document_part` does. Without them a dry run left the
    style it added on the real document, which is not what 12.5 promises. A part the trial
    **creates** still cannot be un-created: a trial of a fragment with a list leaves an empty
    `numbering.xml` in the real package (and its `[Content_Types].xml` entry and relationship),
    and what the trial wrote into it goes with the copy. A test pins both halves.
11. **One `MarkdownIt` serves the process.** A parser per call cost 600 µs of the 800 a
    one-paragraph fragment took. A `MarkdownIt` keeps no per-parse state — the block and inline
    states are made inside `parse` — so it can be shared where CR-001 section 14.7's `ParserConfig`
    could not. `parser()` is the accessor and the place the import happens.
12. **`tests/agent/test_markdown.py` is `test_markdown_workflows.py`.** pytest's prepend import
    mode refuses two test modules with the same basename in directories that have no `__init__.py`,
    and `tests/` has none by design (every file there does `from conftest import ...`).

### 13.3 The numbers, measured

The 200-page document is section 7's fixture, unchanged: 2,000 paragraphs with a `Heading1` every
fortieth, 20 three-by-three tables, 2,180 paragraphs and 2,200 blocks.

| call | |
|---|---:|
| its markdown | **208,172 characters** (208,172 bytes of UTF-8) |
| `to_markdown()` | **7 ms** |
| `to_markdown(addresses=True)` | 50 ms (245,442 characters) |
| `markdown_budget(16 KB)` | 8 ms |
| `get_text()`, for comparison | 9 ms |
| `outline()`, for comparison | 23 ms |
| `insert_markdown` of all 208 KB | **113 ms**, 2,020 blocks |
| of which markdown-it's own parse | 28 ms |
| `insert_markdown` of one paragraph | 205 µs |
| `insert_paragraph`, for comparison | 27 µs |
| `import markdown_it` | 17 ms, and **not** loaded by `import docx4j_py` (656 ms, unchanged) |

Reading is cheaper than the outline, which is the right way round: markdown *is* the cheap read.
`addresses=True` costs seven times as much, because every block asks `address_of` for its address
and a paragraph without a `w14:paraId` is an upward walk — the same cost 12.4 measured, and the
same fix would apply (a renderer that knows the index it is at could build the address itself);
50 ms for a 200-page document did not justify the complication. Writing is an order of magnitude
dearer than the equivalent verb, and three quarters of that is this code rather than the parser:
a `w:rPr` per run, a `w:pPr` per paragraph and a style lookup per styled block.

### 13.4 The limits

- **Math is out of scope.** Java's module converts OMML to LaTeX and back (`docx4j-markdown`'s
  CR-006); an `m:oMath` here contributes nothing to the markdown, and `$...$` in markdown is
  text. A later phase can port `OmmlToLatex` / `LatexToOmml`; nothing in this design is in its way.
- **GFM footnote *import* is out of scope**, and the decision was the dependency: `markdown-it-py`
  has no footnote rule, `mdit-py-plugins` is the only reasonable way to get one, and section 3.5
  allows exactly one dependency. Doing it by hand means a block rule *and* an inline rule *and* a
  definition collector, which is not "a few lines". So `[^1]` stays literal text on the way in,
  while footnotes are exported properly. A footnotes part is written by nothing in this phase.
- **Export-only constructs**: task list items (`- [x]`), YAML front matter, a fence's info string
  (` ```python ` comes back as ` ``` `), indented code blocks as distinct from fenced ones,
  reference-style links, and inline HTML. Java carries the first two; both would need
  `mdit-py-plugins`.
- **A loose list item's follow-on paragraph is not reattached on export.** Java appends a
  `ListParagraph`-styled paragraph with no `w:numPr` to the open list item; here it closes the
  list and becomes a plain paragraph. The import writes such paragraphs (indented, unnumbered), so
  a list with multi-paragraph items does not survive a coarse round trip as one list. It is a
  handful of lines in `_render_blocks` and belongs with Phase H, which owns lists.
- **Escaping is narrow and hand-written**, because there is no commonmark renderer to delegate to:
  `\`, `` ` ``, `*`, `_`, `[`, `]`, `<`, `>` inline, and a leading `#`, `>`, `+`, `-`, `=`, `|` or
  `N.` at the start of a rendered paragraph. It is deliberately not exhaustive; a paragraph of raw
  HTML-looking text will round-trip, a pathological one may not.
- **`mc:AlternateContent` and text boxes** contribute nothing, as they do to `Body.text`
  (decided question 8).
- **Headers, footers and endnotes** are not in `pkg.to_markdown()`: Java's exporter leaves them
  out too, and `header_part.body.to_markdown()` renders one when a caller wants it.
- The addressed export is not re-importable as markdown (13.2 item 2).

### 13.5 What Phase C needs

- **`Table.to_markdown()` hangs on `table_markdown(element, context)`**, which already takes the
  element and any context (a `Body`, a renderer context, or nothing). Add the method; do not
  duplicate the renderer, and in particular do not re-derive `_rows_of` / `_cells_of`, which
  already unwrap a row- or cell-level `w:sdt` as section 4 requires.
- **`insert_markdown` builds its tables with the Phase A `tbl` / `tr` / `tc` builders and sizes
  the grid from `w:sectPr`**, which is what `insert_table` is specified to do; when `insert_table`
  lands, `_Importer.table` should call it rather than keep its own copy of the sizing, and
  `writable_width()` is the one function to move.
- **An image should become a real `InlinePicture` when the destination is a local file**, through
  Phase C's `insert_inline_picture`. The remote case stays a link, always (13.2 item 7).
- `ContentControl` views change nothing here: the renderer descends through every `w:sdt` form
  already, because `block_children_of` does.

### 13.6 What Phase H needs

- **The list renderer is `_OpenList` in `export.py`**, which numbers items itself from the
  numbering part's `w:numFmt` and `w:start`, as section 6 says it must until the `Emulator` lands.
  When `ListItem.list_string` exists, the marker should come from it, and the four format families
  this does not distinguish (`lowerLetter`, `lowerRoman`, `upperLetter`, `upperRoman` all render
  as `N.`) come right for free.
- **A run of list paragraphs is one markdown block**, broken by any non-list paragraph and by a
  different top-level `w:numId`. That is Java's rule and it is why four list paragraphs separated
  by empty ones each restart at `1.` (the `tests/fixtures/lists.docx` test pins it). Phase H should
  decide whether a `List` view makes the "loose item's follow-on paragraph" rule of 13.4 worth
  implementing.
- **`_Numbering` in `importer.py` is docx4j's `ImportNumbering`**, including its per-depth
  signature scan and the "bullet-only lists share one `w:num`" rule. A `List` API should create
  definitions through it rather than beside it, and its id allocation (the next free
  `w:abstractNumId` and `w:numId` above the document's own) is what keeps section 3.4's
  determinism.

*Done 2026-09-17, section 18: the markers come from the emulator (so the four items of
`lists.docx` are 1 2 3 4, which is what Word paints), the loose item's rule of 13.4 is
implemented, and the part creation and the two allocators moved into
`model/content/lists.py`, which `_Numbering` now calls. Section 18.3 also records two things the
real numbers made visible in the renderer and one gap they closed: a trial that creates a
numbering part now un-creates it.*

## 14. Phase C implementation notes (2026-09-17)

Phase C is done: `Table`, `TableRow`, `TableCell` and `InlinePicture` with the header readers of
Phase A, `insert_ooxml` over a flat OPC `pkg:package`, the `ContentControl` reads and `delete`,
the tests of section 7 and acceptance artefact 6. The suite is **1,011 tests** (1,010 passing
plus one `xfail`; 1,002 of them fast, 53 s, and 62 s for the whole), against 941 at the end of
Phase K; **71** of the new ones are `tests/content/test_table.py` (20), `test_picture.py` (14),
`test_ooxml.py` (13), `test_controls.py` (15) and `tests/agent/test_tables_and_pictures.py` (9).
Nothing in `~/git/docx4j-xsdata` changed, no schema patch was needed, the model was not
regenerated and `codegen/generate_el.py` did not change at all: every Phase C name is reached
through `docx4j_py.model.content`, so `ENGINE_EXPORTS` gained nothing.

```python
from docx4j_py import load

pkg = load("in.docx")
table = pkg.body.insert_table(3, 2, values=[["Name", "Value"]], style="TableGrid")
table.cell(1, 1).paragraphs[0].insert_text("120")
pkg.body.insert_inline_picture(png_bytes, width=180, alt_text_description="A pangolin")
pkg.body.insert_ooxml(package_xml)          # Word's own clipboard format
```

### 14.1 What landed

| Piece | Where | Signature |
|---|---|---|
| the tables | `docx4j_py/model/content/table.py` (896 lines) | `Table(element, container, parent_body)` with `row_count`, `rows`, `values` (get and set), `style` / `style_id` / `style_built_in`, `header_row_count` (get and set), `text`, `address`, `ordinal`, `parent_table_cell`, `cell(row_index, cell_index)`, `add_rows(row_count=1, *, location="End", values=None)`, `delete_rows(row_index, row_count=1)`, `column_widths()`, `column_widths_twips()`, `insert_rows`, `delete()`, `to_markdown()`, `get_xml()`, `to_dict()`; `TableRow` (`row_index`, `cell_count`, `cells`, `values`, `is_header`, `insert_rows`, `delete`); `TableCell` (`body`, `paragraphs`, `tables`, `text`, `value`, `row_index`, `cell_index`, `parent_row`, `parent_table`, `width`, `column_width`, `insert_paragraph`, `insert_text`) |
| the shared row walk | `.text_model` | `rows_of(table)`, `cells_of(row)` → `[(element, the live list holding it)]`, row- and cell-level `w:sdt` / `w:customXml` unwrapped |
| the sizing | `.table` | `writable_width(body) -> int` (twips), `insert_table_into(...)`, `cell_of(value, body)` |
| the pictures | `docx4j_py/model/content/picture.py` (601 lines) | `InlinePicture(element, run, paragraph)` with `width` / `height` (points, get and set), `alt_text_description`, `alt_text_title`, `image_format`, `rel_id`, `inline`, `image_part`, `get_bytes()`, `get_base64()`, `delete()`, `get_xml()`, `to_dict()`; `add_image(body, data, *, width, height, alt_text_description, alt_text_title, name) -> NewPicture`, `free_image_name`, `next_drawing_id`, `writable_width_emu`, `pictures_of`, `note_added_part` |
| the controls | `docx4j_py/model/content/controls.py` (613 lines) | `ContentControl(element, container, parent_body)` with `type`, `form`, `tag`, `title`, `id`, `text`, `paragraphs`, `tables`, `content_controls`, `inline_pictures`, `address`, `body()`, `parent_paragraph()`, `get_range(location="Whole")`, `search`, `insert_text`, `insert_paragraph`, `delete(*, keep_content=True)`, `get_xml()`, `to_dict()`; `controls_in`, `controls_in_paragraph`, `parent_control_of` |
| the paste | `docx4j_py/model/content/ooxml.py` (469 lines) | `content_of(ooxml, *, target=None, package=None)`, `is_flat_opc`, `rewrite_relationship_ids`, `REL_ATTRIBUTES`, `insert_ooxml_into_body` / `_paragraph` / `_range` |
| flat OPC, read | `docx4j_py/openpackaging/stores.py` (+89 lines) | `FlatOpcStore.parse(source) -> FlatOpcStore`, a `MemoryPartStore` subclass; `FlatOpcStore.NAMESPACE` |
| on the views | `.body`, `.paragraph`, `.range` | `Body.tables` / `content_controls` / `inline_pictures` / `insert_table` / `insert_inline_picture` / `insert_inline_picture_from_base64` / `insert_ooxml`; `Body.view_for` hands out `Table` and `ContentControl`; `Paragraph.parent_table_cell` / `parent_content_control` / `content_controls` / `inline_pictures` / `insert_inline_picture` / `insert_inline_picture_from_base64` / `insert_ooxml`; `Range.insert_ooxml` |
| the trial's undo log | `.trial` | `TrialPackage.note_added_part(part, relationship, source, *, added_content_type=True)`, `TrialPackage.discard_added_parts()` |
| the outline | `.reports` | `_table_shape` is now `rows_of` / `cells_of`; `_is_row` is gone |

`Body.view_for` was the **one** place section 12.8 said had to change, and it was: a path is
`block_children_of` all the way down, so `body/4/0/1/0` meant table, row, cell, block before the
views existed and means the same now. Two Phase B tests that asserted `Block` for a `w:tbl`
became `Table`; nothing else moved.

### 14.2 Departures from section 3.2 and section 4, all deliberate

1. **`Body.tables` is this body's own list, not every table under it.** Office JS's
   `Body.tables` is the body's top-level tables (a nested one is `cell.body.tables`, one inside a
   control is `control.tables`), and the TypeScript engine reads it the same way. `paragraphs`
   still descends everywhere, which is the asymmetry Office JS itself has. A test pins both
   halves over `tests/fixtures/nested-table.docx`.
2. **`column_widths()` is points; `column_widths_twips()` is the twips.** Section 3.2 declares
   `list[float]`, and every other measurement in this API is points (`TableCell.width`,
   `Paragraph.left_indent`). The TypeScript engine returns twips there; the twips are still one
   call away, and `add_rows` uses them.
3. **`add_rows` takes `row_count` first and `location` as a keyword**, where Office JS's is
   `addRows(location, rowCount, values)`. Decided question 2 and section 3.1: the location has a
   default and options are keyword-only, so the common call is `table.add_rows()`.
4. **`TableRow.insert_rows` and `Table.add_rows` refuse `row_count < 1`** with
   `table.no_rows` rather than doing nothing, and `insert_table` refuses a zero row or column
   count with `table.empty`. An agent that computed a count wrongly gets told.
5. **`Table.address` has no paraId form.** A `w:tr` carries `w14:paraId` in this schema but a
   `w:tbl` does not, so a table's address is always the ordinal --- which is what
   `Block.address` returned before, so no address changed (section 12.8's promise).
6. **`ContentControl.text` does not go through `text_of` for the block, row and cell forms.**
   `text_of` treats a `w:sdtContent` as a *run holder* (it is in its `RUN_HOLDERS` set, because a
   run-level control's content is one), so a block control's two paragraphs came back as one
   line, `"onetwo"`. The three block forms now answer through `body().text`, which is a line per
   paragraph; the run form still reads `text_of`, which is right for it. Found by a test.
7. **`insert_text(location="Start" | "End")` on a run-level control edits the control's own
   items**, not `Paragraph.splice` at the control's boundary. `splice` at a boundary extends the
   **neighbouring** run (Phase B, section 11.3: that is what makes `replace_text` replace exactly
   what `search` matched), and at a control's boundary the neighbour is a run *outside* it, so
   `insert_text("The ", location="Start")` landed before the control and the control's text did
   not change. Word puts text asked for at the start or the end of a control inside it.
   `"Replace"` is still `splice(start, end, text)`, which is correct because the whole span is
   inside. Found by a test.
8. **`ContentControl.form` is lower case** (`"block"`, `"run"`, `"row"`, `"cell"`), as section
   3.2 spells it; the TypeScript engine capitalises. It is not an Office JS value --- Office JS
   has no `form` at all --- so it is not data that crosses into a tool argument under an Office
   JS name, and section 3.1's rule does not bind it.
9. **`ContentControl.body()` is a method, not a property**, because it *creates* nothing but is
   a constructor call over the control's content and reads better as one; `paragraphs`, `tables`
   and `content_controls` are the properties a caller wants. `parent_paragraph()` likewise.
10. **The ids Phase C allocates come from the document's own state, not from
    `pkg.id_generator()`.** Section 12.8 asked for the generator "so that determinism holds for
    image part names and relationship ids". It holds — but a *random* generator is the wrong tool
    for these three: `/word/media/imageN.<ext>` is the first free N (docx4j's `getNewPartName`),
    a relationship id is the relationships part's own next free `rIdN`, and `wp:docPr/@id` is one
    above the highest in the part. All three are derived from the document, so the same document
    and the same calls give the same bytes — which a test asserts by running eleven calls twice
    and comparing the saved bytes — and the names stay readable. `id_generator()` goes on serving
    the paraIds, which have no such natural order.
11. **`insert_ooxml` reports `ooxml.no_main_part` for any incoming package it cannot read as a
    WordprocessingML document**, the underlying `InvalidFormatException` quoted in the message.
    A flat package with no `officeDocument` relationship fails inside the loader, and two codes
    for "this is not a document you can paste from" would be two codes an agent has to learn.
12. **`Table.parent_table_cell` and `Paragraph.parent_table_cell` share `cell_of`**, which walks
    **up** the parent pointers and is transparent to a cell-level `w:sdt`. A paragraph outside a
    table costs one `getattr` chain to the `w:body`; there is no scan.
13. **`_is_row` is gone.** Section 12.8 asked for the `Table` view to be slotted into
    `_table_shape`; `_is_row` accepted a `w:sdt` *as a row*, so an OpenDoPE repeat outlined as one
    row whose "cells" were its rows. `rows_of` unwraps it, and the outline now reports the invoice
    fixture's repeating section as the 2×4 table Word shows. That is a fix, and a test pins it.
14. **`Body.insert_ooxml` takes `target=`**, which section 3.2 does not list, so that
    `"Before"` and `"After"` work as they do for `insert_xml`; `"Replace"` clears the body first,
    as Office JS's does.

### 14.3 The flat OPC decision

`insert_ooxml` needs to read a `pkg:package`, and CR-002 Phase C (flat OPC) is proposed, not
implemented. The choice was a private reader inside `ooxml.py` or a real
`PartStore`. The `PartStore` protocol made it small enough that there was no argument:

```python
class FlatOpcStore(MemoryPartStore):
    NAMESPACE = "http://schemas.microsoft.com/office/2006/xmlPackage"

    @classmethod
    def parse(cls, source: str | bytes) -> FlatOpcStore: ...
```

**89 lines**, of which the parse is thirty: a `MemoryPartStore` already answers `part_names`,
`has`, `load` and `size`, so unpacking each `pkg:part` into it (a `pkg:xmlData`'s root element
serialised, or a `pkg:binaryData` base64-decoded) is the whole job, and `load()` takes any
`PartStore`. One thing had to be added that a zip does not need: a flat package carries **no
`[Content_Types].xml`** — each part states its own `pkg:contentType` — so one is synthesised from
those through `ContentTypeManager`, which is what docx4j's `FlatOpcXmlImporter` does.

So this delivers the **read** half of CR-002 Phase C's flat OPC item; writing one
(`FlatOpcXmlExporter`, a `PartSink`) is still that phase's, and a note in CR-002 section 12 says
so. `scripts/acceptance.py` and `tests/content/test_ooxml.py` each carry a 25-line `flat_opc()`
that writes one, which is the measure of how small the exporter would be.

### 14.4 `dry_run`, and the parts a verb adds

Section 12.5 recorded that a part added during a trial "is discarded with it, and cannot be
un-added", and required the docstring of anything that adds a part to say so. Phase C's two verbs
add parts, so the question was whether to say it or fix it. Fixing it turned out to be **26
lines**, so it is fixed:

- `TrialPackage.note_added_part(part, relationship, source, *, added_content_type)` appends to an
  undo log; the free function `picture.note_added_part` calls it and is a no-op on a real package,
  so neither verb knows what kind of package it is in.
- `dry_run.__exit__` calls `TrialPackage.discard_added_parts()`, which removes the relationship,
  the part and — only when this call added it — the content-type override.
- A test asserts that a dry run of `insert_inline_picture` and one of `insert_ooxml` each leave
  the real package **byte for byte**, relationship parts included.

A parts *overlay* was the alternative and is not small: a trial would need its own copy of every
relationships part the verb touches, its own `get_part`, and a rule for resolving across the two
maps. The undo log answers the same question at a twentieth of the size.

What still cannot be un-created is a part a trial **creates for a different reason** and does not
report: Phase K's `insert_markdown` makes an empty `numbering.xml` when the document has none.
That is unchanged and 13.2 item 10 still describes it; when Phase H owns lists it should report
through the same log.

### 14.5 The numbers, measured

Against `samples/2010-sample1.docx` loaded and its body read, with the 157 KB PNG out of
`samples/Images.docx`:

| call | |
|---|---:|
| `insert_table(3, 3, values=…)` | **214 µs** |
| `insert_inline_picture` (157 KB PNG) | **1.0 ms** |
| the same with a 75-byte PNG | 0.85 ms |
| of which `next_drawing_id`, a `find` over the part | 0.13 ms and rising |
| of which `image_size`, the header reader | 1.1 µs |
| `insert_ooxml`, a 226 KB `pkg:package` with one image | **3.7 ms** |
| `insert_ooxml`, a bare one-paragraph fragment | 435 µs |
| `insert_paragraph`, for comparison | 17 µs |

The picture's millisecond is **not** the image: a 75-byte PNG costs 85% of what a 157 KB one
does, and reading the header is a microsecond. It is the two scans that make the call
deterministic --- `free_image_name` over the package's parts and `next_drawing_id` over the part's
tree --- plus the relationship and the content type. `next_drawing_id` is the one that grows:
**8 ms** on the 200-page document of section 7, where the whole call is 9 ms. That is the cost
12.4 measured for `address_of` in another guise, and the same fix would apply (cache the highest
id per body on the package, as `_para_ids_taken` caches the paraIds); one picture in a 200-page
document at 9 ms did not justify it, and a phase that inserts pictures in a loop should.

The package paste is three quarters parse --- `load()` of a whole package, through
`FlatOpcStore` --- and one quarter copy.

On the 200-page document of section 7 (2,000 paragraphs, 20 three-by-three tables):

| call | |
|---|---:|
| `outline()` **before** Phase C (`_table_shape` as Phase D wrote it) | 20.8 ms |
| `outline()` **after** (the shared `rows_of` / `cells_of`) | **20.5 ms** |
| `body.tables` (the body's own list, 20 of them) | 0.1 ms |
| `body.content_controls` (none, but the walk is the same) | 1.7 ms |
| `body.inline_pictures` (none; a walk of every run) | 3.8 ms |

The outline is unchanged within the noise, which is what 12.8 wanted: the view was slotted in
rather than duplicated, and it costs nothing because `rows_of` is the same walk `block_children_of`
was doing, with one element-name test per child. The budget test of section 7 is untouched.

### 14.6 What Phase E needs

- **`sdt_property` and `sdt_kind_of` are the only accessors**, and they already look in `w:` and
  `w15:` (Phase A, section 10.3 item 4), which is what `w15:dataBinding` needs. `ContentControl`
  has a private `_property(local_name)` for the string-valued ones; a setter belongs beside it.
- **`ContentControl.form` decides from the content for `SdtBlock`.** A typed kind must not change
  that: a `w:picture` control is block-form in `invoice2013.docx` and run-form elsewhere.
- **`insert_content_control` is not written**, at any level. `Range.require_one_holder(
  "insert_content_control")` is written and tested (12.8) and is what the range-level one should
  call; `next_sdt_id(root)` (Phase A) is the id, and `sdt(content, form=…)` the builder.
  `RepeatingSection` is already refused at run level by the builder.
- **A bound control's `insert_text` must write through to the custom XML node** (section 4). The
  run-level path is `ContentControl._extend` and `Paragraph.splice`; both are in one place, so the
  write-through hook is one call.
- **`placeholder_text` needs `w:showingPlcHdr` and the control's own runs**, and `_extend` is the
  function that builds a run inside an empty control.

### 14.8 A Phase K correction, found while checking Phase C (2026-09-17)

The table renderer of section 13 compared `w:vMerge/@w:val` to `"restart"` through `str()`,
and the model's value is an enum whose `str()` is the member's qualified name, so the first row
of a vertically merged cell rendered empty (`samples/sample-docx.docx`'s "Vertical merge" cell).
It now compares the enum's value; `test_a_vertically_merged_cells_first_row_keeps_its_text` pins
it. Nothing else in section 13 changes.

### 14.9 A Phase B correction: a built-in style the document lacks is defined, not dangled (2026-09-17)

**What Word showed.** Acceptance artefact 6 does
`body.insert_paragraph("Tables and pictures", style="Heading 1")` on a loaded
`samples/2010-sample1.docx`, whose `styles.xml` defines six styles and no heading among them. The
saved paragraph carried `<w:pStyle w:val="Heading1"/>` and Word rendered it as **Normal**: no
repair prompt, no warning, the style simply gone. Section 11.2's item 10 had it backwards. Word
does not materialise a definition for a dangling `w:pStyle`; it falls back to Normal, and a
dangling `w:tblStyle` falls back to Table Normal the same way.

**The rule now.** A name that resolves through `BUILT_IN_STYLES` to a style the document's styles
part does not define gets its **definition added** --- docx4j's `KnownStyles.xml`, the same 164
styles Phase K's markdown import activates on demand --- before the id is written. A custom name
the document does not define still raises `StyleError` with `code="style.not_found"` and the five
closest names: nothing to copy from, and guessing is worse than refusing. Two cases still write
the id as it stands, because there is nothing to add it to or nothing to add:

- **a document with no styles part at all** --- `ensure_style` returns the id untouched, which is
  what it already did (*superseded 2026-12-29 by CR-047 Phase C: such a document is given a styles
  part holding the style*);
- (*added 2026-12-29, CR-051 Phase A2*: "does not define" is by the style's name and type, not its id, and the id written
  is the document's own: `berschrift1` in a German document);
- **the seven modern table styles** (`PlainTable1` ... `PlainTable5`, `GridTable1Light`,
  `ListTable1Light`). They are in `BUILT_IN_STYLES` because Office JS's `Word.Style` has them, and
  they are *not* in `KnownStyles.xml`, which predates them. `define_built_in` swallows
  `style.not_creatable` for exactly this case and writes the id. Word has them latent and will
  most likely resolve them; if it does not, the fix is seven more definitions in the resource, not
  a different rule.

**What a setter may now touch.** Reads are unchanged: `style`, `style_id` and `style_built_in`
unmarshal nothing, and `test_reading_a_style_never_unmarshals_the_styles_part` pins it over a
whole document. A setter unmarshals `/word/styles.xml` only when it has to add a definition ---
`style_ids_of` reads the ids with lxml from the part's bytes first, so a style already defined
costs no re-marshalling --- and when it does add one, `/word/styles.xml` goes into the call's
`ChangeReport.parts_touched`, through `current_recorder(package).parts`. Artefact 6's heading
insert now reports `('/word/document.xml', '/word/styles.xml')`; a second
`insert_paragraph(style="Heading 1")` on the same document adds nothing and reports
`('/word/document.xml',)` alone.

The callers that pass `define=True`: `Paragraph.style` (and so `Range.style`, which delegates),
`Body.insert_paragraph(style=)` and `Paragraph.insert_paragraph(style=)` (both through
`view.style`), `Table.style`, `Body.insert_table(style=)`, and the two `style_built_in` setters,
which bypass `style_id_of` and call `define_built_in` on what `id_of_built_in` returns.
`Table.style` and `Table.style_built_in` now open their own `recording` so that the definition is
added inside it and the part reaches the report. **`style_id` stays raw**: "set `style_id` to
write the id as it stands" is the documented escape hatch, it is what the error's hint offers, and
`add_styled_paragraph_of_text` (docx4j's own API) goes through it.

**Where the machinery lives.** `ensure_style`, `style_ids_of`, `_known_styles` and
`CUSTOM_STYLE_XML` moved from `docx4j_py/model/markdown/importer.py`, where Phase K built them,
into `docx4j_py/model/content/styles.py`, where the style rule lives: the markdown package imports
the content layer and not the other way round. They are re-exported from
`docx4j_py.model.markdown.importer` and `docx4j_py.model.markdown`, so Phase K's `__all__` and its
tests are unchanged, and the `wml` import `CUSTOM_STYLE_XML` needs is deferred into the one branch
that uses it.

**Two consequences worth knowing.** docx4j's `Heading1` carries `w:link w:val="Heading1Char"` and
`w:numPr/w:numId w:val="3"`, and a document that has neither gets a definition pointing at both.
That is what Java docx4j's `ImportStyles` writes too, and Word resolves an unresolvable `w:link`
or `w:numId` by ignoring it. And a `dry_run` defines the style on the **trial's** copy of the part
only: `TrialPackage.style_definitions_part` already returned a trial part for Phase K's sake, and
`test_a_trial_defines_the_style_on_the_trial_only` pins that the real part is left alone.

**What this does not fix.** Artefact 6's *pasted* heading still renders as Normal, and should:
`insert_ooxml` takes the body of a flat OPC package and merges neither its styles nor its
numbering (section 4 --- that is docx4j's `MergeDocx`), so a `w:pStyle` the fragment brings dangles
by design. The acceptance row in `tests/README.md` now says so, so that the next Word check does
not read it as the same defect.

### 14.7 What Phase G (comments) and Phase F (tracking) need

- **`TableRow.delete` and `Table.delete_rows` remove the row.** Tracked, a deleted row must stay
  in the tree with a `w:trPr/w:del` until it is accepted (section 4), and `TrPr.content` is the
  choice list to put it in --- `TableRow.is_header` is the worked example of reading and writing
  that list. `Table.delete` should mark every row rather than removing the table.
- **A new row's paragraphs need `w:ins`** when tracking is on: `_row_element` is the one place
  rows are built, in `add_rows` and `insert_rows` alike.
- **Deleting a content control is not tracked** (section 4), and `ContentControl.delete` writes
  no revision markup, which is already right.
- **`InlinePicture.delete` prunes the run through `Paragraph._remove_empty_runs`**, which knows
  about `w:ins` and `w:del`; a tracked delete should wrap rather than prune.
- **A comment anchored in a cell** gets its `Range` from `cell.body`, which is an ordinary `Body`
  with the cell's address prefix, so nothing in Phase G has to know about tables.

## 15. Phase G implementation notes (2026-09-17)

Phase G is done: comments as section 3.9 specifies them and section 4's "Comments" bullet rules
them --- `get_comments()` on a body, a paragraph, a range and a content control,
`insert_comment(text)` on a paragraph and a range, `Comment` with its replies, its `resolved`
flag and its `delete()`, `WordprocessingMLPackage.author`, the five parts kept in step --- with
the tests of section 7, acceptance artefact 7 and the README's "The audit trail". The suite is
**1,067 tests** (1,066 passing plus one `xfail`; 1,058 of them fast, 53.7 s, and 60.0 s for the
whole), against 1,020 at the end of Phase C; **47** of the new ones are
`tests/content/test_comments.py` (39) and `tests/agent/test_comment_workflows.py` (8). Nothing in
`~/git/docx4j-xsdata` changed, no schema patch was needed, the model was not regenerated and
`codegen/generate_el.py` did not change at all.

```python
from docx4j_py import load
from docx4j_py.model.content import Author

pkg = load("in.docx")
pkg.author = Author("Claude", initials="C", email="claude@example.com")
comment = pkg.find("first")[0].range(pkg.body).insert_comment("Changed because the source says 'red'.")
comment.reply("Checked against the source; agreed.")
comment.resolved = True
```

### 15.1 What landed

| Piece | Where | Signature |
|---|---|---|
| the part half | `docx4j_py/openpackaging/parts/wml/comments.py` (335 lines) | `CommentParts(main, comments_part, comments)` with `comments_ex`, `people`, `ids_part`, `extensible_part`, `added`, `part_names`; `comment_parts_of(main) -> CommentParts | None`, `create_comment_parts(main) -> CommentParts`; the lxml accessors `durable_ids_in_use`, `durable_id_for`, `set_comment_id`, `remove_comment_id`, `set_extensible`, `remove_extensible`; `COMMENTS_IDS_NS`, `COMMENTS_EXTENSIBLE_NS`, `NEW_COMMENTS_IGNORABLE` |
| the view half | `docx4j_py/model/content/comments.py` (1,255 lines) | `Author(name, initials=None, email=None)` and `initials_of`, `DEFAULT_AUTHOR`, `author_of`; `CommentMarker(id, kind, item, owner, run, run_owner, paragraph, paragraph_container, offset)`, `markers_of`, `markers_of_paragraph`, `comment_ids_of`; `next_comment_id`; `ensure_comment_styles(package) -> tuple[str, ...]`; `Comment(element, parts, body)` with `id`, `author_name`, `initials`, `author_email`, `creation_date`, `para_id`, `comment_body`, `paragraphs`, `content` (get and set), `resolved` (get and set), `replies`, `parent`, `anchor_address`, `reply(text)`, `delete()`, `get_range() -> list[Range]`, `get_xml()`, `to_dict()`; `insert_comment_into(range, text)`, `comments_of(scope)` |
| on the views | `.body`, `.paragraph`, `.range`, `.controls` | `Body.get_comments`, `Paragraph.get_comments` / `insert_comment`, `Range.get_comments` / `insert_comment`, `ContentControl.get_comments` |
| on the package | `.__init__`'s `register()`, and `OpcPackage` | `pkg.author` (a property installed by `register()`), over the `_author` slot |
| the trial | `.trial` | `TrialPart` copies an lxml part as well as a typed one (`tree`, `set_tree`), and answers `comments_extended_part`, `comments_ids_part`, `comments_extensible_part` and `people_part`; `TrialPackage.author`; `discard_added_parts` clears the part shortcut an un-added part left behind |
| the fixture | `tests/fixtures/comments-modern.docx` | docx4j's `loadAndSave.docx`, the one document in any of the three checkouts with all five comment parts |

The **`parts/wml.py` module became a `parts/wml/` package**, which is the only structural change
outside the content layer: `__init__.py` is what `wml.py` was, character for character, so every
import path, `wml.__all__` and `test_every_typed_part_names_a_model_class_that_exists` are
unchanged. `codegen/clean.py`'s `KEEP` lists `openpackaging` whole, so it needed nothing.

**No registries.** docx4j-core-ts needed two (`setCommentPartsAccess`, `setCommentApi`) to keep
its import graph acyclic. Here the direction was already settled by section 5 --- the content
layer imports the parts layer and never the other way round --- so
`model/content/comments.py` simply imports `openpackaging/parts/wml/comments.py`, and the part
module knows nothing of `Comment`. That is 60 lines of seam the Python port does not have.

### 15.2 Departures from sections 3.9 and 4, all deliberate

1. **The comment ids come from the document's own state, not from `pkg.id_generator()`.**
   Section 3.9's "comment ids are their own space" is kept exactly --- `next_comment_id` is one
   above the highest `w:comment/@w:id` **and** the highest id on any marker in the body, and
   revision ids (Phase F) will be a different counter --- but the number is *derived*, as Phase C
   decided for part names and relationship ids (14.2 item 10). A random generator is the wrong
   tool for a counter that has a natural order. The `w14:paraId` of a comment's paragraphs and
   the `w16cid:durableId` **do** come from `pkg.id_generator()`, because those have no natural
   order; a test runs the whole audit-trail sequence twice under one seed and compares the saved
   bytes, every part but `word/comments.xml` exactly and that one with `w:date` masked, since the
   date a comment is written is the wall clock and not a property of the agent surface (12.6
   made the same exception for `dcterms:created`).
2. **Three styles are defined, not two.** Section 3.9 and section 4 both say "the two comment
   styles". `CommentText` and `CommentReference` are the two that are *referred to*; docx4j's
   `KnownStyles.xml` gives `CommentText` a `w:link w:val="CommentTextChar"`, and 14.9's whole
   point is that a definition should not dangle, so `CommentTextChar` goes in with them.
   `CommentSubject` and `CommentSubjectChar` are **not** added: Word stopped writing the subject
   line years ago, and nothing this phase writes refers to them. `ensure_comment_styles` returns
   the part names it touched, and reads the ids out of the part's *bytes* first
   (`style_ids_of`), so a document that already has the three keeps `/word/styles.xml` byte for
   byte --- which a test pins over `comments-modern.docx`.
3. **`Author` lives in the content layer; its storage is on `OpcPackage`.** 12.1 put state on
   `OpcPackage` "because it needs no import from this layer", and `pkg.author` breaks that rule:
   its *value* is a content-layer class. So the split is the same one `body` uses --- an
   `_author` slot on `OpcPackage`, and an `author` property installed on
   `WordprocessingMLPackage` by `register()`, through a new `_PACKAGE_PROPERTIES` table beside
   `_PACKAGE_MEMBERS` (a property is not a function, so it could not go in the old one). The
   setter also accepts a bare string (`pkg.author = "Claude"`), and refuses anything else with
   `code="author.invalid"`. `Author` is **not** a top-level `docx4j_py` export: that would mean
   regenerating `docx4j_py/__init__.py`'s footer for one name, and
   `from docx4j_py.model.content import Author` is where every other view comes from.
4. **`delete()` reads the thread from `w15:paraIdParent`, not from `replies`.** The TypeScript
   engine walks its in-memory reply list, so deleting a `Comment` built any way but through
   `getComments()` leaves its replies behind. `Comment._thread()` walks the w15 entries instead,
   which is the document's own answer and is correct for a view built anywhere. A test deletes a
   comment whose reply this view was never told about.
5. **A reply's `w:commentRangeEnd` goes *after* its parent's, not before.** Word nests the starts
   outward (`<start 0/><start 1/>`) and the ends inward (`<end 1/><end 0/>`); this writes
   `<end 0/><end 1/>`, as docx4j-core-ts does. Both anchor exactly the same text, and Word shows
   the thread correctly either way; keeping the two engines identical is worth more than
   matching Word's own byte order here. The three insertions are made **last first** --- the
   reference run, the end, the start --- because all three are usually in one list.
6. **`ContentControl.get_comments()` is implemented**, though `tests/office_js_subset.json` has
   no such member: Office JS's `ContentControl` has no `getComments`, but section 3.2 lists it,
   and a bound control an agent has just filled in is where a comment about it belongs. Marked an
   extension in the docstring, as section 3.13 requires.
7. **`Comment.anchor_address` is an extension section 3.9 does not list**, and it is what
   `repr`, `to_dict()` and `change.touched()` report: a comment's address is the address of the
   paragraph its first marker is in. `comment_body`, `paragraphs`, `para_id`, `element`,
   `get_xml()` and `to_dict()` are the other extensions, as they are in the TypeScript engine.
8. **`Comment.id` is `-1` for a `w:comment` with no `w:id`** rather than raising. `w:id` is
   required by the schema and Word always writes it; a document that has lost one should still
   be readable, and `-1` matches no marker, so such a comment is simply never in scope.
9. **A comment in a header or a footer is accepted**, as the TypeScript engine accepts it, and
   the `w:comment` goes into the *document's* comments part, which is the only one there is.
   Word does not write comments in headers and will not show them; a test pins the behaviour and
   says so rather than refusing, because refusing would cost an error code an agent has to learn
   for a case it will not meet.
10. **A newly created `w:comments` carries `mc:Ignorable="w14 w15"`, and the two w15 parts carry
    none.** Word writes `mc:Ignorable` on every part; on `w15:commentsEx` and `w15:people` it
    names prefixes that are not the root's own, and naming `w15` there would ask Word to ignore
    the root element. `w:comments` gets it because its paragraphs carry `w14:paraId`; both
    prefixes are in docx4j's prefix table, so `XmlPart.xml` declares them (the check section 3.9
    asked for).
11. **`w16cid` and `w16cex` are edited as lxml**, because the registry gives them
    `DefaultXmlPart` (CR-001 section 13.5). That is three small accessors per part rather than a
    schema patch, and the alternative --- adding the two namespaces to the schema closure --- is
    a CR-001 decision, not this phase's.
12. **`tests/agent/test_comments.py` is `tests/agent/test_comment_workflows.py`.** pytest cannot
    collect two test modules with the same basename without turning the test directories into
    packages, and every other pair in this repository already avoids it
    (`content/test_markdown.py` and `agent/test_markdown_workflows.py`).

### 15.3 The trial, and the parts a comment adds

`insert_comment` creates up to four parts, so 14.4's undo log is what makes a dry run honest, and
two things had to be added to it:

- **`TrialPart` now copies an lxml part.** `w16cid:commentsIds` is a `DefaultXmlPart`, which has
  a `tree` and no `contents`; a trial that did not copy it would write its entries into the real
  document. The copy is `copy.deepcopy` of the element, and parsing the real part to make it
  costs **nothing in bytes**: a test in CR-002's round trip already shows that lxml writes back
  what it read, and this phase measured both Word-written parts of `comments-modern.docx` as
  byte-identical after a parse and a serialise.
- **`discard_added_parts` clears the shortcut.** A picture part has no shortcut on the document
  part; a comments part has five of them (`main.comments_part` and its siblings). Removing the
  part without clearing `main.comments_part` left the next real call holding a part the package
  no longer had. One `set_part_shortcut(None, relationship_type)` per un-added part.
- `TrialPackage.author` is **trial-local**: reading it falls through to the real package, setting
  it does not reach back. A trial is a preview, not a place to change the document's identity.

`test_a_dry_run_of_insert_comment_leaves_the_package_byte_for_byte` runs the whole verb on
`2010-sample1.docx`, then asserts that all four parts are gone, their content-type overrides with
them, `main.comments_part` is None again, `pkg.body.get_comments()` is empty and the saved bytes
--- the relationship parts included --- are what they were. 12.5's **first** limitation is
unchanged and the second test says so in a comment: a trial's first look at `/word/styles.xml`
unmarshals the real part, so a caller who wants the bytes compared must read that part first, as
the caller would have anyway.

### 15.4 The numbers, measured

Against `samples/2010-sample1.docx` loaded and its body read, and against the 200-page document
of section 7 (2,000 paragraphs, 20 tables) with a comment on every tenth paragraph:

| call | |
|---|---:|
| `insert_comment`, first one on a document with **no** comment parts | **577 µs** |
| `insert_comment`, second one (the parts are there) | **167 µs** |
| `insert_paragraph`, for comparison (12.4) | 17 µs |
| `get_comments()` on `comments-modern.docx`, one comment, three parts unmarshalled | **1.04 ms** |
| `insert_comment` on the 200-page document, 200 of them | **3.5 ms** each |
| of which `next_comment_id`, a marker walk of the whole body | **2.9 ms** |
| of which `_para_ids_taken`, a walk of the comments part | 0.04 ms |
| `get_comments()` over 205 comments on the 200-page document | **6.0 ms** |
| of which the same marker walk | 2.9 ms |
| a two-comment thread's `to_dict()` as compact JSON | **461 bytes** |

The first call's 577 µs is the four parts, their relationships, their content types and the three
style definitions; the second call's 167 µs is the real cost of a comment, and two thirds of that
is splitting the runs at the span's boundaries (`segments_of` twice, `split_at` twice), which is
the same work `Range.font` does.

**`next_comment_id` is this phase's `next_drawing_id`** (14.5): a walk of the whole body, 2.9 ms
at 200 pages and rising, and it is *both* verbs' cost, because `get_comments` walks the markers
too. The same fix applies --- cache the highest id and the marker index per body on the package,
as `_para_ids_taken` caches the paraIds --- and the same judgement: one comment in a 200-page
document at 3.5 ms did not justify it, and a phase that comments in a loop should. The 200-comment
run above took 0.70 s in all, which is the honest shape of the quadratic.

The thread's 461 bytes is well inside the 2 KB a tool result should cost, and a test pins it.
Nothing here changes the budgets of 12.3: `outline()` gained no field, and `stats.comments` was
already counted with lxml from the comments part's bytes (12.2 item 5), which a test now shows
agrees with `len(get_comments())` counting replies.

### 15.5 The fixture decision

Section 7 asks for "a document with comments and replies, copied from docx4j's samples". There
is **no such document**. Every `.docx` in `~/git/docx4j`, `~/git/docx4j-core-ts` and this
repository was checked: fourteen have a `w:comments` part, exactly one ---
`docx4j-core-tests/src/test/resources/loadAndSave.docx` --- has all five, and it has a single
comment and no reply. docx4j-core-ts's own Phase G fixture, `comments-two.docx`, is two
*unrelated* comments in a `w:comments` part alone.

So the phase uses two:

- **`tests/fixtures/comments-modern.docx`**, `loadAndSave.docx` copied verbatim (Apache-2.0,
  55 KB). It is what Word writes: `mc:Ignorable` on every part, a `w15:commentEx` with
  `w15:done="0"`, a `w15:person` whose `w15:userId` is Word's Active-Directory
  `S::address::guid` form, a `w16cid:durableId` and a `w16cex:dateUtc`. It is what the
  byte-for-byte tests and the email, paraId and done-flag reads run against.
- **`conftest.threaded_package()`**, built here from XML written in the open. Two comments on one
  range, the second a **reply** through `w15:paraIdParent`, and a third **resolved** on another
  paragraph, with all five parts. It is declared as hand-built in `tests/README.md` and in its
  own comment; it is not presented as a Word document, because it is not one. If a genuine
  Word-written thread turns up it should replace it, and the tests would not change.

### 15.6 What Phase F needs

- **The marker hoist is written and tested, and is the piece Phase F inherits.**
  `_marker_site(paragraph, segment, after=)` answers "where does a marker for this run go": beside
  the run, but **outside** the `w:ins` / `w:del` / `w:moveTo` / `w:moveFrom` the run sits in,
  found through `segment.run.parent` and that holder's own parent. It is why
  `test_the_markers_are_hoisted_out_of_a_tracked_insertion` passes over
  `samples/sample-docx.docx`. What Phase F must not do is undo it: when tracking is on, a
  `w:commentRangeStart` must still be written **outside** any `w:ins` the anchor is in, and the
  reference run must not itself be wrapped in a `w:ins`, or accepting the revision would take the
  comment with it. The cost, recorded so it is not read as a bug: a comment on *part* of an
  insertion widens to the whole of it, which is what Word shows once the insertion is accepted.
  *2026-10-21: superseded for a `w:ins` by Word's own form
  ([CR-010](CR-010-tracked-changes-as-word-resolves-them.md) section 12.8, the user's fix 1): the
  range start inside the `w:ins`, the end and the reference run after it, the `w:ins` split
  there, so the anchor no longer widens. The reference run is still never inside a `w:ins`; a
  `w:del` and a move keep the hoist.*
- **`pkg.author` is the shared setting**, already installed and documented as such
  (`Author.name` / `initials` / `email`; `initials_of` derives the initials). Phase F should read
  `author_of(package)` from `model/content/comments.py` rather than add a second setting, and
  `pkg.tracked_change_date` (section 3.8) is the only identity field still missing.
- **The two id spaces are separate and stay separate** (section 4). `next_comment_id` is over
  `w:comment/@w:id` and the comment markers only; Phase F's revision counter is over every
  `CTMarkup` `w:id` in the parts unmarshalled, **excluding** `w:comment/@w:id`. Nothing in this
  phase touches a revision id.
- **The text model already hides deleted content from the markers.** `_visit_runs` enters a
  `w:ins` and a `w:moveTo` and not a `w:del` or a `w:moveFrom`, so a marker's offset is an
  offset into the *accepted* view, which is what `Range` uses. A `get_comments()` over the
  original view is not offered and should not be: a `Range`'s original view is refused already
  (section 4).
- **`Comment.delete()` is not tracked**, as `ContentControl.delete` is not (section 4, 14.7). A
  comment is not content; deleting one leaves no revision markup, and Phase F should leave that
  as it is.

### 15.7 What Word said about artefact 7 (2026-09-17)

The Word check passed, with two observations worth keeping. The comments pane lists threads in
**document order of their anchors**, not insertion order: the whole-paragraph comment comes first
because its `w:commentRangeStart` sits at the paragraph's start, before the range on "first"
inside the same paragraph. And on save Word's Compatibility Checker reported "Comments which have
been collapsed will no longer be collapsed", one occurrence: `samples/2010-sample1.docx` is a
Word 2010 document (`w:compatSetting compatibilityMode` 14) and a resolved thread (`w15:done`)
is a Word 2013 feature, so Word warns that saving in the older mode drops it. It is Word's own
downgrade warning, the same one a person resolving a comment in that document would see, and not
a defect in the markup. A `resolved = True` on a document whose compatibility mode is below 15
could add a `ChangeReport.warnings` line saying so, which would cost one lxml read of
`settings.xml`; not done, noted for whoever finds an agent confused by the dialog.


## 16. Phase F implementation notes (2026-09-17)

Phase F is done: change tracking as section 3.8 specifies it and section 4's "Tracking rules,
Word's not just the markup" rules it --- `pkg.change_tracking_mode` over `w:trackRevisions`,
`pkg.tracked_change_date`, the revision markup every mutation writes in the paragraph-level
primitives, `TrackedChange` with `accept()` and `reject()`, `get_tracked_changes()` on a body, a
paragraph, a range and the package, `accept_all()` / `reject_all()`, and `replace_text` at all
three levels --- with the tests of section 7, acceptance artefact 8 and the README's audit
trail, which now leads with both halves. The suite is **1,138 tests** (1,137 passing plus one
`xfail`; 1,129 of them fast, 55.0 s, and 60.6 s for the whole), against 1,067 at the end of
Phase G; **71** of the new ones are `tests/content/test_tracking.py` (65) and
`tests/agent/test_audit_trail.py` (6). Nothing in `~/git/docx4j-xsdata` changed, no schema patch
was needed, the model was not regenerated and `codegen/generate_el.py` did not change at all:
every Phase F name is reached through `docx4j_py.model.content`.

*Since [CR-010](CR-010-tracked-changes-as-word-resolves-them.md) (2026-10-16 to 2026-10-18,
its sections 10 to 12) the reading half is a view over `docx4j_py.model.revisions`, the port of
docx4j CR-043: the listing groups as Word's Review pane does, `accept()`, `reject()`,
`accept_all()` and `reject_all()` resolve as Word's Accept All and Reject All do, and Phase F's
`TrackedChangeTarget`, `folded_in_row` and `join_with_next` are gone (CR-010 section 10.1;
the Phase F tests Word contradicts are changed in its section 10.6). The writing half, the
tracker, stays; CR-010 Phase C gave it check 29's form for an appended paragraph (16.10's
pointer, CR-010 section 12).*

```python
from docx4j_py import load
from docx4j_py.model.content import Author

pkg = load("in.docx")
pkg.author = Author("Claude", initials="C")
pkg.change_tracking_mode = "TrackAll"
pkg.body.replace_text("colour", "color")     # a w:del and a w:ins each
pkg.get_tracked_changes()[0].to_dict()
pkg.body.accept_all()
```

### 16.1 What landed

| Piece | Where | Signature |
|---|---|---|
| the tracker | `docx4j_py/model/content/tracking.py` (825 lines) | `ChangeTracker(package, mode)` with `author`, `date`, `markup_roots()`, `next_id()`, `markup()`, `track_change()`, `ins(items)`, `deletion(items)`, `own_insertion(revision)`, `own_paragraph(p)`, `assert_editable(revision)`, `record_r_pr_change(r_pr)`, `record_p_pr_change(p_pr)`, `mark_paragraph_inserted` / `_deleted`, `mark_row_inserted` / `_deleted`; `tracker_of(package)`, `Revision` and `revision_of(run)`, `FontTracking`, `track_inserted_paragraph`, `wrap_new_runs`, `track_inserted_table`, `para_r_pr_of`, `row_pr_of`, `prune_paragraph_properties`, `mark_deleted` / `mark_inserted`, `to_deleted_text` / `to_restored_text`, `copy_r_pr`, `restore_r_pr`, `restore_p_pr`, `xml_date` / `date_of`, `mode_of` / `set_mode` |
| the view | `docx4j_py/model/content/tracked_change.py` (662 lines) | `TrackedChangeTarget(kind, value, element, owner, mark)`; `TrackedChange(target, paragraph, body)` with `type`, `author`, `date`, `text`, `get_range()`, `accept()`, `reject()`, `to_dict()`, and `id`, `element`, `kind`, `target`, `address` as extensions; `tracked_changes_of_paragraph`, `tracked_changes_of_row`, `tracked_changes_of_body`, `join_with_next` |
| the values | `.enums` | `ChangeTrackingModeValue` and `ChangeTracking`, `TrackedChangeTypeValue` and `TrackedChangeType`, with `CHANGE_TRACKING_MODES` and `TRACKED_CHANGE_TYPES` beside them |
| the error | `.errors` | `TrackedChangeError(ContentError)`, codes `tracking.deleted_text`, `tracking.already_deleted`, `tracking.gone`, `tracking.no_paragraph` |
| on the package | `.__init__`'s `register()`, and `OpcPackage` | `pkg.change_tracking_mode` and `pkg.tracked_change_date` (properties over the `_change_tracking_mode`, `_change_tracker` and `_tracked_change_date` slots), `pkg.get_tracked_changes()` |
| on the views | `.body`, `.paragraph`, `.range` | `Body.change_tracker` / `get_tracked_changes` / `accept_all` / `reject_all`, `Paragraph.change_tracker` / `font_tracking` / `get_tracked_changes`, `Range.get_tracked_changes`; `Table.change_tracker` |
| the tracked primitives | `.paragraph` (+397 lines) | `Paragraph.splice`'s tracked branch, `_delete_text`, `_insert_tracked`, `_isolate`, `_split_run_before` / `_after`, `_tracked_delete`, and the hook in the one `_p_pr()` accessor |
| the trial | `.trial` | `TrialPackage.change_tracking_mode` (trial-local), `tracked_change_date`, `get_tracked_changes()`, `document_settings_part` (the real part until written to) and `writable_settings_part()` |
| the fixture | `tests/fixtures/tracked-pprchange.docx`, `tests/content/conftest.py` | docx4j's `unmarshallFromTemplateDirtyExample.docx`; `moves_package()` for the forms no document carries |

**Note, 2026-10-21 (CR-010 section 12.9).** The dates changed to Word's convention. `xml_date`
now writes `w:date` on the process's local wall clock with a `Z`, as Word writes it, and the new
`xml_date_utc` writes `w16du:dateUtc` in UTC. `ChangeTracker.markup()` gives both, "now" to the
minute. The tracker a `Body` uses is bound to its part (`ChangeTracker.for_part`) and declares
`w16du` in that part's `mc:Ignorable`. `date_of` reads a `w:date` as local time, and
`TrackedChange.date` prefers `w16du:dateUtc`. A naive `tracked_change_date` is still UTC. A
comment's `w:date` takes the same local form, to the minute, and `Comment.creation_date` prefers
the document's `w16cex:dateUtc`. Before, `w:date` carried the true UTC to the second, with no
`w16du:dateUtc`, and Word showed it shifted by the reader's UTC offset.

`Body.insert_element` and `Paragraph.splice` are where the whole phase hangs from. Everything
else --- `Range.insert_text`, `Range.delete`, the `text` setter, `insert_xml`, `insert_ooxml`,
`insert_markdown`, `insert_table`, `ContentControl.insert_text`, `TableCell.value` --- already
ran through those two, so it was tracked the day the branch landed and the tests only had to
prove it (`test_a_content_control_inherits_tracking_and_its_delete_does_not`,
`test_markdown_inserted_while_tracking_is_on_is_one_report_and_all_insertions`).

### 16.2 Departures from sections 3.8 and 4, all deliberate

1. **`TrackedChange` is its own module**, `tracked_change.py`, as section 3.8 allowed
   ("or in `tracking.py`; record the choice"). The two halves share nothing but the small
   helpers `tracking.py` exports, they are 825 and 662 lines, and the writing half must not
   import the reading half (a primitive never needs a view). The CR's section 5 table says
   "`ChangeTracker`, `TrackedChange` | `docx4j_py.model.content.tracking`"; both names are
   re-exported from `docx4j_py.model.content`, which is where every other view comes from, so
   nothing outside this repository can tell.
2. **Reading the mode does not unmarshal the settings part.** Section 3.8 says "reading or
   writing the mode unmarshals the settings part"; reading it with lxml instead --- the same
   `_root(part)` `describe()`'s `tracking_on` uses (12.2 item 5) --- costs 3.2 ms once and
   **0.2 µs** thereafter (the answer is cached on the package), and it keeps a promise worth
   more than the simplicity: a document whose mode is only *read* saves `/word/settings.xml`
   byte for byte, which `test_reading_the_mode_leaves_the_settings_part_byte_for_byte` pins.
   Writing does unmarshal, because changing the flag means re-marshalling the part anyway.
   The cache is invalidated by the setter and is the only state the mode has.
3. **A tracked deletion does not reach a field instruction.** `w:instrText` is not text (the
   text model excludes it, 11.2 item 11), so a span never covers one and `_isolate` splits it
   into a run of its own: deleting "the whole field" through a `Range` deletes its result and
   leaves the instruction. Word deletes both. `to_deleted_text` / `to_restored_text` do rename
   `w:instrText` to `w:delInstrText` and back, and a test exercises them directly, so the
   markup half of section 4's rule is kept and the field-awareness is what is missing; a phase
   that owns fields should close it.
4. **`TrackMineOnly` is remembered for the session and stored as `TrackAll`.** Section 4 says
   only the second half. Reading the mode back in the same session gives what was asked for
   (the tracker carries it), and a reload gives `TrackAll`, which a test states in both
   directions. The distinction changes nothing this engine does: it matters only when a second
   author edits the same package, which is Office JS's concern.
5. **Accepting or rejecting away a table's last row takes the table with it.** docx4j's
   `AcceptTrackedChanges` leaves the husk, because it is a conversion preprocessor and a
   `w:tbl` with no `w:tr` never reaches the renderer's output. This document is saved again,
   and an empty `w:tbl` is not valid WordprocessingML, so `_remove_row` drops it. That is the
   same reasoning section 4 already applied to `w:rPrChange` and `w:pPrChange`.
6. **A paragraph this author inserted records no `w:pPrChange`, and a run inside a `w:ins` of
   ours no `w:rPrChange`.** The second is the TypeScript engine's `ownInsertions` rule; the
   first is its counterpart for `_p_pr()` and is new here, and it is what stops
   `body.insert_paragraph("x", style="Heading 1")` writing a formatting revision on a paragraph
   that did not exist a moment ago. `ChangeTracker.own_paragraph(p)` is the test.
7. **`replace_text` reports the pair, not the text either side.** `text_before` is `find` and
   `text_after` is `replace`, at body, paragraph and range level, because one call may touch
   two thousand paragraphs and "the text before" would then be one arbitrary paragraph's. The
   count is the return value; `ChangeReport` has no field for it and gained none. The three
   verbs open one `recording("replace_text")` and the nested ones are no-ops inside it, so a
   whole-body replace is one report (12.4's rule).
8. **`OutlineStats.tracked_changes` is counted through the view**, not structurally. Phase D
   counted `w:ins`, `w:del` and `w:rPrChange` by element name over `iter_nodes`; a paragraph
   mark's `w:ins` is a `CTTrackChange` in a single-valued field and `element_name` answers
   `None` for it (CR-001's warning about `XmlMeta.qname`, in another guise), so that count
   could never have agreed with `get_tracked_changes()`. Counting the collection instead makes
   them agree by construction **and is six times cheaper** (16.4).
9. **A `TrackedChange`'s `text` for a deletion is the deleted text.** Section 3.8 says only
   "text". `_revision_text` reads a `w:delText` inside the revision it belongs to, which is
   what the original view shows and what `to_markdown(view="markup")` renders between `{--`
   and `--}`; a test asserts the two agree over `samples/sample-docx.docx`.
10. **`TrackedChange.type` never answers `"None"`**, though the `Literal` carries it, because
    every piece of markup a change is over is an insertion, a deletion or a formatting change.
    Office JS's `"Unknown"` is not in the `Literal` at all: section 3.8 lists four values and
    `"Unknown"` is not one of them.
11. **A trial's mode is the trial's.** `TrialPackage.change_tracking_mode` falls through to the
    real package until the trial sets one, and setting it writes `w:trackRevisions` into the
    trial's **copy** of the settings part (`writable_settings_part()`), so
    `with pkg.dry_run() as trial: trial.change_tracking_mode = "TrackAll"` leaves the real
    document's mode alone. Reading it still reads the real part's bytes, so `describe()` on a
    trial costs no unmarshalling --- which is how the Phase K dry-run test stayed green.
    12.5's first limitation is unchanged: a trial that *writes* the mode unmarshals the real
    settings part, as it does for any part it copies.
12. **Corrected 2026-09-17 (16.10): "an inserted paragraph carries its own mark" holds in the
    middle of a container and nowhere else.** Section 4 and docx4j-core-ts's phase F both say a
    paragraph this API inserts marks its **own** mark, and Phase F shipped that everywhere. At
    the **end** of a container it is wrong and Word cannot handle it; the rule is now Word's own
    (mark the preceding paragraph's mark, leave the final one alone), and 16.10 says what Word
    did with the version that was not.

### 16.3 The one thing Word does that this does not

A `w:moveFrom` / `w:moveTo` pair is **read** (both `TrackedChange`s, both views, accept and
reject, the `moves_package()` fixture) and never **written**: nothing in the content API moves
content as a move. Word writes the pair when a user drags a selection; an agent's equivalent is
a delete and an insert, which is what this writes. `w:moveFromRangeStart` and its three
siblings are carried through untouched, as they always were. Section 3.8 asks for the forms to
be covered by `TrackedChange`, which they are.

*Measured against Word on 2026-10-16 (section 22): Word's Accept All and Reject All remove the
four range markers, and pair a move's halves by `w:name` on its range starts. A move Word wrote
between paragraphs (docx4j CR-043's C15) is left unresolved here.*

### 16.4 The numbers, measured

Against the 200-page document of section 7 (2,000 paragraphs, 20 three-by-three tables), loaded
and its body read, with `pkg.tracked_change_date` fixed:

| call | |
|---|---:|
| `insert_text`, untracked | 18 µs |
| `insert_text`, **tracked** | **45 µs** |
| the **first** tracked call, which pays for the id scan | **7.4 ms** |
| the second | 81 µs |
| `replace_text("lazy", "energetic")` over the whole document, untracked (1,950 matches) | 186 ms |
| the same, **tracked** | **366 ms** |
| `get_tracked_changes()` over the 3,900 revisions it made | **45 ms** |
| `accept_all()` over those 3,900 | **30 ms** |
| `reject_all()` over those 3,900 | 39 ms |
| `outline()` with Phase D's structural counter | 20.6 ms |
| `outline()` with Phase F's counter (16.2 item 8) | **13.9 ms** |
| `change_tracking_mode`, first read (an lxml parse of `settings.xml`) | 3.2 ms |
| `change_tracking_mode`, every read after it | **0.2 µs** |
| `change_tracking_mode = "TrackAll"` (unmarshals the part) | 17.4 ms |

A tracked edit costs **two and a half times** an untracked one, and a tracked `replace_text`
just under twice: the extra is the run isolation (two `split_at`s and the run splitting, which
is the work `Range.font` already does) and the two wrappers. That is the honest price of
writing revision markup, and it is paid per edit rather than per document.

**The id scan is the one fixed cost**, 7.4 ms on a 200-page document, and it is paid **once per
package**: `ChangeTracker` caches the counter, and the tracker itself is cached on the package,
so the second tracked call is 81 µs. It walks every node of every part already unmarshalled and
tests `isinstance(node, CTMarkup)`, which the generated model makes exact --- `CTBookmark`,
`CTMarkupRange`, `CTTrackChange`, `CTRPrChange` and the rest all extend it, and
`CommentsComment` extends it too and is the one exclusion (section 4). A part the package has
not read is not unmarshalled for an id; the annotation ids of an untouched header cannot collide
with an edit to the body in any way Word minds.

`accept_all()` over 3,900 changes in 30 ms is a tenth of the edits that made them, because it is
one pass in reverse document order over a list already collected: no re-collection, no
re-walking, and a paragraph join never disturbs a change still to do.

Nothing here changes the budgets of 12.3: `outline()` gained no field and got faster, and
`TrackedChange.to_dict()` is 180 bytes of compact JSON, so the 20 an agent would show cost under
4 KB.

### 16.5 The fixture decision

Section 7 asks for "a document with tracked changes, copied from docx4j's samples". Every
`.docx` in `~/git/docx4j`, `~/git/docx4j-core-ts` and this repository was searched for the eight
forms. The result:

- `samples/sample-docx.docx` has one `w:ins` and one `w:del`, by "Jason Harrop", 2007.
  docx4j-core-ts's own Phase F fixture, `test/fixtures/tracked-changes.docx`, is **the same
  document** (the same ids, author and dates), so copying it would have added nothing.
- **`tests/fixtures/tracked-pprchange.docx`** is docx4j's
  `docx4j-samples-docx4j/sample-docs/unmarshallFromTemplateDirtyExample.docx` copied verbatim
  (Apache-2.0, 17 KB), and it is the **only** document in any of the three checkouts with a
  `w:pPrChange`. It is Word-written and also carries a paragraph mark marked inserted, which is
  the other form no other sample has.
- A **move**, a **`w:rPrChange`** and a **tracked row** are in none of them. So
  `tests/content/conftest.py`'s `moves_package()` builds one, in the open, from XML written to
  match what Word writes: a `w:moveFrom` / `w:moveTo` pair, a run whose `w:rPrChange` records
  the italic it used to be, an inserted row and a deleted row. It is declared as hand-built in
  `tests/README.md` and in its own docstring, exactly as Phase G's `threaded_package()` is
  (15.5). If a genuine Word-written one turns up it should replace it, and the tests would not
  change.

### 16.6 What Phase E needs

- **A bound control's `insert_text` writes through to the custom XML node** (section 4), and it
  now runs through a `Paragraph.splice` that may be writing revision markup. The write-through
  hook belongs *outside* the tracked branch: the data node takes the new text whatever the mode
  is, because Word refreshes a bound control from the data on open and a `w:del` in the control
  does not change the data. 14.6 named `ContentControl._extend` and `Paragraph.splice` as the
  one place; it still is.
- **`ContentControl.delete()` stays untracked** (section 4, 14.7), and a test now pins it while
  the mode is on.
- **The two id spaces are three.** Revision ids are `ChangeTracker.next_id()` over every
  `CTMarkup`, comment ids are `next_comment_id`, and `w:sdt/@w:id` is `next_sdt_id(root)`
  (Phase A, 10.3 item 3), which is a fourth thing again. A typed control Phase E creates should
  take its id from the last of those, not from the tracker.

### 16.7 What Phase H needs

- **A list paragraph's `w:numPr` is a paragraph property**, so `attach_to_list` and
  `detach_from_list` must go through `Paragraph._p_pr()` like every other property setter, and
  they will then record a `w:pPrChange` while tracking is on --- which is what Word does for a
  numbering change on an existing paragraph. `start_new_list()` on a paragraph this author
  inserted records nothing, by 16.2 item 6.
- **`w:numberingChange` is not written.** It is the deprecated numbering revision
  (ECMA-376 17.13.5.19) and Word writes `w:pPrChange` instead; `TrackedChange` does not offer
  it, and a document that carries one is left alone.
- **The numbering part is not tracked at all**: a revision is body markup, and a definition
  added to `/word/numbering.xml` is a part edit. Nothing in Phase H needs a tracked branch
  beyond the paragraph property one.

*Implemented 2026-09-17 exactly as written, section 18; three tests in
`tests/content/test_lists.py` pin the three points, and the reject test asserts the markup is
gone rather than only the value.*

### 16.8 What the Word check is for

`scripts/acceptance.py` writes `8-tracked-changes.docx`: `samples/2010-sample1.docx` with the
author set, the mode on, a replacement, an inserted paragraph, a deleted paragraph, a bold run,
a table row added and one deleted, and a comment on the replacement. Two paragraphs and the
table are written **before** the mode goes on, so that there is something of the document's own
to delete and to re-format. What to look for is in `tests/README.md`: the Review pane listing
each change with its author and date, Accept All leaving the intended document, Reject All
restoring the pre-edit one, the comment surviving both, and a save-close-reopen with no repair
prompt. **Not yet run.** The Compatibility Checker note of 15.7 may appear again, for the same
reason: the source is a Word 2010 document.

### 16.9 A defect found the same day: a comment inside a same-author insertion

**The defect.** A comment on text that lay **wholly inside** this author's own `w:ins` --- which
is exactly what commenting on a `replace_text` gives, the commonest thing the audit trail of
section 3.4 does --- had its `w:commentRangeStart`, its `w:commentRangeEnd` **and its reference
run written inside the `w:ins`**. Accepting the revision was harmless, but rejecting it deleted
the comment with the insertion, which is precisely what section 15.6's marker hoist exists to
prevent.

**The cause was not in Phase G's hoist**, which is correct and untouched. It was a stale parent
pointer in `Paragraph._delete_text`. Moving the runs into the new `w:del` is
`ChangeTracker.deletion(items)`, which sets each run's `parent` to the `w:del`; the code then
asked `group[0].run.parent` for "what held this run", got the `w:del` it had just made, and gave
both the `w:del` and the `w:ins` of the replacement that as their `parent`. The two elements sat
in the right place in `w:p/@content` --- the XML was valid and every text test passed --- but
`_marker_site` walks `segment.run.parent` and then **that** element's parent to find the list to
hoist into, found the `w:del` instead of the `w:p`, could not find the `w:ins` in the `w:del`'s
own list, and fell through to its un-hoisted branch. `revision_of` was reading the same wrong
`owner`, so the fix repairs that too.

**The fix** is four lines: `_Target` now captures `parent` at collection time, before any run is
moved, and the `w:del` (and the anchor the following `w:ins` is placed against) take that. Three
tests pin it --- the markers and the reference run are **siblings** of the `w:ins` and the two
revisions are children of the `w:p`; the comment survives `accept_all()` with its range still
reading `"report"`; it survives `reject_all()` with an **empty** range where it was, and
`get_comments()` still lists it --- and a fourth does the same for a comment on a **whole
paragraph inserted while tracking is on**, where rejecting joins the paragraph into the one
before it and carries the markers along.

The lesson for anything else that moves elements while tracking: **read a parent before the
move, never after**. `wrap_new_runs`, `Paragraph.insert_break` and `Body.insert_break` set the
wrapper's parent explicitly and were never affected; `_insert_tracked`'s non-anchor path reads a
parent nothing has moved.

The suite was **1,125 tests** at that point (1,124 passing plus one `xfail`); the four new ones
are `tests/content/test_tracking.py`'s. Section 16.10, the same day, took it further.

*2026-10-21: the aim of this section, a comment that survives the rejection of what it explains,
is withdrawn ([CR-010](CR-010-tracked-changes-as-word-resolves-them.md) section 12.8). Word 16's
Reject All of artefact 8 removed such a comment, and the tracker now writes Word's own form, the
range start inside the `w:ins`, so the engine removes it too. This section's tests are changed
to that, and renamed where their names said "survives" or "hoisted"; the lesson about parents
stands.*

### 16.10 What the Word check of artefact 8 found (2026-09-17)

The Word check of `8-tracked-changes.docx` **failed**, in three ways, and two rules came out of
it. Both are Word's, neither is docx4j's --- docx4j's `AcceptTrackedChanges` reads revision
markup and never writes any, so it could not have said.

**1. A deleted row was shown pink and not struck through.** The row carried
`w:trPr/w:del` and nothing else: its cells' runs were still plain `w:r`/`w:t` and their paragraph
marks were unmarked. Word writes a deleted row as the row mark **and** every run of every cell in
a `w:del` with `w:delText` **and** every cell paragraph's mark marked `w:pPr/w:rPr/w:del` --- the
exact mirror of the inserted row this phase already wrote correctly. A row marked but not emptied
is a row Word knows is going and whose text it still believes is live, which is what the pink
without strikethrough was saying.

`ChangeTracker.mark_row_deleted` is unchanged (it writes the row mark, and nothing else should);
the new `track_deleted_row(tracker, row, body)` wraps it and empties the row through
`Paragraph.delete_text_tracked` and `mark_paragraph_deleted` --- the **same primitives a
paragraph deletion uses**, so accepting and rejecting need no special case. `Table.delete_rows`,
`Table.delete`, `TableRow.delete` and `Body.clear` all go through it. A row **this author
inserted** is now taken back whole instead, as deleting text this author inserted is (section 4);
the caller removes it and there is no revision left behind.

**The row is still one `TrackedChange`, and that is a decision.** The cell-level revisions a row
insertion or deletion is made of --- same author, same direction --- are **folded into** the row's
change, because that is what Word's Reviewing pane shows and what an agent means by "the row I
deleted"; `folded_in_row(change)` is the function, accepting or rejecting the row processes them,
and anything else inside the row (another author's edit, a formatting revision) is **listed
separately and is not touched**. A three-cell deleted row is therefore one change and not seven.

**2 and 3. The appended paragraph could not be seen, and Reject All hung Word.** The inserted
paragraph was the body's last block and carried its own `w:pPr/w:rPr/w:ins`. **Word never marks a
container's final paragraph mark as inserted**, because that mark cannot be deleted: pressing
Enter at the end of the last paragraph marks the **preceding** paragraph's mark and gives the new
paragraph the original, unmarked final mark. A final mark marked inserted is a revision Word
cannot reject --- it hung, and the changes stayed as they were.

So `track_inserted_blocks(tracker, elements, container)` replaces the per-paragraph call in
`Body.insert_element`, which is where `insert_paragraph`, `insert_xml`, `insert_ooxml` and
`insert_markdown` all arrive. A paragraph with nothing after it but the other paragraphs of the
same insert **shifts its mark back one**: the paragraph before it takes it. For a fragment of
three appended blocks that marks the paragraph that was already there and the first two inserted
ones, and leaves the third --- the one that now ends the container --- unmarked, which is exactly
what Word writes for three presses of Enter. In the **middle** of a container nothing changes:
each inserted paragraph carries its own mark, as section 4 says and as docx4j-core-ts does. With
no paragraph before it (an empty container, or a table) nothing is marked and only the runs are
wrapped: there is no earlier mark for the break to live on, and rejecting then leaves the
paragraph empty rather than removing it.

Three things follow from the shift:

- **The take-back follows the mark.** `insertion_mark_of(paragraph, container)` answers "which
  mark records this paragraph's insertion" --- its own, or the previous paragraph's when it is
  last --- and `Paragraph.delete()` clears that one when it takes its own insertion back.
- **Rejecting an inserted mark keeps the surviving paragraph's own properties.**
  `join_with_next(..., keep_properties=True)`. docx4j's rule --- the joined paragraph takes the
  *next* one's `w:pPr` --- is right for **accepting a deleted mark**, where the mark that
  survives is the next one's; in the reject direction the paragraph that survives is one the
  document already had and nobody edited, and taking the new paragraph's (usually empty)
  properties would strip its style. A test appends to a `Heading1` paragraph and rejects it.
- **No fixture could be copied.** Every Word-written `.docx` in the three checkouts was searched
  again: none has a deleted table row, and none has a final paragraph whose mark is marked
  inserted --- which is itself the evidence that Word never writes one. The expected markup in
  the tests is therefore built from Word's rules and says so, as `moves_package()` does (16.5).

**The numbers.** The suite was **1,131 tests** at that point; `tests/content/test_tracking.py` was 58. Seven of its
tests pinned the form Word rejected --- an inserted paragraph's own mark at the end of a body, and
six changes for an inserted two-by-two table --- and were **changed to the new rules**, not the
other way round. Artefact 8 was rebuilt: the inserted paragraph now goes **after the first
paragraph**, where a human can see it, a second one is appended at the very end so that the
final-mark rule is exercised, and the table is written before both so that the body ends with a
paragraph. Accepting gives the intended document, rejecting gives back exactly the document that
was there before the mode went on, and the comment survives both.

*CR-010 (2026-10-16 and 2026-10-18) took 16.10 further in two places. The engine's join keeps
the **next** paragraph's properties and id in both directions, as Word's does (CR-010 section
10.6, C10), so `keep_properties` went with Phase F's `join_with_next`. And Word's own form for
Enter at the end of a paragraph records, on the new line, the properties the old mark carried
when they differ --- a `w:pPrChange` holding Heading 1 after a heading (docx4j-core-ts check 29,
29a) --- which this tracker now writes for the appended paragraph, so rejecting an append after a
heading gives the heading back (CR-010 section 12).*

### 16.11 The last of it: the mark goes with the break it recorded

The Word check's second rule (16.10) left one thing half done, and a second check of the
regenerated artefact found it: **rejecting an inserted paragraph mark joined the paragraphs but
left the mark behind**, so `reject_all()` over a loaded document ended with the text right, an
empty paragraph where the inserted one had been, and `get_tracked_changes()` still listing the
two `mark` changes. Accepting was clean throughout.

The cause is `keep_properties`, introduced in 16.10. docx4j's join replaces the surviving
paragraph's properties with the **next** one's, and that wholesale replacement is what used to
carry the `w:pPr/w:rPr/w:ins` away; keeping the surviving paragraph's own properties --- which
16.10 had to do, so that rejecting an appended paragraph does not strip the formatting of a
paragraph nobody edited --- left the mark sitting in them. `TrackedChange.reject()` now drops it
explicitly after the join, which is what "the break this mark recorded is gone" means. One line,
and `join_with_next`'s docstring says whose job it is.

Both forms were affected and neither was covered: the own-mark form in the middle of a container
and the shifted-back form at the end. The tests that did pass passed because they asserted the
**text** after rejecting and not the markup, and because they ran over a created package whose
paragraphs had no properties to keep. `test_rejecting_both_mark_forms_of_a_loaded_document_leaves_the_source`
now runs the coordinator's own reproduction --- a **loaded** document, a
paragraph inserted in the middle and one appended, rejected through `reject_all()` **and** one
change at a time in reverse --- and asserts three things the older tests did not: the body is the
source document, `get_tracked_changes()` is **empty**, and no `w:ins` or `w:del` is left in the
part. The two neighbouring tests gained the same two assertions.

The lesson, beside 16.10's: **a test that rejects must assert the markup is gone, not only that
the text came back.** Text equality passed through every version of this defect --- and 16.12
takes it to its conclusion, asserting that the whole part is canonically what it was.

### 16.12 The invariant, and what proving it cost

The defect the second Word check did not find: **rejecting an inserted paragraph in the own-mark
form kept the inserted element and discarded the original next paragraph's**. The join moved the
original's content into the inserted `w:p`, so the original's attributes --- its `w:rsid*` and,
on a document Word stamps, its `w14:paraId` --- went with the element. An agent's address for a
paragraph **nobody edited** would break after a reject, which is the address promise of section
3.4.

**The rule now**: rejecting an inserted mark leaves the **original** paragraph standing, in both
forms. At reject time the inserted paragraph's runs have already been rejected, so the one still
holding content is the original and it survives; when that does not decide it --- both empty, or
both holding content --- the one carrying more of the document's own attributes wins
(`w14:paraId`, `w:textId`, the four `w:rsid*`), and a genuine tie goes to the **next** paragraph,
which is the original in the own-mark form. Whichever survives keeps its element, its attributes
and its properties; the other's leftover content is merged into it.

Then the invariant the coordinator asked for, which is the test that would have caught every
defect of 16.9, 16.10 and 16.11 at once:

> Over a **loaded** document, with tracking on, perform **every verb this phase tracks** ---
> `replace_text`, `insert_text` at Start and End, `insert_paragraph` after the first and appended
> at the end, `insert_markdown` of a three-block fragment, `Paragraph.delete`, `font.bold`,
> `alignment`, `insert_table`, `add_rows`, `delete_rows`, `insert_inline_picture` --- and then
> `reject_all()`. The body must be **canonically** what it was (`scripts/canon.py`'s normal
> form, the one CR-002's round trip uses), `get_tracked_changes()` empty, every `w14:paraId`
> still on its paragraph, and `describe()` and `outline()` in agreement.

It **holds**, and proving it found five more defects, none of which any earlier test could see,
because every earlier test asserted text rather than markup:

1. **`insert_inline_picture` wrapped the paragraph's own runs.** It called `wrap_new_runs`, which
   wraps *every* top-level run; rejecting the picture then took the paragraph's text with it.
   `wrap_run(tracker, run, paragraph)` wraps the one run the verb added.
2. **A split run was never put back together.** Isolating `document` for a `w:del` splits
   `<w:t>document.</w:t>` into `document` and `.`, and rejecting the deletion restores the text
   but not the run. `merge_runs` now joins them at the boundary a revision vacates, and
   `tidy_runs` makes a second pass after `accept_all()` / `reject_all()`, because the order the
   changes come in decides what is mergeable when. **It is as narrow as it can be**: the two runs
   must be identical but for their content (the same `w:rPr` by value, the same `w:rsidR` /
   `w:rsidRPr` / `w:rsidDel`, which a split now copies onto both halves) **and** be the two
   halves of one split **this package made** --- `_split_runs` on the package is
   `id(tail) -> id(head)`, filled at every split and remapped as halves merge. An earlier version
   merged on equality alone and joined runs that four of the sample documents keep apart; a
   reloaded package remembers nothing and merges nothing, which is the honest answer.
3. **`xml:space` came and went.** The halves of a split need `preserve` where the whole did not,
   so the joined `w:t` has to lose it --- but only when the **split** put it there: a redundant
   `xml:space="preserve"` the document itself wrote (`tests/fixtures/nested-table.docx` has two)
   must stay. `_split_spaces` on the package records the `w:t`s whose attribute a split set, and
   nothing else is ever cleared.
4. **A property setter stopped recording `w:pPrChange`.** Since 16.10 an `ins` on a paragraph's
   mark may belong to the paragraph *after* it, so "this paragraph's mark is an insertion of
   ours" no longer means "we inserted this paragraph" --- and `_p_pr()`'s optimisation (16.2 item
   6) misfired, applying alignment to a pre-existing paragraph with no revision at all.
   `_inserted_paragraphs` on the package is the precise answer, filled by `track_inserted_blocks`.
5. **An emptied `w:trPr` husk** was left when a row revision was accepted or rejected.

**Where it holds.** All three documents the test runs over --- `samples/2010-sample1.docx`
(no `w14:paraId`), `samples/sample-docx.docx` (revisions of its own, which `reject_all()`
rejects too, so the control is the source with **its** revisions rejected) and
`samples/DrawingML_GraphicData_wps.docx` (Word-stamped `w14:paraId`) --- and, measured over the
whole corpus while the fixes were made, **19 of the 20 documents** in `samples/` and
`tests/fixtures/`. The exception is `samples/invoice2013.docx`, whose body ends with two
block-level bookmark elements: a paragraph appended there has no preceding **paragraph** to carry
its mark (16.10), so nothing is marked and rejecting empties the paragraph rather than removing
it. That residue is pinned by
`test_a_paragraph_appended_where_no_paragraph_can_carry_its_mark` rather than left to be
rediscovered.

**The accept side is asserted differently, and that is a decision.** `accept_all()` gives the
same **text**, the same paragraph ids and no revision markup as the same calls made untracked ---
but not the same runs: an accepted insertion stays a run of its own where an untracked
`insert_text` puts the characters into the run that was there. Word leaves the same, the two
documents are semantically identical, and making them identical byte for byte would mean merging
an accepted insertion into its neighbours, which is a different rule from putting a split back
together. One id may differ too, and it is the mark join's: accepting a deleted paragraph mark
keeps the **first** paragraph's `w14:paraId` and takes the second's properties, as docx4j's
`AcceptTrackedChanges` does, where an untracked delete removes the first paragraph and keeps the
second's id.

The suite is **1,138 tests** (1,137 passing plus one `xfail`; 1,129 of them fast, 55.0 s, and
60.6 s for the whole); `tests/content/test_tracking.py` is 65.

## 17. Phase E implementation notes (2026-09-17)

Custom XML parts, XML mapping, the typed content-control kinds,
`insert_content_control` and the two template verbs (section 3.7), with the
bindings rules of section 4. The phase is the last of the Office JS surface:
with it, **every one of the 200 non-extension members of
`tests/office_js_subset.json` is implemented**, and the test's "later phases
still to come" line is empty for the first time.

The shape of it is CR-002's, one simplification lighter. docx4j-core-ts had to
build an XPath engine, warm it, and make every selection asynchronous; **lxml's
XPath 1.0 is complete and synchronous**, so `select_nodes(xpath,
namespace_mappings=None)` is a call, there is no `load()` to await, no optional
dependency, and the design section that described the engine has no counterpart
here.

### 17.1 What landed

A new package, `docx4j_py/model/customxml/`, and the members it hangs off the
existing views.

| file | lines | what |
|---|---:|---|
| `customxml/xpath.py` | 184 | `parse_prefix_mappings` / `format_prefix_mappings` (Word's `xmlns:ns0='urn:invoice'` string), `select(context, xpath, mappings)` over lxml, `canonical_xpath_of(node) -> CanonicalXPath(xpath, prefix_mappings)` |
| `customxml/nodes.py` | 670 | `CustomXmlNode` (the full DOM-shaped node model: `base_name`, `namespace_uri`, `node_type`, `node_value`, `text`, `xml`, `xpath`, `attributes`, `child_nodes`, `child_elements`, `parent_node`, `first_child`, `last_child`, `next_sibling`, `previous_sibling`, `owner_part`, `has_child_nodes`, `select_nodes`, `select_single_node`, `append_child_node`, `insert_node_before`, `remove_child` / `remove_child_node`, `replace_child_node`, `delete`, `get_xml`, `set_xml`, `to_dict`), `CustomXmlPrefixMapping`, `CustomXmlPrefixMappingCollection`, `namespaces_of`, `node_for`, `require_node` |
| `customxml/parts.py` | 679 | `CustomXmlPart` (`id`, `namespace_uri`, `built_in`, `document_element`, `namespace_manager`, `schema_collection`, `get_xml`, `set_xml`, `select_nodes`, `select_single_node`, `insert_element`, `insert_attribute`, `update_element`, `update_attribute`, `delete_element`, `delete_attribute`, `delete`, `touch`, `part`), `CustomXmlPartCollection` (`items`, `get_item`, `get_by_namespace`, `add`, `apply_bindings`, `update_from_content_controls`, `describe`, `fill`, `__len__`, `__iter__`), `BUILT_IN_NAMESPACES`, `normalise_id`, `custom_xml_parts_of` |
| `customxml/mapping.py` | 223 | `XmlMapping` (`is_mapped`, `xpath`, `prefix_mappings`, `store_item_id`, `custom_xml_part`, `custom_xml_node`, `data_binding`, `set_mapping`, `set_mapping_by_node`, `delete`, `to_dict`) |
| `customxml/kinds.py` | 627 | `CheckboxContentControl`, `DatePickerContentControl`, `ListContentControl` with `DropDownListContentControl` and `ComboBoxContentControl`, `ContentControlListItem`, `PictureContentControl`, `RepeatingSectionContentControl`, `GroupContentControl`, `kind_view`, `format_date` (Word's .NET `w:dateFormat` patterns) |
| `customxml/insert.py` | 199 | `insert_content_control_in_body` / `_in_paragraph` / `_in_range` |
| `customxml/bindings.py` | 447 | `apply_bindings`, `update_from_content_controls`, `write_control_to_node`, `runs_for_value`, `bound_bodies`, `controls_of`, `is_container`, the frozen `BindingEntry` and `BindingResult` |
| `customxml/template.py` | 583 | `describe_template` and `fill_template`, the frozen `Skeleton`, `BindingInfo`, `TemplatePart`, `FillEntry` and `FillResult` |
| `customxml/__init__.py` | 142 | the exports |
| **the package** | **3,754** | |

| changed | lines | what |
|---|---:|---|
| `model/content/controls.py` | +456 | `placeholder_text`, `appearance`, `color`, `cannot_delete`, `cannot_edit`, `remove_when_edited`, `is_showing_placeholder`, `run_properties`, `is_multi_line`, `xml_mapping`, the seven `*_content_control` properties, `properties()` / `put_property` / `remove_property` with `SDT_PR_ORDER`, `set_bound_content`, `set_checkbox_glyph`, `write_through`, `insert_copy_after`, and the write-through call in `insert_text` |
| `model/content/__init__.py` | +59 | `pkg.custom_xml_parts` as a property that imports this package on first use, and sixteen lazy names |
| `model/content/body.py`, `paragraph.py`, `range.py` | +43 | `insert_content_control(kind="RichText")`, three lines of delegation each |
| `model/content/errors.py` | +17 | `BindingError` |
| `model/content/trial.py` | +40 | `TrialPart.mark_modified` / `is_modified`, `TrialPackage.custom_xml_parts`, and the index entry `discard_added_parts` now clears |
| `openpackaging/parts/default_xml_part.py` | +58/-19 | the parsed-versus-modified split (17.3) |
| `openpackaging/parts/wml/comments.py` | +18 | `_touch(part)` after the four in-place edits of the two lxml comment parts |
| `openpackaging/packages/opc_package.py` | +5 | one slot for the collection |

Tests: `tests/content/test_customxml.py` (22), `tests/content/test_controls_typed.py`
(30), `tests/agent/test_template_workflows.py` (13), and two more in
`tests/content/test_office_js_subset.py`. **1,138 before, 1,205 after**, and
1,212 once the reports of 17.9 were tested.

### 17.2 Departures from section 3.7 and section 4, all deliberate

1. **`built_in` is by namespace, not by store item id.** Office JS's `builtIn`
   means "one of Word's own property stores", and the TypeScript engine decided
   the test is the document element's namespace (core properties, extended
   properties, custom properties, cover-page properties, Dublin Core). That sits
   exactly beside section 4's rule that the three well-known docProps **store
   item ids** are not special-cased: a binding to one of them resolves only when
   the package really holds such a part, and `custom_xml_part` answers None
   otherwise rather than reaching into `/docProps/core.xml`.
2. **`insert_element` takes `namespace_mappings` third and `index` fourth**, and
   `insert_attribute` / `update_attribute` / `delete_attribute` take it last.
   Office JS's desktop-only signatures put it second, before the XML. Putting it
   after, with a default, makes the common call two arguments ---
   `part.insert_element("/invoice/lines", "<lineitem/>")` --- for a part with one
   namespace or none, which is every part in `samples/`. These six members are
   therefore **outside** the compatibility promise: they are not in
   `tests/office_js_subset.json`, and a test asserts that they are not, so the
   departure cannot be forgotten.
3. **A `w15:dataBinding` keeps its namespace when it is rewritten.** The
   TypeScript engine always writes `w:dataBinding`, which on a repeating section
   or a container-bound rich-text control leaves Word holding *two* bindings,
   because `put_property` matches on the namespace as well as the local name.
   `XmlMapping._write` reads the namespace of the binding it is replacing and
   writes back into it; a control with no binding at all gets `w:dataBinding`,
   which is what Word writes for a text control. `test_a_w15_binding_keeps_its_
   namespace_when_it_is_rewritten` pins it on `samples/invoice2013.docx`'s own
   repeating section.
4. **`set_mapping` resolves before it writes** (the TypeScript engine's rule,
   adopted): the candidates are the control's current part, then the customer's
   own parts, then Word's property stores, and the first that resolves the XPath
   is written. An XPath that resolves nowhere leaves the binding exactly as it
   was and the call answers `False`. `set_mapping_by_node` cannot fail and
   answers `True`.
5. **Dates are formatted in English, whatever `w:lid` says.** Section 4 asks for
   "the `w:lid` locale". `format_date` implements the .NET token set Word's
   `w:dateFormat` uses --- `d`, `dd`, `ddd`, `dddd`, `M` to `MMMM`, `yy` to
   `yyyy`, `H`, `h`, `m`, `s`, `tt`, and quoted literals --- and takes the locale,
   but the month and weekday names come from one committed English table.
   Python's `locale` module is process-global and not thread-safe, which CR-001
   section 14.7's thread rule forbids, and `babel` would be a second dependency
   where decided question 6 allowed one. `en-AU`, `en-GB` and `en-US` --- which
   is what Word writes in practice, and what `invoice2013.docx` carries --- name
   the months identically, and the invoice's `d MMMM yyyy` gives
   `29 January 2015`, which is what Word shows. A non-English `w:lid` falls back
   to the same names, and the docstring says so.
6. **The checkbox glyphs come from `w14:checkedState` / `uncheckedState`**, as
   section 4 requires and docx4j does **not**: `BindingTraverserXSLT.checkboxRun`
   hard-codes `☒` / `☐` and MS Gothic with a `// TODO: use the symbols specified`
   beside it. `_symbol_of` reads the stored value as a hex code point when it
   looks like one (`2612`) and as a literal glyph otherwise, falling back to
   Word's defaults; `is_checked = True` writes `w14:checked` **and** the glyph
   run, because Word draws the box from the content.
7. **`update_from_content_controls` writes `true` / `false`, the entry's
   `w:value` and the stored `w:fullDate`**, where docx4j writes the rendered
   glyph and skips dates altogether. Section 4 makes this a rule; the TypeScript
   CR calls docx4j's behaviour a data-loss bug, and this port agrees.
8. **A `fill()` key matches an XPath, then a `w:tag`, then a `w:alias`**, in that
   order, and a key that matches none is *reported* in `FillResult.skipped` with
   the code `no_binding` rather than raised. A template fill is a bulk operation;
   an agent wants the list of what did not land, not the first exception.
9. **`describe()` and the binding results cut a value at 200 characters.**
   `samples/invoice2013.docx`'s picture binding holds a 9 KB base64 PNG in its
   node, and `describe().to_json()` was 31 KB before the cut and 6.5 KB after;
   `apply_bindings().to_json()` was 31 KB and is 5.7 KB. Section 3.4's budgets
   are what a tool result has to live inside. `describe(max_value_chars=None)`
   gives the whole value back.
10. **`CustomXmlPart.delete()` is refused inside a `dry_run`.** Section 14.4 made
    an *added* part undoable, and `add()` is; a *deleted* part is not, because
    un-deleting one would mean re-registering the part, its properties part, two
    relationships, two content types and every mapping the delete unlinked. The
    trial raises `ContentError("dry_run.delete_part")` and says to delete on the
    real package instead, which is honest where doing it and hoping would not be.
11. **`delete()` unlinks the mappings it can reach, and says which.** The
    TypeScript engine's rule: only the controls of the parts already unmarshalled
    are visited, so a document whose main part was never read keeps a
    `w:dataBinding` naming a part that is gone --- which Word reads as an unbound
    control. `part.unlinked` holds the XPaths that were unlinked, so a caller can
    report it.
12. **`insert_content_control` at body level refuses an empty body.** Office JS
    would make an empty control; a control that wraps nothing is a thing a caller
    almost never means, and the error names the fix.
13. **`RepeatingSectionContentControl.insert_item_after(index)` is an extension**
    in name --- Office JS has no such method --- and a structural deep copy with a
    fresh `w:id` from `next_sdt_id`, which is what Word's `+` button does.
14. **`ContentControlListItem` and the two list kinds share one class.** Office
    JS's `ListContentControl` is the shape; `DropDownListContentControl` and
    `ComboBoxContentControl` subclass it and add nothing, so that
    `control.drop_down_list_content_control` is None on a combo box and the
    other way round, as Office JS has it.

### 17.3 The engine change: parsed is not modified

The one change outside the content layer, and the reason the phase's central
promise holds. `DefaultXmlPart` used to write its **tree** back whenever the tree
existed, so merely reading `part.tree` --- which is what `select_nodes` does ---
re-serialised the part and lost the source's bytes. CR-002's rule is that a part
which is only read goes out byte for byte, and CR-003 section 3.7 repeats it for
custom XML specifically.

The split is the one docx4j-core-ts added for the same reason, in **58 lines**:

* `tree` parses and caches, and marks nothing;
* `mark_modified()` adopts the tree: from then on `xml` serialises it;
* `set_tree`, `set_bytes` and `set_xml` mark it too, because they *are* the
  content;
* `is_parsed` and `is_modified` are both readable, and `describe()` already
  tested the first.

Two callers had to be told. `openpackaging/parts/wml/comments.py` edits
`w16cid:commentsIds` and `w16cex:commentsExtensible` in place, so its four
mutators call `_touch(part)`; and `TrialPart` answers `mark_modified()` itself,
because `__getattr__` would otherwise hand it to the **real** part and let a
trial's node edit escape. Nothing else in the repository edits an lxml part's
tree, and the whole suite passed unchanged after the split, which is the evidence
that no other caller was relying on the old behaviour.

`test_reading_every_part_and_node_leaves_the_document_byte_for_byte` is the
promise: `invoice2013.docx` loaded, every custom XML part's XML read, every child
node's text and every attribute read, `describe()` called, saved --- and every
entry of the zip, `customXml/item1.xml`, `customXml/itemProps1.xml` and
`word/document.xml` included, is the source's bytes.

### 17.4 The numbers, measured

Against `samples/invoice2013.docx` (13 parts, 22 content controls, 20 bindings, a
28 KB `customXml/item1.xml`), the part and the body already read:

| call | |
|---|---:|
| `pkg.custom_xml_parts` (the collection, nothing parsed) | **under 1 µs** |
| `part.document_element`, parsing the 28 KB part | 1.3 ms, once |
| `part.select_single_node("/invoice/customer/company")` | **5 µs** |
| `body.content_controls` (22 of them) | 41 µs |
| `describe()`, the body already read | **1.0 ms** |
| `describe()`, nothing unmarshalled (the lxml path, `load()` included) | 2.2 ms |
| `apply_bindings()`, 20 bindings | **1.8 ms** |
| `update_from_content_controls()`, 20 bindings | 1.4 ms |
| `fill()` of four keys, `apply_bindings` included | 2.9 ms |
| `insert_content_control` at range level | 257 µs |
| `custom_xml_parts.add()` of a small part, on a created package | 0.9 ms |

| result | chars of JSON |
|---|---:|
| `describe().to_json()` | **6,563** |
| the same with `max_value_chars=None` | 31,473 |
| `apply_bindings().to_json()` | **5,728** |
| the same before the cut of 17.2 item 9 | 30,633 |

`apply_bindings` at 1.8 ms for twenty bindings is 90 µs a binding, and three
quarters of that is `body.content_controls` plus the twenty XPath evaluations;
the XPath itself is 5 µs, so the cost is the walk, not the engine. Nothing here
needed a cache.

`insert_content_control` at 257 µs is dominated by `next_sdt_id`, a `find` over
the whole part's tree --- the same shape as section 14.5's `next_drawing_id`, and
the same answer: one control in one document does not justify a cache, and a
phase that inserts them in a loop should add one.

Importing `docx4j_py` is **unchanged at 0.66 s**, because nothing imports this
package until something asks for it: `pkg.custom_xml_parts` is a property that
imports it on first use, and `insert_content_control` a method that does. The
package itself costs **53 ms** to import when it is first touched. The suite is
**1,138 tests in 64.0 s before, 1,205 in 63.9 s after**; `-m "not slow"` is 1,195
in 55 s. (`test_a_warm_import_is_faster_still` is timing-sensitive and failed once
in five runs of the full suite on a loaded machine, before and after this phase
alike; it is not a Phase E regression.) The seven tests of 17.9 take it to
**1,212 in 63.3 s**.

### 17.5 The fixture decision

`samples/invoice2013.docx` is Word-authored and carries a checkbox, a date
picker, a picture control, two `w15:repeatingSection`s with their
`w15:repeatingSectionItem`s, and twenty bindings of which three are
`w15:dataBinding` --- everything section 7 promised. What **no** document in
`samples/`, in docx4j's repository or in docx4j-core-ts carries is a **drop-down
list, a combo box or a group control**, and none was fabricated: those three
kinds, and every `w:sdtPr` property setter, are exercised on documents this
engine builds with `insert_content_control`, which is what the TypeScript engine
did and what section 16.5 established as the rule for this repository. A
namespaced custom XML part is built the same way, because the invoice's
`<invoice>` has no namespace at all --- which is *why* its twenty bindings carry
an empty `w:prefixMappings` and paths like `/invoice[1]/customer[1]/contact[1]`.

### 17.6 What is not in this phase: OpenDoPE

docx4j's `OpenDoPEHandler` is a second templating system layered over the same
markup, and none of it is here:

* **conditions** (`od:condition` in `w:tag`, the `ConditionsPart`): a control
  whose content is removed when a test over the data fails;
* **repeats as a section per node** (`od:repeat`, `od:rptd`, `od:RptPosCon`): the
  `w:sdt` is *cloned* once per node the XPath selects, with the descendants'
  XPaths rewritten to the repeat's index. A `w15:repeatingSection` is Word's own
  feature and is left exactly as it is: it is a container, never bound, and
  `fill()` fills the items that already exist;
* the **`od:Handler`** extensions (pictures from base64, XHTML content,
  `altChunk` documents).

What *is* read is an OpenDoPE **XPaths part** (`http://opendope.org/xpaths`),
when a document has one: `describe()` adds its `xpath/@id`, `@name` and
`dataBinding` entries to the skeleton, because that is where docx4j-mcp's
`describe_template` finds the question names. `invoice2013.docx` has none, so its
skeleton comes from `w:dataBinding` alone and `skeleton.open_dope` is False.

The other two things this phase counts as **skipped** rather than failed, per
section 4: a **picture** binding, which needs the `a:blip` embed replaced from
base64, and an **explicitly rich-text** binding (`w:sdtPr/w:richText`), which
carries a whole flat OPC package rather than a value. Both are reported with
their reason and their code, so a caller sees them.

### 17.7 Two defects the tests found

Recorded because both were silent, and both are the kind that a value read back
through the view that wrote it would have hidden (section 16.11's lesson):

1. **A dry run's `apply_bindings` edited the real document.** `bound_bodies`
   reached a part's body through `part.body`, and `TrialPart` has no `body` of
   its own, so `__getattr__` handed the attribute to the **wrapped** part and the
   trial wrote its bindings into the real tree. It goes through
   `body_of(part)` --- which reads `part.contents`, and a `TrialPart`'s
   `contents` is the copy --- and `test_a_dry_run_of_a_fill_leaves_the_document_
   alone` compares the saved bytes.
2. **Two empty controls asked for at the same offset came out reversed.** The
   insertion index stopped at the last run *with text*, so a second empty control
   at the end of a paragraph landed in front of the first. `_offset_index` now
   walks past anything already sitting there that carries no text, and the
   end-to-end test asserts the two controls in the order they were asked for.

A third, smaller: `w15:color/@w:val` is `ST_HexColorAuto`, a union with
`xs:hexBinary`, so a **parsed** document hands the colour back as `bytes` while a
document this API built hands back the string it was given. `color` converts.

### 17.8 What Phase J (the python-docx facade) needs

Phase J sits on a complete core, which is why section 8 put it after this one.

* **The whole Office JS subset is implemented.** `tests/office_js_subset.json`'s
  200 non-extension members are all present and the subset test's "later phases"
  line is empty, so the facade has a complete surface to delegate to and its own
  subset list (`tests/python_docx_subset.json`) is the only thing left to write.
* **python-docx has no custom XML.** Nothing in this phase has a python-docx
  counterpart, so Phase J inherits no obligations from it; `document.part` and
  the `_Body` shim are what its list will need, and both are Phase B's.
* **`put_property` / `remove_property` is the one way to set a `w:sdtPr` child**,
  and `SDT_PR_ORDER` is the order Word writes them in. Anything that adds another
  property --- a facade, or Phase H's lists --- should go through it rather than
  appending to the choice list, or Word reads the control and rewrites it.
* **`insert_content_control` is the only verb that wraps existing content.**
  Every other insert makes new content; a facade that offers "wrap this in a
  control" should call it rather than build a `w:sdt` by hand, because the three
  refusals (a crossed run holder, a repeating section at run level, an empty
  body) are what stop Word repairing the document.

### 17.9 The `ChangeReport` every mutation records (2026-09-17)

Phase E shipped without one, which was a gap against decided question 4 and
section 12.8: *every* mutating content-API call records one
:class:`ChangeReport` naming every part it touched, because an MCP tool returns
exactly `pkg.last_change`. A `fill_template` tool would have returned nothing at
all, and the bound control's write-through reported `('/word/document.xml',)`
although it had written a custom XML part that re-marshals on save. Fixed here.

**A package-level `recording`.** `recording(body, operation)` takes a body,
which is what every Phase B to G verb has. A custom XML node write and
`custom_xml_parts.add()` have a **package** and a **part** instead, so
`reports.recording_on(package, operation, *parts)` is the variant: the same
re-entrant machinery, the same `package._current_change` latch, a
`ChangeRecorder` whose `body` is None. `ChangeRecorder` gained `part(*names)`
--- a part or a part name, de-duplicated --- so a call can name a part its body
does not own, and `touched()` skips `address_of` when there is no body.
`CustomXmlPart.recording(operation)` is the one-liner the nodes use.

**What records what:**

| call | operation | addresses | parts touched |
|---|---|---|---|
| a node's `text` / `node_value` setter | `custom_xml_node.text` / `.node_value` | the node's canonical XPath | the data part |
| `append_child_node`, `insert_node_before`, `replace_child_node`, `remove_child`, `delete`, `set_xml` | `custom_xml_node.<verb>` | the node's XPath | the data part |
| the six XPath-addressed editors | `custom_xml_part.<verb>` | the node's XPath | the data part |
| `CustomXmlPart.set_xml` | `custom_xml_part.set_xml` | the part name | the data part |
| `custom_xml_parts.add(xml)` | `custom_xml_parts.add` | the new `ds:itemID` | **the item part, its `itemProps` part and the main part's `.rels`** |
| `CustomXmlPart.delete()` | `custom_xml_part.delete` | the `ds:itemID` | both parts and the `.rels`; each unlinked binding is a warning |
| `apply_bindings()` | `apply_bindings` | the controls whose content changed | the body parts written |
| `update_from_content_controls()` | `update_from_content_controls` | the controls read | the **data** parts written, not the body |
| `fill(data)` | `fill` | the controls that changed | the data parts **and** the body parts |
| `XmlMapping.set_mapping` / `set_mapping_by_node` / `delete` | `xml_mapping.<verb>` | the control | its body's part |
| the `w:sdtPr` setters | `control.appearance`, `control.color`, `control.cannot_delete`, `control.cannot_edit`, `control.remove_when_edited`, `placeholder_text` | the control | its body's part |
| the kind setters | `checkbox.is_checked`, `date_picker.*`, `list.add_list_item`, `list.delete_all_list_items`, `list.last_value`, `list_item.*`, `repeating_section.*`, `insert_copy_after` | the control | its body's part |

Three decisions inside that:

1. **A node's address is its canonical XPath.** `ChangeReport.addresses` is "the
   addresses touched", and an XPath into a custom XML part is the only address
   that part has; adding a field for it would have been a worse answer than
   reading the field it has. It follows that a bound `insert_text` reports two
   addresses --- the paragraph's ordinal and the node's XPath --- which is
   exactly what a caller wants to know about that call.
2. **`fill()` records one report, not one per key plus one for the apply.** A
   fill of three keys over the invoice writes three nodes and applies twenty
   bindings, which would have been thirty-four reports; `recording_on` is
   re-entrant, so the outermost owns it and everything inside is a no-op. The
   set/skipped counts go in `text_after` --- `"2 set, 1 skipped, 16 bindings
   applied"` --- and each key that matched no binding is a `warning`, which is
   what that field is for; no new field was added.
   `test_fill_records_exactly_one_report_for_the_whole_call` pins the count at 1.
3. **`tag` and `title` have no setters**, so there was nothing to record for
   them; `w:tag` and `w:alias` are read-only in this phase and a caller that
   wants to change one goes through `put_property(el.tag(val=…))`, which is
   `ContentControl`'s own extension and records nothing of its own.

**Cost**, measured as section 12.4 measured a report: `apply_bindings` over the
invoice's twenty bindings goes from 1.79 ms to **1.94 ms** (about 9 µs a
control, which is the `address_of` each applied control now costs), `fill()` of
four keys from 2.92 ms to **3.25 ms**, and one node write is **9 µs** all told.
The suite is **1,205 tests before this correction, 1,212 after**; the acceptance
artefacts are byte for byte what they were, so the Word check is unaffected.

### 17.10 What the Word check of artefact 9 found (2026-09-17)

**Word expands a bound repeating section when it opens the document**, and
section 17 said it does not. Artefact 9's row in `tests/README.md` claimed
"there is still one line item — a repeating section is a container and is never
bound, so the repeat is not expanded and Word will not add rows of its own".
The user opened the file: **Word showed two line items**, which is exactly the
number of `/invoice/lines/lineitem` nodes `samples/invoice2013.docx`'s data part
holds, though the document itself carries **one** `w15:repeatingSectionItem`.
The source opens the same way, so this is Word's behaviour and not something the
fill did.

What Word actually does, and what the two halves of the claim were:

* a `w15:repeatingSection` **is** bound — its `w15:dataBinding` selects a node,
  `/invoice[1]/lines[1]/lineitem[1]` here — and Word reads the binding as *the
  node set of that node's siblings*. On open it clones the section's single item
  once per node and reconciles the items to the nodes, which is also what the
  `+` and `×` buttons do in the other direction;
* so **the engine is still right not to expand the repeat** (17.2 item 13, and
  section 4's "a container is never bound" for `apply_bindings`, which skips it
  with a warning). Cloning the item here would give a reader *twice* as many
  rows as the data has: Word's own clones, plus ours.

The consequence is for `fill()`: what an agent means by "three line items" is
**three data nodes**, and until now `fill()` could only set fields of the nodes
that were already there. So a key whose XPath is a repeat's now takes a **list**.

**The list form.** `fill({"/invoice[1]/lines[1]/lineitem[1]": [ {...}, {...},
{...} ]})`, or the same list under the parent of the items
(`/invoice[1]/lines[1]`), or under the repeat control's `w:tag` or `w:alias`:

* the node the repeat's XPath selects is the **template**. One data node per
  list entry: the template is `copy.deepcopy`'d for each extra, with the two
  tails swapped so the part stays indented as its author left it, and surplus
  siblings of the same tag are removed;
* each entry is a mapping of **fields** — a child element name
  (`"productcode"`), or a relative XPath for anything that is not one
  (`"address/postcode"`, `"@kind"`) — and each is written through
  `CustomXmlNode.text`, so an entry names what the template node has and nothing
  else;
* a repeat whose node has **no** child elements (`invoice2013.docx`'s `note`)
  takes a list of plain values instead, and `describe()` says so by reporting no
  fields for it;
* the document is **not** touched: its one template item is left exactly as it
  is, and Word does the expansion. `apply_bindings()` then fills the item that
  is there from the first node, as it did before.

**`describe()` says what a list entry takes.** `Skeleton.repeats` was a tuple of
XPath strings and is now a tuple of frozen `RepeatInfo(xpath, fields, count,
prefix_mappings, store_item_id)`: `fields` is the template node's child element
names in order, and `count` is how many nodes the data holds — which, by the
paragraph above, is **how many rows Word will show**. An agent can now write the
list from the skeleton alone, without reading the XML. The JSON key is still
`repeats`; its members are objects rather than strings.

**Refusals, because a list is a structural change** (17.2 item 8's "report, do
not raise" is for a *value* that does not land):

| code | when |
|---|---|
| `binding.not_a_repeat` | a list under a key that is not a repeat's XPath, its items' parent, or the repeat control's tag or title; the hint lists the repeats |
| `binding.unknown_field` | an entry names something the template node has not; the hint lists the fields |
| `binding.entry_not_a_mapping` | a plain value in a list for a repeat whose node **has** fields, which would wipe them |
| `binding.empty_repeat` | an empty list, which would leave nothing to clone from — and, with no nodes at all, nothing for Word to show |

**What is reported.** `FillResult` gained `created` and `removed`, the canonical
XPaths of the nodes it made and took away; the one `ChangeReport` names the data
part, carries each created node's XPath among its addresses, and its
`text_after` grows the counts only when they are not zero — `"1 set, 0 skipped,
1 node created, 16 bindings applied"`, so a fill with no list reads exactly as it
did.

**Artefact 9 now fills three line items**, so the Word check is unambiguous:
three rows on open, from a file that carries one template item. `tests/README.md`
says so, and says which of the two numbers is Word's doing.

Seven tests in `tests/agent/test_template_workflows.py`: the three items with
their children, the document still one item, save-reload-read-back, the parent
key and the surplus removed, the one `ChangeReport`, a `dry_run` that leaves the
document alone, the two refusals, and `describe()`'s fields. **1,212 tests
before, 1,219 after.**

### 17.11 `pkg.compatibility_mode`, and what a created document targets (2026-09-17)

Asked for in the same session, from the same Word check: *"does our API include a
way to set compatibility mode? Where we are using features which require newer
versions of Word, I'd expect to be setting compatibility accordingly."* It did
not, and worse: **`create_package()` wrote no `compatibilityMode` at all**, only
`overrideTableStyleFontSizeAndJustification`, which is what docx4j's
`createPackage` writes. Word reads a document with no mode as **Word 2007** and
opens it with *Compatibility Mode* in the title bar. Every document this library
created was in that state.

**The property** (section 3.4). `pkg.compatibility_mode` is an `int` over
`w:settings/w:compat/w:compatSetting[@w:name='compatibilityMode'][@w:uri='http://schemas.microsoft.com/office/word']/@w:val`,
in `docx4j_py/model/content/compatibility.py` (270 lines) and shaped exactly like
`change_tracking_mode` (section 16): **a read goes through lxml** from the bytes
the part would be saved as and is cached on the package, so a document whose mode
is only read keeps `/word/settings.xml` byte for byte; **a write unmarshals the
part**, writes or replaces the setting (first in `w:compat`, where Word puts it)
and records a `ChangeReport`. A `TrialPackage` has its own, so a dry run writes
into the trial's copy. `CompatibilityMode` is an `IntEnum` beside it
(`WORD_2003` 11, `WORD_2007` 12, `WORD_2010` 14, `WORD_2013` 15), so
`pkg.compatibility_mode == 15` and `CompatibilityMode.WORD_2013` are the same
value and what crosses into JSON is the number Word writes. **12 is the answer
when the document declares nothing**, which is what Word assumes rather than a
default of ours. 11, 12, 14 and 15 are accepted and anything else is refused with
`compatibility.mode_invalid`: there is no 16, and Word 2016, 2019 and 365 all
write 15. `describe()` gained `compatibility_mode`.

**What a created document now carries.** `create_package()` writes the whole
`w:compat` Word writes into a new document, in Word's order — the table is
`NEW_DOCUMENT_COMPAT` in `docx4j_py/openpackaging/parts/wml/__init__.py`, and it
lives in the **engine** because `create_package` writes it and the engine imports
nothing from the content API (CR-002 section 12.10):

```xml
<w:compat>
  <w:compatSetting w:name="compatibilityMode" w:uri="…/office/word" w:val="15"/>
  <w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" … w:val="1"/>
  <w:compatSetting w:name="enableOpenTypeFeatures" … w:val="1"/>
  <w:compatSetting w:name="doNotFlipMirrorIndents" … w:val="1"/>
  <w:compatSetting w:name="differentiateMultirowTableHeaders" … w:val="1"/>
  <w:compatSetting w:name="useWord2013TrackBottomHyphenation" … w:val="0"/>
</w:compat>
```

**Warnings, not silent downgrades.** A verb that writes a Word 2013 feature into
a document whose mode is below 15 writes it — Word does not refuse such markup;
it reports it in the Compatibility Checker and may drop it, which is exactly what
section 15.7 saw with a resolved comment on a Word 2010 document — and adds one
line to that call's `ChangeReport.warnings` naming the feature, the mode the
document declares and the fix (`pkg.compatibility_mode = 15`). Five sites, which
are the `w15` markup this API writes:

| call | feature |
|---|---|
| `comment.resolved = True` | `w15:done` (section 15.7's Compatibility Checker case) |
| `insert_content_control("RepeatingSection")`, at body and paragraph level | `w15:repeatingSection` |
| `RepeatingSectionContentControl.insert_item_after` | `w15:repeatingSectionItem` |
| `XmlMapping.set_mapping` / `set_mapping_by_node` writing into a `w15:dataBinding` | the binding of a repeating section or a container |
| `control.color`, `control.appearance` | `w15:color`, `w15:appearance` |

The mode is never changed for the caller: which Word can open the document is a
decision, not a detail. The cost is one lxml read of `settings.xml` per package,
cached, and nothing at all on a document that is already 15.

Two decisions inside that:

1. **`insert_item_after` opens the report itself.** It delegates to
   `insert_copy_after`, which opens one of its own; the warning has to land on
   the report the *caller* sees, so `insert_item_after` opens `recording(...)`
   first and the inner call is the usual re-entrant no-op. The operation a caller
   reads is therefore `insert_item_after` rather than `insert_copy_after`, which
   is the better name for it anyway.
2. **The two settings helpers in `tracking.py` are now public.**
   `settings_part_for_write` and `create_settings_part` are what write to
   `/word/settings.xml` — a trial's copy when there is one, and a part created
   with its relationship and content type when the document has none — and
   both modules need them. Renaming them was cheaper than a second copy.

A `dry_run` of the setter leaves the real package byte for byte **when the
settings part has already been read**; when it has not, the trial's first look
unmarshals it, which is section 12.5's documented limit of every trial and not of
this setter. Both are tested, the second for what actually matters: the mode and
every other part unchanged.

Thirteen tests in `tests/content/test_compatibility.py`, and the `create_package`
test in `tests/openpackaging/test_parts_and_relationships.py` now pins the exact
`w:compat`. **1,219 tests before, 1,232 after.** Artefacts 3, 4, 5 and 9 were
regenerated; the Word check of them is outstanding.

## 18. Phase H implementation notes (2026-09-17)

Lists (section 3.10), and under them the numbering **emulator** CR-002 section
6.2 promised for its Phase B: the labels had to come from somewhere, and a
second counting engine to be thrown away when Phase B lands would have been the
wrong thing to write. CR-002 section 12.11 records the loan from that end.

### 18.1 What landed

| module | lines | what it is |
|---|---:|---|
| `docx4j_py/model/listnumbering/definitions.py` | 721 | `ListLevel`, `AbstractListNumberingDefinition`, `ListNumberingDefinition`, `Counter`, `NumberingState`, `NumberingStates`, `Indent`, `read_definitions` |
| `docx4j_py/model/listnumbering/emulator.py` | 782 | `Emulator`, `NumRef`, `NumberingResult` (`ResultTriple`), the style resolution, `labels_for` and the per-story caches |
| `docx4j_py/model/listnumbering/formats.py` | 143 | the eight number formats, and the decimal fall-back with one warning per format |
| `docx4j_py/model/listnumbering/__init__.py` | 79 | the exports |
| `docx4j_py/model/content/lists.py` | 1,025 | `List`, `ListItem`, the five verbs, and the one place a numbering part is created |
| `tests/content/test_listnumbering.py` | 283 | 25 tests: the emulator against Word's own goldens |
| `tests/content/test_lists.py` | 599 | 41 tests: the views, the verbs, tracking, the round trips |
| `tests/agent/test_list_workflows.py` | 150 | 5 tests: the tool shape |

Beside them: `Paragraph` gains `is_list_item`, `list`, `list_item`,
`start_new_list`, `attach_to_list`, `detach_from_list` and a `list_item` key in
`to_dict()`; `Body` gains `lists`; `NumberingDefinitionsPart` gains
`get_emulator()`, `numbering_state` and the two definition maps;
`markdown/export.py` takes its list markers from the emulator; `OpcPackage` and
`TrialPackage` each hold the emulator in a slot, as they already hold the
tracker and the split-run map. **1,222 tests before, 1,293 after.**

`codegen/clean.py` needed no change: `KEEP` holds `model` as a directory, so
`model/listnumbering/` is covered, which
`test_codegen_el.py`'s "every hand-written path is in `KEEP`" test confirms.

The emulator matches Word on **every one** of the labels docx4j's CR-014 and
CR-015 measured (section 18.5).

### 18.2 Departures from sections 3.10, 3.2 and 4, and from docx4j-core-ts 3.9

1. **The definitions are read as bytes with lxml, not from `part.contents`.**
   The obvious implementation unmarshals `/word/numbering.xml`, and Phase K
   promised that reading a document — `to_markdown()` reads every list marker —
   leaves an untouched part byte for byte. So `Emulator` reads the numbering
   part and the styles part the way `describe()` and the markdown exporter
   already read them: `etree.fromstring(part.get_xml())`, which is the source
   bytes for an untouched part and the current tree for an edited one, and is
   therefore one reader rather than two. A *write* to the numbering part makes
   the next label read re-marshal it (1.7 ms for a one-list document, 13 ms for
   a ten-list one), which is the price; a reader pays nothing.
   `test_reading_the_labels_leaves_the_numbering_part_untouched` pins the
   promise.
2. **`ResultTriple.ind` is an `Indent`, not a typed `w:ind`.** It follows from
   item 1: the level definitions are lxml, so the indent comes out as a frozen
   dataclass of twips (`left`, `right`, `hanging`, `first_line`) with
   `to_dict()`. It is the better answer for this API anyway — points and twips
   are numbers here, not elements — and `NumberingResult.level` still carries
   the whole `ListLevel` for a caller who wants more.
3. **docx4j's overloaded `getNumber` is two names.** Python has no overloads:
   `Emulator.get_number(package, p_pr, state=None)` is the `PPr` form and
   `Emulator.get_number_of(package, p_style_val, num_id, ilvl, direct_num_pr,
   state)` the explicit one, with `Emulator.peek(...)` beside them. The
   instance methods `number`, `number_of` and `peek_number` are what the views
   call, so that a caller with an emulator in hand does not look it up again.
4. **A list the document does not define answers `None`, not an empty result.**
   docx4j returns a `ResultTriple` with a null `numString` when the `w:numId` is
   missing or the level is not there, and logs; here `get_number` returns
   `None`, which is what "not a list item" means to every caller in this
   package and what `is_list_item` is written over. `NumberingResult` gains four
   fields docx4j has no member for — `num_id`, `ilvl`, `count` and
   `sibling_index` — because Office JS's `ListItem` reports the last of them and
   computing it a second way would have been the only alternative.
5. **`set_level_numbering`'s `format_string` is a `w:lvlText`, not Office JS's
   array.** Office JS takes `[{level, ...}]` and builds the level text from it;
   this takes the level text itself (`"%1)"`, `"Article %1."`), which is the
   same thing said once and is what a caller who knows Word writes anyway. A
   `numbering_type` of `"None"` also **clears** the level text, because Word's
   own *None* writes an empty `w:lvlText` beside the `w:numFmt` and leaving the
   old pattern behind paints a bare `"."` in front of every item.
6. **`set_level_indents` maps to `w:ind` directly**: `text_indent` is
   `@w:left` and `bullet_number_picker_indentation` is `@w:hanging`, which is
   what Office JS's own documentation says the two are ("the same as paragraph
   indent", "the same as paragraph hanging indent"). Both are in points.
   **Superseded by CR-023 (2026-10-26):** Word 365 writes the second as the marker's
   *first-line* indent, `w:firstLine` when zero or more and `w:hanging` of its
   magnitude when negative (core-ts check 71, case 86).
7. **`start_new_list` takes `kind=` and `like=`.** Office JS's `startNewList()`
   takes nothing and always makes a numbered list. `kind="Bullet"` is the
   obvious extension (docx4j's default numbering carries both sets, and the
   markdown importer needs both); `like=` is Word's *Restart numbering at 1*,
   which is docx4j's `NumberingDefinitionsPart.restart` — a second `w:num` over
   the **same** `w:abstractNum` with a `w:startOverride` of 1 at level 0 — and
   there is no other way to ask for it. Both are marked as extensions in the
   docstrings.
8. **`list_string` translates Word's private-use bullets.** A bullet level's
   `w:lvlText` is `""` in Symbol or `""` in Wingdings: a glyph, not
   a character, and meaningless outside Word. `ListItem.list_string` reports the
   Unicode look-alike (`"•"`, `"▪"`, `"❖"`, `"➢"`, `"✓"`), which is what a tool
   result wants; `List.get_level_string(level)` and the emulator's
   `num_string` still give the document's own text. `BULLET_GLYPHS` is the
   table, and it is the inverse of the one `set_level_bullet` writes.
9. **`ListParagraph` is applied only to a paragraph with no style of its own.**
   Section 14.9 required the decision either way. Word applies *List Paragraph*
   when the ribbon makes a list item, and the markdown importer writes it, so
   `start_new_list` and `attach_to_list` do too — through `ensure_style`, so the
   definition is added rather than dangled — but a paragraph that already names
   a style (a heading, a quote) keeps it, which is also what Word does when
   numbering is applied to a heading. `detach_from_list` never changes the
   style: Word leaves *List Paragraph* on a paragraph whose numbering it removes.
10. **`detach_from_list` writes `w:numId 0` for style-contributed numbering.**
    Removing the `w:numPr` would leave the style still numbering the paragraph.
    Word writes `<w:numPr><w:numId w:val="0"/></w:numPr>`, ECMA-376 17.9.18's
    "no numbering", and so does this; a `w:numPr` of the paragraph's own is
    simply removed. Which of the two it is comes from the emulator's `NumRef`,
    not from the markup, so a direct `w:numPr` of `w:ilvl` alone is correctly
    read as style-contributed.
11. **`parts_touched` names `/word/numbering.xml` only when the call writes
    it.** `attach_to_list`, `detach_from_list` and `ListItem.level` write a
    paragraph property and nothing else, and `parts_touched` is "the parts that
    will be re-marshalled on the next save" (section 3.4). Naming a part a call
    did not touch would make the field useless for the thing an MCP server does
    with it. `start_new_list` names three (the body, the numbering part, and
    `styles.xml` when *List Paragraph* had to be defined), and the level setters
    two.
12. **No null-object members.** Office JS has `listOrNullObject` and
    `listItemOrNullObject`; section 3.1 says `None` is Python's answer and there
    are no null objects here, so `list` and `list_item` are `None` when the
    paragraph is not an item and the two extra members do not exist.
    `setLevelAlignment` and `setLevelStartingNumber` are not in this phase; the
    first is `w:lvlJc` and the second is `w:start`, and neither has a caller yet.
13. **docx4j's `restart` and `addAbstractListNumberingDefinition` live in
    `model/content/lists.py`**, not on `NumberingDefinitionsPart` where docx4j
    has them. They write model objects, which the engine may only import
    lazily, and they exist for `start_new_list`; the part keeps what CR-002
    section 6.2 actually promised — `get_emulator()`, `numbering_state` and the
    two definition maps — and delegates them to the emulator.
14. **The emulator belongs to the package, not to the part.** docx4j holds the
    maps on `NumberingDefinitionsPart` and makes `Emulator` a static marker;
    here resolution needs the **styles** part as well (there is no
    `PropertyResolver` to hide it), so one object over the package holds the
    definitions, the style map, the default `NumberingState` and the per-story
    label caches. `package._numbering_emulator` is a slot, beside the tracker
    and the split-run map that are there for the same reason.
15. **The counted labels are thrown away by `recording`.** A paragraph
    inserted, deleted or renumbered changes what every item after it is
    numbered, and no verb can know that on its own; `recording.__exit__` and
    `recording_on.__exit__` clear the caches, which costs one attribute lookup
    on every mutation of every phase and nothing at all until something has
    asked for a label. A change to the *definitions* calls
    `listnumbering.invalidate` explicitly, and `ensure_style` calls
    `invalidate_styles` when it adds a definition, because a style may carry a
    `w:numPr`.
16. **Resolution is direct, and moves onto `PropertyResolver` when it lands.**
    The paragraph's own `w:numPr`; else its style's, following `w:basedOn`
    attribute by attribute so that a style stating only `w:ilvl` inherits the
    `w:numId`; else the `w:default="1"` paragraph style, which may itself be
    numbered. `w:numId` 0 turns numbering off, and a level whose `w:pStyle`
    names another paragraph style numbers only that style unless the `w:numPr`
    is the paragraph's own. Every one of those is a rule docx4j's CR-014
    measured against Word (section 18.5), and the style walk is the **only**
    part of this module that is not docx4j's own logic: when CR-002 Phase B
    lands, `Emulator.effective_numbering` is the method that goes.
    *2026-09-19, later the same day: docx4j adopted this rule (`VERSION_17_1_1`
    `01d661547`, "a w:numId of 0 turns numbering off"), so the `w:numId` 0 half of this item
    is no longer a departure; the reason strings are docx4j's (section 18.10).*
    **Closed 2026-09-19 by CR-002 Phase B (its section 15.2): the style walk is gone.**
    `Emulator.effective_numbering` is `PropertyResolver.getEffectivePPr(styleId).getNumPr()`
    now --- the resolver merges the `w:basedOn` chain member by member and `w:numId` and
    `w:ilvl` each inherit on their own, which is the rule this walk reproduced --- and so are
    `default_paragraph_style_id` and the `w:basedOn` walk inside `styleLinkedElsewhere`. The
    old reading stays only as the fallback for a body with **no package**, which is the one
    caller that has no resolver to ask. `resolve` gained the two reason strings the walk could
    not produce, `"style 'X' has a w:numPr without a w:numId val"` and `"cyclic styles at X"`,
    so the module is docx4j's logic end to end.
    *2026-09-20: docx4j-core-ts's own Phase H landed and its subset declaration now
    carries `listOrNullObject` and `listItemOrNullObject`; they are recorded as deliberate
    omissions in `tests/office_js_subset.json` (an `OMITTED` table in the derivation script,
    as the python-docx one has) rather than implemented. The four other members that
    declaration has and section 3.10 did not name --- `level_existences`, `get_level_font`,
    `set_level_alignment`, `set_level_starting_number` --- were added the same day, so the
    hand-carried "ahead of docx4j-core-ts" block in `scripts/office_js_subset.py` is gone and
    the JSON is wholly derived again.*

### 18.3 What the markdown exporter gained, and two things it had wrong

Section 13.6 asked for the marker's number to come from `list_string`. It does:
`_OpenList` counts nothing now, so the four list paragraphs of
`tests/fixtures/lists.docx` — one `w:numId`, separated by empty paragraphs —
come out **1. 2. 3. 4.**, which is what Word paints, where the renderer's own
count restarted at 1. in every block. The block rule of 13.6 is unchanged: a run
of list paragraphs is one markdown block, broken by a non-list paragraph and by a
different top-level `w:numId`.

Two things the real numbers made visible, both fixed because Phase H owns lists:

- **A nested item is indented to its parent's content column**, not two spaces
  per level. Two spaces is right under `- ` and wrong under `1. `, so a sublist
  of an ordered list did not round-trip as a sublist at all — the items came
  back at level 0. `_OpenList.indents` carries the column per level.
- **A list that follows another list with nothing between them takes the other
  CommonMark delimiter** (`1)` after `1.`, `*` after `-`), and only when the two
  are of the same kind and different `w:numId`s. CommonMark reads two adjacent
  lists of one delimiter as a single list, so a restarted list came back merged
  into the one before it. With the two fixes a created two-level list with a
  restart round-trips through markdown **exactly**, which
  `test_a_two_level_list_with_a_restart_round_trips_through_markdown` pins.

**The loose item's follow-on paragraph (section 13.4) is implemented**, as Java
has it and as 13.4 guessed it would be: a `ListParagraph`-styled paragraph with
no `w:numPr` immediately after an item is rendered under that item at its
content column, and an empty one contributes nothing and does not close the
list. It is what the importer already writes for a loose item, so
`- one\n\n  continued here\n- two` now round-trips.

### 18.4 The numbers, measured

Reading labels, on this machine (Python 3.14, the fork's parser):

| | |
|---|---:|
| a document with **no** numbering part (`2010-sample1.docx`, `tables.docx`) | **0.3 µs**, cached, nothing built |
| `tests/fixtures/lists.docx` (12 paragraphs, 4 items), first read | **0.33 ms** |
| `samples/sample-docx.docx` (74 paragraphs, 5 items), first read | **0.73 ms** |
| the same, after a mutation (the definitions kept, the counting again) | 0.16 ms |
| the same, cached | 1.3 µs |
| a created document of **1,000 items** over three levels, first read | 9.9 ms |
| the same, recounted | 7.3 ms, **7.3 µs an item** |
| `paragraph.is_list_item` on a held view, cached | 1.4 µs |
| `list_item.list_string` on a held view, cached | 2.8 µs |
| `to_markdown()` of the 1,000-item document | 10.4 ms |

The verbs, on a loaded `2010-sample1.docx` in a warm process:

| call | |
|---|---:|
| `insert_paragraph` + `attach_to_list` | **37 µs** |
| `insert_paragraph` + `start_new_list` (the first on a document) | **3.9 ms** |
| `set_level_numbering`, `detach_from_list` | 6 µs |
| the numbering part re-marshalled for the label read after a write | 1.7 ms |

Three things were worth fixing once measured, and are in the module:

1. docx4j's default numbering was parsed on **every** `start_new_list` (2.5 ms);
   it is now parsed once per process into `_DEFAULTS`, and every caller gets a
   `deep_copy`, so the cache cannot be mutated.
2. The emulator **keeps its style map** across a change to the numbering part.
   Re-reading it means re-marshalling `styles.xml` — 6 to 20 ms on a document of
   any size — and a numbering change cannot change what a style contributes.
3. `is_list_item` **resolves before it counts**: a paragraph with no `w:numPr`
   of its own whose style chain is not numbered is not an item, and answering
   that costs the style map alone. Ten lists started one after another on one
   document went from 4, 6, 8 … 15 ms to 4, 7, 0.3, 0.3 … ms.

What remains slow is by construction: after a **write** to the numbering part,
the next label read re-marshals it (item 1 of 18.2). Reading the definitions
from the typed tree when the part is unmarshalled would remove it, at the cost
of a second reader to keep in step with the first; it is not worth it until
something loops.

### 18.5 The fixture decision, and Word's own answers

Six documents were copied into `tests/fixtures/` from docx4j's
`docx4j-layout-fidelity` corpus (Apache-2.0, listed in `tests/README.md` with
their origin). They are not samples: they are **probes**, written for docx4j's
CR-014 and CR-015 to ask Word a question each, and Word answered them in the
goldens of 2026-09-12. Testing the emulator against anything else would have
been testing it against docx4j, which is a port of the same C# code.

| fixture | the question | Word's answer, and this emulator's |
|---|---|---|
| `numbering-shared-abstract` | do two `w:num` over one `w:abstractNum` share a sequence? | 1 2 3 4 5 6 across the interleaved lists |
| `numbering-numstylelink-separate` | is a `w:numStyleLink` definition a list of its own? | Y 1 2 3, X 1 2 3, Y 4 5 6 |
| `numbering-default-style-numbered` | may the `w:default="1"` paragraph style be numbered? | yes: three paragraphs with no `w:pStyle` are 1 2 3 |
| `numbering-lvlrestart` | what does `w:lvlRestart` mean? | `w:val=0` never restarts (… 1.2.3. / 2. / 2.1.4.), `w:val=1` restarts on level 0 only (… / 2. / 2.1.1.) |
| `numbering-stories` | which stories count on their own? | header 1 2 3 and its footer 4 5 6; the body 1 2 3 then 4 5 6 past the notes; the footnotes part one count across notes; the endnotes and the comments their own |
| `styles-numpr-ilvl-only` | may a style state only `w:ilvl`? | yes: 1. 1.1. 2. 2.1. 2.2. |

Four of the eight CR-014 probes were **not** copied, deliberately:
`numbering-override-rpr` and `numbering-level-vs-style-indent` are about the
label's run properties and the indent arithmetic, which this phase reports
(`NumberingResult.ind`) but does not lay out; `numbering-level-pstyle-in-ppr`
settled a question about `getInd` returning null; and `numbering-label-ilvl0` is
the style-linked rule, which is tested here over a document built in the open,
because the probe is a four-page layout document and the rule is three lines of
resolution. A text box's own count (part of probe P7) is not asserted: the
content API does not descend into a `w:drawing` (decided question 8), so a text
box neither gets labels nor disturbs the body's count — which is what Word does
anyway.

### 18.6 What the Word check is for

`scripts/acceptance.py` writes `10-lists.docx`: `samples/2010-sample1.docx` with
a numbered list of three started by `start_new_list()`, a fourth item at level 1,
a second list restarted with `like=`, a bullet list, one list restyled to
`a) b) c)` — a `w:lvlOverride/w:lvl` on its `w:num`, since it shares the definition
with the restarted list — a
paragraph detached, and, with tracking on, a paragraph of the document's own
attached. `tests/README.md` says what to look for: the labels, the restart at
**1.** rather than 4., the bullets, the detached paragraph with no bullet and no
indent, the *Formatted* revision in the Reviewing pane with its formatting
balloon, Reject All taking the bullet off that one paragraph and nothing else,
and — the thing that matters most — **Word not renumbering anything when it
saves the file**, which would mean the definitions are not what it expects.
Run the same day: section 18.8 records what it found.

### 18.7 What Phase I and Phase J need

- **Phase I (`to_api_script`)**: a list paragraph is
  `paragraph.start_new_list()` for the first item of each `w:numId` and
  `attach_to_list(list_id, level)` for the rest, in document order, with
  `list_id` the numbers the script's own calls will allocate rather than the
  document's. What the verbs cannot express is the **definition**: a list whose
  `w:abstractNum` is not one of docx4j's two defaults needs
  `set_level_numbering` / `set_level_bullet` / `set_level_indents` per level, and
  anything beyond those three (`w:lvlJc`, `w:isLgl`, `w:suff`, a picture bullet)
  falls back to `body.insert_xml` of the whole numbering part, which is section
  3.11's rule applied here. `List.to_dict()` and
  `emulator.instance_list_definitions` are what it reads.
- **Phase J (the python-docx facade)**: python-docx has **no** list API at all.
  `document.add_paragraph(text, style="List Bullet")` is how its users make a
  list, and that writes a `w:pStyle` and no `w:numPr` — a paragraph Word
  numbers only if the style is numbered, which in python-docx's own default
  template it is. The facade should therefore map `style="List Bullet"` /
  `"List Number"` to `ensure_style` plus the style, exactly as python-docx does,
  and **not** to `start_new_list()`; a caller who wants a real list reaches for
  `paragraph.start_new_list()`, which the facade leaves in view. `ListItem.level`
  is the nearest thing python-docx has to a level, and it has no name for it.
- **CR-002 Phase B** still owns: resolution through `PropertyResolver` (item 16
  above names the method that goes), the twenty exotic number formats,
  `NumberingDefinitionsPart.getInd`'s full form (the level's indent through the
  linked style's `w:basedOn` chain is here; the rest is `StyleUtil`'s), and the
  label's own run properties (docx4j's `labelRPr`, the `w:lvlOverride/w:lvl`
  rule CR-014 probe P3 measured), which nothing in this API reports yet.

### 18.8 What the Word check of artefact 10 found (2026-09-17)

Word's PDF of the first `10-lists.docx` showed every row of the checklist as written
except one: the first list read **1. 2. 3.** with **a.** under it, not `a) b) c)`. The
restart at 1., the bullets, the detached paragraph and the tracked bullet with its
revision mark were all right.

The cause was in the numbering part, not the emulator. `set_level_numbering` had done
what section 18.2 item 13 says: the decimal definition was shared with the restarted
list, so it copied `w:abstractNum` 0 to `w:abstractNum` 2, repointed `w:num` 1 at the
copy and wrote `lowerLetter` and `%1)` into the copy's level 0. The emulator, which
resolves by `w:abstractNumId`, then said `a) b) c)`, and so did the suite. **Word
resolves a definition by its `w:nsid`.** `deep_copy` had kept the original's nsid
(`7E706046`) on the copy, and to Word two `w:abstractNum`s with one nsid are one list:
it took the first and numbered from it. The same defect was latent in `start_new_list`
itself, whose comment claimed "two lists in one document may share [the nsid], as
Word's own do": they do not, only `w:tmpl` is shared, and two plain `start_new_list()`
calls gave two decimal definitions with the default's nsid, which Word would have run
on as one list.

The fix is in two parts, and the second is the one that matters. First,
`fresh_nsid(numbering, seed)` in `lists.py` gives every definition `start_new_list`
creates an eight-digit hex nsid the part does not already carry, derived from the
seed (the template's nsid and the new `w:abstractNumId`) with CRC-32 rather than
drawn at random, so that the same calls still give the same bytes (section 12.6),
and stepped past any value already in the part. `w:tmpl` and the levels' `w:tplc`
are left as they are: they name the gallery template and Word's own lists share
them. Second, on the user's direction the same day, **a level setter on a shared
definition no longer copies it at all**: the change is written as a
`w:lvlOverride/w:lvl` on this list's `w:num`, the instance-level override ECMA-376
17.9.16 provides for exactly this, which Word and the emulator both apply over the
abstract level and which a `like=` restart already uses for its `w:startOverride`.
The override's `w:lvl` is a copy of the abstract level with the change applied, since
an override level replaces the whole level; a second setter on the same level edits
the same override. The `w:abstractNum` count therefore never changes under a setter,
which is what the test now asserts, and docx4j-core-ts CR-002 section 3.9's
"copying the abstract definition first" should be revised to match when its Phase H
is built. The markdown importer's definitions carry no nsid at all, which artefact 5
shows Word accepts; they are left alone. Tests pin both parts (two new lists differ,
a restyled shared list adds no definition and writes the override, a seed steps
past a taken value), and the entry is in the portfolio's `word-hangs.md` under quiet
failures. The regenerated artefact **passed** in Word the same day: all ten acceptance
artefacts have now passed.

### 18.10 Parity against docx4j's goldens (2026-09-19)

Section 18.5 held the emulator to the labels Word painted, transcribed by hand from
docx4j's CR-014 and CR-015. Those are still the right answers, but they were a
handful of strings; the **Java parity harness** that landed in `docx4j-core-ts`
today (`test/java/`, harness version 2) writes down what **docx4j itself** answers
for every paragraph of every story of every fixture, counters included. CR-002
section 12.12 settled that the harness lives there and that this repository
*consumes* its committed goldens, so the JSON is not copied here:
`tests/content/test_numbering_goldens.py` reads `../docx4j-core-ts/test/golden/`
and skips when the sibling checkout is absent. The existing
`tests/content/test_listnumbering.py` is unchanged — it is the Word-measured half,
and the goldens are the docx4j-measured one.

**What was consumed.** The 45 goldens of commit `1e5ad74`, made from docx4j
`VERSION_17_1_1` at `d5809a1d8`, of which **19** have their fixture here. Twelve
fixtures were copied across for this (`tests/README.md` carries the provenance
rows): six `numbering-*` probes from `Corpus.java` (`label-ilvl0`, `leader-kinds`,
`level-pstyle-in-ppr`, `level-vs-style-indent`, `override-rpr`,
`stories-coretests`) and six docx4j-core-tests documents (`NumberingImplicitNumId`,
`numbering_indentation_firstline`, `NumberingIndents`, `startOverride`,
`article-section-isLgl`, `article-section-NotIsLgl`). The six numbering fixtures
already here, and `styles-numpr-ilvl-only.docx`, carry the golden's own name;
`lists.docx` **is** `numbering_indentation.docx` byte for byte, so the test maps
the name rather than duplicating the file. The seven already here differ from the
core-ts copies only in the `xmlns:` declarations docx4j's prefix mapper writes on
the root (and, in `numbering-stories.docx`, the attribute order inside the VML
`mc:Fallback`): every element and attribute that numbering reads is identical,
checked before the goldens were believed. ~~The remaining 26 goldens are CR-002
Phase B's — fonts, styles, tables, revisions — and their fixtures are not copied.~~
**Copied 2026-09-19 by CR-002 Phase B**: all 45 fixtures are in `tests/fixtures/`,
with their provenance rows in `tests/README.md`.

**The story rule**, which is docx4j's `NumberingStates.forPart` and which
`NumberingStates` here already implemented: the main document is one story; **every
header and footer of the document share one** (not one each); the footnotes,
endnotes and comments parts have one each; a text box is a fresh story
(`NumberingStates.new_story()`) whose paragraphs stay in the containing part's list
in document order. Nothing had to be fixed — `labels_for` and `_story_bodies`
already shared one state across headers and footers — and the goldens now pin it:
`numbering-stories` and `numbering-stories-coretests` run the header 1 2 3 and the
footer 4 5 6 out of the state they share, the body 1 2 3 then 4 5 6 either side of
a text box that counts 1 2 3 of its own. The stories are walked in the order the
golden lists them, which is the harness's (main, headers by relationship id,
footers, footnotes, endnotes, comments); the order matters, because two of them
share a state. The walk mirrors the harness's `Walk` — into tables, content
controls, hyperlinks and revisions; a fresh state at a `wps:wsp` — and the package
is loaded with `mce_preprocess=True`, which is the only way a text box's paragraphs
are typed at all.

**What is compared**, per paragraph: `numString`, `isBullet`, `ilvl`, `numId`,
`numRef` (docx4j's own resolution from its new public `Emulator.numRefFor`: `numId`,
`ilvl`, `direct`, `notNumbered`) against `Emulator.resolve`, and `stateAfter` —
every counter of the story keyed `"<abstractNumId>/<ilvl>"`, with **all three**
fields (`value`, `encounteredAlready`, `resetPending`; this `Counter` has all
three), plus `startOverridesApplied` keyed `"<numId>/<ilvl>"`. The golden's
paragraph `text` preview is compared too, as a guard that the two walks are in
step. ~~**Not** compared, because they are CR-002 Phase B's: `effectivePPr`,
`paragraphMarkRPr`, `runs` and their `fontSpans`, and numbering's `ind`,
`indResolved`, `lvl`, `labelRPr` and `numFont` — `ind` and `lvl` come out here as
an `Indent` and a `ListLevel` rather than as typed elements (section 18.2 item 2),
so comparing them is Phase B's job once a `PropertyResolver` exists.~~

**Amended 2026-09-19, CR-002 Phase B (its section 15.2).** All of it is compared
now, and by three test files rather than one. This one gained `numFont`, `ind`,
`indResolved`, `lvl` and `labelRPr` as **object trees** — `ListLevel` unmarshals
its `w:lvl` elements once and keeps them, so `ind` is the typed `w:ind` docx4j
hands out and `labelRPr` the `w:rPr` the label is drawn with — and it runs over
**all 45** goldens rather than 19, because Phase B copied the rest of the fixtures:
618 paragraphs over 88 stories, 183 of them numbered over 21 documents, zero
differences. `effectivePPr`, `paragraphMarkRPr` and the runs' `effectiveRPr` are
`tests/content/test_properties_goldens.py`'s and their `fontSpans`
`tests/content/test_fonts_goldens.py`'s, both also at zero differences; the walk
the three share is `tests/content/goldens.py`.

`NumberingState` gained the two accessors docx4j made public in 17.1.1 for exactly
this, `counters` and `start_overrides_applied`, so that the test reads the state
through an API rather than through `_counters`.

**Two facts of docx4j's the goldens show, and this emulator already had.** All nine
level counters of an abstract list are created together on the list's first use,
only the used one carrying `encounteredAlready` and the deeper ones sitting at
their start value with `resetPending` (here: `increment_counter` initialises the
shallower levels and resets the deeper ones, which creates them); and a `w:num`'s
first use is recorded in `startOverridesApplied` whether or not it carries a
`w:startOverride` (here: `ListLevel.increment_counter` marks it on the branch that
takes the start value). Neither is written down in ECMA-376; both were confirmed
with docx4j. `startOverride.json` was the one that would have caught a difference.

**Divergences: two, both already recorded departures; nothing was fixed and nothing
is `xfail`.** Both are the same two paragraphs of `numbering-label-ilvl0` — a
paragraph whose direct `w:numPr` names `w:numId` **0**, Word's "no numbering":

1. Section 18.2 item **16**. docx4j's `resolve` does not special-case `w:numId` 0:
   its `NumRef` comes back `numId "0"`, `ilvl "0"`, `direct`, `notNumbered` **false**,
   and `getNumber` then simply fails to find list 0. `Emulator.resolve` here answers
   it one step earlier, with `not_numbered` and the reason "w:numId 0 turns numbering
   off", which is what `is_list_item` and `detach_from_list` are written over. The
   test asserts exactly that, naming the item.
2. Section 18.2 item **4**. For those paragraphs docx4j returns a non-null
   `ResultTriple` with a null `numString`; `number` here returns `None`, which is what
   "not a list item" means to every caller in this package. The test asserts `None`
   against the golden's null `numString`, naming the item, and still compares the
   counters — which must be untouched, and are.

No label, no counter and no start override differs anywhere. Word paints nothing in
front of either paragraph, so the two departures are in the shape of the answer and
not in the answer.

**The numbers.** 19 goldens, 43 stories, **285 paragraphs** compared, of which 174
carry a label and 2 are docx4j's empty result; 20 tests (one per golden, plus one
that asserts the only numbering goldens without a fixture here are
`fonts-modesOfApplication` and `tracked-changes`, whose subjects are fonts and
revisions). Zero `xfail`s, zero skips when the sibling checkout is present, and the
whole file runs in 0.25 s. A negative control — `Counter.increment` stepping by two
— fails all 19.

## 19. Phase I implementation notes (2026-09-17)

`to_api_script` (section 3.11): the content-API calls that would produce what
you show it, as Python source against a name `body`, with `body.insert_xml(...)`
of the marshalled fragment for what the verbs cannot express. docx4j-core-ts's
Phase I is a `Word` shim plus `toApiScript`; section 3.11 already said the shim
has no Python counterpart worth building, so this phase is the generator alone
--- and, unlike the TypeScript one, its output is **executable as it stands**:
`exec(script, {"body": body})`, nothing else in scope.

### 19.1 What landed

| module | lines | what it is |
|---|---:|---|
| `docx4j_py/model/content/api_script.py` | 1,275 | `to_api_script`, `script_blocks`, `ScriptBlock`, `PLACEHOLDER_PNG`, the emitter and the expressibility rules |
| `tests/content/test_api_script.py` | 650 | 71 tests: the executed round trip of section 7, and one per rule |
| `tests/agent/test_api_script_workflows.py` | 120 | 32 tests: reveal codes under a budget, and the whole corpus |

Beside them: `Body`, `Paragraph`, `Range` and `Table` gain a thin delegating
`to_api_script(**options)`; `docx4j_py.model.content` exports `to_api_script`,
`script_blocks` and `ScriptBlock` through its lazy `_LAZY` table, so nothing new
is imported until it is called. **1,306 tests before, 1,409 after.**

`codegen/clean.py` needed no change: `KEEP` holds `model` as a directory, which
`test_codegen_el.py`'s "every hand-written path is in `KEEP`" test confirms.

**No acceptance artefact.** The generator writes no markup of its own: every
line it emits is a call to a verb that has already passed its own Word check in
phases B to H, and the one thing it does write --- the `insert_xml` fragment ---
is the source document's own bytes. `out/acceptance/` is unchanged, and
`tests/README.md`'s checklist gains no eleventh document.

### 19.2 The rules the generator follows

The decision is taken **per block, before a line is emitted**: the paragraph's
properties, every run's formatting and every run-level child are checked first,
and one `_Unexpressible` sends the whole paragraph to `insert_xml`. So a
paragraph comes out whole either way, which is section 3.11's rule.

| what it meets | what it emits |
|---|---|
| a `w:p` of one unformatted run, no `w:pPr` | `body.insert_paragraph("…")`, one line, no variable |
| anything more | `p1 = body.insert_paragraph("<the leading run>")` and then the members |
| `w:pStyle` | `p1.style_built_in = "Heading1"` for a built-in, `p1.style_id = "MyOwn"` otherwise (19.3 item 1) |
| `w:jc` | `p1.alignment = "Centered"` |
| `w:ind` | `left_indent`, `right_indent`, `first_line_indent`, in points |
| `w:spacing` | `space_before`, `space_after`, `line_spacing` (`w:lineRule="auto"`, stated or the default, since CR-024; `"exact"` only until then) |
| `w:outlineLvl` | `p1.outline_level = n + 1` |
| `w:numPr` | `list1 = p1.start_new_list(kind=…)` for the first item of each `w:numId`, then `p2.attach_to_list(list1.id, level)` (19.3 item 4) |
| a level that is not docx4j's default | `list1.set_level_numbering(…)` / `set_level_bullet(…)` / `set_level_indents(…)` |
| a run of text | `r1 = p1.insert_text("…")` and the `Font` members that differ from the previous run; two plain runs of the same formatting side by side are **one** call (19.3 item 16) |
| `w:tab`, a text-wrapping `w:br` in the leading run | `"\t"` and `"\n"` in `insert_paragraph`'s text, which the `r` builder writes back as `w:tab` and `w:br` |
| a `w:br` alone in a run | `p1.insert_break("Page")` / `("Line")` |
| a `w:drawing` that is an inline picture | `p1.insert_inline_picture_from_base64(…, width=…, height=…, alt_text_description=…)` |
| a comment anchored in the paragraph | `body.package.author = Author(…)`, `c1 = p1.search("…")[0].insert_comment("…")`, `c1.reply("…")`, `c1.resolved = True` |
| a `w:tbl` that is a plain grid of single-paragraph text cells | `t1 = body.insert_table(rows, cols, values=[[…]])`, then `style_built_in` / `style_id` and `header_row_count` |
| `w:proofErr`, `w:lastRenderedPageBreak`, `w:bookmarkStart` / `End`, `w:lang`, `w:noProof`, the comment markers | nothing: dropped |
| everything else | `# <the construct>: as XML` and one `body.insert_xml("""…""")` |

`script_blocks(target, **options)` is the same answer machine-readable: a
`ScriptBlock` per block with `kind` (`"paragraph"`, `"table"`, `"xml"`,
`"note"`), `address`, `lines`, `exact` and `reason`, with `to_dict()`. It is
what a tool returns beside the source and what section 19.4's measurement reads.

### 19.3 Departures from section 3.11 and from docx4j-core-ts section 10, each deliberate

1. **A style that is not built in is written by its id, not its display name.**
   Section 4 and the TypeScript engine emit `style = '<display name>'`; but
   `Paragraph.style`'s setter resolves the name against *this* package and
   refuses one the document does not define (section 14.9), so a script run
   against a fresh body would raise on every custom style. `style_id` is the
   docx4j-named extension that writes the id the source has, which is exactly
   what `insert_xml` would have left; a built-in still gets
   `style_built_in`, whose setter **defines** the style in the target.
2. **`Font.style` is emitted.** `w:rStyle` sends a paragraph to `insertXml` in
   the TypeScript engine, which has no `Font.style`; this one has, so a run
   style is `r1.font.style = "Emphasis"` and the paragraph stays in the verbs.
   For the same reason `Font.size = 0` and `Font.color = ""` are emitted where
   the TypeScript engine gives up: `apply_run_options` removes the element for
   both, so every one of the twelve `Font` members can be turned off again.
3. **`w:lang` and `w:noProof` are dropped**, wherever they appear --- a run's
   `w:rPr` or the paragraph mark's. They are language and proofing hints, no
   verb writes them, they change nothing Word paints, and Word rewrites them on
   the next save; dropping them is the same decision as `w:proofErr`, and it
   moves 59 of the corpus's 237 paragraph marks out of the fallback.
4. **A list names its list, not a number.** Section 18.7 asked for
   `attach_to_list(list_id, level)` "with `list_id` the numbers the script's own
   calls will allocate". A literal would have to predict the target's allocator,
   so the script holds the `List` the call returns in a variable and passes
   `list1.id`. Same promise, no prediction.
5. **An inexpressible list definition is a comment, never an `insert_xml`.**
   Section 18.7's "falls back to `body.insert_xml` of the whole numbering part"
   cannot be done: `insert_xml` takes *body-level* fragments, and there is no
   verb that writes a numbering part. Emitting the list's paragraphs as
   `insert_xml` instead would leave them naming a `w:numId` the target has never
   heard of --- Word would show them unnumbered, silently. So the paragraphs
   stay list items through `start_new_list` / `attach_to_list`, the three level
   setters say what they can, and what none of them says (`w:lvlJc`, `w:isLgl`,
   `w:suff`, `w:start`, `w:lvlRestart`, `w:pStyle`, a picture bullet, a
   multi-character bullet, a `w:numFmt` outside `Word.ListNumbering`) is named
   in a `#` comment on the block and the block is marked `exact=False`. What the
   generator compares each level against is not the resource but **what
   `start_new_list(kind=…)` itself produces**, read once per process from a
   throwaway package, so the two can never drift.
6. **`start_new_list` applies *List Paragraph*; the script takes it off again.**
   A source list item that names no style would otherwise come back carrying
   `w:pStyle ListParagraph` (section 18's rule for the verb), so the block ends
   with `p1.style_id = ""`.
7. **A tracked change is `insert_xml`, not accepted content.** The brief offered
   "as accepted, with a comment" or the fallback; the fallback keeps section
   3.11's promise, because `insert_xml` reproduces the revision with its author,
   date and `w:id`, and emitting the accepted text would drop the revision
   without saying so. `change_tracking_mode` is never emitted, as asked.
8. **A content control is `insert_xml`.** `ContentControl.tag` and `.title` are
   **read-only** here (Office JS's are read/write), so a control emitted through
   `insert_content_control(kind)` would silently lose the `w:tag` that binds it
   to its data. Everything else the brief named --- `placeholder_text`,
   `appearance`, `color`, the typed kinds' members, `w:dataBinding` --- is
   worth nothing without it, and `insert_xml` of the `w:sdt` reproduces all of
   it exactly. A read/write `tag` and `title` would be a one-line change in
   `controls.py` and would move this into the verbs; it is noted for Phase J.
9. **A comment block is `exact=False`.** The paragraph itself is reproduced, and
   `get_comments()` comes back with the same text, author, reply nesting and
   `resolved`; but `insert_comment` places its own markers and allocates its own
   `w:id`, and the creation date is the wall clock, so the block is not the
   source's bytes and does not claim to be. The comment's own content is
   compared instead (`test_a_thread_with_a_reply_and_a_resolved_thread_reproduce`).
10. **A `w:tab` outside the leading run is a tab *character*.** Section 4's
    rule, kept, but the reason is Python's: `insert_paragraph` goes through the
    `r` builder, which writes `w:tab` and `w:br` for `\t` and `\n`, while
    `insert_text` writes the characters. So the leading run's tabs and line
    breaks round-trip **exactly** --- better than the TypeScript engine --- and
    a later run's do not; that block is marked `exact=False` with the reason. A
    `w:br` beside text in a later run has no honest spelling at all and falls
    back.
11. **A table is `exact=False` even when it is expressed.** `insert_table` sizes
    its own `w:tblGrid` from `w:sectPr` (section 4), so the column widths are
    the target's, not the source's. `TableCell.column_width` writes `w:tcW` on
    one cell and would leave the grid inconsistent, so no width lines are
    emitted at all.
12. **`addresses=True` names the ordinal, never the `w14:paraId`.** `address_of`
    prefers the paraId, and a paraId is an id of the *source* document, which
    section 3.11's determinism rule keeps out of the script.
13. **A `Range` emits its runs only**, against `variable` as a `Paragraph` name
    (the TypeScript engine wraps them in a new paragraph instead). The docstring
    says so, because the default `variable="body"` would then insert into a
    `Body`, which also has `insert_text`.
14. **A run left with no content is dropped**, not emitted as
    `insert_text("")` --- a comment-reference run, a run holding only a
    bookmark. Nothing is painted by one and the empty call would carry the run's
    formatting into the next.
15. **The fallback is a marshalled XML string, not `to_source`.** The
    TypeScript CR's closing note wants `body.insertElement(<the factory calls>)`
    from its objects package; CR-001 has no `to_source` either, so the same
    wish is recorded here rather than acted on.

16. **Adjacent plain runs of the same formatting are one `insert_text`**
    (*added the same day, on the coordinator's report*). Word splits a sentence
    into runs at every editing session --- `w:rsidRPr` and nothing else tells
    them apart --- and items 3 and 12 drop exactly what did: the ids and the
    language hints. Emitting one call per source run gave a wall of alternating
    one-word lines that said nothing; `lists.docx`'s first list item came out as
    ten `p2.insert_text(" ")` / `p2.insert_text(".  Some content,")` lines.
    `_coalesce` joins consecutive pieces whose run held `w:t` and nothing else
    and whose twelve `Font` values are equal, and joins them into the leading
    run's text when the first of them is the leading run. `exact` is untouched:
    `insert_text` merges the runs again anyway, and the comparison's normal form
    merges the source's (that is the last of the nine items 19.4 lists). A run
    holding a `w:tab` or a `w:br` is **not** plain and is never coalesced,
    because the normal form does not merge those either. Finding this also
    found a defect: a paragraph whose runs all coalesced into one plain leading
    run took the one-line `body.insert_paragraph("…")` form, which is emitted
    before the comment calls and so dropped them --- so the comments a
    paragraph carries, like its `w:numPr`, are now resolved **before** the
    shortcut is taken.

### 19.4 The numbers, measured

The corpus is the 13 WordprocessingML documents of `samples/` (the other three
are a `.pptx`, an `.xlsx` and a `.dotm`). Every script parses with `ast.parse`,
every script executes against a fresh `create_package().body`, and every
document's text survives.

| | blocks | the verbs | `insert_xml` |
|---|---:|---:|---:|
| the corpus | 365 | 169 (46%) | 196 |
| the corpus less `Symbols.docx` | 205 | 162 (79%) | 43 |
| the six of section 7's round trip | 117 | 90 (77%) | 27 |

`Symbols.docx` is the outlier and the reason for both rows: 142 of its 160
paragraphs carry a paragraph mark whose `w:rPr` states `w:rFonts`, `w:sz` and
`w:szCs`, and no verb writes the mark's run properties.

**Of the 169 blocks the verbs expressed, 160 claim `exact=True` and every one of
them is canonically the source block**; the nine that do not claim it are seven
inline pictures and two paragraphs with a `w:tab` outside the leading run. The
comparison is `scripts/canon.py`'s normal form less what the test module's
docstring lists --- the `w:rsid*` ids, `w14:paraId` / `w14:textId`, `w:lang` /
`w:noProof`, the `w:bCs` / `w:iCs` / `w:szCs` twins, an empty `w:rPr` / `w:pPr`
/ `w:tcPr`, a run left with only a `w:rPr`, `w:numPr`, a redundant
`xml:space="preserve"`, and two adjacent runs of the same `w:rPr` written as
one. Every one of those is something Word paints identically either way, and
each is there because a verb cannot write it: `Font.bold = False` removes `w:b`
but leaves the `w:rPr` it was in, `insert_text` at the end of a paragraph
extends the last run rather than starting a new one, and the `w:numId` a list
gets is the target document's own (item 4).

What forced the 196 fallbacks, by construct:

| count | construct |
|---:|---|
| 153 | the paragraph mark's `w:rPr` |
| 14 | `w:pPr` beyond the six members (`w:tabs`, `w:sectPr`, `w:adjustRightInd`, `w:autoSpaceDE`/`DN`, `w:pBdr`, `w:shd`) |
| 13 | a `w:tbl` that is not a plain grid (`w:trHeight`, `w:gridAfter`, `w:tblBorders`, `w:shd`, a cell paragraph with properties, ragged rows) |
| 6 | a `w:sdt`, at block, table or run level |
| 2 | `mc:AlternateContent` in a run |
| 8 | one each: `oMathPara`, `w:hyperlink`, `w:ins`, a block-level `w:bookmarkStart` / `End`, `w:rFonts` with a `w:cs`, `w:sdt` |

Beyond the corpus, `w:spacing w:lineRule="auto"` is the other common one: it
accounts for 27 of the 49 fallbacks over the numbering fixtures, because
`line_spacing` writes `w:lineRule="exact"` and only an exact rule round-trips.
(Since CR-024, 2026-10-28, `line_spacing` writes `w:lineRule="auto"`, as Word
365's own setter does, so an auto rule is expressed and an exact or at-least
one falls back instead.)

Generation is a marshal of whatever falls back, and costs what that costs:

| document | blocks | script | time |
|---|---:|---:|---:|
| `2010-sample1.docx` | 4 | 2,926 chars, 10 lines | 10 ms |
| `sample-docx.docx` | 64 | 11,189 chars, 248 lines | 96 ms |
| `Symbols.docx` (the largest) | 160 | 807,459 chars, 477 lines | 841 ms |

Item 16's coalescing is what the last column of that table is measured after.
Its effect is on **lines**, not bytes, because the bytes are the fallbacks':
over the corpus it takes the `insert_text` calls from 54 to 33, the lines from
1,180 to 1,159 and the characters from 937,781 to 937,347. Per document, where
it shows: `sample-docx.docx` 253 lines and 11 `insert_text` calls to 248 and 6
(11,295 chars to 11,189); `Symbols.docx` 478 lines and its one `insert_text`
call to 477 and 0 (807,478 chars to 807,459); `toc.docx` 216 lines and 39 calls
to 204 and 27; `lists.docx` 47 lines and 14 calls to **35 and 2**, which is the
document the report came from --- its first list item is now a single
`insert_paragraph`.

The 807 KB is the honest cost of a document the verbs cannot express: 153
marshalled paragraphs of symbol runs. `limit=` is the answer for an agent, and
`to_api_script(paragraph)` for one block.

### 19.5 The fixture decision

Nothing new was copied. Section 7's executed round trip runs over
`samples/2010-sample1.docx` and `samples/sample-docx.docx` and the four fixtures
earlier phases already brought in --- `lists.docx`, `comments-modern.docx`,
`hyperlink.docx`, `nested-table.docx` --- and the two documents the rules needed
that no fixture carries (a two-list document with a non-default level 0, and a
comment thread with a reply and a resolved thread) are **built in the test from
the content API itself**, which is what phases G, F and H did for the same
reason. The comment thread is `tests/content/conftest.py`'s `threaded_package`,
written for Phase G; Phase I reuses it unchanged.

### 19.6 What Phase J needs

- **The python-docx facade can reuse the generator as it is**: `to_api_script`
  emits *this* API's calls, and a facade over it does not change them. If a
  `to_api_script(target, dialect="python-docx")` is ever wanted, the shape to
  keep is `script_blocks` --- the emitter decides expressibility once and the
  lines are the only dialect-specific part.
- **Two one-line changes would move whole categories into the verbs**, and both
  belong to whichever phase next touches those files: a read/write
  `ContentControl.tag` and `.title` (item 8), and a `Paragraph.mark_font` over
  `w:pPr/w:rPr` (which is 153 of the corpus's 196 fallbacks). Neither is Office
  JS's --- Office JS has no paragraph-mark font either --- so both are
  extensions, and each would need its own Word check.
- **`insert_table` sizing** (item 11) is the third: a `column_widths` setter on
  `Table` that writes `w:tblGrid` and every row's `w:tcW` together would make a
  plain table `exact`.
- CR-001 still owes `to_source(element)` --- the `el.p({...})` / `p([r('x')])`
  calls that build an element --- which would make the fallback readable source
  rather than a marshalled string (item 15). The TypeScript CR asks its objects
  package for the same thing.

## 20. Phase J implementation notes (2026-09-18)

The python-docx facade (section 3.6): `docx4j_py.docx`, a structural subset of
python-docx's public API over this engine, with **python-docx's** semantics
wherever they differ from Office JS's. The last phase of CR-003, and the one
with an oracle: python-docx is installed, introspected and then run beside the
facade, so the promise is against its real API and the comparison is its own
reading of what this engine wrote.

### 20.1 What landed

| module | lines | what it is |
|---|---:|---|
| `docx4j_py/docx/text.py` | 1,662 | `Paragraph`, `Run`, `Font`, `ParagraphFormat`, `ColorFormat`, `Hyperlink`, `RenderedPageBreak`, `_Text` |
| `docx4j_py/docx/table.py` | 853 | `Table`, `_Row`, `_Rows`, `_Column`, `_Columns`, `_Cell`, and python-docx's layout-grid walk |
| `docx4j_py/docx/section.py` | 605 | `Section`, `Sections`, `_Header`, `_Footer`, and the part-creating `is_linked_to_previous` |
| `docx4j_py/docx/styles.py` | 565 | `Styles`, `BaseStyle`, `CharacterStyle`, `ParagraphStyle`, `_TableStyle`, `_NumberingStyle`, `style_for`, `style_id_for` |
| `docx4j_py/docx/enums.py` | 420 | the eighteen `WD_*` / `MSO_*` enumerations, `BaseEnum` and `BaseXmlEnum` |
| `docx4j_py/docx/coreprops.py` | 344 | `CoreProperties` over `/docProps/core.xml`, created when absent |
| `docx4j_py/docx/document.py` | 264 | `Document`, `read_image` |
| `docx4j_py/docx/comments.py` | 246 | `Comment`, `Comments`, `add_comment` over Phase G |
| `docx4j_py/docx/shape.py` | 235 | `InlineShape`, `InlineShapes`, `Drawing` |
| `docx4j_py/docx/shared.py` | 192 | `Length`, `Pt`, `Inches`, `Cm`, `Mm`, `Emu`, `Twips`, `RGBColor`, and the two unit bridges |
| `docx4j_py/docx/_base.py` | 193 | `Story` and `BlockItemContainer`: what every view shares |
| `docx4j_py/docx/__init__.py` | 174 | the public surface, 65 names |
| `docx4j_py/docx/settings.py` | 77 | `Settings`, the one document-level setting python-docx offers |
| `scripts/python_docx_subset.py` | 306 | the derivation: introspects an installed python-docx and writes the JSON |
| `tests/python_docx_subset.json` | 3,300 | the committed list: 35 interfaces, 312 members, 18 enumerations (tab stops added 2026-09-18) |
| `tests/content/test_docx_facade.py` | 1,199 | 100 tests: every read, every write saved, reloaded and read back |
| `tests/agent/test_docx_facade_workflows.py` | 335 | 10 tests: the section 3.6 snippet, a tutorial script, and a loaded document edited |
| `tests/content/test_python_docx_parity.py` | 294 | 12 tests: one script through both libraries, read back by python-docx |
| `tests/content/test_python_docx_subset.py` | 254 | 11 tests: the committed list asserted, member by member |

Beside them: `codegen/clean.py`'s `KEEP` gains `"docx"` and
`tests/test_codegen_el.py` gains three tests over it --- the three hand-written
*packages* named by name, and every tracked file under `docx4j_py/docx/`
checked against `KEEP` **without** the `__init__.py` exemption the general test
grants; `pyproject.toml` gains a `parity` extra naming `python-docx==1.2.0` and
saying it is not a dependency; `scripts/acceptance.py` gains an eleventh
artefact. Nothing in `docx4j_py/model/` or `docx4j_py/openpackaging/` changed:
the facade is additive, and the content API needed nothing from it.

**1,406 tests before, 1,530 after** (124 new; 1,492 of them outside the `slow`
marker, in 58 s, the whole suite in 70 s). `ruff check` is clean on every new
file.

### 20.2 The mapping: every python-docx member, and what it is here

| python-docx | here |
|---|---|
| `Document(path_or_stream=None)` | `load(...)`, or `create_package()` for None; the class itself, not python-docx's factory function (departure 3) |
| `document.paragraphs` / `.tables` / `.iter_inner_content()` | the ``w:body``'s **direct** `P` / `Tbl` children, filtered off `body.content` (departure 5) |
| `document.add_paragraph(text, style)` | `Body.insert_paragraph(text)` then the style setter |
| `document.add_heading(text, level)` | `add_paragraph` + `style_id_of(..., define=True)`, so a built-in heading the document lacks is defined (section 14.9) |
| `document.add_page_break()` | `add_paragraph` + `Run.add_break(WD_BREAK.PAGE)`, a typed `w:br` |
| `document.add_table(rows, cols, style)` | `Body.insert_table`, whose grid is sized from `w:sectPr` --- the same number python-docx computes from `page_width` less the margins |
| `document.add_picture(path_or_stream, width, height)` | `Paragraph.insert_inline_picture(bytes, width=points, height=points)`, the image part under a free `/word/media/imageN.<ext>` |
| `document.add_section(start_type)` | the typed tree: `deep_copy` of the sentinel `w:sectPr` into a new `w:p/w:pPr`, the references stripped off the sentinel |
| `document.add_comment(runs, text, author, initials)` | Phase G's `insert_comment_into(Range(...))`, with `pkg.author` set for the length of the call |
| `document.save(path_or_stream)` | `pkg.save(...)`; with no argument, the bytes |
| `document.sections` / `.styles` / `.settings` / `.core_properties` / `.inline_shapes` / `.comments` | `Sections`, `Styles`, `Settings`, `CoreProperties`, `InlineShapes`, `Comments`, each over the engine's part |
| `document.part` / `.element` | the `MainDocumentPart` and the typed `w:document`; `document.package` is the extension |
| `paragraph.text` (get) | the runs and the hyperlinks, python-docx's `w:r | w:hyperlink` |
| `paragraph.text` (set) | `clear()` then `add_run(text)`, as python-docx does |
| `paragraph.style` | `style_for(...)` / `style_id_for(..., define=True)` over `docx4j_py.model.content.styles` |
| `paragraph.alignment`, `paragraph_format.alignment` | `Paragraph.alignment` (the content API's, through `ALIGNMENT_TO_OFFICE_JS`) for the four values Office JS has, the typed `w:jc` for the other five |
| `paragraph_format.*` | the typed `w:pPr`: `w:ind`, `w:spacing`, `w:keepNext`, `w:keepLines`, `w:pageBreakBefore`, `w:widowControl` |
| `paragraph.add_run` / `insert_paragraph_before` / `clear` | the typed `content` list, and `Paragraph.insert_paragraph(location="Before")` |
| `paragraph.runs` / `.hyperlinks` / `.iter_inner_content()` | the typed `content` list, filtered |
| `paragraph.contains_page_break` / `.rendered_page_breaks` | `w:lastRenderedPageBreak` under the paragraph; usually none, since nothing here renders |
| `run.text` (get/set), `add_text`, `add_tab`, `add_break`, `clear` | the typed `content` list and the `r(text)` builder's tab and break splitting |
| `run.bold` / `.italic` / `.underline` / `.font` / `.style` | `Font`, and the typed `w:rStyle` |
| `run.add_picture` | `Paragraph.insert_inline_picture`, with the `w:drawing` moved into *this* run, as python-docx puts it |
| `font.*` (twenty booleans) | the typed `w:rPr` directly, tri-state (departure 4) |
| `font.name` / `.size` / `.highlight_color` / `.underline` | the typed `w:rFonts` / `w:sz` + `w:szCs` / `w:highlight` / `w:u` |
| `font.color.rgb` / `.theme_color` / `.type` | the typed `w:color` |
| `table.cell(r, c)`, `.rows[i].cells`, `.columns[j].cells`, `row_cells`, `column_cells` | python-docx's layout-grid walk, honouring `w:gridSpan`, `w:vMerge` and `w:gridBefore` / `w:gridAfter` --- **not** the content API's per-`w:tc` indexing |
| `table.add_row()` | `Table.add_rows(1)` |
| `table.add_column(width)`, `_Column.width`, `_Cell.width` | the typed `w:tblGrid` and `w:tcW` |
| `table.style` / `.alignment` / `.autofit` / `.table_direction` | `Table.style_id` and the typed `w:tblPr` |
| `_Cell.text`, `.paragraphs`, `.tables`, `.add_paragraph`, `.add_table` | `Body.sub(tc)`, the content API's cell body |
| `_Cell.vertical_alignment`, `_Row.height`, `.height_rule` | the typed `w:tcPr/w:vAlign` and `w:trPr/w:trHeight` |
| `section.*` (the page setup) | the typed `w:sectPr`: `w:pgSz`, `w:pgMar`, `w:type`, `w:titlePg` |
| `section.header` / `.footer` and their five siblings | `_Header` / `_Footer` over `w:headerReference` / `w:footerReference` and a `HeaderPart` / `FooterPart` |
| `_Header.is_linked_to_previous = False` | a new part under the first free `/word/headerN.xml`, `main.add_target_part` for the relationship and the content type, and the reference appended to this `w:sectPr` |
| `section.iter_inner_content()` | the body's blocks between the previous break and this one, the carrying paragraph included |
| `inline_shape.width` / `.height` / `.type` | the typed `wp:inline/wp:extent` and `pic:spPr/a:xfrm/a:ext`, and the `a:graphicData/@uri` |
| `styles[...]`, `add_style`, `default`, `get_by_id`, `get_style_id` | the typed `w:styles`, with `display_name_of` and `style_id_of` for the name-to-id table (section 4) |
| `style.name` / `.style_id` / `.type` / `.builtin` / `.hidden` / `.base_style` / `.next_paragraph_style` / `.font` / `.paragraph_format` / `.delete()` | the typed `w:style` |
| `core_properties.*` | the typed `cp:coreProperties`, with the `SimpleLiteral` wrapper and the `W3CDTF` `xsi:type` handled in one place |
| `settings.odd_and_even_pages_header_footer` | the typed `w:evenAndOddHeaders` |
| `Comment.*` | Phase G's `Comment`, with `comment.view` the door to replies, resolution and the anchor range |
| `Length`, `Pt`, `Inches`, `Cm`, `Mm`, `Emu`, `Twips`, `RGBColor` | python-docx's own constants and rounding, copied (departure 2) |
| the `WD_*` enumerations | `BaseEnum` / `BaseXmlEnum` re-implemented, with python-docx's member names, MS API integers and `w:val` strings |

`style="List Bullet"` and `"List Number"` are **style only**, which is section
17.8's instruction and python-docx's behaviour: a `w:pStyle` and no `w:numPr`.
`paragraph.view.start_new_list()` is the real list, and stays in view.

### 20.3 Departures, each deliberate

1. **The default template.** `Document()` is `create_package()`: **A4**, 2.54 cm
   margins, `compatibilityMode` 15, and docx4j's 24 default styles. python-docx's
   `Document()` is its own `default.docx` --- US Letter, 1 inch margins, its own
   style set and a frozen `dcterms:created` of 2013. Copying it would mean
   shipping a second template and a second style set for no gain; the difference
   is visible and asserted in `test_what_the_two_default_templates_differ_in_is_only_the_template`,
   and a script that sets its own page size (as most do) gets the same document
   from both.
2. **`Length` is an `int` of EMU, and the rest of this package is points.**
   Every other measurement in CR-003 is a float of points --- `Paragraph.left_indent`,
   `InlinePicture.width`, `Table.column_widths()` --- because that is what Office
   JS reports. python-docx code does arithmetic on `Inches(2)` and reads
   `font.size.pt`, so the facade measures in EMU on an `int` subclass, with
   python-docx's constants, truncation (`int(inches * 914400)`) and rounding
   (`round()` for twips) copied rather than re-derived. `docx4j_py/docx/shared.py`
   is the **only** place the two systems meet (`points_of`, `twips_of`,
   `emu_for_points`, `emu_for_twips`), and `Inches(1) + Inches(1)` is a plain
   `int`, as python-docx's is.
3. **`Document` is a class, not a factory function.** python-docx's
   `docx.Document` is a function returning a `docx.document.Document`;
   `docx4j_py.docx.Document` is the class. `Document("in.docx")` reads the same,
   `isinstance` works, and the subset test maps python-docx's class to it.
4. **The tri-state booleans go straight to the typed `w:rPr`.** The content API's
   `Font` is Office JS's, which is two-state: `bold = False` *removes* `w:b`.
   python-docx's `False` means "off, whatever the style says" and must write
   `<w:b w:val="0"/>`, and its `None` means "remove". So each of `Font`'s twenty
   booleans reads and writes the element itself, inside a `recording` block.
   `bold` and `italic` still write the `w:bCs` / `w:iCs` twins CR-003 section
   3.12 keeps beside them, and `size` writes `w:szCs` beside `w:sz`, which
   python-docx does not: a caller who sets `font.bold = True` and then reads
   `font.cs_bold` sees `True` here and `None` in python-docx. Keeping the twins
   is worth more than that reading, because Word wants them and because a run
   formatted through either surface then reads back the same through both.
5. **`paragraphs`, `tables` and `iter_inner_content()` are direct children
   only.** python-docx's rule: a paragraph in a table cell is not in
   `document.paragraphs`, and neither is one inside a `w:ins` or a content
   control. The content API's `body.paragraphs` descends into all three, and is
   one attribute away as `document.part.body`. `test_paragraphs_are_the_bodys_own_children_not_the_cells`
   pins both answers side by side.
6. **`Run.text` gives a page or column `w:br` no newline.** python-docx's
   `CT_R.text` renders only a *line* break as `\n`; the content API's `text_of`
   gives every `w:br` one (CR-001 section 6.2's table). The facade follows
   python-docx, because `Run.text` and `Paragraph.text` are python-docx's
   members, so `document.add_page_break().text` is `""` here as it is there.
7. **`InlineShape.width` sets only the axis it is given.** The content API's
   `InlinePicture.width` keeps the aspect ratio and resizes the other axis;
   python-docx's does not, and neither does the facade's. Both are reachable.
8. **The errors are this package's hierarchy, not python-docx's.** A style name
   the document does not define and Word does not know raises
   `StyleError` --- with its `code` and its `hint`, per section 3.1 --- rather
   than python-docx's bare `KeyError`. `Styles["nope"]` does raise `KeyError`,
   because that is a mapping lookup and python-docx's contract for it is clear.
   `Document.add_comment` raises `ContentError` for no runs and for a span
   across paragraphs.
9. **A built-in style the document lacks is defined, not refused.** python-docx
   raises for `style="Heading 7"` on a document whose template does not define
   it; here `add_heading(text, 7)` works, because `create_package()` defines
   Heading 1 to 4 and section 14.9's rule --- a dangling `w:pStyle` falls back to
   Normal in Word, silently --- makes defining it the only safe answer. This is
   the one place the facade accepts what python-docx refuses, which section 3.6's
   "existing code runs" wants.
10. **`part` and `element` answer rather than raising.** python-docx's
    `ElementProxy.part` raises `ValueError` when the proxy has no parent, which
    is what `style.font.part` does there. Here a `Font`, `ParagraphFormat`,
    `ColorFormat` or `BaseStyle` with no story answers `None` (and `BaseStyle.part`
    answers `/word/styles.xml`, which this engine can reach and python-docx
    cannot).
11. **`_Cell.merge` is not implemented.** python-docx's is about 150 lines of
    grid surgery --- grow the top-left `w:tc`'s `w:gridSpan`, move every covered
    cell's content into it, mark the rest `w:vMerge="continue"` with their spans
    adjusted --- whose failure mode in Word is a repair prompt. Half of it would
    be worse than none, so it raises `NotImplementedError` naming the typed way
    round (`cell.element.tc_pr.grid_span` / `v_merge`, or `body.insert_xml`).
    Reading a merged table is fully implemented: the layout-grid walk is
    python-docx's, and `test_a_grid_span_cell_appears_at_every_position_it_covers`
    pins it.
12. **`Styles.latent_styles` is not offered.** 371 `w:lsdException` entries
    behind an API nothing in the facade's corpus or in the wild uses; it raises
    `AttributeError` naming `document.styles.element.latent_styles`, the typed
    `w:latentStyles`.
13. **`ParagraphFormat.tab_stops` was not offered on the day, and is since
    2026-09-18.** `TabStops` and `TabStop` in `docx/text.py` over `w:pPr/w:tabs`,
    with python-docx's semantics: sorted insertion by position (after an equal
    one), `SPACES` writing no `w:leader`, `w:tabs` removed with its last stop,
    the position setter re-inserting in order, and a style's `paragraph_format`
    carrying them too. Every write is a `ChangeReport`. Neither Office JS nor the
    content API has tab stops, so this is the one facade member over the typed
    tree alone.
14. **`Comments.add_comment` (the unanchored form) is not offered.** Word shows
    nothing for a comment with no `w:commentRangeStart`, and Phase G has no verb
    for one; `Document.add_comment(runs, text)` is the anchored form and is
    implemented. It raises `NotImplementedError` saying so.
15. **`Document.add_comment` refuses a first and last run in different
    paragraphs**, which python-docx allows. Phase G's `Range` is one paragraph's
    and its marker placement (section 15.2: hoisted out of a `w:ins`) is written
    for one; the error names `paragraph.view.insert_comment(text)`.
16. **`Run.mark_comment_range`, `Drawing.image` and the two
    `RenderedPageBreak` paragraph fragments are not offered**, each with a
    reason in `tests/python_docx_subset.json`: the first is python-docx's
    internal helper for `add_comment` and Phase G places the markers itself;
    the second is python-docx's whole image-format parser, whose useful half is
    `InlinePicture.get_bytes()` and `.image_part`; the last two split a
    paragraph at a rendered page break, and nothing here renders, so nothing
    writes the break they need.
17. **`WD_BUILTIN_STYLE` is not offered.** 163 members naming Word's built-in
    styles by an MS API integer; `BUILT_IN_STYLES` is the same list keyed by
    style id and display name, which is what a style setter takes.
18. **The wall clock.** `Document()` writes `create_package()`'s
    `dcterms:created` and `modified` as **now**, where python-docx's template
    carries a frozen 2013 date. The facade does not fix them --- there is no
    `id_seed` to read at construction time, since the caller sets it afterwards
    --- and `doc.core_properties.created = ...` is how a caller makes a build
    reproducible, which is what
    `test_two_identical_scripts_give_identical_bytes` and acceptance artefact 11
    do. Those two dates and a comment's `w:date` (section 15.2 item 1) are the
    only wall clock in what the facade writes; with them pinned, the same script
    gives the same bytes.
19. **A tracked insertion's runs are not in `Paragraph.text`.** python-docx's
    own docstring says "paragraphs within revision marks such as `w:ins` do not
    appear in this list", and its `CT_P.text` is `w:r | w:hyperlink`; the facade
    keeps that, so a paragraph the facade inserted with tracking on reads `""`
    through `document.paragraphs` and reads its text through
    `document.part.body`. `test_a_facade_edit_can_be_tracked_and_reviewed` pins
    both, and `accept_all()` then puts it in the facade's view.
20. **Run properties are read as Word 365 reads them, not as python-docx 1.2.0
    parses them** ([CR-018](CR-018-run-properties-as-word-reads-them.md) Q9,
    decided 2026-10-24; Phases A and B). python-docx accepts exactly `1`, `0`,
    `true`, `false`, `on` and `off` for an on/off value and raises
    `InvalidXmlError` for any other; raises `ValueError` for a `w:u` or a
    `w:highlight` outside its enumeration, for every colour name, `Auto`,
    `#FF0000`, `F00` and `""`; and reads five or seven hex digits as `FF0000` and
    `" FF0000"` as `0FF000`, by slicing. Over the 227 marker reads of the first
    four probe rounds it raises on 121, and where it answers it differs from Word
    in those three colours only. The facade reads every one as Word does
    (`docx4j_py.model.values`), in python-docx's tri-state shape: an on/off value
    is off only for exactly `false`, `off` or `0` (so `w:val=""` is on); a value
    outside an enumeration is `None`, unset, for `underline`, `highlight_color`,
    `superscript` and `subscript`, and `w:u`'s six on/off words are `none`, so
    `False`; `color.rgb` is the colour Word draws for six hex digits in any
    spelling or a classic HTML colour name (`red` is `FF0000`), and `None` for
    `auto` and for a value Word rejects, whose `color.type` is then `None`, as
    for no `w:color`. So the facade answers where python-docx raises, and departs
    from python-docx's answer only where python-docx misparses a colour.
    `test_run_property_values.py` holds each reader to Word's saves of the
    probes; python-docx's parity test does not run in `.venv-fork`, which has no
    python-docx.

### 20.4 The numbers, measured

Import, on top of the model (the median of three runs of a cold interpreter):

| | cost |
|---|---:|
| `import docx4j_py` (the model, unchanged) | 620 ms |
| the content API modules the facade imports eagerly | 54 ms |
| the facade's own thirteen modules | **5 ms** |
| `import docx4j_py.docx` from cold, all told | 680 ms |

The facade is 5 ms because it is 5,800 lines of pure Python with no data tables:
the enumerations are the only constants and there are 230 members across them.
The 54 ms is the content API's, and it is paid by any caller that touches a
view; CR-003 section 11.5 made the content package lazy on purpose, and the
facade imports `body`, `paragraph`, `table`, `comments`, `picture` and `styles`
because every one of python-docx's verbs lands in one of them.

The work, median of twenty runs:

| | time |
|---|---:|
| the section 3.6 snippet, `Document()` to `save()` bytes, with the picture | **17.0 ms** |
| the same without the picture | 16.0 ms |
| `Document(path)` then every paragraph's `style.name` and `text` over `2010-sample1.docx` | 5.3 ms |

Almost all of the 16 ms is `create_package()` and the save, not the facade:
unmarshalling docx4j's default styles and writing eleven parts. The picture
costs 1 ms, which is the PNG header read and the part write.

The subset: **35 interfaces, 312 members, 305 implemented, 7 omitted** (as of 2026-09-18, when `TabStops` and `TabStop` joined; 33 / 303 / 295 / 8 on the day the phase landed), plus 6
`Length` constructors and **18 enumerations with 230 members**, every one of
them asserted by name, MS API integer and `w:val` string.
`tests/python_docx_subset.json` is 3,300 lines and derived, not written.

One measured cost worth recording, because it surprised the test that found it:
a `dry_run` whose facade calls include `add_heading` on a document that does not
define the heading makes the trial **copy** `/word/styles.xml`, and copying a
part unmarshals the real one. The trial's edit does not leak --- the style is
not in the real part afterwards --- but that part is re-serialised on the next
save, so its bytes change while its content does not. `word/document.xml` stays
byte for byte, and the styles part stays canonically identical; that is the cost
CR-003 section 14.4 named, now measured, and
`test_a_dry_run_around_facade_calls_leaves_the_document_alone` asserts exactly
that and no more.

### 20.5 The parity result

`tests/content/test_python_docx_parity.py` runs one ordinary python-docx script
--- a Title, two headings, a paragraph of five runs with a bold, an italic
14 pt Consolas run in `C00000`, an explicit not-bold and a justified alignment,
a three-column Table Grid table with a bold header row built from a list of
dicts, a page break, a `List Bullet` and a `List Number` paragraph, and a second
section in landscape with its own page size and margin --- **twice**, once
through `docx4j_py.docx` and once through python-docx 1.2.0, and then opens both
files **with python-docx** and compares what it reads.

Run on 2026-09-18 from a throwaway virtual environment with python-docx 1.2.0,
`docx4j-xsdata` and this package installed: **12 passed**. The paragraph texts,
the style names, the alignments, every run's `text` / `bold` / `italic` /
`font.size` / `font.name` / `font.color.rgb`, the table's row and column counts,
its cell texts, its style name, its alignment and its header row's bold, every
section's `start_type` and `orientation`, the last section's `page_width`,
`page_height` and `left_margin` to the EMU, the six core properties including
both dates, the index of the paragraph holding the page break, and the order of
`iter_inner_content()` are all **equal as python-docx reads them**.

The only thing that differs is the first section's page setup, which is each
library's default template (departure 1); the twelfth test asserts that
difference on purpose --- A4 against US Letter --- so that it cannot change
silently.

The same environment runs the subset derivation
(`scripts/python_docx_subset.py --check` passes) and the subset test. In
`.venv-fork`, where python-docx is absent, the parity module and the
derivation check **skip**, which is the two skips in the suite count.

### 20.6 The fixture decision

**Nothing new was copied.** The facade's tests build their own documents
through the facade --- which is the point, since the facade is a *writing* API
--- and read three of `samples/`: `2010-sample1.docx` for the loaded-document
workflows, `Images.docx` for the PNG every picture test uses, and `Headers.docx`
for a header that a real Word document, rather than this engine, wrote. The one
table shape no sample carries, a `w:gridSpan` beside a `w:vMerge`, is built in
the test from XML written to match what Word writes, as phases F, G and I did
for the same reason and for the same stated reason: a fixture presented as
Word's should be Word's.

### 20.7 What the Word check is for

Artefact 11, `out/acceptance/11-python-docx-facade.docx`, is **new and
unchecked**. It is written entirely by code that would run unchanged against
python-docx, so what it tests is the facade's *write* path end to end, and three
things in it are worth a human's eyes:

* the **header and footer parts** `is_linked_to_previous = False` created, with
  their relationships, their content types and the `w:headerReference` /
  `w:footerReference` in the second section's `w:sectPr`. No earlier artefact
  creates a header part at all;
* the **cloned `w:sectPr`**: `add_section` copies the sentinel into a new
  paragraph and strips the references off the sentinel, which is python-docx's
  algorithm and not one this engine had before;
* the **`List Bullet` / `List Number` paragraphs**, which are the one place the
  facade's faithfulness to python-docx may read oddly in Word. Section 17.8's
  instruction is that they are the *style* and no `w:numPr`, as python-docx
  writes them. docx4j's `KnownStyles.xml` definitions of both **do** carry a
  `w:numPr` --- `w:numId` 4 for `ListBullet` and 9 for `ListNumber` --- and the
  document has **no `/word/numbering.xml`**, because nothing in the facade
  creates one. So the expectation is: the two paragraphs carry the styles and
  Word paints **no bullet and no number**. If Word paints one, it is supplying
  a definition of its own, which is worth knowing; either way the paragraphs
  must not make Word repair the file, and
  `paragraph.view.start_new_list()` is the verb that gives a real list.
  *Checked the same day: Word painted a decimal `1.` on the List Bullet paragraph
  and nothing on the List Number one. Section 20.9 records the correction.*

Nothing else in the artefact is new markup: the headings, the table, the picture
and the runs all go through verbs phases B, C and H already had checked.
`tests/README.md`'s artefacts table carries the row.

### 20.8 What CR-003 leaves open

With this phase **every phase of CR-003 is implemented**. What is still owed,
by whom:

* **Hyperlinks** (2026-09-21, `docs/user/hyperlinks.md`): the API has no verb for a link ---
  `insert_markdown` and the typed tree are the ways --- because `Range.hyperlink` and
  `getHyperlinkRanges()` are not in core-ts's subset declaration the member list is derived
  from. That document proposes them in Office JS's shape, an `insert_hyperlink` sugar as the
  first extension member, a facade `add_hyperlink`, and records a defect: `insert_text` at
  `"End"` after a link extends the link's run instead of closing the link as Word does
  (its section 3; the fix is one condition in `splice`). *2026-10-12:* core-ts's subset gained
  `Range.hyperlink`, which **section 21** implements; `get_hyperlink_ranges`, the sugar, the
  facade's `add_hyperlink` and the defect stay open (21.8).

* **The three extensions section 19.6 asked for, none of them taken.** Phase J
  needed none of them: a `Paragraph.mark_font` over `w:pPr/w:rPr` has no
  python-docx counterpart (python-docx has no paragraph-mark font either); a
  read/write `ContentControl.tag` and `.title` has none (python-docx has no
  content controls at all); and a `Table.column_widths` setter is not what
  python-docx's `column.width` and `cell.width` need, because each of those
  writes **one** half --- `w:gridCol/@w` and `w:tcW` respectively --- and only
  `add_column` and `add_table(rows, cols, width)` write both, which the facade
  does in a private helper (`Table._set_column_widths`). All three would still
  move whole categories of `to_api_script` fallback into the verbs, and each
  needs its own Word check; they belong to whichever phase next touches those
  files.
* **`_Cell.merge`** (departure 11): the one member of the facade's own promise
  that is refused rather than implemented. It wants python-docx's grid surgery
  and a Word check of a merged table written from nothing.
* **`Styles.latent_styles`** (departure 12): not implemented, by a size judgement
  rather than difficulty; the typed `w:latentStyles` is one attribute away on the
  styles part's contents. These two are the whole of what the facade's promise
  still lacks, `tab_stops` having joined on 2026-09-18 (departure 13).
* ~~**CR-002 Phase B**, which every phase of this CR has now asked for:
  `PropertyResolver`, so that `Font` and `paragraph_format` report **effective**
  formatting rather than direct (section 6, and `tests/content/test_font.py`'s
  `xfail` waiting to flip; the facade inherits it exactly, and its `None` means
  "not set here" rather than "inherited from nowhere"); resolution for a list
  level (section 18.2 item 16); the twenty exotic number formats;
  `NumberingDefinitionsPart.getInd`'s full form; and the label's own run
  properties.~~ **Implemented 2026-09-19** (CR-002 section 15): every one of
  those five. The content API's reads are effective (section 6), the list
  resolution is the resolver's (18.2 item 16), the format registry is docx4j's
  whole twenty-nine, `getInd` follows the level's linked style, and the label's
  `w:rPr` is on the result. The **python-docx facade stays direct**, because
  python-docx is: its `None` means "inherited", which is section 20.3's decision
  and is unchanged.
* **CR-001's `to_source(element)`** (section 19.6), which would make a
  `to_api_script` fallback readable source rather than a marshalled string.
* **The `mc:AlternateContent` gap** of CR-002 section 12.5, pinned so that
  closing it is visible.
* **A numbering part for the list styles** (section 20.7). python-docx's
  template defines `numbering.xml`, and `create_package()` does not; a caller
  who wants `style="List Bullet"` to *paint* a bullet needs
  `paragraph.view.start_new_list()`, or `create_package()` would have to copy
  docx4j's default numbering the way it copies the default styles. That is a
  CR-002 question about what a created document carries, not a facade one, and
  the Word check of artefact 11 is what should settle it.
* **The Python MCP server** (decided question 11): a separate product
  repository, with docx4j-mcp's tool names, its path policy and its inline caps,
  over the API this CR has now finished.

### 20.9 What the Word check of artefact 11 found: a style's numbering must not dangle (2026-09-18)

Word showed the `List Bullet` paragraph numbered **`1.`** and the `List Number`
paragraph with no label at all. Everything else on the row was as written. The
cause is older than Phase J: docx4j's `KnownStyles.xml` carries Word's template's
**style-level** numbering --- `ListBullet` to `ListBullet5` name `w:numId` 4 to 8,
`ListNumber` to `ListNumber5` 9 to 13, and `Heading1` to `Heading9` all name 3 ---
while docx4j's default `numbering.xml` defines `w:num` 1 and 2 only. Every
definition `ensure_style` had added since Phase B therefore dangled, and Word's
response to a dangling style-level `w:numId` is arbitrary: nothing for the
headings (artefacts 5 and 6 passed that way), nothing for List Number, and a
decimal `1.` for List Bullet, which is the same class of quiet failure as the
dangling `w:pStyle` of section 14.9 and the shared `w:nsid` of section 18.8.

The correction is in `ensure_style`, so it covers every caller: a definition it
adds never names a `w:numId` the document lacks. `_reconcile_style_numbering`
checks the numbering part for the id; when it is missing, the two families that
exist to be lists get a definition of their kind from docx4j's defaults through
`add_abstract_definition` --- one `w:num` per style, as Word's template has, a
bullet set for `ListBullet*` and a decimal set for `ListNumber*`, creating
`numbering.xml` when there is none --- and the style's `w:numId` is rewritten to
it; any other style-level `w:numPr` with no definition behind it is dropped,
which is what Word's own Heading styles carry. `is_list_item` is now **true** for
a `List Bullet` paragraph, through the style, with `list_string` `•`; section
17.8's rule that the facade writes the style and no `w:numPr` stands, since that
is what python-docx writes and its template is what makes python-docx's bullet
appear.

What changed on disk: artefacts 3, 5 and 6 lose the `w:numPr` from the Heading
definitions they add (Word had ignored it; a re-check is cheap), and artefact 11
gains `numbering.xml` with a bullet and a decimal definition. Two tests pin it,
and the entry is in the portfolio's `word-hangs.md`. The regenerated artefact 11
**passed** the same day: a bullet on the first paragraph, `1.` on the second. With it
all eleven acceptance artefacts have passed in Word, and CR-003 is closed.

*Corrected 2026-12-29 by CR-051 Phase A:* the check for the id was itself wrong. Where the document does define the
`w:numId` a known style names, it is one of the document's own lists, and the added heading joined it. An added style is
now given a new list or none, whatever the document defines.

*Later on 2026-09-19:* the `w:numId` 0 finding went to docx4j and was fixed there the same day
(`VERSION_17_1_1` `01d661547`, `numIdZeroTurnsNumberingOff` in `ParityAccessorsTest`):
`numRefFor` now answers `notNumbered` with the reason "the paragraph's w:numId 0 turns numbering
off" for a direct 0 and "style 'X's w:numId 0 turns numbering off" for one from the style
chain, and `getNumber` returns null for the paragraph. The goldens were regenerated from that
commit (docx4j-core-ts `b6bc425`); only `numbering-label-ilvl0.json` changed, its two numId-0
paragraphs now `numbering: null` like any unnumbered one, every other golden byte-identical
but for its header. The assertion this test had around that case is removed, and this
emulator's reason strings are now docx4j's, so the TypeScript port and this one read alike.
Items 4 and 16 of section 18.2 lose their numId-0 halves. The test still passes at 20 of 20.


*Later still on 2026-09-19, two readings outside every fixture,* raised by the TypeScript port
(docx4j-core-ts CR-001 section 15.2) once it matched all 45 goldens, and aligned here with
docx4j, which is the oracle, since Word has not been measured on either:

1. **`w:isLgl` on an override level.** docx4j reads `w:isLgl`, `w:pStyle`, `w:suff`, `w:lvlJc`
   and `w:lvlPicBulletId` off **one** `w:lvl`, the `w:lvlOverride/w:lvl` when the instance has
   one, while `w:start`, `w:lvlRestart`, `w:lvlText`, `w:numFmt` and the font are merged
   attribute by attribute. This emulator merged `w:isLgl` too, so an override level that states
   no `w:isLgl` kept legal numbering on; it now turns it off, as docx4j and the TypeScript
   port do (`ListLevel.set_overrides`). A probe document for docx4j's harness, checked in
   Word, would settle which reading is Word's; until then docx4j's stands.
2. **A malformed `w:lvlText`.** A trailing `%` contributed itself to the label here; docx4j
   drops it, and its TypeScript port never throws where docx4j would (a `%` before a
   non-digit, a `%n` naming a level the definition lacks). This emulator now reads all three
   as the port does: nothing, the character alone, nothing.

Both are pinned in `tests/content/test_listnumbering.py`; neither changes a golden.


*And the reason strings, the same day.* docx4j at `VERSION_17_1_1` `7fba7a150` fixed the
wording of `numRefFor`'s reasons, and the goldens were regenerated from it (harness version 3;
zero non-header changes, so 20 of 20 holds). Those strings are now the shared contract of the
three implementations, and this emulator says them verbatim: the two `w:numId` 0 forms above,
and the two that never appear in a golden because they make `numbering` null --- "no w:num for
numId N (the paragraph's own)" / "(from style 'X')" and "no w:lvl L in w:num N (...)" --- which
`resolve` now answers in docx4j's check order (the style chain, numId 0, no `w:num`, the level
defaulted to 0, no `w:lvl`, style-linked-elsewhere, numbered) and a unit test pins, as
docx4j's `ParityAccessorsTest` and the port's `numbering.test.mjs` do on their sides. The
pre-existing reasons ("no numId, no paragraph style and no default paragraph style", "no numId,
and style 'X' is not numbered", "level L of numId N is linked to a paragraph style other than
'X'") were already docx4j's. What this emulator does not say: "no pPr", "no numbering part",
"cyclic styles at X", "style 'X' has no pPr" and "style 'X' has a w:numPr without a w:numId
val", which arise before `resolve` here (a package with no numbering part answers `None`
one level up; the style walk does not detect a cycle, CR-002 Phase B's resolver will) ---
recorded rather than imitated.

## 21. `Range.hyperlink` (2026-10-12)

**Why.** docx4j-core-ts added `hyperlink` to its `Word.Range` subset on 2026-09-25 (its `d64ab67`,
its CR-002 section 20, at the editor's request), and `tests/office_js_subset.json` is derived from
that declaration (section 11.4). The fast suite's one failure was
`test_the_script_would_write_what_is_committed`; re-deriving the list with
`scripts/office_js_subset.py` adds exactly one member --- `Range.hyperlink`, a read/write property,
Phase B, not an extension: 26 interfaces, **231 members** --- after which
`test_every_implemented_member_is_there_with_the_right_kind` asked for it. The member is the
vocabulary half of `docs/user/hyperlinks.md` section 5.1; the rest of that proposal (the
`insert_hyperlink` sugar, `get_hyperlink_ranges`, the facade's `add_hyperlink`, the section 3
defect) is **not** in this section and its open questions stay open (21.8).

The behaviour is docx4j-core-ts's **at its HEAD** (`1f78b94`), not at `d64ab67`: five commits after
it changed the setter, each from a check run in Word through Office JS (its `test/README.md`
checks 15, 16 and 19; its CR-002 section 25) --- `25e7e68` (`w:history`), `34f9d59` (the
`Hyperlink` style, and removing only the links the range touches), `4c9b2c8` (a link over the edge
of another takes it in), `4e17e63` (a new link's identical text runs become one) and `581a009` (a
caret is refused). Java docx4j is the markup oracle (`P.Hyperlink`; `MainDocumentPart` and the
`HyperlinkTest` sample: an external relationship of type `.../relationships/hyperlink`, then the
element with its `r:id` and `w:history`).

### 21.1 What landed

| file | what |
|---|---|
| `docx4j_py/model/content/hyperlinks.py` (new, 494 lines) | the getter and the setter: `links_of`, `hyperlink_of`, `set_hyperlink`, the pre-check, unwrap, wrap, the split of a revision around a link, the restyle and the run merge |
| `docx4j_py/model/content/range.py` | `Range.hyperlink`, a property delegating to the module; `holder_boundaries` and `require_one_holder` gain `revisions=` (the four revision holders count as holders) and `unwrapped=` (holders the operation removes first are seen through), both off by default so the comment and content control callers are unchanged |
| `docx4j_py/model/content/trial.py` | `note_added_relationship` and `TrialPackage.discard_added_relationships`: a relationship added with **no part behind it** is undone when a `dry_run` ends, with its relationships part when the call created it, and the part's id allocator put back |
| `tests/office_js_subset.json` | re-derived, never hand-edited: the one new member |
| `tests/content/test_hyperlinks.py` (new) | 29 tests (21.5) |
| `scripts/acceptance.py` | artefact 6 gains a bookmark on its heading and a closing paragraph with an external and an internal link (21.7) |

`model/` is in `codegen/clean.py`'s `KEEP` as a directory, so the new module needs no entry.

### 21.2 The rules, as built

* **Read.** The first `w:hyperlink` the range touches, as Office JS's `address#location`: the
  target of the relationship its `r:id` names **in the range's own part**, then `#` and the
  `w:anchor` when there is one; `""` where the range touches no link. A non-empty range touches a
  link whose text it overlaps; an **empty** range one it lies in or sits at either end of (Office
  JS reads a caret just after a link as in it, check 19 case K; the start edge is unmeasured and
  counted in). A link is where its accepted-view text is, so one holding no text is in no range.
* **Write.** `value.partition("#")`: what precedes the first `#` is the address, what follows the
  location. An address becomes a **new** external relationship of the range's part --- a header's
  paragraph relates from the header part, whose `.rels` is created when it has none --- and the
  `r:id`; the location becomes `w:anchor`; `w:history` is written on every new link (Word and
  docx4j both write it). The links the range touches are unwrapped, their runs staying where they
  were; then the runs are split at the span's boundaries on grapheme boundaries, as `Range.font`
  splits them, and the slice of the run-level list **from the first run to the last** goes into
  one new `w:hyperlink` --- a bookmark, a comment marker or a `w:proofErr` between them goes in
  with them.
* **The edge rule** (check 16): a range that crosses a link's edge is extended over the whole of
  that link, so linking "beta gamma" after "alpha beta" gives one link over "alpha beta gamma"
  (case F); a range inside a link replaces it with a link over the range alone (case G); and `""`
  on part of a link removes all of it (case H).
* **The style** (check 15): every run of the new link takes `w:rStyle w:val="Hyperlink"` in place
  of any character style it had (case C), and loses its direct `w:color` (case D); the rest of its
  direct formatting stays. A link removed takes `Hyperlink` off the runs that carry it, and a
  `w:rPr` left empty goes (case E). The `Hyperlink` definition is added to `styles.xml` from
  docx4j's `KnownStyles.xml` when the document lacks it (`define_built_in`, section 14.9's rule);
  a document that has it keeps its styles part byte for byte, because the check reads the part's
  bytes without unmarshalling it.
* **The run merge**: adjacent runs of the new link that hold nothing but `w:t` and whose `w:rPr`
  are equal become one run, as Word writes case F. Runs that differ at all --- a `w:rPrChange`
  under tracking among them --- stay apart.
* **`""` or None** removes the links the range touches and wraps nothing. The relationship stays:
  it is harmless and may be shared, and docx4j-core-ts leaves it too.
* **Refused, before anything changes**, with `SpanError` (nothing unwrapped, split or related, and
  no `ChangeReport`): an empty range (`range.empty`; Office JS refuses it, check 19); a range whose
  runs would not sit in one run-level list once the touched links are unwrapped --- across a
  content control, a field, a smart tag, or into or out of a tracked insertion
  (`range.crosses_holder`, through `require_one_holder(revisions=True, unwrapped=...)`); a range
  with a tracked change **between** its runs, which is how a `w:del` shows, since it has no
  accepted-view text for the holder walk to see (`range.crosses_holder`, the message naming the
  element); and a range that covers no text (`range.no_text`). An address on a body with no part
  is `ContentError` `hyperlink.no_part`; a location alone needs no part.
* **A range inside a tracked insertion.** `CT_RunTrackChange` holds `EG_ContentRunContent`, which
  has no `w:hyperlink`, so a link cannot be in a `w:ins`; a `w:ins` can be in a link. The insertion
  is split at the span: the part before keeps the element and its `w:id`, the span's runs go into a
  revision of the same kind and attributes with a new id **inside** the link, and the part after
  into another; an insertion wholly covered goes into the link as it is. The ids come from the
  package's tracker, or, with tracking off, from one made for the call over the same annotation id
  space. Rejecting the insertion leaves the link empty.
* **Change tracking.** The restyle is a formatting revision: each run's properties as they stood are
  recorded in `w:rPrChange` before the write, as `Font` records them, unless the run is this
  author's own insertion; so `insert_text(...)` then `.hyperlink = ...` under tracking records no
  formatting change. The wrap itself is not a revision --- Word has no markup for one (open
  question 2 of `docs/user/hyperlinks.md` 5.8, answered as it recommended and as docx4j-core-ts
  does). Rejecting takes the style off and leaves the link.
* **`ChangeReport`**: operation `"hyperlink"` (a property with its own name, as `placeholder_text`
  is), the paragraph's address, `text_before` / `text_after` as `hyperlink=<value>` (the shape of a
  `"format"` report), and `parts_touched` naming the body's part, the `.rels` when a relationship
  was added, and `/word/styles.xml` when the style was defined.
* **`dry_run`**: the relationship goes into the real part's `.rels` (a trial shares the part graph,
  section 12.5) and is taken out when the block ends, with the `.rels` itself when the call created
  it; the allocator is put back, so the commit after a trial gets the `rId` the trial reported.
* **`to_api_script`**: a paragraph holding a `w:hyperlink` is one `insert_xml`, as before and as
  docx4j-core-ts's `toApiScript` does; the setter is not emitted (21.8).

On a created document, with the `search()` that finds the span included, a read is 55 us, a
write 161 us (a read for the report's `text_before` among it) and a removal 71 us.

### 21.3 Differences from docx4j-core-ts, each deliberate

1. **`w:history="1"`**, where core-ts writes `true`: both are `ST_OnOff`, and this package
   marshals every boolean numeric, as Word writes them (CLAUDE.md). Not a difference in behaviour.
2. **The style is defined in the setter**, synchronously, through `define_built_in`; core-ts's
   setter cannot await, so it asks the package (`requireStyles`) and `saveTo` splices the
   definition in. The saved document is the same; here `styles.xml` is named in the
   `ChangeReport`, and a read before the save already sees the style.
3. **The empty-range refusal is `SpanError` with code `range.empty`**, this package's error scheme
   (section 3.1), where core-ts throws its `GeneralException` with `code` `'GeneralException'`,
   Office JS's own.
4. **None is accepted as `""`**, the Python spelling of "no link".
5. **Every refusal comes before any change.** core-ts unwraps the touched links and adds the
   relationship *before* its one-holder check, so a refused call leaves the links it touched
   unwrapped and an orphan relationship behind. Measured on its build: a link inside a run-level
   content control, then `"see this"` linked across the control's edge --- refused, and the
   control's link reads `""` afterwards. Here it still reads its address
   (`test_a_span_crossing_a_content_control_is_refused_and_a_link_it_touches_survives`). **A core-ts
   defect, for its session.** *Fixed there in `70afad5` (21.9), so no longer a difference.*
6. **What lies between the first run and the last goes into the link.** core-ts replaces as many
   items of the run list as there are runs, starting at the first run; with a `w:bookmarkStart`
   between two runs that drops the bookmark and leaves the second run twice --- measured on its
   build, "alpha beta gamma" became "alpha betabeta gamma". Here the slice goes in whole
   (`test_a_bookmark_between_the_runs_goes_into_the_link_and_no_text_moves`). **A core-ts defect**,
   which corrupts text. *Fixed there in `70afad5` (21.9), so no longer a difference.*
7. **A range inside a tracked insertion puts the link outside the `w:ins`** (21.2). core-ts puts the
   `w:hyperlink` inside the `w:ins` --- measured on its build:
   `<w:ins ...><w:hyperlink xsi:type="w:P.Hyperlink" ...>`, which the schema does not allow, as its
   own CR-002 section 37 item 4 records for the holders `trackInsertedBlocks` writes. This package
   could not marshal that form even if it wanted it (the serialiser names the element
   `w:PHyperlink`, there being no `w:hyperlink` in `CT_RunTrackChange`). The form chosen here is
   the one core-ts writes for a run holder in an insertion and that Word leaves empty on a reject
   (its check 30). **A core-ts defect, and a form not yet opened in Word** (21.7). *Fixed there in
   `70afad5` (21.9): core-ts now writes this form too.*
8. **A tracked deletion between the runs is refused.** core-ts does not see it --- a `w:del` has no
   accepted-view text --- and by item 6 would lose it. Refusing is core-ts's own stated rule, "a
   range spanning a tracked change is refused". *Fixed there in `70afad5` (21.9), `w:moveFrom`
   included, so no longer a difference.*
9. **No settle under tracking.** A link made and removed under tracking leaves its `w:rPrChange`,
   recording the original properties, where core-ts's `settleRPrChange` (its check 24) drops a
   record whose properties are back to what it recorded. This package's `Font` setters do not
   settle either; porting check 24 is its own item, for every formatting write at once
   (`test_a_link_made_and_removed_under_tracking_keeps_its_recorded_original` pins today's
   behaviour).
10. **The range's own offsets are snapped** to grapheme boundaries by the split, as `Range.font`
    snaps them (section 11.3); core-ts does not snap. A range extended by the edge rule keeps its
    own offsets in both.

Not ported, because it is not the setter: core-ts's `8cfdef9` (`insertText('Before')` on a
link's range goes into the link, its check 32) changes `Range.insert_text`, and belongs with the
section 3 defect of `docs/user/hyperlinks.md` (21.8).

### 21.4 Differences from `docs/user/hyperlinks.md` section 5.1, each following docx4j-core-ts

1. **A span crossing a link's edge** was to be refused with `SpanError`; Word takes the link in
   (check 16 case F), and so does this. A span crossing any **other** run holder is still refused.
2. **The style** was to be `Hyperlink` on each run's `w:rStyle`; Word also **replaces** a run's own
   character style and **removes** its direct colour (check 15 cases C and D), and so does this.
3. **An empty range** was not mentioned; Office JS refuses it (check 19), and so does this.
4. **Inside a tracked insertion**, 5.1 said the `w:hyperlink` "goes inside" the `w:ins`. It cannot
   (item 7 of 21.3); the insertion goes inside the link.
5. **`get_hyperlink_ranges()`** is not added: it is not in core-ts's subset, which is the list this
   package promises.
6. **The `ChangeReport`** names `/word/styles.xml` as well as the paragraph and the `.rels`, when the
   style is defined.
7. **`to_api_script`** was to emit two calls for the sugar; there is no sugar, and the setter is not
   emitted (21.8).

What 5.1 said and this does: `""` or None unwraps with the style coming off and the relationship
staying; the tracking recommendation of open question 2; `dry_run` un-adding the relationship.

### 21.5 Tests and numbers

`tests/content/test_hyperlinks.py`, 29 tests. core-ts's three of section 20 (an external link over
a span with its `r:id`, `TargetMode="External"` relationship and `w:history`, read back after a save
and reload, `""` outside it; an anchor with no relationship, an address with a location, and removal
leaving the runs; reading what Word wrote in `hyperlink_dupe.docx`); its checks 15, 16 and 19 held to
the paragraph XML Word wrote, compared by exclusive canonicalisation with `w:rsid*`, the `w14`
attributes and the relationship id taken out; the links removed being only the ones touched; the
style defined where absent and the styles part byte for byte where present. Then this package's:
**every `w:hyperlink` in `samples/` and `tests/fixtures/` reads back its relationship target or
`#anchor`** --- 23 links in 7 documents (`comments-modern`, `hyperlink`, `hyperlink_dupe`,
`loadAndSave`, `sample-docx`, `toc`, `tracked-changes`), over a range on the link's text, a caret
inside it and a caret at its end; `to_markdown` and the python-docx facade reading the setter's
links; a header's link related from the header (`header-no-rels.docx`, whose `.rels` is created);
each refusal with the document and the relationships unchanged; a link over part of an insertion
splitting it into three revisions with three ids, every parent pointer right, and a reject leaving
the link empty; the bookmark case of 21.3 item 6; the `ChangeReport`; a refused call recording none;
`dry_run` byte for byte with the commit getting the trial's `rId`, and a header `.rels` created in a
trial detached again; tracking (a `w:rPrChange` by the author, a `"Formatted"` change, the reject;
none over the author's own insertion; the unsettled record of 21.3 item 9); `to_api_script`.

The fast suite: **1,989 passed, 8 skipped**, with nothing failing. The subset: 231 members, 229
implemented, the two null-object members omitted as before (section 18.2 item 12).

### 21.6 Found on the way, and not fixed here

1. **The markdown importer's link relationship escapes a `dry_run`, and its report does not name
   the `.rels`.** `insert_markdown("[x](https://example.com/)")` in a trial leaves the relationship
   on the real package, and the report's `parts_touched` is the body and `styles.xml` only ---
   `docs/user/hyperlinks.md` section 2.1 said the report named the relationships part, which it
   did not. The fix is the one this section added: `note_added_relationship` and `change.part(rels)`
   in `open_hyperlink`.
2. **`trial.header_parts()[i].body` is the real header's body**: `TrialPart` has no `body`, so its
   `__getattr__` hands back the real part's, and an edit through it in a `dry_run` changes the real
   document. `trial.bodies()` gives the copies; a `body` property on `TrialPart` would close it.
3. **`to_api_script`'s fallback for a linked paragraph carries the `r:id` and not the
   relationship**, so the executed script's link names a relationship the target document does not
   have, or one it has for something else.
4. **The markdown importer under change tracking.** A link in a new paragraph keeps its runs out of
   any `w:ins` (`insert_markdown("see [x](https://example.com/) now")` tracks "see " and " now"
   and not "x", so rejecting leaves the link's text); and a one-paragraph fragment with a link
   merged into an existing paragraph (`paragraph.insert_markdown("[y](...)", location="End")`) puts
   the `w:hyperlink` **inside** the `w:ins`, which `CT_RunTrackChange` does not allow and which the
   serialiser writes as `<w:PHyperlink ...>` --- not WordprocessingML at all. The form of 21.2, a
   link holding its `w:ins`, is what both should write.

Items 5 to 7 of 21.3 are docx4j-core-ts's, for its session.

### 21.7 What the Word check is for

Artefact 6 (`6-tables-and-pictures.docx`, a loaded `2010-sample1.docx`, whose `styles.xml` has no
`Hyperlink` style) gains a bookmark `tables_and_pictures` around its "Tables and pictures" heading
and, at the end, the paragraph "Set through Range.hyperlink: the docx4j site, and back to the
tables." with **the docx4j site** linked to `https://www.docx4java.org/` (a relationship of the
main part) and **back to the tables** to `#tables_and_pictures`. Against the artefacts built the
commit before, `scripts/compare_acceptance.py` finds 11 artefacts, 147 entries, and **one artefact
differing**: artefact 6's `word/document.xml`, its `.rels` and `word/styles.xml`; the other ten are
identical once the dates are scrubbed. In Word: no repair prompt; both link texts blue and
underlined in the Hyperlink style; Ctrl+click on the first opens docx4java.org and on the second
jumps to the heading; Insert > Link on each shows the address or "Place in This Document" with the
bookmark. **Not in any artefact yet**: the form of 21.2 for a link over a tracked insertion
(`w:hyperlink` holding the `w:ins`), which is new markup from this engine's setter and the thing a
check should open next, with Accept All and Reject All.

**Passed, 2026-10-12** (Jason: "out/acceptance/6-tables-and-pictures.docx is ok"): artefact 6
opens in Word without a repair prompt and its two links are as described. The tracked form above
is still unopened.

### 21.8 What stays open

* `docs/user/hyperlinks.md` section 5.8's questions **1** (the `insert_hyperlink` sugar, the first
  extension member), **3** (the facade's `add_hyperlink`) and **4** (fixing the section 3 defect,
  `insert_text` at `"End"` after a link extending it, now or with the sugar) are the user's and
  undecided. Question **2** is answered by what core-ts does and this follows: the restyle is a
  `w:rPrChange`, the wrap no revision.
* **`get_hyperlink_ranges()`**, until core-ts's subset declares it.
* **`to_api_script` emitting the setter.** It waits on question 4: the script inserts a link's text
  and then the text after it with `insert_text`, and today the text after a link at `"End"` joins
  the link's run, so the emitted script would not reproduce the paragraph.
* **The settle of check 24** (21.3 item 9), for `Font` and the restyle together.
* **The `HYPERLINK` field form** (`docs/user/hyperlinks.md` 5.4): the getter reads `w:hyperlink`
  only, and gives `""` for a field-form link.
* The four defects of 21.6, the fourth the most serious: it writes markup that is not
  WordprocessingML.

### 21.9 docx4j-core-ts's reply, and the same slice in `insert_content_control` (2026-10-12)

The four core-ts defects of 21.3 (items 5 to 8) were reported to the docx4j-core-ts session the
same day, at Jason's request. It reproduced all four on its 0.4.0 code (three worse than measured
here: "alpha betata gamma" for the bookmark, the `w:hyperlink` marshalled with an `xsi:type`
inside the `w:ins`, the `w:del` lost and "ta" doubled) and fixed them in its CR-002 section 43,
following this section's design: every refusal first, judged on the range as it would be once the
touched links are unwrapped; the whole slice from the first run to the last wrapped; a link over
runs in a `w:ins` or `w:moveTo` placed between the revision's halves, holding a revision of the
same kind with a new `w:id`. Four tests, its suite 815 of 815; **not committed when reported**,
awaiting Jason. It found the same slice in its `insertContentControl` and fixed that too.
**Committed 2026-10-13** as core-ts `70afad5` on `main`, unpushed. The four tests are in
`test/content.test.mjs`, and each fails on the code before the fix. Of 21.3's ten differences,
items 1 to 4, 9 and 10 remain.

core-ts's section 43 also says that its `insertContentControl`'s revision branch now applies only
where the run sits directly in the revision. Before, a run in a hyperlink inside an insertion took
index `-1` there. This package can't reach that case, because it can't put a `w:hyperlink` inside
a `w:ins` (21.3 item 7).

**This package had it as well**, in a milder form: `insert_content_control_in_range` moved the
span's runs alone into the control and left what lay between them after it, so a bookmark between
two runs stopped marking the second, and a `w:del` between them moved past the wrapped text (its
rejected view read differently). Fixed here the same day
(`docx4j_py/model/customxml/insert.py`): the control takes the whole slice, and a tracked change
between the span's first run and its last (`_require_no_revision_between`, the rule of item 8) is
refused before anything splits. Two tests in `tests/content/test_controls_typed.py`, both failing
before. The acceptance artefacts regenerated: 11, 147 entries, 0 differing beyond the dates, so
no Word check.

One thing core-ts recorded that bears on 21.7's unopened form: **Word's own markup for a link set
on inserted text** (its check 30) is a `HYPERLINK` **field** inside the one `w:ins`, not a
`w:hyperlink` at all, and neither engine's getter reads the field form (21.8). The form both
engines now write, a `w:hyperlink` holding a `w:ins`, is valid and is what core-ts writes for a
content control over inserted text, but it is not Word's; the Word check of it, with Accept All and
Reject All, is still to be made.

## 22. Hand-off from docx4j CR-043: Word's Accept All and Reject All, measured (2026-10-16)

docx4j's session reported its CR-043 done, with an agreement run against this package's
`accept_all()` and `reject_all()`. Nothing here has changed yet. This section records what docx4j
measured, what was confirmed here, and what is left for the user to schedule.

### 22.1 What docx4j built, and the oracle

- **The API.** `org.docx4j.model.revisions` lists, accepts and rejects tracked changes, in every
  story. It follows docx4j-core-ts's engine and is held to Word 365's own Accept All and Reject
  All saves. The commits are `062bd4a44`, `737c32139` and `00614748e` on `VERSION_17_3_3`
  (unpushed), shipping in 17.3.3.
- **The rules** are docx4j's `docs/developer/change-requests/CR-043-tracked-changes-accept-reject-api.md`
  section 3.2: one row per kind of markup, each with the Word check that measured it. Its section
  11 lists what Word has not been seen to do (U1 to U20), and section 14 is the run.
- **The fixtures** are in `docx4j-core-tests/src/test/resources/revisions/`:
  - `cr043/`: CR-043's own probe (`cr043-tracked.docx`, one tagged case per paragraph, C01 and
    on) and Word's saves of it, plus Word's saves of `../tracked-changes-equations.docx`;
  - `core-ts/checkNN/`: docx4j-core-ts's Word checks 18 to 36, with Word's saves;
  - `editor/`: docx4j-ts-editor's review files.

  Each began as a test file an engine built and was edited in Word by Jason, so none is a
  business document.
- **The run** is `revisions/agreement/`. `py_resolve.py` loads each fixture into this package,
  calls `body.accept_all()` or `body.reject_all()` and saves; docx4j's `PortsAgreement` compares
  the result structurally with docx4j's own.

### 22.2 The run, as docx4j reported it

Description lines differing from docx4j's, accept / reject. On every fixture but `25a`'s and
`25e`'s accept, which no Word save covers, Word's own save takes docx4j's side.

| Fixture | This package | docx4j-core-ts |
|---|---|---|
| `cr043-tracked` (the probe) | 42 / 60 | 10 / 14 |
| `tracked-changes-equations` | 10 / 10 | 10 / 10 |
| `revisions-word15` (core-ts's check 18) | 15 / 24 | 2 / 0 |
| `review-for-word` (the editor's) | 2 / 4 | 0 / 0 |
| check 28 | 12 / 12 | 0 / 0 |
| check 25: `25a`, `25e` | 0 / 6, 0 / 2 | 0 |
| checks 22, `26a`, `26d`, `33a` | 0 | 0 |

Where this package differs, by docx4j's account:

1. **Moves Word wrote with range markers between paragraphs** are left unresolved: the probe's
   C15, three paragraphs moved into a table cell. The range markers and the moved paragraph marks
   stay. Word pairs a move's halves by `w:name` on their range starts. Section 16.3 carried the
   range markers through on purpose; Word removes them.
2. **Check 25's list rules on reject** are not applied. A restored `w:ind` equal to the list
   level's own should be dropped, and a `w:numPr` with no `w:ilvl` should get `w:ilvl` 0.
3. **Fields go as units.** A PAGE field inserted, then rejected, goes whole (C01). This is the
   field-awareness that section 16.2 item 3 said was missing.
4. **A note whose reference goes** is removed from its part with it (the review file's tracked
   footnote; C12's endnote).
5. **A bookmark** with a marker inside removed content goes whole (C11, accept), and so does one
   around content that goes and is left empty by it (C11b, reject).
6. **A comment range emptied by the change** goes; this package keeps it (the review file,
   reject).
7. **Outside what this package resolves:** table, row, cell and grid property records (check 28),
   `w:sectPrChange`, headers and footers, the content-control markers
   (`w:customXmlInsRangeStart` and its siblings), and text boxes.

### 22.3 Measured here (2026-10-16)

`py_resolve.py` was rerun at HEAD over seven of the fixtures, into the scratchpad. The tracking
code (`tracked_change.py`, `tracking.py`, `body.py`) is unchanged since `v0.1.0`, so these are
0.1.0's results. Every resolution ran without an error. The revision markup left in each saved
body, counted against Word's own saves of the same file:

| Fixture, verb | Left here | Left by Word |
|---|---|---|
| probe, accept | `w:ins` 2, `w:del` 2, `w:moveFrom` 2, `w:moveTo` 2, the four move range markers, `w:rPrChange` 1, `w:sectPrChange` 1, the table's four records, `w:customXmlInsRangeStart` 2 | none |
| probe, reject | the same | none |
| check 28 (`28a`), either | `w:tblPrChange` 2, `w:tblGridChange` 2, `w:trPrChange` 2, `w:tcPrChange` 8 | none |
| equations, either | `w:ins` 25, `w:del` 14 | none |

docx4j's account is confirmed, item by item where a fixture holds it:

- **C15:** the moved marks keep `w:pPr/w:rPr/w:moveFrom` (2) and `w:moveTo` (2, in the cell).
- **25a and 25e, reject:** the paragraphs keep a `w:numPr` with no `w:ilvl` and a restored
  `w:ind` where Word's save has `w:ilvl` 0 and no `w:ind`.
- **The review file:** the footnotes part keeps two notes for one remaining reference; Word's
  saves keep one.

Three findings go further than the hand-off:

- **C01 leaves a broken field, not just its result.** After `reject_all()` the paragraph holds a
  lone `w:fldChar w:fldCharType="separate"` and the text `1`, with no begin and no end, because
  the begin and the instruction were in one `w:ins` and the end in another.
- **Math is not seen at all.** `tracked-changes-equations.docx` lists **0** changes, so
  `accept_all()` resolves nothing. Word writes math revisions inside `m:r` and in a structure's
  `m:ctrlPr`, and none of those are run-level `w:ins` or `w:del` in a paragraph's content.
- **The listing says the document is clean when it is not.** After `accept_all()`,
  `body.get_tracked_changes()` lists **0** changes on the probe and on `28a`, yet the markup in
  the table above is still there: in the two text-box branches, on moved and formatted paragraph
  marks, in the table and section records, at the content-control markers, and in math. An agent
  that accepts everything and then checks the listing is told there is nothing left. Word would
  still show those revisions. This is the difference with the most consequence here, because
  the outline's `OutlineStats.tracked_changes` (16.2 item 8) counts the same listing, and CR-006
  section 7 plans `get_tracked_changes`, `accept_all` and `reject_all` tools over it.

### 22.4 What stays open

*Scheduled by the user on 2026-10-16 as [CR-010](CR-010-tracked-changes-as-word-resolves-them.md), whose phases follow the order below.*
*Implemented: CR-010 Phases A, B and C (its sections 10, 11 and 12; 2026-10-16 to 2026-10-18).
Every item below is done, and against Word's saves of the eleven agreement fixtures no line of
the structural comparison differs, by this package's `DocumentDescription` port and by docx4j's;
rerunning docx4j's agreement run, and recording python's column, is docx4j's session's.*

Nothing was changed. Phase F (section 16) built tracking to Office JS's API over the body, and
CR-043 is now the measured rule set for every story. Bringing this package to it is new work for
the user to schedule.

**Recommendation:** port it as one piece of work, in the order below, with docx4j's agreement run
as the gate (the fixtures read from the sibling checkout, skipping without it, as the theme vectors
do).

1. **The listing and the sweep.** List and resolve what the body actually holds:
   - mark-level moves and formatting;
   - the table, row, cell, grid and section records;
   - the content-control markers;
   - text boxes, in both branches of `mc:AlternateContent`;
   - math.

   This closes the "listed clean, not clean" gap.
2. **Fields as units.** C01's broken field is the one case where this package writes malformed
   structure.
3. **Moves paired by `w:name`, with their range markers.**
4. **Notes, bookmarks and emptied comment ranges** go with the content that held them.
5. **Check 25's list rules on reject.**
6. **The other stories**: headers, footers, notes and comments, as docx4j's `acceptAll` covers
   them.

docx4j-core-ts follows the same rules and is closer to them (its differences are its known scope
and C23), so its engine is the nearer model for the port's code, as for the rest of CR-003.

## 23. Office JS parity with docx4j-core-ts (decided 2026-10-23)

**The question.** On 2026-10-22 docx4j-core-ts's CR-014 phase 1 (`ef57729`, ranges across
paragraphs) changed its `test/office-js-subset.ts`. That made `tests/office_js_subset.json`
stale, and `tests/content/test_office_js_subset.py::test_the_script_would_write_what_is_committed`
failed, holding up 0.2.0's release gate. The user asked: "remind me, office js compatible methods
was a design goal of ours? how useful is this really in python land?"

### 23.1 What this CR decided, and why

**Yes, it was a design goal.** The title of this CR says it, and the shape was decided on
2026-09-16 (section 9). It gave three reasons (sections 1 and 2):
1. **The verbs.**
   - Every Word library converges on the same operations, and Office JS's insert locations
     (`Start`, `End`, `Before`, `After`, `Replace`) are the cleanest spelling of them.
   - `search` returns ranges.
   - The API takes "Office JS's verbs, python-docx's habits", and gives agents addresses that
     survive edits.
2. **Agents and MCP.** The API is built for code an LLM writes, and for an MCP server whose tools
   take JSON arguments. Office JS's values stay its strings (section 3.1) because they are data
   that cross into tool arguments. The MCP tools (CR-006) are written over this vocabulary.
3. **One design in two languages.** docx4j-core-ts has Office JS's shapes over the docx4j tree.
   Sharing them means the documentation, the MCP tool surface and the agents' training material
   read across, and a fix in one engine is a fix for both. Where Python has a convention, it wins
   over the TypeScript spelling.

**This CR conceded the Python point itself.** Section 3.6 says: "The Python analogue is not Office
JS, it is **python-docx**: the API in every tutorial, in every model's memory". That is why the
python-docx facade exists (`docx4j_py.docx`, Phase J: 305 of python-docx 1.2.0's 312 members).
Section 3.6 also keeps Office JS primary: "The Office JS vocabulary remains the primary API and
the one the MCP tools are written over; the facade exists so that code already written, by people
or by models, runs."

**The mechanism of parity.**
- `tests/office_js_subset.json` is derived from core-ts's `test/office-js-subset.ts` by
  `scripts/office_js_subset.py` (section 11.4).
- `test_the_script_would_write_what_is_committed` compares it with the sibling checkout's file. It
  skips when that checkout is absent, as in CI.
- So a member core-ts adds becomes a member this package owes: `Range.hyperlink` came that way
  (section 21).

### 23.2 How useful it is in Python (the coordinator's assessment, 2026-10-23)

- **As a familiar API: low.** Few Python developers know Office JS. People and models write
  python-docx, and the facade serves them.
- **As a specification Word itself defines: high.** Office JS is the one Word API whose behaviour
  Word implements and that can be measured, in Script Lab, over a probe. So this package's readers
  and edits can be held to what Word does rather than to opinion.
  - CR-011 Phase F is the example: core-ts check 49 measured `paragraph.text` over a kept
    `mc:AlternateContent` in Word 365, and the readers followed.
  - Many of core-ts's checks are of this kind.
- **For agents and MCP: useful.** Office JS is well documented and in models' training. Its
  location strings and options are natural JSON tool arguments.
- **Parity with core-ts: useful, and the expensive part.**
  - The use is one design: documentation, a tool surface and Word-measured rules shared, and fixes
    carried across.
  - The cost is that member-for-member tracking turns every member core-ts adds into work here,
    whether or not a Python or agent use needs it. CR-014's ranges across paragraphs are the first
    large case. python-docx has no equivalent of them.
- **The coordinator's recommendation** was the middle way:
  - keep the vocabulary and the Word-measured semantics;
  - pin the subset to the core-ts commit it was derived from (`96f735b`), so the test checks the
    pin rather than core-ts's working tree;
  - adopt each later member by a change request of its own when a Python or agent use appears.

### 23.3 The decision (2026-10-23)

The user: **"for now let's aim to maintain parity with core-ts and see how that goes"**. So:
- **No pin.** The subset stays derived from core-ts's, and the test keeps comparing with the sibling
  checkout, as before.
- **The gap is owed.** core-ts `ef57729` (CR-014 phase 1) takes the subset from 231 members to 241.
  Measured here at `7b7e416` by name:

  | member | here |
  |---|---|
  | `Body.getRange` | `get_range` exists |
  | `Comment.getRange` | `get_range` exists; CR-014 makes it one range across the paragraphs a comment spans |
  | `Range.paragraphs` | exists; CR-014 makes it the paragraphs a range across paragraphs covers |
  | `Range.styleBuiltIn` | exists |
  | `Paragraph.tableNestingLevel` | missing |
  | `Range.contentControls` | missing |
  | `Range.expandTo` | missing |
  | `Range.isEmpty` | missing |
  | `Range.tables` | missing |
  | `Table.getRange` | missing |

  - A member that exists by name may still differ in behaviour. This package's `Range` is a span
    of one paragraph's text (section 3), and core-ts's CR-014 makes a range that crosses
    paragraphs.
  - CR-014 phase 2 (core-ts `53db5bc`, its writes, held to Word 365 by check 52) changes no member
    list, but its behaviour is part of parity too.
- **The port is its own change request here.** It is ranges across paragraphs, the port of core-ts
  CR-014 phases 1 and 2. It is proposed, not started, and waits on the user's go.
- **Until it lands,** the full suite fails that one test wherever core-ts is checked out beside this
  repository. CI skips it. **0.2.0 waits for the port** (the user, 2026-10-23: "0.2.0 waits for
  the port, which needs a go for a new CR (CR-013, ranges across paragraphs)"). The port is
  CR-013, drafted next.
- **"See how that goes": the review points.**
  - When the port lands, record here what it cost and what it gave Python or agent callers.
  - Revisit this decision if core-ts adds members that have no Python or agent use.
  - Revisit it, too, if keeping up holds up a release of this package.
  - The middle way of 23.2 stays the fallback.

### 23.4 The review point, after CR-013 (2026-10-23)

Section 23.3 asked for a record of what the port cost and what it gave Python and agent callers, once it landed. CR-013 is now complete: Phases A to C are implemented and Word-checked, and its Phase D is this record.

**What it cost.**
- **Scope.** CR-013 had four phases, plus Phase A's amendment (Word's own writers, its section 11). It also took in core-ts's phase 3 (its section 13) and core-ts's check 57 (section 13.7), each folded in when core-ts committed it. The estimate was 10½ to 11½ days, then 12½ to 13½ with phase 3. It was done on one calendar day, 2026-10-23: from the draft (`e87d15d`, 07:36) to Phase C done (`e6f6d31`, 20:22), in 51 commits naming CR-013. Opus agents built each phase, and each was verified by hand here.
- **Code.** In `docx4j_py/`, 36 files changed, +7,778 and −623 lines. The new modules are `span_edits.py` (1,102 lines), `split.py` (614), `story.py` (288) and `math_text.py`. In the tests, 24 Python files changed (+5,675 lines), and `tests/office_js/` gained 25 fixture files: Word's files, Word's saves and Word's JSON.
- **The suite.** It went from 5,262 passed with one failure (the stale subset) to 5,820 passed with none.
- **Word checks.** The user ran three for this package: `python-cr013a` (its file 3 found a 0.1.0 defect, now CR-014's), `python-cr013a2` and `python-cr013c`. The oracles reuse ten Word runs the user made for core-ts (checks 48, 48b, 51, 52, 53, 54, 55, 55b, 56 and 57); no Script Lab run was needed for this package alone.
- **The release.** 0.2.0 waited for the port, by the user's choice (23.3), for about a day.
- **What callers of 0.1.0 see change in 0.2.0:**
  - Office JS's characters: a paragraph mark is `\r`, a break U+000B, and hidden text is left out;
  - `Comment.get_range()` is one range, and `get_ranges()` is the old list (D2);
  - a tracked `Replace` writes the insertion first;
  - a control's, the body's and a table's `get_range()` covers the whole of it;
  - `insert_text` with `\n` makes paragraphs.
  Each is in the CHANGELOG's 0.2.0 entry.

**What it gave Python and agent callers.**
- **A range between any two points, edited as one.** It can be deleted, replaced, made bold, split, commented on, wrapped in a content control, or read as OOXML, whether "from here to there" runs across headings, list items or a table. An agent's edits are usually spans of this kind, and python-docx has nothing like it.
- **0.1.0 defects fixed.**
  - A block control's `get_range().delete()` deleted its first paragraph only, and `Body.get_range()` was the first paragraph's range.
  - `Body.get_range()` on an empty body wrote a paragraph.
  - Text written into a hidden paragraph was hidden.
  - A tracked insertion inside another author's insertion landed after it.
  - A comment beside a tab started a character early, and `Range.font` there formatted the whole run.
  - A tracked document's `get_xml` gave the other words as deletions.
  - Office JS's characters, written back, failed at save.
  - A bound block control was written as a file Word can't open. That one is found, not fixed: it is CR-014.
- **Reads and offsets in Word's characters.** Text, search hits and offsets agree with what Word reports for the same document: every paragraph of checks 48, 48b and 51.
- **Word's own rules, measured.** The writes follow what Word 365 did in checks 52, 54 and 57. Where Word refuses, this package refuses before anything changes, with a stable code and a hint, which suits a tool result.
- **Findings carried across the three engines.**
  - This package's review items B2 and B11 became core-ts's check 57. It changed core-ts (`906d5e3`), and docx4j fixed its Accept All of a deleted equation from it (`ebb21c990`).
  - The port found core-ts's `deleteUntracked` removing the block after a range of one block, which core-ts confirmed.
  - core-ts's own phase 3 fixes (the comment marker beside a tab, tracked `getOoxml`) were found here to be this package's defects too.
  - docx4j's queued Accept All rules (its CR-043 section 17) close the sweep's 64 known differences when they land (the planned `python/accept-all-check54-rules`).
- **What it didn't give.** The python-docx facade gained nothing: its `add_comment` still refuses runs in two paragraphs, as python-docx's own does.

**Against the review's three triggers:**
1. **Members with no Python or agent use: none.** Agents reading a document ask for `expand_to`, `is_empty`, `tables`, `content_controls`, `table_nesting_level` and `get_content_controls(types=)`, and `Table.get_range` makes a table something to delete or comment on.
2. **Holding up a release: once, for about a day, by the user's choice.** That is not a reason to revisit on its own.
3. **The cost** fell mostly on Word checks the user ran for core-ts, which this package reused. The port itself took about one agent session per phase.

**Recommendation: keep parity** (23.3 stands). Review it again at the next large core-ts change request, or when a core-ts member arrives with no Python or agent use; the middle way of 23.2 stays the fallback.

## 24. Members owed as core-ts adds them: `ContentControl.showing_placeholder_text` (2026-10-23)

core-ts `222cc20` (main, unpushed; its CR-012 section 18.1) added `ContentControl.showingPlaceholderText` to `test/office-js-subset.ts`. That made `tests/office_js_subset.json` stale beside the sibling checkout, and 0.2.0's release gate failed. Under section 23.3 the member is owed. The user said on 2026-10-23: "port showing_placeholder_text now".
- **The member.** `ContentControl.showing_placeholder_text` is a read-only `bool`, Office JS's `showingPlaceholderText` (WordApiDesktop 1.3). It is `is_showing_placeholder` under Office JS's name, as core-ts's is.
- **A fix with it.** `w:showingPlcHdr` is an on/off property, so `is_showing_placeholder` now reads `w:val="0"` (or `"false"`) as off, as core-ts's `isShowingPlaceholder` does. It used to read the element's presence alone. `placeholder_text`, which reads through it, follows.
- **The subset**, re-derived from core-ts's committed `HEAD` (`222cc20`) by `scripts/office_js_subset.py`, has **247 members**. `test_the_script_would_write_what_is_committed` passes again.
- **Check 53's oracle** (`tests/content/test_ranges.py`, cases 34 and 35) still lists `showingPlaceholderText` among its differences. Here it reads `True`, and Word's run returned it undefined, as core-ts's test notes at `222cc20`.
- **Not taken now.** The reader change that comes with it in core-ts's CR-012 section 18.1 (a control showing its placeholder reads as no text, with nothing to search), and `222cc20`'s other behaviour changes (core-ts CR-002 sections 55 and 59, CR-012 section 19, check 59's wildcards), wait for the user's decision. They are parity behaviour, not members (section 23.3).
- **Taken 2026-10-24: CR-016** (decided that day; the user: 0.2.0 waits for it). Phase A ports section 55 (a table cell ends with a paragraph, `model/content/table_rules.py`). Phase B ports sections 59, 18 and 19: `Font` over every run in scope; a control showing its placeholder reads as no text and `insert_text` writes in its place; a deleted mark reads as nothing in the default view. Phase C ports check 59's wildcards (K7, `ebb218e`'s grapheme filter). The behaviour parity this section left open is kept, with the departures CR-016 records (its sections 4.9, 11.6 and 12.5).


## 25. Members from CR-019: placeholders in Word's form (2026-10-25)

[CR-019](CR-019-writing-into-a-placeholder.md) (the port of docx4j-core-ts CR-002 section 63, decided 2026-10-25) changes one member of the Office JS subset and adds six extensions. The subset is unchanged at 247 members; its `placeholderText` row carries core-ts's note (`020c039`): `string` in `@types/office-js`, `null` where Word's glossary lacks the entry. This section supersedes section 3.2's `placeholder_text: str` and section 4's "`placeholder_text` refuses to overwrite content" (its bindings bullet).
- **`ContentControl.placeholder_text` is `str | None`** (CR-019 Q2, section 12.2 items 1 and 2; core-ts `aefc41f`'s D8). **Read:** the text of the glossary entry the control's `w:placeholder` names, its paragraphs `\r` apart, read privately so the glossary is saved byte for byte; None in the bare form (no `w:placeholder`) or where the glossary lacks the entry, as Office JS reads it (check 65). Until CR-019 it read the control's runs while `w:showingPlcHdr` was on, else `""`. **Written:** the kind's default text, or `""`, names Word's default entry for the kind; any other text a new entry of 32 upper-case hex digits, which the save writes into the glossary (making one where the file has none). A control showing its placeholder, or holding nothing, shows the text in `PlaceholderText` with the flag; one holding content keeps it. `BindingError` `binding.holds_content` is gone.
- **`ContentControl.placeholder_entry`** (an extension, read-only; core-ts `placeholderEntry`; CR-019 section 4.1): `w:placeholder/w:docPart/@w:val`, `""` for a `w:placeholder` naming none, None without one. It decides the control's form: Word's with an entry, present in the glossary or not, the bare form with None.
- **`ContentControl.show_placeholder()`** (an extension; core-ts `showPlaceholder` at `b12e0c5`; CR-019 sections 4.8 and 12.2 item 3): shows a copy of the named entry's content as the glossary holds it, with `w:showingPlcHdr` (check 68). A control naming none, or an entry the glossary lacks, is made to name its kind's default entry, written into the glossary on save; a kind with none keeps its name and shows docx4j's run. The binding pass calls it for an empty value, and an emptied Word's-form control (its `"Content"` range deleted, untracked) shows its entry through it.
- **`ContentControl.default_placeholder_entry`** (an extension, read-only; core-ts `defaultPlaceholderEntry`, `b12e0c5`; CR-019 section 12.10): Word's default entry for the control's kind, a `placeholders.DefaultEntry` (its `name` and `text`), from the user's Word 365 file of one control of each kind: the text kinds `DefaultPlaceholder_-1854013440`, a date picker `-1854013437`, the lists `-1854013438`, a building block gallery `-1854013436`, a repeating section item `-1854013435`; None for a picture, a check box, a repeating section and the kinds Word was not measured making. It replaced `dfb05fa`'s `is_text_control`, never released.
- **`ContentControl.shows_words_form_placeholder`** (an extension, read-only; core-ts `showsWordsFormPlaceholder`, `b12e0c5`): whether an empty control shows a placeholder in Word's form: a kind with a default entry, or one naming an entry the glossary holds. The binding pass asks it before showing a placeholder; any other control keeps docx4j's run.
- **`ContentControl.shows_placeholder_content`** (an extension, read-only, from CR-019 Phase A; core-ts `showsPlaceholderContent`): whether a text write into the control replaces its placeholder, a block or run control showing it.
- **`package.glossary_entries`** (an extension on the package, and on a `dry_run`'s trial, its own; core-ts `pkg.glossaryEntries`; CR-019 sections 4.9 and 12.2 items 8 to 10): the package's `placeholders.GlossaryEntries`, the glossary read privately on first use and when a body is first read, with the entries the writes name waiting for the save, which writes them (`OpcPackage.save_hooks`, the engine's, and `last_save.added`, CR-002's).
