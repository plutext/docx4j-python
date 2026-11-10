"""A part with a document type declaration is refused when read, as a part not well formed is. CR-031 section 14.

Measured 2026-11-10, before: docx4j's ``broken-part-document-entity.docx`` (case 112) loaded here, the text model
read ``ENTITY_EXPANDED`` with no warning, and a save wrote the expanded text without the DOCTYPE. The fork's
``iterparse`` passes no ``resolve_entities``, and lxml 6.1 (libxml2 2.14) expands internal entities by default. The
same held in ``word/styles.xml`` and in a relationships part, whose ``Target`` an entity could name. A bare DOCTYPE
was read, and a save dropped it.

**Word's reading** (the portfolio's ``dtd-word-check`` round, ``tests/fixtures/dtd/``, Word 16.0.20326.20232): any
DOCTYPE makes a part read as one not well formed, whatever it holds. Word won't open a main part or a header with
one, nor the content types or the package relationships. It repairs styles, settings, the core properties or a
store with one, reading the part as absent, and a part's relationships, keeping none of them.

So the read that meets a DOCTYPE refuses the part:
``Docx4JException("Problem with part /word/document.xml: it has a document type declaration (DOCTYPE), which Word
reads as a part not well formed")``, :class:`~docx4j_py.openpackaging.dtd.DoctypeDeclared` (an lxml
``XMLSyntaxError``) its cause. Every path that reads CR-031's refusal reads this one: the part's ``unreadable``,
``source_tree()`` None, an untouched save writing its bytes, the text model's REQ-801 refusal and ``part.not_read``,
``misplaced()``'s ``part.not_well_formed``, and under ``repair="word"`` a part's relationships read as far as an
error before their root.
"""

from __future__ import annotations

import hashlib
import io
import resource
import zipfile
from pathlib import Path
from typing import Any

import pytest
from lxml import etree

from docx4j_py import load
from docx4j_py.fragments import wml
from docx4j_py.model.text import TextWarning, extract, plain_text
from docx4j_py.openpackaging import dtd
from docx4j_py.openpackaging.exceptions import Docx4JException, InvalidFormatException
from docx4j_py.openpackaging.load import LoadOptions
from docx4j_py.openpackaging.parts.default_xml_part import CustomXmlDataStoragePart
from docx4j_py.openpackaging.parts.docprops import CustomXmlDataStoragePropertiesPart
from docx4j_py.openpackaging.parts.relationships_part import RelationshipsCut
from docx4j_py.openpackaging.parts.xml_part import syntax_error_of
from docx4j_py.openpackaging.stores import FlatOpcStore
from docx4j_py.validator import PartNotWellFormed

ROOT = Path(__file__).resolve().parents[2]
ROUND = ROOT / "tests" / "fixtures" / "dtd"
FAMILY = ROOT / "tests" / "fixtures" / "broken-part"
ENTITY = FAMILY / "broken-part-document-entity.docx"
INTACT = FAMILY / "broken-part-intact.docx"
SAMPLES = ROOT / "samples"
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
DOC = "word/document.xml"
WORD = LoadOptions(repair="word")
REASON = "it has a document type declaration (DOCTYPE), which Word reads as a part not well formed"
WITH_ENTITY = "it has a document type declaration (DOCTYPE) declaring an entity ({}), which Word reads as a part not well formed"


def _unzip(data: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return {name: z.read(name) for name in z.namelist()}


def _zip(entries: dict[str, bytes]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in entries.items():
            z.writestr(name, data)
    return out.getvalue()


def _saved(pkg: Any) -> bytes:
    out = io.BytesIO()
    pkg.save(out)
    return out.getvalue()


def _with_doctype(entry: str, doctype: str, old: str | None = None, new: str | None = None, source: Path = INTACT) -> bytes:
    """`source` with `doctype` after `entry`'s XML declaration, and `old` replaced by `new` in it."""
    entries = _unzip(source.read_bytes())
    head, rest = entries[entry].decode("utf-8").split("?>", 1)
    xml = f"{head}?>{doctype}{rest}"
    if old is not None:
        assert old in xml, f"{entry} holds {old}"
        xml = xml.replace(old, new, 1)
    entries[entry] = xml.encode("utf-8")
    return _zip(entries)


def _assert_refused(error: BaseException, part_name: str, *entities: str) -> dtd.DoctypeDeclared:
    """`error` is the part's refusal: its message, and :class:`DoctypeDeclared` its cause, read as XML not well formed."""
    assert isinstance(error, Docx4JException)
    cause = syntax_error_of(error)
    assert isinstance(cause, dtd.DoctypeDeclared) and isinstance(cause, etree.XMLSyntaxError)
    assert error.__cause__ is cause
    assert cause.entities == entities
    assert str(error) == f"Problem with part {part_name}: {cause.msg}"
    return cause


# ---------------------------------------------------------------------------
# Word's round, tests/fixtures/dtd/
# ---------------------------------------------------------------------------

#: The round's files Word won't open: the main part's seven DOCTYPEs.
WORD_REFUSES_THE_MAIN_PART = (
    "dtd-01-document-bare",
    "dtd-02-document-empty-subset",
    "dtd-03-document-element-declaration",
    "dtd-04-document-attribute-default",
    "dtd-05-document-entity-unused",
    "dtd-06-document-entity-used",
    "dtd-07-document-external-dtd",
)
#: The round's files Word won't open at the load: the content types and the package relationships, after a repair prompt.
WORD_REFUSES_THE_PACKAGE = {
    "dtd-16-content-types-bare": (InvalidFormatException, r"^Bad \[Content_Types\]\.xml: it has a document type"),
    "dtd-17-package-rels-bare": (Docx4JException, r"^Problem with part /_rels/\.rels: it has a document type"),
}
#: The round's files Word repairs, reading the part as absent: the part, and the warning this package's reading raises.
WORD_REPAIRS = {
    "dtd-10-styles-bare": ("/word/styles.xml", [(TextWarning.PART_NOT_READ, "/word/styles.xml")]),
    "dtd-11-styles-entity-used": ("/word/styles.xml", [(TextWarning.PART_NOT_READ, "/word/styles.xml")]),
    "dtd-12-settings-bare": ("/word/settings.xml", [(TextWarning.PART_NOT_READ, "/word/settings.xml")]),
    # the properties are read only for metadata or a property field, which this reading has neither of (CR-034
    # Phase A: under metadata, part.not_read)
    "dtd-14-core-bare": ("/docProps/core.xml", []),
    # pinned: a store is read only for a binding, which this document has none of (WD 0.69)
    "dtd-15-store-bare": ("/customXml/item1.xml", []),
}


def _round(name: str) -> Path:
    return ROUND / f"{name}.docx"


def _word_lines(name: str) -> list[str]:
    """Word's text save, its body's lines: those through ``DTD_END``, the header's coming after."""
    lines = (ROUND / f"{name}-word365.txt").read_text(encoding="utf-8").splitlines()
    return lines[: lines.index("DTD_END") + 1]


def _word_saved(name: str) -> dict[str, bytes]:
    return _unzip((ROUND / f"{name}-word365.docx").read_bytes())


def test_every_fixture_is_the_file_word_read():
    listed = dict(reversed(line.split()) for line in (ROUND / "SHA1SUMS").read_text().splitlines())
    assert set(listed) == {path.name for path in ROUND.iterdir()} - {"SHA1SUMS", "README.md"}
    assert len(listed) == 31  # 17 inputs, and Word's save and text save of the 7 it opened
    for name, digest in listed.items():
        assert hashlib.sha1((ROUND / name).read_bytes()).hexdigest() == digest, name


def test_the_control_reads_as_word_reads_it():
    pkg = load(_round("dtd-00-control"))
    result = extract(pkg)
    assert plain_text(result).splitlines() == _word_lines("dtd-00-control")
    assert result.warnings == []
    assert "HEADER_TEXT" in plain_text(extract(pkg, include="headers"))


@pytest.mark.parametrize("repair", ["refuse", "word"])
@pytest.mark.parametrize("name", WORD_REFUSES_THE_MAIN_PART)
def test_a_main_part_word_won_t_open_is_refused(name: str, repair: str):
    """Every DOCTYPE in the main part, whatever it holds: the load lazy, the main part's read refused, and the text
    model's REQ-801 refusal naming the part, under either ``repair``. None of them is fetched, defaulted or expanded."""
    pkg = load(_round(name), options=LoadOptions(repair=repair))
    with pytest.raises(Docx4JException) as raised:
        _ = pkg.main_document_part.contents
    entities = ("bp",) if "entity" in name else ()
    _assert_refused(raised.value, "/word/document.xml", *entities)
    with pytest.raises(Docx4JException) as text:
        extract(pkg)
    assert str(text.value) == (
        "The content of /word/document.xml could not be read, so it cannot be read as text: "
        + (WITH_ENTITY.format("bp") if entities else REASON)
    )


@pytest.mark.parametrize("repair", ["refuse", "word", "all"])
@pytest.mark.parametrize("name", WORD_REFUSES_THE_PACKAGE)
def test_the_content_types_or_the_package_relationships_word_won_t_open_refuse_the_load(name: str, repair: str):
    kind, message = WORD_REFUSES_THE_PACKAGE[name]
    with pytest.raises(kind, match=message) as raised:
        load(_round(name), options=LoadOptions(repair=repair))
    assert isinstance(syntax_error_of(raised.value), dtd.DoctypeDeclared)


@pytest.mark.parametrize("name", WORD_REPAIRS)
def test_a_part_word_repairs_is_read_around(name: str):
    """The text model reads around the part, as Word's repair reads it as absent: the body's text is Word's text
    save's, the header's too, and ``part.not_read`` names the part where the reading needs it."""
    part_name, warnings = WORD_REPAIRS[name]
    pkg = load(_round(name))
    result = extract(pkg)
    assert plain_text(result).splitlines() == _word_lines(name)
    assert [(w.kind, w.part_name) for w in result.warnings] == warnings
    assert "HEADER_TEXT" in plain_text(extract(pkg, include="headers"))
    part = pkg.get_part(part_name)
    read = (lambda: part.tree) if isinstance(part, CustomXmlDataStoragePart) else part.read_contents
    with pytest.raises(Docx4JException) as raised:
        read()
    _assert_refused(raised.value, part_name, *(("jc",) if "entity" in name else ()))


def test_word_s_repairs_lose_what_the_part_held():
    """The oracle: each value the part carried is gone from Word's save of it, and kept in the control's."""
    control = _word_saved("dtd-00-control")
    assert b'w:styleId="StyleOne"' in control["word/styles.xml"]
    assert b'w:defaultTabStop w:val="1440"' in control["word/settings.xml"]
    assert b"CORE_TITLE" in control["docProps/core.xml"] and "customXml/item1.xml" in control
    for name in ("dtd-10-styles-bare", "dtd-11-styles-entity-used"):
        assert b"StyleOne" not in _word_saved(name)["word/styles.xml"]
    assert b'w:defaultTabStop w:val="720"' in _word_saved("dtd-12-settings-bare")["word/settings.xml"]
    assert b"CORE_TITLE" not in _word_saved("dtd-14-core-bare")["docProps/core.xml"]
    assert not any(entry.startswith("customXml/") for entry in _word_saved("dtd-15-store-bare"))


def test_the_core_properties_read_as_absent_with_part_not_read_under_metadata():
    """CR-034 Phase A (REQ-801, WD 0.76): ``metadata`` has no ``core``, as Word's repair reads the part as absent, and
    ``part.not_read`` names it; with ``metadata`` off nothing is said, the text holding no metadata. Until Phase A
    nothing was said either way."""
    result = extract(load(_round("dtd-14-core-bare")), metadata=True)
    assert result.metadata.get("core") is None
    assert [(w.kind, w.part_name) for w in result.warnings] == [(TextWarning.PART_NOT_READ, "/docProps/core.xml")]
    assert extract(load(_round("dtd-14-core-bare"))).warnings == []
    assert extract(load(_round("dtd-00-control")), metadata=True).metadata["core"] == {"title": "CORE_TITLE"}


def test_a_store_with_a_doctype_reads_as_a_store_not_well_formed():
    """WD 0.69: a store Word can't read it reads as absent, dropping it on save. Here the store's ``tree`` is refused
    and its id still registered, so a binding naming it reads exactly as one naming the family's store cut short
    (``store-not-read.docx``); an untouched save writes the store as read, where Word's drops it (CR-031 D3)."""
    pkg = load(_round("dtd-15-store-bare"))
    (store,) = [p for p in pkg.parts.parts() if isinstance(p, CustomXmlDataStoragePart)]
    assert store.item_id is not None and pkg.custom_xml_data_storage_parts[store.item_id] is store
    assert _unzip(_saved(pkg))["customXml/item1.xml"] == _unzip(_round("dtd-15-store-bare").read_bytes())["customXml/item1.xml"]
    doctype = _with_doctype("customXml/item1.xml", "<!DOCTYPE root>", source=FAMILY / "store-not-read-intact.docx")
    cut = extract(load(FAMILY / "store-not-read.docx"))
    read = extract(load(doctype))
    assert plain_text(read) == plain_text(cut)
    assert [(w.kind, w.address) for w in read.warnings] == [(w.kind, w.address) for w in cut.warnings]


def test_open_point_a_header_word_won_t_open_is_read_around():
    """OPEN: Word won't open a file whose header has a DOCTYPE (``dtd-13``). The WD says nothing explicit about a
    header that can't be read: REQ-318 refuses a main part "as a story part that is not well formed is (section 8)",
    and section 8 says so only in the 0.73 open item's recommendation ("a story part not well formed (the main part, a
    header, a note) refuses as now"), unruled. So CR-027 section 4.6's reading stands, pinned here: the header's read
    is refused; ``extract(pkg)`` reads the body, headers being out of its scope, with no warning; with headers in scope
    the header gives ``content.not_read`` and the body is read; ``extract(header)`` refuses, naming it."""
    pkg = load(_round("dtd-13-header-bare"))
    header = pkg.get_part("/word/header1.xml")
    with pytest.raises(Docx4JException) as raised:
        header.read_contents()
    _assert_refused(raised.value, "/word/header1.xml")
    result = extract(pkg)
    assert plain_text(result).splitlines()[:4] == ["DTD_BEGIN", "Case dtd-13", "TARGET TEXT", "DTD_END"]
    assert result.warnings == []
    with_headers = extract(pkg, include="headers")
    assert [(w.kind, w.address, w.part_name) for w in with_headers.warnings] == [
        (TextWarning.CONTENT_NOT_READ, "header:rId3", "/word/header1.xml")
    ]
    assert "DTD_BEGIN" in plain_text(with_headers)
    with pytest.raises(Docx4JException, match="^The content of /word/header1.xml could not be read"):
        extract(header)


def test_a_part_s_relationships_word_repairs_are_refused_by_default():
    """``dtd-18`` at ``repair="refuse"``: refused as a relationships part not well formed is, the message naming the
    option that reads it as Word's repair does."""
    with pytest.raises(Docx4JException) as raised:
        load(_round("dtd-18-document-rels-bare"))
    assert str(raised.value) == (
        f"Problem with part /word/_rels/document.xml.rels: {REASON}. "
        'LoadOptions(repair="word") reads the relationships before the error, as Word\'s repair does'
    )
    assert isinstance(raised.value.__cause__, dtd.DoctypeDeclared)


def test_under_word_s_repair_a_part_s_relationships_keep_none_as_word_s_do():
    """``dtd-18`` under ``repair="word"``: a :class:`RelationshipsCut` keeping 0, its reason the DOCTYPE, as Word's
    repair keeps none. The text is Word's text save's, the header gone with the rest, and the save holds no styles,
    settings, header or store, as Word's holds none of the source's."""
    pkg = load(_round("dtd-18-document-rels-bare"), options=WORD)
    cuts = [w for w in pkg.warnings if isinstance(w, RelationshipsCut)]
    assert cuts == [RelationshipsCut("/word/_rels/document.xml.rels", 0, REASON)]
    result = extract(pkg, include="headers")
    assert plain_text(result).splitlines() == _word_lines("dtd-18-document-rels-bare")
    assert [(w.kind, w.selector, w.detail) for w in result.warnings] == [
        (TextWarning.PART_NOT_READ, "/word/_rels/document.xml.rels", 0)
    ]
    saved = _unzip(_saved(pkg))
    assert not any(e in saved for e in ("word/styles.xml", "word/settings.xml", "word/header1.xml", "customXml/item1.xml"))
    assert b"<Relationship " not in saved.get("word/_rels/document.xml.rels", b"")  # none kept, so none written
    word = _word_saved("dtd-18-document-rels-bare")
    assert b"StyleOne" not in word["word/styles.xml"] and b'w:val="720"' in word["word/settings.xml"]
    assert not any(e.startswith(("word/header", "customXml/")) for e in word)
    again = load(_saved(pkg))
    assert plain_text(extract(again)).splitlines() == _word_lines("dtd-18-document-rels-bare")


# ---------------------------------------------------------------------------
# docx4j's case 112, broken-part-document-entity.docx
# ---------------------------------------------------------------------------


def test_the_load_is_lazy_and_the_main_part_is_refused_when_read():
    """The load returns; ``contents``, ``read_contents()`` and ``read_xml()`` raise, naming the part and the entity;
    the failure is kept and raised again without a parse (CR-031 D8)."""
    pkg = load(ENTITY)
    part = pkg.main_document_part
    assert part.unreadable is None and not part.is_content_unreadable  # nothing read yet
    with pytest.raises(Docx4JException) as first:
        part.read_contents()
    cause = _assert_refused(first.value, "/word/document.xml", "bp")
    assert str(first.value) == "Problem with part /word/document.xml: " + WITH_ENTITY.format("bp")
    assert cause.position == (2, 1)  # the DOCTYPE, on the line after the XML declaration
    assert part.unreadable is first.value and part.is_content_unreadable
    with pytest.raises(Docx4JException) as second:
        _ = part.contents
    assert second.value is first.value
    assert not part.is_unmarshalled and part.skipped == []
    assert part.source_tree() is None
    with pytest.raises(Docx4JException, match="document type declaration"):
        part.read_xml()  # a reader that parses the bytes itself is refused them too


def test_strict_loading_refuses_the_same():
    pkg = load(ENTITY, options=LoadOptions(strict=True))
    with pytest.raises(Docx4JException) as raised:
        _ = pkg.main_document_part.contents
    _assert_refused(raised.value, "/word/document.xml", "bp")


@pytest.mark.parametrize("case", ["entity", "encoding", "truncated"])
def test_the_text_model_refuses_each_main_part_file_of_the_family(case: str):
    """REQ-801: the family's three main-part files, which Word will not open, are each refused by name. Before, the
    entity file read ``ENTITY_EXPANDED`` with no warning."""
    pkg = load(FAMILY / f"broken-part-document-{case}.docx")
    with pytest.raises(Docx4JException) as raised:
        extract(pkg)
    syntax = syntax_error_of(raised.value)
    assert syntax is not None
    assert str(raised.value) == (
        f"The content of /word/document.xml could not be read, so it cannot be read as text: {syntax.msg}"
    )
    assert isinstance(syntax, dtd.DoctypeDeclared) is (case == "entity")


def test_every_save_writes_the_refused_part_as_read():
    """An untouched save, a save after the refused read, and a save after an edit of another part: byte for byte."""
    source = _unzip(ENTITY.read_bytes())[DOC]
    pkg = load(ENTITY)
    assert _unzip(_saved(pkg))[DOC] == source
    with pytest.raises(Docx4JException):
        _ = pkg.main_document_part.contents
    assert _unzip(_saved(pkg))[DOC] == source
    styles = pkg.main_document_part.style_definitions_part
    styles.contents.style.append(wml(f'<w:style {W} w:type="paragraph" w:styleId="New"><w:name w:val="New"/></w:style>'))
    saved = _unzip(_saved(pkg))
    assert saved[DOC] == source and b'w:styleId="New"' in saved["word/styles.xml"]


def test_misplaced_reports_the_main_part_as_not_well_formed():
    """CR-031 D9: one ``part.not_well_formed``, its message the reason and its line and column the DOCTYPE's."""
    findings = load(ENTITY).misplaced()
    assert [type(f) for f in findings] == [PartNotWellFormed]
    (finding,) = findings
    assert finding.code == "part.not_well_formed" and finding.part_name == "/word/document.xml"
    assert finding.message == WITH_ENTITY.format("bp")
    assert (finding.line, finding.column) == (2, 1)


# ---------------------------------------------------------------------------
# the parts the text model consults: read as one not well formed is, part.not_read
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("doctype", ["bare", "entity"])
@pytest.mark.parametrize("name", ["styles", "numbering", "settings"])
def test_a_doctype_in_a_consulted_part_reads_as_that_part_not_well_formed(name: str, doctype: str):
    """``part.not_read`` at the part, and the text the family's file with that part cut reads, in every view."""
    declaration = f'<!DOCTYPE w:{name} [<!ENTITY h "unused">]>' if doctype == "entity" else f"<!DOCTYPE w:{name}>"
    pkg = load(_with_doctype(f"word/{name}.xml", declaration))
    cut = load(FAMILY / f"broken-part-{name}.docx")
    for view in ("accepted", "original", "markup"):
        result = extract(pkg, view=view)
        assert [(w.kind, w.part_name) for w in result.warnings] == [(TextWarning.PART_NOT_READ, f"/word/{name}.xml")]
        assert plain_text(result) == plain_text(extract(cut, view=view)), view
    part = pkg.get_part(f"/word/{name}.xml")
    _assert_refused(part.unreadable, f"/word/{name}.xml", *(("h",) if doctype == "entity" else ()))


def test_the_content_api_refuses_a_styles_part_with_a_doctype():
    """CR-031 D6: the resolver raises the styles part's own refusal, as for one not well formed."""
    pkg = load(_with_doctype("word/styles.xml", "<!DOCTYPE w:styles>"))
    with pytest.raises(Docx4JException) as raised:
        pkg.get_property_resolver()
    _assert_refused(raised.value, "/word/styles.xml")
    assert raised.value is pkg.main_document_part.style_definitions_part.unreadable


def test_a_part_never_read_is_written_byte_for_byte():
    """The styles part, with a DOCTYPE, never read: an edit of the main part leaves it as it came."""
    data = _with_doctype("word/styles.xml", "<!DOCTYPE w:styles>")
    source = _unzip(data)["word/styles.xml"]
    pkg = load(data)
    pkg.main_document_part.contents.body.content.append(wml(f"<w:p {W}><w:r><w:t>NEW</w:t></w:r></w:p>"))
    saved = _unzip(_saved(pkg))
    assert saved["word/styles.xml"] == source and b"NEW" in saved[DOC]
    assert pkg.main_document_part.style_definitions_part.unreadable is None  # never read


# ---------------------------------------------------------------------------
# what counts: any DOCTYPE
# ---------------------------------------------------------------------------

LAUGHS = (
    '<!DOCTYPE w:document [<!ENTITY a "aaaaaaaaaa">'
    + "".join(f'<!ENTITY {chr(98 + i)} "' + f"&{chr(97 + i)};" * 10 + '">' for i in range(8))
    + "]>"
)


@pytest.mark.parametrize(
    ("doctype", "use", "entities"),
    [
        ("<!DOCTYPE w:document>", None, ()),
        ("<!DOCTYPE w:document []>", None, ()),
        ("<!DOCTYPE w:document [<!ELEMENT w:document ANY>]>", None, ()),
        ('<!DOCTYPE w:document SYSTEM "http://example.com/x.dtd">', None, ()),
        ('<!DOCTYPE w:document PUBLIC "-//x//EN" "http://example.com/x.dtd">', None, ()),
        ('<!DOCTYPE w:document [<!ENTITY x "EXPANDED">]>', None, ("x",)),
        ('<!DOCTYPE w:document [<!ENTITY x SYSTEM "file:///etc/hostname">]>', "&x;", ("x",)),
        ('<!DOCTYPE w:document [<!ENTITY % p "unused">]>', None, ("p",)),
        (LAUGHS, "&i;", tuple("abcdefghi")),
    ],
    ids=["bare", "empty-subset", "element", "external-system", "external-public", "entity-unused", "external-entity",
         "parameter", "laughs"],
)
def test_any_doctype_is_refused(doctype: str, use: str | None, entities: tuple[str, ...]):
    """Bare or not, internal or external, entities or none: refused with the reason. An external DTD or entity is
    never fetched, and the billion laughs are refused before any expansion: its cause is the refusal, not libxml2's
    amplification limit, and the read costs no memory to speak of."""
    data = _with_doctype(DOC, doctype, *(("BP_BEGIN", use) if use else ()))
    before = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
    pkg = load(data)
    with pytest.raises(Docx4JException) as raised:
        _ = pkg.main_document_part.contents
    cause = _assert_refused(raised.value, "/word/document.xml", *entities)
    assert resource.getrusage(resource.RUSAGE_SELF).ru_maxrss - before < 50 * 1024  # KB: under 50 MB
    if len(entities) > 1:
        assert cause.msg == (
            "it has a document type declaration (DOCTYPE) declaring 9 entities (a, b, c, d, e and 4 more), "
            "which Word reads as a part not well formed"
        )


def test_predefined_entities_and_character_references_are_untouched():
    """``&amp;``, ``&lt;`` and character references need no DOCTYPE: read as ever, and a save of the tree writes the
    text escaped."""
    pkg = load(_with_doctype(DOC, "", "BP_BEGIN", "BP&amp;&lt;&#65;&#x42;_BEGIN"))
    assert plain_text(extract(pkg)).startswith("BP&<AB_BEGIN")
    assert pkg.body.paragraphs[0].text == "BP&<AB_BEGIN"
    _ = pkg.main_document_part.contents  # marshalled on save
    assert b">BP&amp;&lt;AB_BEGIN<" in _unzip(_saved(pkg))[DOC]


# ---------------------------------------------------------------------------
# the other routes in: a relationships part, the content types, a generic part, a flat OPC package
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("entry", "target"),
    [("word/_rels/document.xml.rels", "styles.xml"), ("_rels/.rels", "word/document.xml")],
    ids=["document-rels", "package-rels"],
)
def test_a_relationships_part_with_an_entity_is_never_expanded(entry: str, target: str):
    """Before, an entity was expanded in a ``Target`` and the part saved expanded. Now the load is refused by default,
    and under ``repair="word"`` the part's relationships keep none, so the package's names no main part and is
    refused too."""
    data = _with_doctype(entry, f'<!DOCTYPE Relationships [<!ENTITY t "{target}">]>', f'Target="{target}"', 'Target="&t;"')
    with pytest.raises(Docx4JException) as raised:
        load(data)
    assert isinstance(syntax_error_of(raised.value), dtd.DoctypeDeclared)
    assert str(raised.value).startswith(f"Problem with part /{entry}: {WITH_ENTITY.format('t')}")
    if entry == "_rels/.rels":
        with pytest.raises(Docx4JException) as again:
            load(data, options=WORD)
        assert str(again.value) == f"Problem with part /{entry}: {WITH_ENTITY.format('t')}"
        assert isinstance(syntax_error_of(again.value), dtd.DoctypeDeclared)
    else:
        pkg = load(data, options=WORD)
        assert [w for w in pkg.warnings if isinstance(w, RelationshipsCut)] == [
            RelationshipsCut(f"/{entry}", 0, WITH_ENTITY.format("t"))
        ]
        assert pkg.main_document_part.style_definitions_part is None


def test_content_types_with_a_doctype_are_refused():
    """An entity in ``[Content_Types].xml`` was expanded in its attributes; now any DOCTYPE refuses the load."""
    data = _with_doctype(
        "[Content_Types].xml",
        '<!DOCTYPE Types [<!ENTITY x "/word/document.xml">]>',
        'PartName="/word/document.xml"',
        'PartName="&x;"',
    )
    with pytest.raises(InvalidFormatException, match=r"^Bad \[Content_Types\]\.xml: it has a document type declaration"):
        load(data)


def _custom_xml(item: str | None = None, props: str | None = None) -> tuple[bytes, dict[str, bytes]]:
    entries = _unzip((SAMPLES / "invoice2013.docx").read_bytes())
    for entry, doctype in (("customXml/item1.xml", item), ("customXml/itemProps1.xml", props)):
        if doctype is not None:
            head, rest = entries[entry].decode("utf-8").split("?>", 1)
            entries[entry] = f"{head}?>{doctype}{rest}".encode()
    return _zip(entries), entries


@pytest.mark.parametrize("doctype", ["<!DOCTYPE x>", "<!DOCTYPE x [<!ENTITY x 'X'>]>"], ids=["bare", "entity"])
def test_a_custom_xml_part_with_a_doctype_is_refused_when_read(doctype: str):
    """A generic part's ``tree`` kept a use as an entity node and expanded one in an attribute; a save of the tree then
    wrote the use without its declaration. Now ``tree`` refuses any DOCTYPE, as one not well formed (CR-031 D3)."""
    data, entries = _custom_xml(item=doctype)
    pkg = load(data)
    (part,) = [p for p in pkg.parts.parts() if isinstance(p, CustomXmlDataStoragePart)]
    with pytest.raises(Docx4JException) as raised:
        _ = part.tree
    _assert_refused(raised.value, "/customXml/item1.xml", *(("x",) if "ENTITY" in doctype else ()))
    assert _unzip(_saved(pkg))["customXml/item1.xml"] == entries["customXml/item1.xml"]


def test_a_custom_xml_properties_part_with_a_doctype_gives_no_id():
    """None, as for one whose root can't be read: its ``tree`` refuses it."""
    data, _entries = _custom_xml(props="<!DOCTYPE x>")
    (props,) = [p for p in load(data).parts.parts() if isinstance(p, CustomXmlDataStoragePropertiesPart)]
    assert props.item_id is None


def test_a_flat_opc_package_with_a_doctype_is_refused():
    """``insert_ooxml``'s route: a DOCTYPE there is one in every part it holds."""
    xml = (
        '<?xml version="1.0"?><!DOCTYPE pkg:package>'
        '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"/>'
    )
    with pytest.raises(Docx4JException, match=r"^Not well-formed XML: it has a document type declaration"):
        FlatOpcStore.parse(xml)


def test_the_sniff_finds_what_the_parse_finds():
    """:func:`sniff`, to the root's start tag, and :func:`doctype_of` a whole parse agree, in order."""
    data = b'<?xml version="1.0"?><!DOCTYPE r [<!ENTITY % p "x"><!ENTITY g "y"><!ENTITY h SYSTEM "u">]><r/>'
    parsed = etree.fromstring(data, etree.XMLParser(resolve_entities=False))
    assert dtd.sniff(data) == dtd.doctype_of(parsed) == ("p", "g", "h")
    assert dtd.sniff(b"<!DOCTYPE r><r/>") == dtd.sniff(b'<!DOCTYPE r SYSTEM "x"><r/>') == ()
    assert dtd.sniff(b"<r/>") is dtd.sniff(b"") is dtd.sniff(b"<r") is None
