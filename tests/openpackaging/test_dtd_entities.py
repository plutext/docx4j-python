"""A part whose DTD declares an entity is refused when read, as a part not well formed is. CR-031 section 14.

Measured 2026-11-10, before: docx4j's ``broken-part-document-entity.docx`` (case 112) loaded here, the text model
read ``ENTITY_EXPANDED`` with no warning, and a save wrote the expanded text without the DOCTYPE. The fork's
``iterparse`` passes no ``resolve_entities``, and lxml 6.1 (libxml2 2.14) expands internal entities by default. The
same held for an entity in ``word/styles.xml`` and in a relationships part, whose ``Target`` it could name. Word
won't open such a file, and docx4j refuses it at reading (WD REQ-801; the family's ``docx4j-README.md``).

Now the read that meets such a DTD refuses it, before any use is expanded:
``Docx4JException("Problem with part /word/document.xml: its DTD declares an entity (bp), which Word won't open")``,
:class:`~docx4j_py.openpackaging.dtd.EntityDeclared` (an lxml ``XMLSyntaxError``) its cause. So every path that
reads CR-031's refusal reads this one: the part's ``unreadable``, ``source_tree()`` None, an untouched save writing
its bytes, the text model's REQ-801 refusal and ``part.not_read``, ``misplaced()``'s ``part.not_well_formed``.

A DOCTYPE that declares no entity is read as before. Whether Word opens one is unmeasured.
"""

from __future__ import annotations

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
from docx4j_py.openpackaging.parts.xml_part import syntax_error_of
from docx4j_py.openpackaging.stores import FlatOpcStore
from docx4j_py.validator import PartNotWellFormed

ROOT = Path(__file__).resolve().parents[2]
FAMILY = ROOT / "tests" / "fixtures" / "broken-part"
ENTITY = FAMILY / "broken-part-document-entity.docx"
INTACT = FAMILY / "broken-part-intact.docx"
SAMPLES = ROOT / "samples"
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
DOC = "word/document.xml"
REASON = "its DTD declares an entity ({}), which Word won't open"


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


def _with_dtd(entry: str, doctype: str, old: str | None = None, new: str | None = None, source: Path = INTACT) -> bytes:
    """`source` with `doctype` after `entry`'s XML declaration, and `old` replaced by `new` in it."""
    entries = _unzip(source.read_bytes())
    head, rest = entries[entry].decode("utf-8").split("?>", 1)
    xml = f"{head}?>{doctype}{rest}"
    if old is not None:
        assert old in xml, f"{entry} holds {old}"
        xml = xml.replace(old, new, 1)
    entries[entry] = xml.encode("utf-8")
    return _zip(entries)


def _assert_refused(error: BaseException, part_name: str, *names: str) -> dtd.EntityDeclared:
    """`error` is the part's refusal: its message, and :class:`EntityDeclared` its cause, read as XML not well formed."""
    assert isinstance(error, Docx4JException)
    cause = syntax_error_of(error)
    assert isinstance(cause, dtd.EntityDeclared) and isinstance(cause, etree.XMLSyntaxError)
    assert error.__cause__ is cause
    assert cause.names == names
    assert str(error) == f"Problem with part {part_name}: {cause.msg}"
    return cause


# ---------------------------------------------------------------------------
# docx4j's case 112, broken-part-document-entity.docx
# ---------------------------------------------------------------------------


def test_the_load_is_lazy_and_the_main_part_is_refused_when_read():
    """The load returns; ``contents`` and ``read_contents()`` raise, naming the part and the entity; the failure is kept."""
    pkg = load(ENTITY)
    part = pkg.main_document_part
    assert part.unreadable is None and not part.is_content_unreadable  # nothing read yet
    with pytest.raises(Docx4JException) as first:
        part.read_contents()
    cause = _assert_refused(first.value, "/word/document.xml", "bp")
    assert str(first.value) == "Problem with part /word/document.xml: " + REASON.format("bp")
    assert cause.position == (2, 1)  # the DOCTYPE, on the line after the XML declaration
    assert part.unreadable is first.value and part.is_content_unreadable
    with pytest.raises(Docx4JException) as second:
        _ = part.contents
    assert second.value is first.value  # raised again, without a parse (CR-031 D8)
    assert not part.is_unmarshalled and part.skipped == []
    assert part.source_tree() is None
    with pytest.raises(Docx4JException, match="its DTD declares an entity"):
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
    assert isinstance(syntax, dtd.EntityDeclared) is (case == "entity")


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
    assert saved[DOC] == source and b"w:styleId=\"New\"" in saved["word/styles.xml"]


def test_misplaced_reports_the_main_part_as_not_well_formed():
    """CR-031 D9: one ``part.not_well_formed``, its message the reason and its line and column the DOCTYPE's."""
    pkg = load(ENTITY)
    findings = pkg.misplaced()
    assert [type(f) for f in findings] == [PartNotWellFormed]
    (finding,) = findings
    assert finding.code == "part.not_well_formed" and finding.part_name == "/word/document.xml"
    assert finding.message == REASON.format("bp")
    assert (finding.line, finding.column) == (2, 1)


# ---------------------------------------------------------------------------
# the parts the text model consults: read as one not well formed is, part.not_read
# ---------------------------------------------------------------------------

#: The element each consulted part's DTD declares its entity for, and a use of it in the part.
CONSULTED = {
    "styles": ('w:styleId="Heading1"', 'w:styleId="&h;"', "Heading1"),
    "numbering": ('w:abstractNumId="0"', 'w:abstractNumId="&h;"', "0"),
    "settings": ("<w:settings ", "<w:settings ", None),
}


@pytest.mark.parametrize("name", sorted(CONSULTED))
def test_an_entity_in_a_consulted_part_reads_as_that_part_not_well_formed(name: str):
    """``part.not_read`` at the part, and the text the family's file with that part cut reads, in every view."""
    old, new, value = CONSULTED[name]
    doctype = f'<!DOCTYPE w:{name} [<!ENTITY h "{value or "unused"}">]>'
    pkg = load(_with_dtd(f"word/{name}.xml", doctype, old, new))
    cut = load(FAMILY / f"broken-part-{name}.docx")
    for view in ("accepted", "original", "markup"):
        result = extract(pkg, view=view)
        assert [(w.kind, w.part_name) for w in result.warnings] == [(TextWarning.PART_NOT_READ, f"/word/{name}.xml")]
        assert plain_text(result) == plain_text(extract(cut, view=view)), view
    part = pkg.get_part(f"/word/{name}.xml")
    _assert_refused(part.unreadable, f"/word/{name}.xml", "h")


def test_the_content_api_refuses_a_styles_part_whose_dtd_declares_an_entity():
    """CR-031 D6: the resolver raises the styles part's own refusal, as for one not well formed."""
    pkg = load(_with_dtd("word/styles.xml", '<!DOCTYPE w:styles [<!ENTITY h "Heading1">]>'))
    with pytest.raises(Docx4JException) as raised:
        pkg.get_property_resolver()
    _assert_refused(raised.value, "/word/styles.xml", "h")
    assert raised.value is pkg.main_document_part.style_definitions_part.unreadable


def test_a_part_never_read_is_written_byte_for_byte():
    """The styles part, its DTD declaring an entity, never read: an edit of the main part leaves it as it came."""
    data = _with_dtd("word/styles.xml", '<!DOCTYPE w:styles [<!ENTITY h "Heading1">]>')
    source = _unzip(data)["word/styles.xml"]
    pkg = load(data)
    pkg.main_document_part.contents.body.content.append(wml(f"<w:p {W}><w:r><w:t>NEW</w:t></w:r></w:p>"))
    saved = _unzip(_saved(pkg))
    assert saved["word/styles.xml"] == source and b"NEW" in saved[DOC]
    assert pkg.main_document_part.style_definitions_part.unreadable is None  # never read


# ---------------------------------------------------------------------------
# what counts as declaring an entity, and what doesn't
# ---------------------------------------------------------------------------

LAUGHS = (
    '<!DOCTYPE w:document [<!ENTITY a "aaaaaaaaaa">'
    + "".join(f'<!ENTITY {chr(98 + i)} "' + f"&{chr(97 + i)};" * 10 + '">' for i in range(8))
    + "]>"
)


@pytest.mark.parametrize(
    ("doctype", "use", "names"),
    [
        ('<!DOCTYPE w:document [<!ENTITY x "EXPANDED">]>', None, ("x",)),
        ('<!DOCTYPE w:document [<!ENTITY x SYSTEM "file:///etc/hostname">]>', "&x;", ("x",)),
        ('<!DOCTYPE w:document [<!ENTITY x PUBLIC "-//x//EN" "http://example.com/x">]>', None, ("x",)),
        ('<!DOCTYPE w:document [<!ENTITY % p "unused">]>', None, ("p",)),
        ('<!DOCTYPE w:document SYSTEM "x.dtd" [<!ENTITY x "EXPANDED">]>', "&x;", ("x",)),
        (LAUGHS, "&i;", tuple("abcdefghi")),
    ],
    ids=["declared-not-used", "external-system", "external-public", "parameter", "beside-an-external-subset", "laughs"],
)
def test_any_entity_declared_is_refused(doctype: str, use: str | None, names: tuple[str, ...]):
    """Used or not, internal or external, general or parameter: refused with the new reason. An external entity is
    never fetched, and the billion laughs are refused before any expansion: its cause is the refusal, not libxml2's
    amplification limit, and the read costs no memory to speak of."""
    data = _with_dtd(DOC, doctype, *(("BP_BEGIN", use) if use else ()))
    before = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
    pkg = load(data)
    with pytest.raises(Docx4JException) as raised:
        _ = pkg.main_document_part.contents
    cause = _assert_refused(raised.value, "/word/document.xml", *names)
    assert resource.getrusage(resource.RUSAGE_SELF).ru_maxrss - before < 50 * 1024  # KB: under 50 MB
    if len(names) > 1:
        assert cause.msg == "its DTD declares 9 entities (a, b, c, d, e and 4 more), which Word won't open"


@pytest.mark.parametrize(
    "doctype",
    ["<!DOCTYPE w:document>", '<!DOCTYPE w:document SYSTEM "http://example.com/x.dtd">', "<!DOCTYPE w:document [<!ELEMENT w:document ANY>]>"],
    ids=["bare", "external-subset", "element-declaration"],
)
def test_a_doctype_that_declares_no_entity_is_read_as_before(doctype: str):
    """Pinned, not measured: whether Word opens a main part with a DOCTYPE and no entity declared is unknown, and a
    Word round may widen the refusal. Today it is read (docx4j ignores such a DTD), nothing skipped, and a save
    writes the part without it. An external subset is never loaded."""
    pkg = load(_with_dtd(DOC, doctype))
    part = pkg.main_document_part
    assert "BP_BEGIN" in plain_text(extract(pkg))
    assert part.contents is not None and part.unreadable is None and part.skipped == []
    assert b"<!DOCTYPE" not in _unzip(_saved(pkg))[DOC]


@pytest.mark.parametrize("doctype", ["", "<!DOCTYPE w:document>"], ids=["no-doctype", "bare"])
def test_predefined_entities_and_character_references_are_untouched(doctype: str):
    """``&amp;``, ``&lt;`` and character references are declared by nobody: read as ever, and a save of the tree
    writes the text escaped."""
    pkg = load(_with_dtd(DOC, doctype, "BP_BEGIN", "BP&amp;&lt;&#65;&#x42;_BEGIN"))
    assert plain_text(extract(pkg)).startswith("BP&<AB_BEGIN")
    assert pkg.body.paragraphs[0].text == "BP&<AB_BEGIN"
    _ = pkg.main_document_part.contents  # marshalled on save
    assert b">BP&amp;&lt;AB_BEGIN<" in _unzip(_saved(pkg))[DOC]


# ---------------------------------------------------------------------------
# the other routes in: a relationships part, the content types, a generic part, a flat OPC package
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("repair", ["refuse", "word"])
@pytest.mark.parametrize(
    ("entry", "target"),
    [("word/_rels/document.xml.rels", "styles.xml"), ("_rels/.rels", "word/document.xml")],
    ids=["document-rels", "package-rels"],
)
def test_a_relationships_part_declaring_an_entity_refuses_the_load(entry: str, target: str, repair: str):
    """Before, the entity was expanded in a ``Target`` and the part saved expanded. Now the load is refused, as for a
    relationships part not well formed at ``refuse`` (CR-031 D5); under ``repair="word"`` too, since the refusal comes
    before the reading of one as far as its error (CR-033 Phase D), so nothing is expanded either way."""
    data = _with_dtd(entry, f'<!DOCTYPE Relationships [<!ENTITY t "{target}">]>', f'Target="{target}"', 'Target="&t;"')
    with pytest.raises(Docx4JException) as raised:
        load(data, options=LoadOptions(repair=repair))
    assert isinstance(syntax_error_of(raised.value), dtd.EntityDeclared)
    assert f"/{entry}" in str(raised.value) and REASON.format("t") in str(raised.value)


def test_content_types_declaring_an_entity_are_refused():
    """An entity in ``[Content_Types].xml`` was expanded in its attributes; now the load is refused, as for one not
    well formed."""
    data = _with_dtd(
        "[Content_Types].xml",
        '<!DOCTYPE Types [<!ENTITY x "/word/document.xml">]>',
        'PartName="/word/document.xml"',
        'PartName="&x;"',
    )
    with pytest.raises(InvalidFormatException, match=r"^Bad \[Content_Types\]\.xml: its DTD declares an entity \(x\)"):
        load(data)


def _custom_xml(item: str | None = None, props: str | None = None) -> tuple[bytes, dict[str, bytes]]:
    entries = _unzip((SAMPLES / "invoice2013.docx").read_bytes())
    for entry, doctype in (("customXml/item1.xml", item), ("customXml/itemProps1.xml", props)):
        if doctype is not None:
            head, rest = entries[entry].decode("utf-8").split("?>", 1)
            entries[entry] = f"{head}?>{doctype}{rest}".encode()
    return _zip(entries), entries


def test_a_custom_xml_part_declaring_an_entity_is_refused_when_read():
    """A generic part's ``tree`` kept a use as an entity node and expanded one in an attribute; a save of the tree then
    wrote the use without its declaration. Now ``tree`` refuses it as one not well formed (CR-031 D3)."""
    data, entries = _custom_xml(item="<!DOCTYPE x [<!ENTITY x 'X'>]>")
    pkg = load(data)
    (part,) = [p for p in pkg.parts.parts() if isinstance(p, CustomXmlDataStoragePart)]
    with pytest.raises(Docx4JException) as raised:
        _ = part.tree
    _assert_refused(raised.value, "/customXml/item1.xml", "x")
    assert _unzip(_saved(pkg))["customXml/item1.xml"] == entries["customXml/item1.xml"]


def test_a_custom_xml_properties_part_declaring_an_entity_gives_no_id():
    """Its ``ds:itemID`` would read expanded: none, as for one whose root can't be read."""
    data, _entries = _custom_xml(props="<!DOCTYPE x [<!ENTITY x 'X'>]>")
    (props,) = [p for p in load(data).parts.parts() if isinstance(p, CustomXmlDataStoragePropertiesPart)]
    assert props.item_id is None


def test_a_flat_opc_package_declaring_an_entity_is_refused():
    """``insert_ooxml``'s route: the package's DTD would expand in its attributes and leave a use undeclared in a part."""
    xml = (
        '<?xml version="1.0"?><!DOCTYPE pkg:package [<!ENTITY x "X">]>'
        '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"/>'
    )
    with pytest.raises(Docx4JException, match=r"^Not well-formed XML: its DTD declares an entity \(x\)"):
        FlatOpcStore.parse(xml)


def test_the_sniff_finds_what_the_parse_finds():
    """:func:`declared_entities`, to the root's start tag, and :func:`entities_of` a whole parse agree, in order."""
    data = b'<?xml version="1.0"?><!DOCTYPE r [<!ENTITY % p "x"><!ENTITY g "y"><!ENTITY h SYSTEM "u">]><r/>'
    parsed = etree.fromstring(data, etree.XMLParser(resolve_entities=False))
    assert dtd.declared_entities(data) == dtd.entities_of(parsed) == ("p", "g", "h")
    assert dtd.declared_entities(b"<r/>") == dtd.declared_entities(b"<!DOCTYPE r><r/>") == ()
    assert dtd.declared_entities(b"") == dtd.declared_entities(b"<r") == ()
