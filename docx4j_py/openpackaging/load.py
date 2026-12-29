"""Loading a package from a container. docx4j ``io3.Load3``.

CR-002 section 5.5. The order is docx4j's exactly:

1. ``[Content_Types].xml``;
2. ``/_rels/.rels``, unmarshalled;
3. the ``officeDocument`` relationship, whose target's content type picks the
   package class;
4. every part reachable through relationships, depth first, each created once
   through the :class:`PartRegistry` and linked into the package;
5. the custom XML data parts indexed by the ``ds:itemID`` of their properties
   part.

**Parts not reachable through a relationship are not loaded.** That is docx4j's
rule and Word's: a zip entry no relationship names is not part of the document.
It is still in the source store, so a round trip that touches nothing does not
carry it --- which is also what Word does when it rewrites a file.

**Nothing is unmarshalled here.** Loading a package costs the central directory
and the relationship parts; every other part's content waits for ``.contents``.
A part whose XML is not well formed is refused when its content is first read,
not here (CR-031), except a **relationships part**: without it the load cannot
know which parts exist, so one that is not well formed refuses the load, naming
it and the option below (CR-031 D5, Q3). Under ``LoadOptions(repair="word")``
it is read as Word's repair reads it, as far as its error: each whole
``Relationship`` before it, a
:class:`~docx4j_py.openpackaging.parts.relationships_part.RelationshipsCut`
saying how many (CR-033 Phase D). The parts only a lost relationship named are
never reached, so they are absent, and a save writes neither them nor their
``Override``; ``_rels/.rels`` cut before its main relationship is refused still,
with its own parse error.

**Two entries of one name are refused** (CR-032, WD REQ-206): before
``[Content_Types].xml`` is read, the store is asked for its duplicates, and a
package holding any is refused, :class:`DuplicateEntryException` naming each.
``LoadOptions(repair="word")`` reads the first entry of each name instead,
which is Word's reading after its repair, and records a :class:`DuplicateEntry`
per name on ``package.warnings``. A store that does not answer ``duplicates()``
(one written elsewhere) is not checked.

**``LoadOptions(repair=...)``** (WD REQ-207, 0.102) says how a load treats a package Word reads only through a
repair, or won't open: ``"refuse"`` (the default), ``"word"`` (Word's repair where the WD states one: the first of
two entries of one name, the last of two ``officeDocument`` relationships, a relationships part in a wrong
namespace read by local name, :class:`~docx4j_py.openpackaging.parts.relationships_part.RelationshipsNamespace`,
and one not well formed read as far as its error, WD 0.76 (3),
:class:`~docx4j_py.openpackaging.parts.relationships_part.RelationshipsCut`),
``"all"`` (``"word"``, and this package's own repairs: so far one, an ``External`` ``officeDocument`` relationship
beside an internal one, which Word refuses, read as the internal target and dropped, :class:`ExternalMainPart`).
Nothing here fetches a URL. Since CR-033 Phase C there is no ``duplicate_entries`` option: ``repair="word"`` is it.
"""

from __future__ import annotations

import logging
from collections.abc import Callable
from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Any, ClassVar

from docx4j_py.openpackaging.content_types import ContentTypeManager
from docx4j_py.openpackaging.exceptions import (
    Docx4JException,
    DuplicateEntryException,
    ExternalMainPartException,
    InvalidFormatException,
    MultipleMainPartsException,
)
from docx4j_py.openpackaging.part_name import CONTENT_TYPES_NAME, PartName
from docx4j_py.openpackaging.parts.default_xml_part import CustomXmlDataStoragePart
from docx4j_py.openpackaging.parts.docprops import (
    DS_NS,
    CustomXmlDataStoragePropertiesPart,
)
from docx4j_py.openpackaging.parts.namespaces import (
    MAIN_PART_RELATIONSHIP_TYPES,
    Namespaces,
)
from docx4j_py.openpackaging.parts.part import Part
from docx4j_py.openpackaging.parts.registry import PartRegistry, default_part_registry
from docx4j_py.openpackaging.parts.relationships_part import (
    RelationshipsCut,
    RelationshipsNamespace,
    RelationshipsPart,
    is_external,
)
from docx4j_py.openpackaging.stores import PartStore

if TYPE_CHECKING:  # pragma: no cover
    from docx4j_py.openpackaging.packages.opc_package import OpcPackage

__all__ = [
    "REPAIR",
    "DuplicateEntry",
    "ExternalMainPart",
    "LoadOptions",
    "MultipleMainParts",
    "load_package",
]

logger = logging.getLogger("docx4j_py.openpackaging")

_SCHEME = __import__("re").compile(r"^[a-zA-Z][a-zA-Z0-9+.-]*:")


def _looks_absolute(target: str | None) -> bool:
    """Whether a relationship target is an absolute URI rather than a part name."""
    return bool(target) and _SCHEME.match(target) is not None


#: ``LoadOptions.repair``'s values, the WD's (section 10's row, REQ-207).
REPAIR = ("refuse", "word", "all")


@dataclass(frozen=True, slots=True)
class DuplicateEntry:
    """A name the container holds more than one entry of, the first read: ``package.duplicate_entry``, one per name.

    CR-032 D6, WD REQ-206. Recorded under ``LoadOptions(repair="word")`` (or
    ``"all"``) only, since the default refuses the package. The code and the
    fields are docx4j-core-ts's (its CR-024's ``DuplicateEntryWarning``:
    ``entry``, ``count``). Not skipped content: the first entry is read, the
    rest are not, and a save writes only the one read.

    Attributes:
        entry: the name as its first entry spells it, as the container stores
            it (``word/document.xml``, ``[Content_Types].xml``): the WD's
            selector.
        count: the number of entries of that name: the WD's ``detail``.
    """

    code: ClassVar[str] = DuplicateEntryException.code

    entry: str
    count: int

    @property
    def message(self) -> str:
        """``Duplicate entry word/document.xml in this package: 2 entries (REQ-206); the first read``."""
        return f"Duplicate entry {self.entry} in this package: {self.count} entries (REQ-206); the first read"

    def to_dict(self) -> dict[str, Any]:
        """The JSON-ready view, for the MCP server: ``code``, the two fields and ``message``."""
        return {"code": self.code, "entry": self.entry, "count": self.count, "message": self.message}

    def __str__(self) -> str:
        """:attr:`message`."""
        return self.message


@dataclass(frozen=True, slots=True)
class MultipleMainParts:
    """A package with more than one ``officeDocument`` relationship, the last's target read: ``package.multiple_main_parts``.

    WD REQ-206. Recorded under ``LoadOptions(repair="word")`` (or ``"all"``) only, since the default refuses the package.
    Once a package. Not skipped content: a save writes the one main part read, as Word's repaired save does.

    Attributes:
        part_name: the part read, ``/word/document.xml``: the WD's selector.
        count: the number of relationships: the WD's ``detail``.
    """

    code: ClassVar[str] = MultipleMainPartsException.code

    part_name: str
    count: int

    @property
    def message(self) -> str:
        """``2 officeDocument relationships in this package (REQ-206); the last's target read, /word/document.xml``."""
        return f"{self.count} officeDocument relationships in this package (REQ-206); the last's target read, {self.part_name}"

    def to_dict(self) -> dict[str, Any]:
        """The JSON-ready view, for the MCP server: ``code``, the two fields and ``message``."""
        return {"code": self.code, "part_name": self.part_name, "count": self.count, "message": self.message}

    def __str__(self) -> str:
        """:attr:`message`."""
        return self.message


@dataclass(frozen=True, slots=True)
class ExternalMainPart:
    """An ``External`` ``officeDocument`` relationship beside an internal one, dropped: ``package.external_main_part``.

    WD REQ-206's NOTE (0.102). Recorded under ``LoadOptions(repair="all")`` only, since every other setting refuses the
    package, as Word does. Once a package. The repair is this package's own, not Word's: Word offers a repair and then
    fails. The internal target is read, the ``External`` relationship goes, so a save holds none, and the URL is
    never fetched.

    Attributes:
        part_name: the part read, ``/word/document.xml``: the WD's selector.
        urls: each ``External`` relationship's target as written, in the relationships' order. Each is dropped; the
            WD's ``detail`` is the first, as docx4j's is (``880d7a3bb``).
    """

    code: ClassVar[str] = ExternalMainPartException.code

    part_name: str
    urls: tuple[str, ...]

    @property
    def detail(self) -> str:
        """The WD's ``detail``: the (first) URL as written."""
        return self.urls[0]

    @property
    def message(self) -> str:
        """``An External officeDocument relationship, to http://example.org/x.docx, dropped (REQ-206); ...``."""
        return (
            f"An External officeDocument relationship, to {', '.join(self.urls)}, dropped (REQ-206); {self.part_name} "
            "read, a repair of this package's own, since Word refuses such a package"
        )

    def to_dict(self) -> dict[str, Any]:
        """The JSON-ready view, for the MCP server: ``code``, the two fields and ``message``."""
        return {"code": self.code, "part_name": self.part_name, "urls": list(self.urls), "message": self.message}

    def __str__(self) -> str:
        """:attr:`message`."""
        return self.message


@dataclass(slots=True)
class LoadOptions:
    """How to load a package. CR-002 section 5.5.

    Attributes:
        strict: raise on the first piece of content the parser skips, instead of
            reporting it on the part. Off by default (decided question 5):
            lenient with the report is what real documents need, and strict is
            for tests and for callers who prefer to fail. It adds nothing for a
            part whose XML is not well formed, which is refused when read at
            every setting (CR-031 D10), and it does not make the load eager:
            ``package.misplaced()`` reads every part and reports such a one as
            ``part.not_well_formed``.
        mce_preprocess: resolve ``mc:AlternateContent`` before unmarshalling, as
            docx4j does. Off by default (decided question 1): the model holds
            both branches, so resolving is a *view* (``mce="resolve"`` on the
            traversal functions) and not a rewrite.
        registry: the part classes to use; docx4j's table by default.
        mc_load_mode: what a parse does with ``mc:AlternateContent`` at block,
            row and cell level (CR-012 Phase A, docx4j ``McLoadMode``):
            ``"preserve"`` (the default, CR-012 Q7) keeps each whole, every
            branch, as at run and paragraph level; ``"word"`` replaces each,
            before the part is parsed, by the branch Word reads, and records
            what it took out (``part.resolved_alternate_content``). Read when
            each part is first parsed; ``pkg.mc_load_mode`` overrides it for
            one package. See :mod:`docx4j_py.openpackaging.mc_load_mode`.
        normalise_on_save: what ``package.save()`` does when its own
            ``normalise`` is not given (CR-018 Q17): True (the default) writes
            each value a parse kept as its text in the normal form Word reads
            exactly as it read the source (section 4.7,
            :mod:`docx4j_py.openpackaging.normalise`); False keeps the source's
            spelling, for a tool that must change nothing it was not asked to.
        repair: how the load treats a package Word reads only through a
            repair, or won't open (WD REQ-207, 0.102). It acts at the load, for
            every operation on the package, and never at a save (CR-033 Q10).
            ``"refuse"`` (the default): every refusal stands. ``"word"``: Word's
            repair where the WD states one. A container holding two entries of
            one name, compared without case, reads the first of each in the
            container's order (the zip's central directory), records a
            :class:`DuplicateEntry` per name and saves only the copy read
            (REQ-206; under ``"refuse"``,
            :class:`~docx4j_py.openpackaging.exceptions.DuplicateEntryException`).
            More than one ``officeDocument`` relationship reads the **last**
            relationship's target, as a fresh Word does, records one
            :class:`MultipleMainParts` and drops the others, so a save holds one
            main part (under ``"refuse"``,
            :class:`~docx4j_py.openpackaging.exceptions.MultipleMainPartsException`).
            A relationships part in a wrong namespace, its root's or a
            ``Relationship``'s, reads every ``Relationship`` by its local name,
            records a ``RelationshipsNamespace`` and saves them in the
            relationships namespace (under ``"refuse"``, refused as CR-031
            section 13 has it). A relationships part not well formed reads
            each whole ``Relationship`` before its error (WD 0.76 (3)), by
            local name, records a ``RelationshipsCut``, leaves absent the parts
            only a lost relationship named and saves the relationships read
            and none of those parts (under ``"refuse"``, refused as CR-031 D5
            has it); ``_rels/.rels`` cut before its ``officeDocument``
            relationship is refused at every value, with its parse error.
            A content control bound to one value round a table row, several
            cells, a table and a paragraph, a cell that holds a table, several
            paragraphs or other content controls is cut to one cell or
            paragraph holding the value (CR-049 sections 13 to 15; under
            ``"refuse"`` they are read as stored): at the load, reading only a
            part that may hold one, and again before each ``apply_bindings()``
            and each save, each recorded as a
            :class:`~docx4j_py.model.customxml.repairs.BoundControlRepaired`.
            ``strict`` refuses none of these: the option is
            the caller's choice (CR-032 Q4). ``"all"``: as ``"word"``, and this
            package's own repairs of a shape Word won't open, each recorded on
            ``package.warnings`` and read by the text model as ``repaired:
            own``. There are two so far. In place of Word's repair of such a
            bound control, which deletes the rest of what it holds, the binding
            is dropped and everything kept, but for several paragraphs, which
            become one under both. And an ``External`` ``officeDocument``
            relationship beside an internal one, which every other setting
            refuses (:class:`~docx4j_py.openpackaging.exceptions.ExternalMainPartException`),
            read as the internal target with the ``External`` relationship
            dropped (:class:`ExternalMainPart`); the URL is never fetched.
    """

    strict: bool = False
    mce_preprocess: bool = False
    registry: PartRegistry | None = field(default=None)
    mc_load_mode: str = "preserve"
    normalise_on_save: bool = True
    repair: str = "refuse"

    def __post_init__(self) -> None:
        """Refuse a mode that is neither ``"preserve"`` nor ``"word"``, and a ``repair`` the WD lacks."""
        from docx4j_py.openpackaging.mc_load_mode import check_mode

        check_mode(self.mc_load_mode)
        if self.repair not in REPAIR:
            raise ValueError(f"repair must be one of {REPAIR!r}, not {self.repair!r} (WD REQ-207)")

    @property
    def follows_word_repairs(self) -> bool:
        """Whether Word's repairs the WD states are followed: ``repair`` ``"word"`` or ``"all"`` (WD REQ-207)."""
        return self.repair != "refuse"

    @property
    def part_registry(self) -> PartRegistry:
        """:attr:`registry`, or docx4j's table."""
        return self.registry if self.registry is not None else default_part_registry


def load_package(
    store: PartStore,
    create_package: Callable[[str | None], OpcPackage],
    options: LoadOptions | None = None,
) -> OpcPackage:
    """Load a package from a container. docx4j ``Load3.get()``.

    Args:
        store: where the bytes come from.
        create_package: given the main part's content type, returns the empty
            package object to fill in. This is how the kind of package is
            sniffed without this module knowing the package classes.
        options: see :class:`LoadOptions`.

    Returns:
        The package, with every reachable part created but none unmarshalled.

    Raises:
        DuplicateEntryException: the container holds two entries of one name,
            under ``repair="refuse"``, the default (CR-032 D4); an
            :class:`InvalidFormatException`.
        MultipleMainPartsException: the package relationships hold more than one
            ``officeDocument`` relationship, under ``repair="refuse"``,
            the default (WD REQ-206); an :class:`InvalidFormatException`.
        ExternalMainPartException: they hold an ``External`` one beside an
            internal one, under every ``repair`` but ``"all"`` (WD REQ-206's
            NOTE); an :class:`InvalidFormatException`.
        InvalidFormatException: ``[Content_Types].xml`` is missing or not well
            formed ("Bad [Content_Types].xml: ..."), ``_rels/.rels`` is
            missing, or no relationship names the main part.
        Docx4JException: a relationships part, the package's or a part's, is
            not well formed: "Problem with part /word/_rels/document.xml.rels:
            <lxml's message>. LoadOptions(repair="word") reads the
            relationships before the error, as Word's repair does" (CR-031 D5),
            under ``repair="refuse"``; at every value, ``_rels/.rels`` is cut
            before its ``officeDocument`` relationship: "Problem with part
            /_rels/.rels: <lxml's message>" (CR-033 Phase D); or a
            relationships part's root has another local name; or a
            relationship names a part the container does not hold.
    """
    options = options or LoadOptions()

    # CR-032 D4: before anything is read; a store with no duplicates() is not checked (D2)
    duplicates = getattr(store, "duplicates", None)
    found = duplicates() if callable(duplicates) else {}
    if found and not options.follows_word_repairs:
        raise DuplicateEntryException(found)
    records: list[Any] = [DuplicateEntry(name, count) for name, count in found.items()]
    for record in records:
        logger.warning("%s", record.message)

    if not store.has(CONTENT_TYPES_NAME):
        raise InvalidFormatException(f"{CONTENT_TYPES_NAME} is missing from this package")
    ctm = ContentTypeManager.parse(store.load(CONTENT_TYPES_NAME))

    package_rels = RelationshipsPart.create_package_rels()
    if not store.has("_rels/.rels"):
        raise InvalidFormatException("_rels/.rels appears to be missing from this package")
    package_rels_bytes = store.load("_rels/.rels")
    package_rels.set_bytes(package_rels_bytes)
    package_rels.local_names = options.follows_word_repairs
    _note_repairs(package_rels, records)

    # an external target is no part, so it's no main part; beside an internal one Word refuses the package (x-ext-*)
    main_rels = [r for r in package_rels.list if r.type_value in MAIN_PART_RELATIONSHIP_TYPES and not is_external(r)]
    if not main_rels:
        cut = next((w for w in package_rels.warnings if isinstance(w, RelationshipsCut)), None)
        if cut is not None:
            _refuse_cut(cut, package_rels_bytes)
        raise InvalidFormatException("No relationship of type officeDocument")
    *other_rels, main_rel = main_rels
    main_part_name = PartName.resolve(PartName.ROOT, main_rel.target or "")
    externals = [r for r in package_rels.list if r.type_value in MAIN_PART_RELATIONSHIP_TYPES and is_external(r)]
    if externals:
        urls = [r.target or "" for r in externals]
        if options.repair != "all":
            raise ExternalMainPartException(urls, (str(PartName.resolve(PartName.ROOT, r.target or "")) for r in main_rels))
        records.append(ExternalMainPart(str(main_part_name), tuple(urls)))
        logger.warning("%s", records[-1].message)
        for rel in externals:
            package_rels.list.remove(rel)
    if other_rels:
        if not options.follows_word_repairs:
            raise MultipleMainPartsException(str(PartName.resolve(PartName.ROOT, r.target or "")) for r in main_rels)
        records.append(MultipleMainParts(str(main_part_name), len(main_rels)))
        logger.warning("%s", records[-1].message)
        for rel in other_rels:
            package_rels.list.remove(rel)
            other_part_name = PartName.resolve(PartName.ROOT, rel.target or "")
            if other_part_name != main_part_name:
                ctm.remove_override_content_type(other_part_name)

    package = create_package(ctm.get_content_type(main_part_name))
    package.content_type_manager = ctm
    package.source_part_store = store
    package.load_options = options
    package._load_warnings = records
    package.relationships_part = package_rels
    package_rels.source_p = package
    package_rels.package = package

    is_strict = any(r.type_value == Namespaces.DOCUMENT_STRICT for r in package_rels.list)
    if is_strict:
        package.was_strict = True
        package_rels.import_strict()

    loader = _Loader(package, store, options)
    loader.add_parts_from_relationships(package, package_rels)
    loader.register_custom_xml_data_storage_parts()
    if any(isinstance(record, RelationshipsCut) for record in records):
        _drop_unreached_overrides(package)
    if options.repair != "refuse":
        from docx4j_py.model.customxml.repairs import repair_bound_controls

        repair_bound_controls(package)  # CR-049 section 13; reads only a part that may hold one
    return package


def _note_repairs(rels: RelationshipsPart, records: list[Any]) -> None:
    """`rels` read, and its repair recorded where it was read as Word's repair reads it; the part's parse logs it.

    A :class:`RelationshipsNamespace` where it was read by local name (CR-033 Phase C), a :class:`RelationshipsCut`
    where it was read as far as its error (Phase D).
    """
    rels.list  # noqa: B018 - read now, so that a refusal names it before anything it names is loaded
    records.extend(warning for warning in rels.warnings if isinstance(warning, (RelationshipsNamespace, RelationshipsCut)))


def _refuse_cut(cut: RelationshipsCut, data: bytes) -> None:
    """The package relationships cut before the main part's: refused with the part's own parse error, as docx4j does.

    Not "No relationship of type officeDocument", which is what the lost relationship broke, not why (docx4j CR-075
    D6). The message is the one ``repair="refuse"`` gives, less its pointer to the option, which reads no main part
    here either; lxml's ``XMLSyntaxError`` is its cause, or for a DOCTYPE the
    :class:`~docx4j_py.openpackaging.dtd.DoctypeDeclared` (CR-031 section 14).

    Raises:
        Docx4JException: always.
    """
    from lxml import etree

    from docx4j_py.openpackaging import breaks, dtd

    message = f"Problem with part {cut.part_name}: {cut.reason}"
    try:
        dtd.refuse(breaks.parse(data), data)
    except etree.XMLSyntaxError as error:
        raise Docx4JException(message) from error
    raise Docx4JException(message)


def _drop_unreached_overrides(package: OpcPackage) -> None:
    """Each ``Override`` naming a part the load didn't reach removed, so that a save declares no part it doesn't write.

    Run where a relationships part was read as far as its error (CR-033 Phase D): the parts only a lost relationship
    named are never reached, and ``[Content_Types].xml`` is written as it was read. An ``Override`` naming a
    relationships part is left as it is. A package read otherwise keeps every ``Override``, an orphan's too, as it
    always has (CR-032 section 11; Word opens it silently, CR-039 section 9.7).
    """
    ctm = package.content_type_manager
    for name in list(ctm.overrides):
        part_name = PartName.of(name)
        if not part_name.is_relationships_part and package.get_part(part_name) is None:
            ctm.remove_override_content_type(part_name)


class _Loader:
    """The recursion. docx4j's ``Load3`` methods, as one object."""

    __slots__ = ("handled", "options", "package", "registry", "store")

    def __init__(self, package: OpcPackage, store: PartStore, options: LoadOptions) -> None:
        self.package = package
        self.store = store
        self.options = options
        self.registry = options.part_registry
        self.handled: set[str] = set()

    def add_parts_from_relationships(self, source: Any, rels: RelationshipsPart) -> None:
        """Create a part for every internal relationship, in document order."""
        for rel in list(rels.list):
            try:
                self._one(source, rels, rel)
            except Docx4JException:
                raise
            except Exception as exc:  # noqa: BLE001 - name the rels part
                raise Docx4JException(
                    f"Failed to add parts from the relationships of {rels.part_name}: {exc}"
                ) from exc

    def _one(self, source: Any, rels: RelationshipsPart, rel: Any) -> None:
        if (
            rel.type_value == Namespaces.HYPERLINK
            or is_external(rel)
            or _looks_absolute(rel.target)
        ):
            # A hyperlink is a URI even when it is not marked External, and an
            # external target is not a part. docx4j skips the first two; the
            # third is ours, because a producer that writes an absolute URI and
            # forgets ``TargetMode="External"`` would otherwise make the whole
            # package unloadable, and docx4j throws on exactly that.
            return

        part_name = rels.resolve_target(rel)
        if part_name.key in self.handled:
            # A part can be the target of several relationships: a header used
            # by two sections, an image placed twice. Record the extra
            # relationship and do not walk it again.
            existing = self.package.get_part(part_name)
            if existing is not None:
                source.set_part_shortcut(existing, rel.type_value)
                existing.source_relationships.append(rel)
            return

        part = self._create(part_name, rel, rels)
        source.set_part_shortcut(part, rel.type_value)
        if not part.relationship_type:
            part.relationship_type = rel.type_value or ""
        rels.load_part(part, rel)
        self.handled.add(part_name.key)

        rels_name = PartName.rels_for(part_name).store_name
        if self.store.has(rels_name):
            own = RelationshipsPart(part)
            own.set_bytes(self.store.load(rels_name))
            own.local_names = self.options.follows_word_repairs
            own.package = self.package
            _note_repairs(own, self.package._load_warnings)
            part.relationships_part = own
            if self.package.was_strict:
                own.import_strict()
            self.add_parts_from_relationships(part, own)

    def _create(self, part_name: PartName, rel: Any, rels: RelationshipsPart) -> Part:
        from urllib.parse import unquote

        store_name = part_name.store_name
        if not self.store.has(store_name) and not self.store.has(unquote(store_name)):
            raise Docx4JException(
                f"For source {rels.source_name}, cannot find part {part_name} "
                f"from rel {rel.id}={rel.target}"
            )
        content_type = self.package.content_type_manager.get_content_type(part_name)
        return self.registry.create_part(part_name, content_type, rel)

    def register_custom_xml_data_storage_parts(self) -> None:
        """Index the custom XML data parts by their ``ds:itemID``.

        docx4j ``Load.registerCustomXmlDataStorageParts``. The id is read off the
        properties part's root element, so neither part is unmarshalled.
        """
        for part in self.package.parts.parts():
            if not isinstance(part, CustomXmlDataStoragePart):
                continue
            rels = part.relationships_part
            if rels is None:
                continue
            rel = rels.get_relationship_by_type(Namespaces.CUSTOM_XML_DATA_STORAGE_PROPERTIES)
            props = rels.get_part(rel) if rel is not None else None
            if props is None:
                continue
            item_id = _item_id(props)
            if not item_id:
                continue
            part.item_id = item_id.lower()
            self.package.custom_xml_data_storage_parts[part.item_id] = part


def _item_id(props: Part) -> str | None:
    if isinstance(props, CustomXmlDataStoragePropertiesPart):
        return props.item_id
    try:
        from lxml import etree

        from docx4j_py.openpackaging.dtd import refuse

        data = props.bytes_for_save
        # as CustomXmlDataStoragePropertiesPart.item_id: a DOCTYPE gives no id (CR-031 section 14)
        root = refuse(etree.fromstring(data, etree.XMLParser(resolve_entities=False, huge_tree=True)), data)
    except Exception:  # noqa: BLE001 - a broken properties part is not fatal
        logger.warning("%s: could not read ds:itemID", props.part_name)
        return None
    return root.get(f"{{{DS_NS}}}itemID") or root.get("itemID")
