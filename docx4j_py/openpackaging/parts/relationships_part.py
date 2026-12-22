"""``RelationshipsPart``: a ``.rels``, over the generated model.

CR-002 section 5.2, docx4j
``org.docx4j.openpackaging.parts.relationships.RelationshipsPart``. An
:class:`~docx4j_py.openpackaging.parts.xml_part.XmlPart` whose content is the
generated ``docx4j_py.relationships.Relationships`` (CR-002 section 9), so the
relationship graph is typed like everything else.

Every relationships part is always unmarshalled --- loading a package walks it
--- and therefore always re-serialised on save, which is docx4j's behaviour too.
"""

from __future__ import annotations

import enum
from dataclasses import dataclass
from typing import TYPE_CHECKING, Any, ClassVar

from lxml import etree

from docx4j_py.openpackaging.content_types import ContentTypes
from docx4j_py.openpackaging.exceptions import (
    Docx4JException,
    InvalidFormatException,
    InvalidOperationException,
)
from docx4j_py.openpackaging.part_name import PACKAGE_RELS_NAME, PartName
from docx4j_py.openpackaging.parts.namespaces import Namespaces
from docx4j_py.openpackaging.parts.part import Part, _set_relationships_part_factory
from docx4j_py.openpackaging.parts.xml_part import (
    XmlPart,
    _reason,
    _root_tag,
    syntax_error_of,
)
from docx4j_py.runtime import parse_events

if TYPE_CHECKING:  # pragma: no cover
    from docx4j_py.relationships import Relationship, Relationships

__all__ = ["AddPartBehaviour", "RelationshipsCut", "RelationshipsNamespace", "RelationshipsPart", "is_external"]

RELATIONSHIPS_ROOT = f"{{{Namespaces.RELATIONSHIPS}}}Relationships"
_RELATIONSHIP = f"{{{Namespaces.RELATIONSHIPS}}}Relationship"
#: How a refusal points the way to Word's reading.
_BY_LOCAL_NAME = 'LoadOptions(repair="word") reads its relationships by local name, as Word\'s repair does'
_BEFORE_THE_ERROR = 'LoadOptions(repair="word") reads the relationships before the error, as Word\'s repair does'


@dataclass(frozen=True, slots=True)
class RelationshipsNamespace:
    """A relationships part in a wrong namespace, read by local name: ``package.relationships_namespace``, one a part.

    WD REQ-207 and section 8's NOTE (the ``rels-namespace`` round, ``rn-02`` to ``rn-07`` and ``rn-09``): Word repairs
    such a part and reads every ``Relationship`` by its local name, element by element, the root's namespace and each
    child's ignored. Recorded under ``LoadOptions(repair="word")`` or ``"all"`` only, since the default refuses the
    load (CR-031 section 13; CR-033 Phase C). A save writes them in the relationships namespace, as Word's does.

    Attributes:
        part_name: the relationships part, ``/word/_rels/document.xml.rels``: the WD's selector.
        count: how many relationships were read: the WD's ``detail``.
    """

    code: ClassVar[str] = "package.relationships_namespace"

    part_name: str
    count: int

    @property
    def detail(self) -> int:
        """:attr:`count`, the WD's ``detail``."""
        return self.count

    @property
    def message(self) -> str:
        """``/word/_rels/document.xml.rels is in a wrong namespace: 2 relationships read by local name, as Word's repair reads them``."""
        noun = "relationship" if self.count == 1 else "relationships"
        return (
            f"{self.part_name} is in a wrong namespace: {self.count} {noun} read by local name, as Word's repair "
            "reads them (REQ-207)"
        )

    def to_dict(self) -> dict[str, Any]:
        """The JSON-ready view: ``code``, the two fields and ``message``."""
        return {"code": self.code, "part_name": self.part_name, "count": self.count, "message": self.message}

    def __str__(self) -> str:
        """:attr:`message`."""
        return self.message


@dataclass(frozen=True, slots=True)
class RelationshipsCut:
    """A relationships part not well formed, read as far as its error: ``part.not_read``, one a part.

    WD 0.76 (3), REQ-207: Word repairs such a part and keeps every ``Relationship`` before the break (docx4j's
    broken-part family, ``broken-part-document-rels`` and ``-package-rels``, read by Word 365 on 4 November 2026).
    Recorded under ``LoadOptions(repair="word")`` or ``"all"`` only, since the default refuses the load (CR-031 D5;
    CR-033 Phase D). The parts only a lost relationship named are never reached, so they are absent, and a save writes
    the relationships kept and none of those parts, as Word's repaired save holds them.

    Attributes:
        part_name: the relationships part, ``/word/_rels/document.xml.rels``: the WD's selector.
        kept: how many relationships were read before the error: the WD's ``detail``.
        reason: why the part is not well formed, lxml's message.
    """

    code: ClassVar[str] = "part.not_read"

    part_name: str
    kept: int
    reason: str

    @property
    def detail(self) -> int:
        """:attr:`kept`, the WD's ``detail``."""
        return self.kept

    @property
    def message(self) -> str:
        """``/word/_rels/document.xml.rels is not well formed (Premature end of data ...): 3 relationships read ...``."""
        noun = "relationship" if self.kept == 1 else "relationships"
        return (
            f"{self.part_name} is not well formed ({self.reason}): {self.kept} {noun} read before the error, as Word's "
            "repair reads them (REQ-207)"
        )

    def to_dict(self) -> dict[str, Any]:
        """The JSON-ready view: ``code``, the three fields and ``message``."""
        return {
            "code": self.code,
            "part_name": self.part_name,
            "kept": self.kept,
            "reason": self.reason,
            "message": self.message,
        }

    def __str__(self) -> str:
        """:attr:`message`."""
        return self.message


#: How much of a relationships part not well formed :func:`_before_the_break` feeds at a time: ``iterparse``'s own read,
#: since it reads to the error. Over ``samples/`` (30 parts, none over 2,123 bytes) 2 KB and 32 KB cost the same; over a
#: part of 1,000 relationships, 184 KB, 32 KB was 4% faster under lxml 6.2.1 and level under 6.1.3.
_BREAK_CHUNK = 32768


def _before_the_break(data: bytes) -> tuple[str | None, list[dict[str, str]]]:
    """The root's name, and the attributes of each whole ``Relationship`` child of it before `data` stops being well formed.

    docx4j's ``RelationshipsPart.readRelationshipsBeforeTheBreak`` (CR-075 D5). Each found by its local name, in any
    namespace, as a part in a wrong namespace is read; a cut inside one keeps none of it, so a part cut before any whole
    child, or before its root, keeps none. One with no ``Id``, ``Type`` or ``Target`` is left out, as docx4j leaves it
    ("one Word's reader couldn't use either"). The parse is no less safe than the package's own: no entities resolved,
    no network, no DTD loaded.

    The root is None where its start tag never ended: libxml2 reports such a tag at the end of the data as begun, under
    as much of its name as it holds, where docx4j's reader reports no element.

    Read :data:`_BREAK_CHUNK` bytes at a time by :func:`~docx4j_py.runtime.parse_events`, which gives every event before
    the error under any lxml. Since lxml 6.2 ``iterparse`` loses the events of the 32 KB it was reading when it meets the
    error, so a part with an error inside, a tag mismatch say, kept none of the relationships in those 32 KB; a part cut
    at its end kept them, its error coming at the end of the parse.
    """
    kept: list[dict[str, str]] = []
    root = None
    events = parse_events(
        data,
        ("start", "end"),
        chunk=_BREAK_CHUNK,
        resolve_entities=False,
        no_network=True,
        load_dtd=False,
        huge_tree=True,
    )
    alone = False  # the root's start is the last event so far
    try:
        for event, element in events:
            alone = root is None
            if event == "start":
                if root is None:
                    root = element
            elif element.getparent() is root and etree.QName(element).localname == "Relationship":
                attributes = dict(element.attrib)
                if all(attributes.get(name) is not None for name in ("Id", "Type", "Target")):
                    kept.append(attributes)
    except etree.XMLSyntaxError as error:
        if alone and error.code == etree.ErrorTypes.ERR_GT_REQUIRED:
            root = None  # its start tag never ended: "Couldn't find end of Start Tag"
    return (None if root is None else root.tag), kept


def _rebuilt(held: list[dict[str, str]]) -> bytes:
    """A ``Relationships`` part in the relationships namespace holding a ``Relationship`` with each set of attributes."""
    read = etree.Element(RELATIONSHIPS_ROOT, nsmap={None: Namespaces.RELATIONSHIPS})
    for attributes in held:
        etree.SubElement(read, _RELATIONSHIP, attrib=attributes)
    return etree.tostring(read, xml_declaration=True, encoding="UTF-8", standalone=True)


class AddPartBehaviour(enum.Enum):
    """What ``add_part`` does when the package already holds that part name.

    docx4j's enum, with its three values and docx4j's semantics:

    ``OVERWRITE_IF_NAME_EXISTS``
        the default: the new part replaces the old one under the same name, and
        an existing relationship with that target is reused rather than
        duplicated.
    ``REUSE_EXISTING``
        the part already in the package wins and is returned; nothing is
        written. What you want when adding the same image twice.
    ``RENAME_IF_NAME_EXISTS``
        the new part is given the first free name of the form
        ``image2.png``, ``image3.png``, ... and added under that.
    """

    OVERWRITE_IF_NAME_EXISTS = "overwrite"
    REUSE_EXISTING = "reuse"
    RENAME_IF_NAME_EXISTS = "rename"


def is_external(rel: Any) -> bool:
    """Whether a relationship's target is a URI rather than a part.

    ``TargetMode`` is a generated enum (``RelationshipTargetMode.EXTERNAL``),
    because the schema declares it as an inline enumeration; the string form is
    accepted too, so a hand-built relationship works either way.
    """
    mode = getattr(rel, "target_mode", None)
    if mode is None:
        return False
    return getattr(mode, "value", mode) == "External"


class RelationshipsPart(XmlPart["Relationships"]):
    """A ``.rels`` part. docx4j ``RelationshipsPart``."""

    __slots__ = ("_next_id", "local_names", "source_p")

    def __init__(
        self,
        source: Any = None,
        part_name: PartName | str | None = None,
    ) -> None:
        """Build the relationships of `source`, or of the package at ``/_rels/.rels``."""
        if part_name is None:
            part_name = (
                PartName.rels_for(source.part_name) if source is not None else PACKAGE_RELS_NAME
            )
        super().__init__(
            part_name,
            ContentTypes.RELATIONSHIPS_PART,
            "",
            RELATIONSHIPS_ROOT,
        )
        #: The part, or package, whose relationships these are. docx4j ``sourceP``.
        self.source_p = source
        self._next_id = 1
        #: Whether a root or a ``Relationship`` in a wrong namespace is read by its local name, as Word's repair reads
        #: it, rather than refused: the load sets it under ``LoadOptions(repair="word")`` or ``"all"`` (CR-033 D5).
        self.local_names = False
        if source is not None:
            self.package = getattr(source, "package", None) or (
                source if hasattr(source, "parts") else None
            )

    model_class_path = "docx4j_py.relationships.Relationships"
    default_namespace = Namespaces.RELATIONSHIPS

    def _read_root(self, data: bytes) -> tuple[bytes, Any, list[Any]]:
        """`data`, its root and children in the relationships namespace, read as Word's repair reads them or refused.

        A root ``Relationships`` in a wrong namespace, or in none, would parse as no relationships with nothing said, and
        a save would then lose every part it named. Under :attr:`local_names` (``LoadOptions(repair="word")``), every
        ``Relationship`` it holds, in whatever namespace, is read by its local name, as Word's repair reads it, and the
        part is written in the relationships namespace, a :class:`RelationshipsNamespace` saying so; anything else it
        holds names no part and is ignored, as docx4j ignores it. Otherwise it is refused as one not well formed is
        (CR-031 section 13), the message naming the option. A root of another local name is unmeasured, and refused
        either way. A part whose root is right pays the read of one start tag, under ``repair="refuse"``.

        A part not well formed is read the same way under :attr:`local_names` as far as its error (CR-033 Phase D):
        each whole ``Relationship`` child before it, a :class:`RelationshipsCut` saying how many; one whose root
        couldn't be read keeps none (docx4j's reading; Word's is unmeasured), and one whose root has another local name
        is refused. Otherwise the parse refuses it, naming the part (CR-031 D5).
        """
        root = _root_tag(data)
        if not self.local_names and root in (None, RELATIONSHIPS_ROOT):
            return data, None, []
        from docx4j_py.openpackaging import breaks

        try:
            element = breaks.parse(data)
        except etree.XMLSyntaxError as error:
            if not self.local_names:
                return data, None, []  # the parse refuses it, naming the part and the option (CR-031 D5)
            root, kept = _before_the_break(data)
            if root is not None and etree.QName(root).localname != "Relationships":
                raise Docx4JException(f"Problem with part {self.part_name}: its root is {root}, not {RELATIONSHIPS_ROOT}") from error
            return _rebuilt(kept), RelationshipsCut(str(self.part_name), len(kept), _reason(error)), []
        if etree.QName(element).localname != "Relationships":
            raise Docx4JException(f"Problem with part {self.part_name}: its root is {element.tag}, not {RELATIONSHIPS_ROOT}")
        held = [child for child in element if isinstance(child.tag, str) and etree.QName(child).localname == "Relationship"]
        if element.tag == RELATIONSHIPS_ROOT and all(child.tag == _RELATIONSHIP for child in held):
            return data, None, []
        if not self.local_names:
            raise Docx4JException(
                f"Problem with part {self.part_name}: its root is {element.tag}, not {RELATIONSHIPS_ROOT}. {_BY_LOCAL_NAME}"
            )
        written = _rebuilt([dict(child.attrib) for child in held])
        return written, RelationshipsNamespace(str(self.part_name), len(held)), []

    def _read_doctype(self, data: bytes, error: Any) -> tuple[bytes, Any, list[Any]]:
        """A part with a DOCTYPE, read as one not well formed whose error comes before its root (CR-031 section 14).

        Word's repair keeps none of its relationships (``dtd-18``): under :attr:`local_names` the part holds none, a
        :class:`RelationshipsCut` keeping 0 saying why, and the parts only those relationships named are never reached.
        The package's own then names no main part, and the load is refused, as Word refuses ``dtd-17``. Otherwise it
        is refused, the message naming the option, as for a part not well formed (CR-031 D5).

        Raises:
            Docx4JException: not under :attr:`local_names`.
        """
        if not self.local_names:
            raise Docx4JException(f"Problem with part {self.part_name}: {error.msg}. {_BEFORE_THE_ERROR}") from error
        return _rebuilt([]), RelationshipsCut(str(self.part_name), 0, error.msg), []

    def _parse(self, data: bytes, settings: Any) -> tuple[Any, Any, list[Any], list[Any]]:
        """The parse, refused where a ``Relationship`` stands in a wrong namespace, the same loss one child at a time.

        Word reads such a part only through a repair (``rn-06``, ``rn-07``). Any other element beside the relationships
        names no part, and is ignored, as docx4j ignores it. A part not well formed is refused as every part is (CR-031
        D5), the message naming the option that reads it as far as its error, as Word's repair does (CR-033 Phase D).
        """
        try:
            parsed = super()._parse(data, settings)
        except Docx4JException as error:
            if self.local_names or syntax_error_of(error) is None:
                raise
            raise Docx4JException(f"{error}. {_BEFORE_THE_ERROR}") from error
        for item in getattr(parsed[1].skipped, "items", ()) or ():
            if str(getattr(item, "qname", "")).rpartition("}")[2] == "Relationship":
                raise Docx4JException(
                    f"Problem with part {self.part_name}: it holds {item.qname}, in a wrong namespace. {_BY_LOCAL_NAME}"
                )
        return parsed

    @property
    def is_relationships_part(self) -> bool:
        """True. A ``.rels`` never has relationships of its own."""
        return True

    # -- construction ------------------------------------------------------

    @classmethod
    def create_package_rels(cls) -> RelationshipsPart:
        """An empty ``/_rels/.rels``."""
        from docx4j_py.relationships import Relationships

        part = cls(None, PACKAGE_RELS_NAME)
        part.set_contents(Relationships())
        return part

    @classmethod
    def create_for(cls, source: Any) -> RelationshipsPart:
        """An empty relationships part for a part. docx4j ``createRelationshipsPartForPart``."""
        from docx4j_py.relationships import Relationships

        part = cls(source)
        part.set_contents(Relationships())
        package = getattr(source, "package", None)
        if package is not None:
            part.package = package
            package.content_type_manager.add_default_content_type(
                "rels", ContentTypes.RELATIONSHIPS_PART
            )
        return part

    # -- the graph ---------------------------------------------------------

    @property
    def source_name(self) -> PartName:
        """The name of the part these relationships belong to; ``/`` for the package."""
        source = self.source_p
        if source is None:
            return PartName.ROOT
        name = getattr(source, "part_name", None)
        return name if isinstance(name, PartName) else PartName.ROOT

    @property
    def is_package_relationship_part(self) -> bool:
        """Whether this is ``/_rels/.rels``."""
        return self.source_name == PartName.ROOT

    @property
    def relationships(self) -> Relationships:
        """The typed root. docx4j ``getRelationships()``."""
        return self.contents

    @property
    def list(self) -> list[Relationship]:
        """The live list of relationships, in document order."""
        return self.relationships.relationship

    def __len__(self) -> int:
        """The number of relationships."""
        return len(self.list)

    def __iter__(self):
        """Iterate the relationships in document order."""
        return iter(self.list)

    def get_relationship_by_id(self, rel_id: str) -> Relationship | None:
        """The relationship with this ``Id``, or None."""
        for rel in self.list:
            if rel.id == rel_id:
                return rel
        return None

    def get_relationship_by_type(self, relationship_type: str) -> Relationship | None:
        """The first relationship of this ``Type``, or None."""
        for rel in self.list:
            if rel.type_value == relationship_type:
                return rel
        return None

    def get_relationships_by_type(self, relationship_type: str) -> list[Relationship]:
        """Every relationship of this ``Type``, in document order."""
        return [rel for rel in self.list if rel.type_value == relationship_type]

    def resolve_target(self, rel: Relationship) -> PartName:
        """The part name an internal relationship's target resolves to."""
        return PartName.resolve(self.source_name, rel.target or "")

    def get_part(self, rel: Relationship | str) -> Part | None:
        """The part a relationship targets; None for an external target."""
        resolved = self.get_relationship_by_id(rel) if isinstance(rel, str) else rel
        if resolved is None or is_external(resolved):
            return None
        package = self.package
        if package is None:
            return None
        return package.get_part(self.resolve_target(resolved))

    def get_rel(self, part_name: PartName | str) -> Relationship | None:
        """The first relationship here that targets a part."""
        wanted = PartName.of(part_name)
        for rel in self.list:
            if not is_external(rel) and self.resolve_target(rel) == wanted:
                return rel
        return None

    def is_a_target(self, part_name: PartName | str) -> bool:
        """Whether a part is the target of any relationship here."""
        return self.get_rel(part_name) is not None

    # -- ids ---------------------------------------------------------------

    def get_next_id(self) -> str:
        """The next free ``rIdN``. docx4j ``getNextId``."""
        used = {rel.id for rel in self.list}
        while True:
            candidate = f"rId{self._next_id}"
            self._next_id += 1
            if candidate not in used:
                return candidate

    def reset_id_allocator(self) -> None:
        """Recompute the id counter from the relationships. docx4j ``resetIdAllocator``."""
        highest = 0
        for rel in self.list:
            rel_id = rel.id or ""
            if rel_id.startswith("rId"):
                try:
                    highest = max(highest, int(rel_id[3:]))
                except ValueError:
                    continue
        self._next_id = highest + 1

    # -- mutation ----------------------------------------------------------

    def add_relationship(self, rel: Relationship) -> str:
        """Add a relationship, allocating an id when it has none. Returns the id.

        Raises:
            InvalidOperationException: the id is already used here, which
                docx4j refuses rather than silently renaming.
        """
        if not rel.id:
            rel.id = self.get_next_id()
        elif self.get_relationship_by_id(rel.id) is not None:
            raise InvalidOperationException(
                f"Refusing to add another rel with id {rel.id}. Target is {rel.target}"
            )
        self.list.append(rel)
        return rel.id

    def add_external_relationship(
        self, relationship_type: str, target: str, rel_id: str | None = None
    ) -> Relationship:
        """Add an external relationship: a hyperlink, a linked image."""
        from docx4j_py.relationships import Relationship, RelationshipTargetMode

        rel = Relationship(
            id=rel_id or "",
            type_value=relationship_type,
            target=target,
            target_mode=RelationshipTargetMode.EXTERNAL,
        )
        self.add_relationship(rel)
        return rel

    def add_part(
        self,
        part: Part,
        mode: AddPartBehaviour | str | None = None,
        rel_id: str | None = None,
    ) -> Relationship:
        """Add a part as a target of these relationships. docx4j ``addPart``.

        Registers the part in the package and its content type in the manager,
        writes a relationship whose target is relative to the source part, and
        returns that relationship. `mode` is :class:`AddPartBehaviour` and
        defaults to ``OVERWRITE_IF_NAME_EXISTS``, as docx4j's does.
        """
        from docx4j_py.relationships import Relationship

        behaviour = _behaviour(mode)
        package = self.package
        if package is None:
            raise InvalidFormatException("This relationships part has no package")

        existing = package.get_part(part.part_name)
        if existing is not None:
            if behaviour is AddPartBehaviour.REUSE_EXISTING:
                part = existing
            elif behaviour is AddPartBehaviour.RENAME_IF_NAME_EXISTS:
                part.part_name = self._new_part_name(part.part_name)

        target = PartName.relativize(self.source_name, part.part_name)
        exists_already = next((r for r in self.list if r.target == target), None)

        if exists_already is not None:
            if behaviour is AddPartBehaviour.REUSE_EXISTING:
                return exists_already
            if behaviour is AddPartBehaviour.RENAME_IF_NAME_EXISTS:
                raise InvalidFormatException(
                    "Found existing rel, and yet the constructed part name should be "
                    "globally unique"
                )
            if existing is not None:  # OVERWRITE, and the name was taken
                exists_already.type_value = part.relationship_type
                self.load_part(part, exists_already)
                return exists_already

        rel = Relationship(
            id=rel_id or "",
            type_value=part.relationship_type,
            target=target,
        )
        self.add_relationship(rel)
        package.content_type_manager.add_content_type(part.part_name, part.content_type)
        self.load_part(part, rel)
        return rel

    def load_part(self, part: Part, source_relationship: Relationship) -> None:
        """Link a part into the package as the target of a relationship here."""
        package = self.package
        if package is None:
            raise InvalidFormatException("This relationships part has no package")
        part.owning_relationship_part = self
        if source_relationship not in part.source_relationships:
            part.source_relationships.append(source_relationship)
        part.package = package
        package.parts.add(part)

    def remove_relationship(self, rel: Relationship | PartName | str) -> None:
        """Remove a relationship, by object or by the part it targets."""
        if isinstance(rel, (PartName, str)):
            resolved = self.get_rel(rel)
        else:
            resolved = rel
        if resolved is None:
            return
        try:
            self.list.remove(resolved)
        except ValueError:
            return
        if not is_external(resolved) and self.package is not None:
            target = self.package.get_part(self.resolve_target(resolved))
            if target is not None and resolved in target.source_relationships:
                target.source_relationships.remove(resolved)

    def remove_relationships_by_type(self, relationship_type: str) -> None:
        """Remove every relationship of a type."""
        for rel in self.get_relationships_by_type(relationship_type):
            self.remove_relationship(rel)

    def remove_part(self, part_name: PartName | str) -> list[PartName]:
        """Remove a part, its relationship, and what only it related to.

        Returns:
            The names removed, the part's own first.
        """
        wanted = PartName.of(part_name)
        removed: list[PartName] = []
        package = self.package
        part = package.get_part(wanted) if package is not None else None
        if part is None or package is None:
            return removed
        self.remove_relationship(wanted)
        if part.relationships_part is not None:
            removed.extend(part.relationships_part.remove_parts())
        package.parts.remove(wanted)
        removed.append(wanted)
        return removed

    def remove_parts(self) -> list[PartName]:
        """Remove every part these relationships target, recursively."""
        removed: list[PartName] = []
        for rel in list(self.list):
            if is_external(rel):
                continue
            name = self.resolve_target(rel)
            part = self.package.get_part(name) if self.package is not None else None
            if part is not None and len(part.source_relationships) <= 1:
                removed.extend(self.remove_part(name))
            else:
                self.remove_relationship(rel)
        return removed

    def import_strict(self) -> None:
        """Rewrite Strict relationship types as Transitional. docx4j ``importStrict``."""
        strict_extended = (
            "http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties"
        )
        for rel in self.list:
            value = rel.type_value or ""
            if value == strict_extended:
                rel.type_value = Namespaces.PROPERTIES_EXTENDED
            elif value.startswith(Namespaces.NAMESPACE_PREFIX_STRICT):
                rel.type_value = Namespaces.NAMESPACE_PREFIX_TRANSITIONAL + value[41:]

    # -- helpers -----------------------------------------------------------

    def _new_part_name(self, proposed: PartName) -> PartName:
        """The first free ``image2.png``-style name. docx4j ``getNewPartName``."""
        package = self.package
        assert package is not None
        name = proposed.name
        dot = name.rfind(".")
        if dot > name.rfind("/"):
            prefix, suffix = name[:dot], name[dot:]
        else:
            prefix, suffix = name, ""
        index = 2
        while True:
            candidate = PartName.of(f"{prefix}{index}{suffix}")
            if package.get_part(candidate) is None:
                return candidate
            index += 1

    def __repr__(self) -> str:
        """``RelationshipsPart('/word/_rels/document.xml.rels', 11 rels)``."""
        try:
            count = len(self.list)
        except Exception:  # noqa: BLE001 - repr must not raise
            count = -1
        return f"RelationshipsPart({self.part_name.name!r}, {count} rels)"


def _behaviour(mode: AddPartBehaviour | str | None) -> AddPartBehaviour:
    if mode is None:
        return AddPartBehaviour.OVERWRITE_IF_NAME_EXISTS
    if isinstance(mode, AddPartBehaviour):
        return mode
    try:
        return AddPartBehaviour(mode)
    except ValueError:
        return AddPartBehaviour[mode]


_set_relationships_part_factory(RelationshipsPart.create_for)
