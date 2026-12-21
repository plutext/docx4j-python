"""``XmlPart[T]``: a part whose content is a typed object. docx4j ``JaxbXmlPart<E>``.

CR-002 section 5.4 and 5.6. ``T`` is the root class from the generated model
(``Document``, ``Styles``, ``Settings``, ...).

Three rules, and they are the whole of the part's behaviour:

**Lazy.** ``part.contents`` unmarshals on first access and not before, exactly as
docx4j's ``getContents()`` does. Loading a package therefore costs the zip's
central directory and the relationship parts, and nothing else. A part that
``read_contents()`` has already parsed is not parsed again: ``contents`` adopts
that tree (CR-002 section 16).

**Never silent.** The unmarshal uses a *per-call* :class:`ParserConfig` --- one
per thread, CR-001 section 14 --- that is lenient and carries the fork's
skipped-content report. What lenience cost is kept on the part as
:attr:`skipped` and logged at warning level with the part's name;
``LoadOptions(strict=True)`` raises instead. Where the report names a ``w:br``
outside a ``w:r``, or an element inside a text element, the part is read as
Word reads it (CR-030, :mod:`~docx4j_py.openpackaging.breaks`): the bytes are
repaired and parsed again, and the part's :attr:`warnings` says so.

**Refused, not mended.** A part whose XML is not well formed raises
``Docx4JException`` naming it and lxml's reason when its content is first read
(CR-031, docx4j CR-065 D1): the fork's parser never recovers
(:data:`docx4j_py.runtime.RECOVER`), and the failure is kept on the part
(:attr:`XmlPart.unreadable`), raised again by every later read without another
parse. The load stays lazy, and a save writes such a part's bytes as read. A
part with a document type declaration is refused the same way, as Word reads
it, before any entity is expanded (CR-031 section 14,
:mod:`~docx4j_py.openpackaging.dtd`): every read of the part's bytes goes
through :meth:`XmlPart._read_bytes`.

**Untouched means byte for byte.** :attr:`bytes_for_save` returns the source
bytes unless the part was unmarshalled or had bytes set on it. Only a part the
caller actually touched is re-serialised, which is what makes a round trip of a
document full of markup this model has never seen safe (CR-002 section 1).

Serialisation is CR-002 section 5.6's other half: the prefix table, numeric
booleans, and a root that declares every prefix ``mc:Ignorable`` names --- from
the table where it knows one, and from the *source* root's declarations where it
does not, which is why the part remembers them.
"""

from __future__ import annotations

import logging
from collections import Counter
from dataclasses import dataclass
from typing import Any, Generic, TypeVar

from lxml import etree

from docx4j_py.namespaces import PREFIXES
from docx4j_py.openpackaging import dtd
from docx4j_py.openpackaging.exceptions import Docx4JException
from docx4j_py.openpackaging.mce import UndeclaredPrefix, undeclared_prefixes
from docx4j_py.openpackaging.part_name import PartName
from docx4j_py.openpackaging.parts.part import Part

__all__ = ["XML_DECLARATION", "XmlPart", "syntax_error_of"]

T = TypeVar("T")

logger = logging.getLogger("docx4j_py.openpackaging")

#: The root a main part should have (CR-039).
_DOCUMENT_ROOT = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}document"
_MC_ROOT = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"

#: What Word writes at the top of every XML part, CRLF and all.
XML_DECLARATION = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'

_MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_MC_IGNORABLE = f"{{{_MC_NS}}}Ignorable"

#: The serialiser's prefix table: docx4j's, minus ``xml``, which is bound by
#: definition and invalid to declare.
_NS_MAP: dict[str, str] = {p: u for p, u in PREFIXES.items() if p != "xml"}


@dataclass(frozen=True, slots=True)
class _ParseSettings:
    """What a parse of a part reads from its package. CR-002 section 16.2.

    :meth:`XmlPart._unmarshal` reads the package's load options through this
    and nothing else, and a private tree keeps the settings it was parsed
    under, so that :attr:`XmlPart.contents` adopts it only where a live parse
    now would read the same. CR-012's ``mc_load_mode``, on the load options
    or on the package, is the third field (CR-012 Phase A): a tree parsed in
    one mode is never adopted in the other.
    """

    #: ``LoadOptions.strict``: a parse that skipped content raises.
    strict: bool = False
    #: ``LoadOptions.mce_preprocess``: ``mc:AlternateContent`` resolved first.
    mce_preprocess: bool = False
    #: ``pkg.mc_load_mode`` (CR-012 Phase A): ``"preserve"`` or ``"word"``.
    mc_load_mode: str = "preserve"

    @classmethod
    def of(cls, package: Any) -> _ParseSettings:
        """What a parse of a part of `package` reads now; the defaults for a part with no package."""
        options = getattr(package, "load_options", None) if package is not None else None
        if options is None:
            return _DEFAULT_SETTINGS
        mode = getattr(package, "mc_load_mode", None) or getattr(options, "mc_load_mode", "preserve")
        return cls(
            strict=bool(options.strict),
            mce_preprocess=bool(options.mce_preprocess),
            mc_load_mode=mode,
        )


_DEFAULT_SETTINGS = _ParseSettings()

#: :meth:`XmlPart._read_bytes`'s default: the bytes have not been sniffed for a DOCTYPE yet.
_UNSNIFFED: Any = object()


class XmlPart(Part, Generic[T]):
    """A part whose content is a typed object of the model."""

    __slots__ = (
        "_bytes",
        "_contents",
        "_empty_value",
        "_options",
        "_private_contents",
        "_private_settings",
        "_source_findings",
        "_source_ns_map",
        "_undeclared_ignorable",
        "_unreadable",
        "_unreadable_settings",
        "kept",
        "resolved_alternate_content",
        "root_name",
        "skipped",
        "warnings",
    )

    def __init__(
        self,
        part_name: PartName | str,
        content_type: str = "",
        relationship_type: str = "",
        root_name: str | None = None,
    ) -> None:
        """Build the part; `root_name` is the qualified name of its root element."""
        super().__init__(part_name, content_type, relationship_type)
        self._contents: Any = None
        self._private_contents: Any = None
        #: The settings the private tree was parsed under (CR-002 section 16.2).
        self._private_settings: _ParseSettings | None = None
        self._bytes: bytes | None = None
        #: The ``Docx4JException`` of the read that failed, and the settings it was read under (CR-031 D8).
        self._unreadable: Docx4JException | None = None
        self._unreadable_settings: _ParseSettings | None = None
        #: ``{namespace}localName`` of the root, when the class alone does not say.
        self.root_name = root_name
        self._source_ns_map: dict[str, str] = {}
        #: The source's findings and the store generation they were read at (CR-033 D2): :meth:`source_findings`.
        self._source_findings: tuple[tuple[int, int], Counter] | None = None
        #: The prefixes the source root's ``mc:Ignorable`` names with no declaration on it (WD REQ-323), or None
        #: until read: :attr:`undeclared_ignorable`.
        self._undeclared_ignorable: tuple[str, ...] | None = None
        #: Whether the last parse's source holds an empty attribute value (``=""``): an empty
        #: rsid binds without a record, so this, as well as :attr:`kept`, sends the part through
        #: the save's typed rows (CR-021 D6, :mod:`~docx4j_py.openpackaging.normalise`).
        self._empty_value = False
        #: What the fork's parser skipped, per entry, and what the repairs took out: what CR-030's rule 2
        #: dropped, and each unknown ``w:`` element read through, though what that held stays (CR-037 Q1).
        #: Empty is the good answer.
        self.skipped: list[Any] = []
        #: The values the last parse bound as the text they were read with (CR-018 Q16): the fork's
        #: ``SkippedReport.kept``, each a ``KeptValue`` (``reason`` ``"exact"`` for a value the exact
        #: parse kept on purpose, such as ``w:val=" false"``; ``"invalid"`` for one no rule converts,
        #: such as ``"off"`` or ``"Yellow"``). Not skipped content: the text is in the tree, a save
        #: writes it back (normalised where CR-018 section 4.7 says, :mod:`~docx4j_py.openpackaging.normalise`),
        #: and :mod:`docx4j_py.model.values` reads it as Word does. Empty is the usual answer.
        self.kept: list[Any] = []
        #: Each ``mc:AlternateContent`` the last parse took out in ``"word"`` mode
        #: (CR-012 Phase A), outermost first: a
        #: :class:`~docx4j_py.openpackaging.mc_load_mode.ResolvedAlternateContent`,
        #: the element whole and where it stood. Then, in either mode, each one in
        #: run properties the parse resolved (CR-042), in document order: a
        #: :class:`~docx4j_py.openpackaging.mc_run_properties.ResolvedInRunProperties`,
        #: ``level`` ``"run-properties"``. Empty for a part with neither.
        #: docx4j ``JaxbXmlPart.getResolvedAlternateContent()``, which records no
        #: element in run properties.
        self.resolved_alternate_content: list[Any] = []
        #: What the last parse read otherwise than as written, one record a kind, at most one a part (CR-030 Q2):
        #: a :class:`~docx4j_py.openpackaging.breaks.BrOutsideRun` where it found a ``w:br`` outside a ``w:r``,
        #: or a text element holding elements, and read them as Word reads them. Set by every parse, as
        #: :attr:`skipped` is, cleared by :meth:`set_bytes`; empty is the usual answer. core-ts's
        #: ``XmlPart.warnings``.
        self.warnings: list[Any] = []

    # -- the class to unmarshal as -----------------------------------------

    #: Whether a parse asks what this part's root is (CR-039): the main part alone, the only one measured.
    reads_root = False
    #: Whether a parse reads an ``mc:AlternateContent`` root as the branch Word takes (WD REQ-317): the header, footer,
    #: notes, comments, styles, numbering and settings parts. The main part's is :attr:`reads_root`'s.
    reads_mc_root = False

    #: The dotted path of the model class this part's content is, as a
    #: **string**: ``"docx4j_py.wml.Document"``. A string rather than the class
    #: itself because importing anything under ``docx4j_py`` imports the whole
    #: generated model (CR-001 section 13.5 point 3, 0.6 s), and the engine must
    #: import in milliseconds on top of it. :attr:`model_class` resolves it on
    #: first use and caches it on the class.
    model_class_path: str | None = None

    #: How ``xsd:boolean`` is spelled when this part is written. ``"numeric"``
    #: is CR-001 decided question 5 and is right for WordprocessingML, where
    #: Word writes ``w:val="1"``. The document-properties parts override it with
    #: ``"words"``, because Word writes ``<ScaleCrop>false</ScaleCrop>`` there:
    #: the two spellings are the same ``xsd:boolean``, and matching Word per
    #: part is what makes a round trip byte-comparable rather than merely
    #: equivalent.
    bool_format: str = "numeric"

    #: A namespace to bind as the *default* (prefix-less) one when this part is
    #: written, instead of taking its prefix from the table. Only the
    #: relationships parts use it, because Word writes
    #: ``<Relationships xmlns="...">`` and not ``<rel:Relationships>``
    #: (CR-002 section 5.2).
    default_namespace: str | None = None

    @property
    def model_class(self) -> type | None:
        """The model class, imported on first use. None for a generic part."""
        cls = type(self)
        cached = cls.__dict__.get("_model_class")
        if cached is not None:
            return cached
        path = self.model_class_path
        if path is None:
            return None
        from importlib import import_module

        module_name, _, class_name = path.rpartition(".")
        value = getattr(import_module(module_name), class_name)
        cls._model_class = value  # type: ignore[attr-defined]
        return value

    # -- contents ----------------------------------------------------------

    @property
    def is_unmarshalled(self) -> bool:
        """True once the contents were unmarshalled or set. docx4j ``isUnmarshalled``."""
        return self._contents is not None

    @property
    def is_loaded(self) -> bool:
        """True when the part carries content of its own, tree or bytes."""
        return self._contents is not None or self._bytes is not None

    @property
    def unreadable(self) -> Docx4JException | None:
        """Why the part's content could not be read, or None. docx4j ``JaxbXmlPart``'s ``unreadable``.

        The ``Docx4JException`` the read that failed raised (CR-031 D8): its
        XML is not well formed ("Problem with part /word/document.xml: Premature
        end of data in tag t line 2, line 2, column 351", lxml's
        ``XMLSyntaxError`` the deepest ``__cause__``), or it has a document type
        declaration ("... it has a document type declaration (DOCTYPE), which
        Word reads as a part not well formed",
        :class:`~docx4j_py.openpackaging.dtd.DoctypeDeclared`, an
        ``XMLSyntaxError``, CR-031 section 14), or the parse failed otherwise.
        A later :attr:`contents` or :meth:`read_contents` raises it again
        without parsing, unless the parse settings have changed since
        (``strict``, ``mce_preprocess``, ``mc_load_mode``); :meth:`set_contents`,
        :meth:`set_bytes` and :meth:`set_xml` clear it. None for a part never
        read, one read, and one whose content was replaced.
        """
        return self._unreadable

    @property
    def is_content_unreadable(self) -> bool:
        """Whether the last read of the content failed. docx4j ``isContentUnreadable()``.

        Tells a part that could not be read from one with no content yet (a
        part made in code before :meth:`set_contents`), for which
        :attr:`contents` raises too.
        """
        return self._unreadable is not None

    @property
    def contents(self) -> T:
        """The typed content, unmarshalled on first access. docx4j ``getContents()``.

        Where :meth:`read_contents` has already parsed the part, under the load
        options a parse now would use, that private tree is **adopted** rather
        than the bytes parsed a second time (CR-002 section 16): it becomes the
        live tree, the part is unmarshalled from then on, and the private slot
        and any set bytes are cleared, exactly as an unmarshal leaves them. Its
        parent pointers are wired, and :attr:`skipped` and the source's
        namespace declarations are what that parse of the same bytes found. A
        private tree parsed under other options (``strict``, ``mce_preprocess``,
        the package's ``mc_load_mode``) is dropped and the bytes are parsed
        afresh.

        Adoption depends on one rule: **a private reader never writes into the
        tree it reads**, since what it wrote would now be saved.
        ``tests/openpackaging/test_private_readers.py`` holds every reader to it.

        Raises:
            Docx4JException: the part has no content and no source container, or
                no model class to unmarshal as, or `strict` was asked for and
                something was skipped; or its content cannot be read, its XML
                not well formed (CR-031): :attr:`unreadable`, raised again
                without a parse.
        """
        if self._contents is None:
            if self._private_contents is not None and self._private_settings == self._parse_settings():
                self._adopt()
            else:
                self._unmarshal()
        return self._contents  # type: ignore[return-value]

    def get_contents(self) -> T:
        """docx4j's spelling of :attr:`contents`, for code that reads across."""
        return self.contents

    def read_contents(self) -> T:
        """The typed content, **without** marking the part unmarshalled.

        CR-002 section 6.1. A resolution utility --- the property resolver, the
        numbering definitions, the font selector --- has to read the styles,
        numbering, theme and font table parts of every document it is built
        over. Reading :attr:`contents` would mark each of them for
        re-marshalling, so a document whose styles nobody edited would lose its
        byte-for-byte round trip the moment something asked for an effective
        property.

        The tree is unmarshalled once into a private slot and cached there, with
        the load options it was parsed under. Once the part is unmarshalled for
        real, the live tree is what this returns. :attr:`contents` **adopts**
        the private tree as that live tree where the options are unchanged, so
        a read followed by an edit parses the part once (CR-002 section 16).

        So the tree this returns may become the one that is saved, and a reader
        must **never write into it**: what it wrote would be saved, as an edit
        the caller never made. Every caller in this package keeps the rule, and
        ``tests/openpackaging/test_private_readers.py`` holds each to it.
        """
        if self._contents is not None:
            self._private_contents = None
            self._private_settings = None
            return self._contents  # type: ignore[return-value]
        if self._private_contents is None:
            self._unmarshal(private=True)
        return self._private_contents  # type: ignore[return-value]

    def set_contents(self, value: T) -> None:
        """Replace the content and wire its parent pointers. docx4j ``setContents``."""
        from docx4j_py.child import link_parents
        from docx4j_py.runtime import context

        self._private_contents = None
        self._private_settings = None
        self._contents = value
        self._bytes = None
        self._unreadable = None
        self._unreadable_settings = None
        if value is not None:
            link_parents(value, context=context())

    def set_bytes(self, data: bytes) -> None:
        """Replace the content with raw XML; unmarshalled on the next access."""
        self._bytes = bytes(data)
        self._contents = None
        self._private_contents = None
        self._private_settings = None
        self.skipped = []
        self.kept = []
        self._empty_value = False
        self.resolved_alternate_content = []
        self.warnings = []
        self._undeclared_ignorable = None
        self._unreadable = None
        self._unreadable_settings = None

    def set_xml(self, xml: str) -> None:
        """Replace the content with an XML string."""
        self.set_bytes(xml.encode("utf-8"))

    # -- unmarshalling -----------------------------------------------------

    def _raw_bytes(self) -> bytes:
        data = self._bytes if self._bytes is not None else self._source_bytes()
        if data is None:
            raise Docx4JException(
                f"Part {self.part_name} has no content: set contents, or load it from a container"
            )
        return data

    def source_findings(self) -> Counter:
        """The validator's findings in the part's **source**, apart from misplaced content, counted by what each is.

        CR-033 D2: :func:`docx4j_py.validator.source_keys`, computed once per
        source and kept, so that a document already holding a finding pays one
        parse of that part's source per package, not one per save. The source
        bytes don't change while the package holds its store; a zip store
        reopened after a save over its path (:meth:`ZipPartStore.reopen`) counts
        a new generation, and the next call reads the new source. A copy, so
        that the caller may count it down.
        """
        package = self.package
        store = package.source_part_store if package is not None else None
        stamp = (id(store), getattr(store, "generation", 0))
        if self._source_findings is None or self._source_findings[0] != stamp:
            from docx4j_py.validator import source_keys

            self._source_findings = (stamp, source_keys(self))
        return Counter(self._source_findings[1])

    def ignorable_namespaces(self) -> frozenset[str]:
        """The namespaces the root of the bytes this part was read from makes ignorable: each prefix its ``mc:Ignorable``
        names that the root declares (an undeclared one names none, WD REQ-323). For the save's gate (CR-033 D3)."""
        data = self._bytes if self._bytes is not None else self._source_bytes()
        if data is None:
            return frozenset()
        ns_map, ignorable = _root_declarations(data)
        return frozenset(ns_map[prefix] for prefix in (ignorable or "").split() if prefix in ns_map)

    def read_unchanged(self) -> bytes | None:
        """The bytes this part was read from, where its tree is still what they read as; else None (CR-033 Q8).

        A fresh parse of those bytes through the part's own ``_read_root`` and ``_parse``, with its own settings, so
        that CR-030's, CR-037's and CR-039's passes read them as the first read did, its marshal compared with the
        live tree's. The save's gate asks it of a part holding content the load skipped, so that a part read and not
        changed is written as it was read, dropping nothing, rather than refused.
        """
        if self._contents is None:
            return None
        data = self._bytes if self._bytes is not None else self._source_bytes()
        if data is None or self.model_class is None:
            return None
        try:
            read, _root, _dropped = self._read_bytes(data)
            obj, _parser, _resolved, _warnings = self._parse(read, self._parse_settings())
        except Docx4JException:
            return None
        return data if self._marshal(obj) == self._marshal(self._contents) else None

    def source_tree(self) -> T | None:
        """A fresh tree of the part's **source** bytes, parsed as a parse now would, held by nothing.

        CR-020 Phase B: the save's check (:func:`docx4j_py.validator.check_for_save`)
        compares what a part holds now with what its source held, to tell what a
        session introduced from what the file already had. The part is not
        touched: not its tree, its private tree, its reports nor its bytes. None
        for a part with no source container (one made in code), and for a source
        that cannot be read, its XML not well formed (CR-031 D9): it held
        nothing readable, so every finding in the part now is the session's; and
        for one with a document type declaration, refused the same way (CR-031
        section 14).
        """
        data = self._source_bytes()
        if data is None or self.model_class is None:
            return None
        try:
            read, _root, _dropped = self._read_bytes(data)
            obj, _parser, _resolved, _warnings = self._parse(read, self._parse_settings())
        except Docx4JException:
            return None
        return obj

    def _read_bytes(self, data: bytes, doctype: Any = _UNSNIFFED) -> tuple[bytes, Any, list[Any]]:
        """:meth:`_read_root`, behind the refusal of a document type declaration: every read of the part's bytes.

        :meth:`_unmarshal`, :meth:`read_unchanged`, :meth:`source_tree` and
        :meth:`read_xml` come through here, so that no parse of the part, the
        fork's or a reader's own, meets a DOCTYPE (CR-031 section 14).
        `doctype` is what a sniff of `data` has found already, as
        :meth:`_unmarshal`'s of the root's declarations has: None for no
        DOCTYPE, else the entities it declares. Left out, `data` is read to
        its root's start tag here (:func:`~docx4j_py.openpackaging.dtd.sniff`).

        Raises:
            Docx4JException: `data` has a DOCTYPE, "Problem with part
                /word/document.xml: it has a document type declaration
                (DOCTYPE), which Word reads as a part not well formed",
                :class:`~docx4j_py.openpackaging.dtd.DoctypeDeclared` its
                cause, as XML not well formed is refused
                (:meth:`_read_doctype`); or what :meth:`_read_root` raises.
        """
        if doctype is _UNSNIFFED:
            doctype = dtd.sniff(data)
        if doctype is not None:
            return self._read_doctype(data, dtd.refusal(data, doctype))
        return self._read_root(data)

    def _read_doctype(self, data: bytes, error: Any) -> tuple[bytes, Any, list[Any]]:
        """What a part whose bytes hold a DOCTYPE reads as: refused, `error` the cause. A relationships part overrides it.

        Raises:
            Docx4JException: "Problem with part <name>: <the reason>".
        """
        raise Docx4JException(f"Problem with part {self.part_name}: {error.msg}") from error

    def _read_root(self, data: bytes) -> tuple[bytes, Any, list[Any]]:
        """`data` with its root as Word reads it, for a part that asks (CR-039): the bytes, the warning, what went whole.

        A part whose root is the one it should have pays the read of one start tag.

        Raises:
            Docx4JException: a root Word refuses, as a part not well formed is
                refused, or XML that isn't well formed under a root not expected.
        """
        if not (self.reads_root or self.reads_mc_root):
            return data, None, []
        root = _root_tag(data)
        if root in (None, _DOCUMENT_ROOT) or (self.reads_mc_root and root != _MC_ROOT):
            return data, None, []
        from docx4j_py.openpackaging import repeated

        try:
            if self.reads_mc_root:
                return repeated.read_part_root(data, str(self.part_name), str(self.root_name))
            return repeated.read_root(data, str(self.part_name))
        except (repeated.RootRefused, etree.XMLSyntaxError) as exc:
            raise Docx4JException(f"Problem with part {self.part_name}: {_reason(exc)}") from exc

    def _parse(self, data: bytes, settings: _ParseSettings) -> tuple[Any, Any, list[Any], list[Any]]:
        """Parse `data` under `settings`: the tree, the parser (its skipped report), the ``mc`` content resolved, and the warnings.

        The ``mc`` passes come first, on the bytes: ``mc_load_mode="word"``'s
        splice, then either ``mce_preprocess`` or, without it, CR-042's
        resolution of an ``mc:AlternateContent`` in run properties
        (:func:`~docx4j_py.openpackaging.mc_run_properties.resolve_bytes`),
        behind its byte gate, its records added to the resolved list, what its
        merge read as one to the part's ``ReadAsWord`` and the values that
        replaced to the report. After the fork's parse, a part whose skipped
        report names a ``w:br`` outside a ``w:r``, an element in a text element,
        a ``w:`` element the model has no name for or a child given twice is
        read as Word reads it (CR-030 section 4.1, CR-037, CR-039, and in any
        part a ``w:pPr``'s or ``w:rPr``'s child, CR-042 Q7): its bytes go through
        :func:`~docx4j_py.openpackaging.read_through.repair_bytes`, and the fork
        parses the result, whose tree and report are the part's, with what the
        passes took out added to that report. A clean part pays the test of an
        empty report and two substring tests.

        XML that is not well formed is refused by whichever parser meets it
        first, the ``mc`` passes' or the fork's, which never recovers (CR-031
        D2): ``Docx4JException`` "Problem with part <name>: <lxml's message>",
        lxml's ``XMLSyntaxError`` the deepest ``__cause__``.
        """
        from docx4j_py.runtime import parser

        clazz = self.model_class
        resolved: list[Any] = []
        # what CR-042's merge read as one, and the values it replaced
        merged = 0
        replaced: list[Any] = []
        try:
            if settings.mc_load_mode == "word":
                # CR-012 Phase A: block-, row- and cell-level mc:AlternateContent
                # replaced by the branch Word reads; a part without the element
                # pays one substring test
                from docx4j_py.openpackaging.mc_load_mode import splice_word

                data, resolved = splice_word(data)
            if settings.mce_preprocess:
                from docx4j_py.openpackaging.mce import mce_preprocess_bytes

                data = mce_preprocess_bytes(data)
            elif b"AlternateContent" in data:
                # CR-042: an mc:AlternateContent in run properties replaced by the branch Word reads, and the
                # w:rPr that held one read as one, before the parse; behind the byte gate, which a part whose
                # elements are all a drawing's passes without a parse
                from docx4j_py.openpackaging.mc_run_properties import resolve_bytes

                data, in_run_properties, merged = resolve_bytes(data, replaced)
                resolved.extend(in_run_properties)

            xml_parser = parser(lenient=True, skipped_report=True)
            obj = xml_parser.from_bytes(data, clazz)
        except Exception as exc:  # noqa: BLE001 - the part name is the useful half
            raise Docx4JException(f"Problem with part {self.part_name}: {_reason(exc)}") from exc
        warnings: list[Any] = []
        items = getattr(xml_parser.skipped, "items", None) or []
        # CR-030 and CR-037: docx4j's parse, repair and parse again, keyed on the report rather than on a failure,
        # but for an unknown element in a kept branch, which a wildcard holds and no report names
        if items or b"AlternateContent" in data:
            from docx4j_py.openpackaging import breaks, read_through, repeated

            if (
                repeated.triggers(items)
                or read_through.triggers(items)
                or breaks.triggers(items)
                or read_through.in_a_branch(data)
            ):
                dropped: list[Any] = []
                repaired, _elements, found, texts, joined = read_through.repair_bytes(data, dropped)
                if found or texts:
                    warnings.append(breaks.BrOutsideRun(str(self.part_name), found, texts))
                if joined or merged:
                    # one record a part, CR-042's merge counted with CR-039's (CR-042 section 4.3)
                    warnings.append(repeated.ReadAsWord(str(self.part_name), None, joined + merged))
                    merged = 0
                if repaired is not data:
                    if settings.mc_load_mode == "word" and b"AlternateContent" in repaired:
                        # one an unknown element held reaches block level only now (rq-10)
                        from docx4j_py.openpackaging.mc_load_mode import splice_word

                        repaired, more = splice_word(repaired)
                        resolved.extend(more)
                    xml_parser = parser(lenient=True, skipped_report=True)
                    try:
                        obj = xml_parser.from_bytes(repaired, clazz)
                    except Exception as exc:
                        raise Docx4JException(f"Problem with part {self.part_name}: {_reason(exc)}") from exc
                    xml_parser.skipped.items.extend(dropped)
        if merged:
            from docx4j_py.openpackaging import repeated

            warnings.append(repeated.ReadAsWord(str(self.part_name), None, merged))
        if replaced:
            xml_parser.skipped.items.extend(replaced)
        if xml_parser.config.on_bind is None:
            # No post-bind hook on this config, so the parse left the parent
            # pointers unwired and the second walk is still needed. With the
            # hook --- which `runtime.parser_config` fills in --- every object
            # was linked as it was built (CR-002 section 12.14).
            from docx4j_py.child import link_parents
            from docx4j_py.runtime import context

            link_parents(obj, context=context())
        return obj, xml_parser, resolved, warnings

    def _unmarshal(self, private: bool = False) -> None:
        clazz = self.model_class
        if clazz is None:
            raise Docx4JException(
                f"Part {self.part_name} ({self.content_type}) has no model class; "
                "it is a generic XML part, use .tree"
            )
        settings = self._parse_settings()
        if self._unreadable is not None and self._unreadable_settings == settings:
            # docx4j's unreadable: the read that failed, raised again without a second parse (CR-031 D8)
            raise self._unreadable.with_traceback(None)
        data = self._raw_bytes()
        # the sniff of the root's declarations finds a DOCTYPE too, at no further cost (CR-031 section 14)
        self._source_ns_map, ignorable, doctype = _root_sniff(data)
        self._undeclared_ignorable = undeclared_prefixes(self._source_ns_map, ignorable)
        # an empty attribute value, either quote and any spacing round "=": two substring tests
        self._empty_value = b'""' in data or b"''" in data

        try:
            read, root_warning, root_dropped = self._read_bytes(data, doctype)
            if read is not data:
                self._source_ns_map = _root_ns_map(read)
            obj, xml_parser, resolved, warnings = self._parse(read, settings)
        except Docx4JException as error:
            self._unreadable = error
            self._unreadable_settings = settings
            raise
        self._unreadable = None
        self._unreadable_settings = None

        report = xml_parser.skipped
        self.skipped = [*root_dropped, *(getattr(report, "items", ()) or ())]
        self.kept = list(getattr(report, "kept", ()) or ())
        self.resolved_alternate_content = resolved
        if root_warning is not None:
            from docx4j_py.openpackaging.repeated import with_root

            warnings = with_root(root_warning, warnings)
        if self._undeclared_ignorable:
            warnings = [*warnings, UndeclaredPrefix(str(self.part_name), self._undeclared_ignorable)]
        self.warnings = warnings
        for warning in warnings:
            # once a part, as docx4j's WARN (its CR-073 D3)
            logger.warning("%s", warning.message)
        if self.skipped:
            for item in self.skipped:
                logger.warning("%s: skipped %s", self.part_name, item)
            if settings.strict:
                raise Docx4JException(
                    f"{self.part_name}: {len(self.skipped)} item(s) were skipped "
                    f"and strict=True: {self.skipped[:5]}"
                )

        if private:
            self._private_contents = obj
            self._private_settings = settings
            return
        self._contents = obj
        self._bytes = None
        self._private_contents = None
        self._private_settings = None

    def _adopt(self) -> None:
        """The private tree made the live one: what :meth:`_unmarshal` would leave, without the parse.

        :attr:`skipped`, :attr:`kept`, :attr:`resolved_alternate_content`,
        :attr:`warnings` and ``_source_ns_map`` are already that parse's: the
        private parse set them from the same bytes under the same settings.
        """
        self._contents = self._private_contents
        self._bytes = None
        self._private_contents = None
        self._private_settings = None

    def _parse_settings(self) -> _ParseSettings:
        """What a parse now reads from the package."""
        return _ParseSettings.of(self.package)

    # -- serialising -------------------------------------------------------

    @property
    def xml(self) -> bytes:
        """The bytes as they will be written. docx4j's part of ``Save``.

        The source bytes when the part was never touched; otherwise the tree
        re-serialised with the prefix table, numeric booleans and the
        ``mc:Ignorable`` reconciliation of CR-002 section 5.6.
        """
        if self._contents is not None:
            return self._marshal(self._contents)
        if self._bytes is not None:
            return self._bytes
        data = self._source_bytes()
        if data is None:
            raise Docx4JException(f"Part {self.part_name} has no content and no source container")
        return data

    @property
    def bytes_for_save(self) -> bytes:
        """:attr:`xml`."""
        return self.xml

    def read_xml(self) -> bytes:
        """:attr:`xml` with its root as Word reads it, for a reader that parses the bytes itself.

        What a save writes stays :attr:`xml`. Such a reader, the numbering emulator's say, leaves the part unmarshalled,
        and would otherwise see an ``mc:AlternateContent`` root and neither branch's content (WD REQ-317). An
        ``mc:AlternateContent`` in run properties is resolved too, as the typed parse resolves it (CR-042,
        :mod:`~docx4j_py.openpackaging.mc_run_properties`), so that such a reader reads a numbering level's or a
        style's run properties as Word does; a part without one pays a substring test.

        Raises:
            Docx4JException: a root Word refuses, or a document type
                declaration (CR-031 section 14), which a reader's own parse
                would read, entities and all.
        """
        # a tree's marshal holds no DOCTYPE, so only bytes are sniffed
        data = self._read_bytes(self.xml, None if self._contents is not None else _UNSNIFFED)[0]
        if self._contents is None and b"AlternateContent" in data:
            from docx4j_py.openpackaging.mc_run_properties import resolve_bytes

            try:
                data = resolve_bytes(data)[0]
            except etree.XMLSyntaxError:
                pass  # not well formed: the reader's own parse refuses it, as before
        return data

    @property
    def undeclared_ignorable(self) -> tuple[str, ...]:
        """The prefixes the source root's ``mc:Ignorable`` names with no declaration on that root (WD REQ-323).

        Read from the bytes the part holds, the root's start tag alone, once, so a reader that never unmarshals the
        part (the numbering emulator's) has it too. Empty for a part with nothing to read and for the usual part.
        """
        if self._undeclared_ignorable is None:
            data = self._bytes if self._bytes is not None else self._source_bytes()
            if data is None:
                return ()
            ns_map, ignorable = _root_declarations(data)
            self._undeclared_ignorable = undeclared_prefixes(ns_map, ignorable)
        return self._undeclared_ignorable

    def get_xml(self) -> str:
        """:attr:`xml` decoded, for reading and for tests."""
        return self.xml.decode("utf-8")

    def _marshal(self, obj: Any) -> bytes:
        """The object as the bytes of a part: one render, one serialisation.

        The fork's CR-001 Phase A. The render goes straight into an lxml tree
        (:func:`~docx4j_py.runtime.tree_serializer`), the namespace
        reconciliation happens **in place** on that tree, and ``tostring`` is
        the only serialisation. Before Phase A this rendered to a string,
        re-parsed it, and copied the whole tree into a new root to change its
        namespace map --- 42% of a marshal of a 771 KB part.
        """
        from docx4j_py import mc_declarations
        from docx4j_py.openpackaging.normalise import normalise_render
        from docx4j_py.runtime import tree_serializer

        ns_map = _NS_MAP
        if self.default_namespace is not None:
            ns_map = {p: u for p, u in _NS_MAP.items() if u != self.default_namespace}
            ns_map[None] = self.default_namespace  # type: ignore[index]
        root = tree_serializer(bool_format=self.bool_format).render(obj, ns_map).getroot()

        wanted = self.root_name or _element_name(obj)
        if wanted is not None and root.tag != wanted:
            # The namespace is declared on the root already: every prefix of the
            # table is, before the cleanup below, so the rename keeps its prefix.
            root.tag = wanted

        # A normalising save writes the enumerations and colours in Word's normal
        # form (CR-018 section 4.7, Phase B), found by name in the render, so that
        # the tree keeps what was read; outside such a save this does nothing.
        normalise_render(root, str(self.part_name))

        # Drop what the tree does not use, then put back the prefixes
        # mc:Ignorable names --- they must be declared even though nothing in
        # the tree is in them, or Word rejects the file.
        etree.cleanup_namespaces(root)
        declared = root.nsmap
        # WD REQ-323: a prefix the source root listed with no declaration names no namespace; written anew, the list
        # goes without it, unless what the part holds now declares it. A save of the source bytes keeps it.
        listed = root.get(_MC_IGNORABLE)
        if listed is not None and self._undeclared_ignorable:
            gone = {prefix for prefix in self._undeclared_ignorable if prefix not in declared}
            kept = " ".join(prefix for prefix in listed.split() if prefix not in gone)
            if kept:
                root.set(_MC_IGNORABLE, kept)
            elif gone:
                del root.attrib[_MC_IGNORABLE]
        missing: dict[str, str] = {}
        for prefix in sorted(_ignorable_prefixes(root)):
            if prefix in declared:
                continue
            # the source's binding first, then the table's (docx4j CR-052's D3)
            uri = self._source_ns_map.get(prefix) or PREFIXES.get(prefix)
            if uri is not None:
                missing[prefix] = uri
            else:
                logger.warning(
                    "%s: mc:Ignorable names the prefix %r, which neither the "
                    "prefix table nor the source declared; it is left undeclared",
                    self.part_name,
                    prefix,
                )
        # A prefix only an mc:Choice's Requires (or its own mc:Ignorable or
        # mc:MustUnderstand) names is no element's or attribute's, so the
        # cleanup took its declaration: on the root or on the Choice, as Word
        # places it (CR-011 Q3 and Q11, docx4j CR-052).
        declarations = mc_declarations.plan(root, obj, missing, self.part_name)
        missing.update(declarations.root)
        if missing:
            # ``top_nsmap`` declares them on the root, ``keep_ns_prefixes`` stops
            # the cleanup taking them straight back off again.
            etree.cleanup_namespaces(root, top_nsmap=missing, keep_ns_prefixes=list(missing))
        declarations.apply()

        data = etree.tostring(root, encoding="utf-8")
        return XML_DECLARATION + mc_declarations.finish(data, declarations)

    # -- introspection -----------------------------------------------------

    @property
    def source_ns_map(self) -> dict[str, str]:
        """The namespace declarations the source root carried, prefix -> URI."""
        return dict(self._source_ns_map)


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------


def _element_name(obj: Any) -> str | None:
    from docx4j_py.traversal import element_name

    return element_name(obj)


def syntax_error_of(error: BaseException | None) -> etree.XMLSyntaxError | None:
    """lxml's ``XMLSyntaxError``, `error` or one of its causes (``__cause__``), or None: why XML was not well formed.

    The engine's refusal of such a part is a ``Docx4JException`` from the
    fork's ``ParserError``, from lxml's error (CR-031 Q8), or from lxml's error
    directly where an ``mc`` pass met it first. Its ``position`` is the line
    and the column. A part with a document type declaration is refused as one,
    from :class:`~docx4j_py.openpackaging.dtd.DoctypeDeclared` (CR-031 section 14).
    """
    seen: set[int] = set()
    while error is not None and id(error) not in seen:
        if isinstance(error, etree.XMLSyntaxError):
            return error
        seen.add(id(error))
        error = error.__cause__
    return None


def _reason(error: BaseException) -> str:
    """Why a parse failed: lxml's message where the XML is not well formed, else the error's own.

    lxml's ``msg``, without the ``(<string>, line 2)`` its ``str()`` appends
    for a source with no file name (CR-031 section 4.2).
    """
    syntax = syntax_error_of(error)
    if syntax is not None and syntax.msg:
        return str(syntax.msg)
    return str(error)


def _root_tag(data: bytes) -> str | None:
    """The name of a part's root, or None where its start tag can't be read: a pull parser stopped at the tag.

    Fed a little at a time, since ``iterparse`` reads 32 KB first and this runs on every main part (CR-039 section 5).
    """
    parser = etree.XMLPullParser(events=("start",), resolve_entities=False, no_network=True, huge_tree=True)
    try:
        for start in range(0, len(data), 2048):
            parser.feed(data[start : start + 2048])
            for _event, element in parser.read_events():
                return element.tag
        parser.close()  # a short part's start tag waits in the parser until it ends
    except etree.XMLSyntaxError:
        pass  # an error after the start tag leaves its event queued, and one before leaves none
    for _event, element in parser.read_events():
        return element.tag
    return None


def _root_declarations(data: bytes) -> tuple[dict[str, str], str | None]:
    """The namespace declarations on a part's root element and its ``mc:Ignorable``, as :func:`_root_ns_map` reads them."""
    ns_map, ignorable, _doctype = _root_sniff(data)
    return ns_map, ignorable


def _root_sniff(data: bytes) -> tuple[dict[str, str], str | None, tuple[str, ...] | None]:
    """:func:`_root_declarations`, and the part's DOCTYPE: :func:`~docx4j_py.openpackaging.dtd.doctype_of` its root.

    One parse to the root's start tag, by which libxml2 has read any DOCTYPE (CR-031 section 14).
    """
    import io

    try:
        for _event, element in etree.iterparse(
            io.BytesIO(data),
            events=("start",),
            resolve_entities=False,
            huge_tree=True,
        ):
            ns_map = {p: u for p, u in element.nsmap.items() if p is not None}
            return ns_map, element.get(_MC_IGNORABLE), dtd.doctype_of(element)
    except etree.XMLSyntaxError:
        return {}, None, None
    return {}, None, None


def _root_ns_map(data: bytes) -> dict[str, str]:
    """The namespace declarations on a part's root element.

    Parsed with ``iterparse`` and abandoned at the root's start tag, so this
    costs the root element and not the document. It never recovers (CR-031
    D4): lxml yields the root's start event before an error later in the
    bytes, so a part whose root start tag is well formed gives the same, and
    one whose root start tag is broken gives ``{}``.
    """
    import io

    try:
        for _event, element in etree.iterparse(
            io.BytesIO(data),
            events=("start",),
            resolve_entities=False,
            huge_tree=True,
        ):
            return {p: u for p, u in element.nsmap.items() if p is not None}
    except etree.XMLSyntaxError:
        return {}
    return {}


def _ignorable_prefixes(root: etree._Element) -> set[str]:
    """Every prefix named by an ``mc:Ignorable`` anywhere in the tree."""
    found: set[str] = set()
    for node in root.iter():
        if not isinstance(node.tag, str):
            continue
        value = node.get(_MC_IGNORABLE)
        if value:
            found.update(value.split())
    return found
