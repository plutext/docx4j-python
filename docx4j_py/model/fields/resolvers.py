"""A ``DOCPROPERTY``'s and a ``DOCVARIABLE``'s value. CR-011 section 6; CR-034 Phase A.

docx4j's ``DocPropertyResolver`` and ``DocVariableResolver`` at
``198d015a3``, read without changing the package (each part with
``read_contents``). Since docx4j ``VERSION_17_3_5`` (``ea5461ee9``, #244,
measured in Word 365), a ``DOCPROPERTY`` name is matched in any case, a custom
property's exactly first; and ``Keywords`` is a core property (``f15bce627``,
#277).

A name with no value, since docx4j ``6e6483a0f`` (its CR-067 section 16, the
WD's NOTE of 7 November 2026 to 0.72 (4); CR-034 Phase A), reads by the
property, not the part: a part absent, one that can't be read, one no
relationship names, and one present without the property are the same. Where
Word shows a value of its own the resolver raises :class:`PropertyAbsentError`
carrying it, which the text model under ``fields: update`` shows and the public
route turns into the cached result:

* "Error! Unknown document property name." for Title, Subject, Author,
  Keywords, Comments and LastSavedBy, and for a name that is no property;
* ``""`` for Company, Manager, HyperlinkBase, LastSavedTime and LastPrinted;
* ``"1"`` for RevisionNumber and ``"0"`` for TotalEditingTime.

The rest raise a plain :class:`FieldValueError`, the field keeping its cached
result: CreateTime and Word's own values (Template, NameofApplication, the
counts, Security), which Word takes from its clock and its layout whatever the
file says (WD REQ-506), and the built-in names docx4j reads no value for and
hasn't measured (Category, Format, HiddenSlides, MMClips, Notes, Slides).

Each part is read the first time a name needs it: a core name the core part,
an application name the application part, any other the custom part. A part
whose read raised its own refusal (``XmlPart.unreadable``, CR-031) is kept in
:attr:`DocPropertyResolver.unreadable_parts`, which the text model reports as
``part.not_read`` (REQ-801).
"""

from __future__ import annotations

from decimal import Decimal
from typing import Any

from docx4j_py.model.fields.formatting import (
    FieldFormattingError,
    FieldValueError,
    NumberSymbols,
    PropertyAbsentError,
)

__all__ = ["UNKNOWN_PROPERTY", "DocPropertyResolver", "DocVariableResolver"]

#: Word's result for a name it doesn't find, with a custom properties part or without one (docx4j ``UNKNOWN_PROPERTY``).
UNKNOWN_PROPERTY = "Error! Unknown document property name."

#: The core properties' DOCPROPERTY names (matched whole, so a custom property named Page or Time is still found).
_CORE = {
    "Author": "creator",
    "Comments": "description",
    "CreateTime": "created",
    "Keywords": "keywords",
    "LastPrinted": "last_printed",
    "LastSavedBy": "last_modified_by",
    "LastSavedTime": "modified",
    "RevisionNumber": "revision",
    "Subject": "subject",
    "Title": "title",
}
#: The application properties' DOCPROPERTY names.
_EXTENDED = {
    "Characters": "characters",
    "CharactersWithSpaces": "characters_with_spaces",
    "Company": "company",
    "HyperlinkBase": "hyperlink_base",
    "Lines": "lines",
    "Manager": "manager",  # docx4j 6e6483a0f: a built-in, where it was taken for a custom name
    "NameofApplication": "application",
    "Pages": "pages",
    "Paragraphs": "paragraphs",
    "Security": "doc_security",
    "Template": "template",
    "TotalEditingTime": "total_time",
    "Words": "words",
}
_UNSUPPORTED = frozenset({"Bytes"})
#: The built-in dates, which a ``\@`` picture reads as ``CREATEDATE`` reads its own (CR-034 section 11.4, Q9).
_DATES = frozenset({"CreateTime", "LastSavedTime", "LastPrinted"})

#: What Word gives ``DOCPROPERTY`` for a built-in property with no value, its part gone or holding nothing alike
#: (docx4j ``WITHOUT_A_VALUE``, the round ``absent-properties``). A built-in name not here keeps the cached result.
_WITHOUT_A_VALUE: dict[str, str] = {
    **dict.fromkeys(("Title", "Subject", "Author", "Keywords", "Comments", "LastSavedBy"), UNKNOWN_PROPERTY),
    **dict.fromkeys(("Company", "Manager", "HyperlinkBase", "LastSavedTime", "LastPrinted"), ""),
    "RevisionNumber": "1",
    "TotalEditingTime": "0",
}
#: Word's built-in names docx4j reads no value for and hasn't measured: not an unknown name, so the cached result.
_BUILT_IN_NOT_MEASURED = frozenset({"Category", "Format", "HiddenSlides", "MMClips", "Notes", "Slides"})


def _same_name(a: str, b: str) -> bool:
    """Java's ``equalsIgnoreCase``: the same length, each character the same, or the same in upper or lower case."""
    if len(a) != len(b):
        return False
    return all(x == y or x.upper() == y.upper() or x.lower() == y.lower() for x, y in zip(a, b))


def _built_in(names: Any, key: str) -> str | None:
    """The built-in property's name as the table spells it, `key` matched in any case, as Word matches it; None if none."""
    return next((name for name in names if _same_name(name, key)), None)


def _contents(part: Any, unreadable: list[Any] | None = None) -> Any:
    """A part's typed content, privately; None where it is absent or will not read.

    `unreadable`, where given, gets the part where its read raised the part's
    own refusal (``XmlPart.unreadable``, CR-031), as
    ``PackageTrees.part_not_read`` tells it; a read refused for another reason
    (a strict load's skipped content) reads as absent, silently.
    """
    if part is None:
        return None
    try:
        return part.read_contents()
    except Exception as error:  # noqa: BLE001 - a part that will not read has no values
        if unreadable is not None and getattr(getattr(part, "_wrapped", part), "unreadable", None) is error:
            unreadable.append(part)
        return None


def _first(value: Any) -> Any:
    """A Dublin Core value's first piece of text, a date's lexical form, or the value.

    ``cp:lastPrinted`` is a bare ``XmlDateTime``, not a ``W3CDTF``: its lexical form,
    as docx4j reads it (``XMLGregorianCalendar.toXMLFormat``), where the text
    model's reader finds none (CR-025 section 13.10 item 1: ``PRINTDATE`` reads it).
    """
    from docx4j_py.model.text.metadata import _literal, date_text

    found = _literal(value)
    if found is None and value is not None and callable(getattr(value, "to_datetime", None)):
        return date_text(value)
    return found


def built_in_date(key: str | None) -> bool:
    """Whether a ``DOCPROPERTY`` name is a built-in date (CreateTime, LastSavedTime, LastPrinted), in any case."""
    return key is not None and _built_in(_DATES, key) is not None


def _typed_value(kind: str, value: Any, package: Any) -> str | None:
    """A custom property that is a number or a yes or no in the file, as Word shows it; None for any other, or one not read as its type.

    ``14.5``, ``7`` and ``Y`` are Word's (docx4j's round ``hash-w1``), the point
    in the document's symbol, ``N`` by analogy. Not a number outside 1E-4 to
    1E15, whose form in Word isn't measured.
    """
    if kind == "Bool" and isinstance(value, bool):
        return "Y" if value else "N"
    if isinstance(value, bool):
        return None
    if kind == "I4" and isinstance(value, int):
        return str(value)
    if kind == "R8" and isinstance(value, (int, float)) and (value == 0 or 1e-4 <= abs(value) < 1e15):
        text = format(Decimal(repr(value)), "f")
        if "." in text:
            text = text.rstrip("0").rstrip(".")
        return text.replace(".", NumberSymbols.of(package).decimal)
    return None


class DocPropertyResolver:
    """The values ``DOCPROPERTY`` reads: custom, core and application properties. docx4j ``DocPropertyResolver``.

    Each part is read the first time a name needs it (CR-034 Phase A), so a
    reading that asks for a title never reads the custom part.
    """

    __slots__ = ("_package", "_parts", "_trees", "unreadable_parts")

    def __init__(self, package: Any) -> None:
        """A resolver over a package's three properties parts, none of them read yet."""
        self._package = package
        #: The core, application and custom properties parts, where the package has them.
        self._parts: dict[str, Any] = {
            "core": getattr(package, "doc_props_core_part", None),
            "extended": getattr(package, "doc_props_extended_part", None),
            "custom": getattr(package, "doc_props_custom_part", None),
        }
        self._trees: dict[str, Any] = {}
        #: The parts whose content could not be read (CR-031's refusal), each once, in the order met: each reads
        #: as absent, and the text model reports it as ``part.not_read``.
        self.unreadable_parts: list[Any] = []

    def _tree(self, kind: str) -> Any:
        """A part's typed content, read once; None where it is absent or will not read."""
        if kind not in self._trees:
            self._trees[kind] = _contents(self._parts[kind], self.unreadable_parts)
        return self._trees[kind]

    @property
    def core(self) -> Any:
        """The core properties (``cp:coreProperties``), read on first use; None where absent or unreadable."""
        return self._tree("core")

    @property
    def extended(self) -> Any:
        """The application properties, read on first use; None where absent or unreadable."""
        return self._tree("extended")

    @property
    def custom(self) -> Any:
        """The custom properties, read on first use; None where absent or unreadable."""
        return self._tree("custom")

    def _custom_property(self, key: str) -> Any:
        """The custom property of a name: exactly, else in any case, as Word 365 finds one named Client for client,
        CLIENT and "cLiEnT" (docx4j #244, ea5461ee9); None for none."""
        custom = self.custom
        properties = (custom.property or ()) if custom is not None else ()
        found = next((p for p in properties if p.name == key), None)
        if found is None:
            found = next((p for p in properties if p.name is not None and _same_name(p.name, key)), None)
        return found

    def custom_date(self, key: str) -> str | None:
        """The lexical form of a custom property that is a date (``vt:filetime`` or ``vt:date``); None for any other name or type."""
        if any(_built_in(names, key) is not None for names in (_CORE, _EXTENDED, _UNSUPPORTED)):
            return None
        content = getattr(self._custom_property(key), "content", None)
        if type(content).__name__ not in ("Filetime", "Date"):
            return None
        from docx4j_py.model.text.metadata import date_text

        return date_text(content.value)

    def value(self, key: str) -> str | None:
        """A property's value as text; None for one docx4j does not read (``Bytes``).

        A built-in core name reads the core part alone and an application name
        the application part alone, the built-in lookup overriding a custom
        property of the same name, as docx4j's does; any other name reads the
        custom part.

        Raises:
            PropertyAbsentError: no value, where Word shows a value of its own (the module's list); its
                ``result`` is that value.
            FieldValueError: no value, where the field keeps its cached result.
            FieldFormattingError: a custom property of a type docx4j does not convert.
        """
        value: Any = None
        core = _built_in(_CORE, key)
        extended = _built_in(_EXTENDED, key)
        if core is not None:
            tree = self.core
            value = _first(getattr(tree, _CORE[core], None)) if tree is not None else None
        elif extended is not None:
            tree = self.extended
            value = getattr(tree, _EXTENDED[extended], None) if tree is not None else None
        elif _built_in(_UNSUPPORTED, key) is not None:
            return None
        else:
            value = self._custom_property(key)
        if value is None:
            built_in = core if core is not None else extended
            if built_in is not None:
                word = _WITHOUT_A_VALUE.get(built_in)
            else:
                word = None if _built_in(_BUILT_IN_NOT_MEASURED, key) is not None else UNKNOWN_PROPERTY
            if word is not None:
                raise PropertyAbsentError(f"No value found for DOCPROPERTY {key}", word)
            raise FieldValueError(f"No value found for DOCPROPERTY {key}")
        if isinstance(value, bool):
            return "true" if value else "false"
        if isinstance(value, (str, int)):
            return str(value)
        if type(value).__name__ == "PropertiesProperty":
            content = value.content
            kind = type(content).__name__
            if kind == "Lpwstr":
                return content.value
            if kind in ("Filetime", "Date"):
                from docx4j_py.model.text.metadata import date_text

                return date_text(content.value)
            if (text := _typed_value(kind, content.value, self._package)) is not None:
                return text
            raise FieldFormattingError(f"{key}: a custom property of type {kind}")
        if hasattr(value, "to_string"):
            return value.to_string()
        raise FieldFormattingError(f"{key}: no conversion of {type(value).__name__} to text")


class DocVariableResolver:
    """The settings' ``w:docVars``. docx4j ``DocVariableResolver``."""

    __slots__ = ("variables",)

    def __init__(self, package: Any) -> None:
        """A resolver over a package's settings."""
        main = getattr(package, "main_document_part", None)
        settings = _contents(getattr(main, "document_settings_part", None) if main is not None else None)
        doc_vars = getattr(settings, "doc_vars", None) if settings is not None else None
        self.variables = {v.name: v.val for v in getattr(doc_vars, "doc_var", None) or () if v.name is not None}

    def value(self, key: str) -> str:
        """A variable's value.

        Raises:
            FieldValueError: no such variable.
        """
        value = self.variables.get(key)
        if value is None:
            raise FieldValueError(f"No value found for DOCVARIABLE {key}")
        return value
