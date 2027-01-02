"""Field results computed under ``fields: update`` (WD REQ-506). CR-011 section 6; CR-025 Phase B.

docx4j's ``org.docx4j.model.text.FieldValues`` at ``c3e9920e5``: in the walk,
and so without a copy of the package, only the fields that need neither layout
nor external access, through the evaluators by name
(:mod:`docx4j_py.model.fields.evaluators`, docx4j's ``FieldEvaluators``, its
CR-067) with this walk's :class:`~docx4j_py.model.fields.FieldContext`:

* ``DOCPROPERTY`` (core, application and custom properties) and ``DOCVARIABLE``;
* the core-property fields ``AUTHOR``, ``TITLE``, ``SUBJECT``, ``KEYWORDS``,
  ``COMMENTS``, ``LASTSAVEDBY`` and ``REVNUM`` (one given a text argument gives
  that text, as Word sets the property), and ``CREATEDATE`` and ``SAVEDATE``,
  the property's instant to the minute in the package's zone
  (``pkg.date_time_zone``, else the process's), in the document's language's
  own short form where the field has no ``\\@`` (``2/3/2024 3:05:00 PM``,
  ``03.02.2024 15:05:00``);
* ``SEQ``, counted in reading order (``\\r``, ``\\c`` and ``\\h`` honoured;
  ``\\s`` not);
* ``REF`` to a bookmark, its text in the view (with ``\\n``, ``\\r``, ``\\w``,
  ``\\p`` or ``\\f``, which need numbering or layout, it keeps its cached
  result);
* ``QUOTE``, its argument, empty where it has none;
* since docx4j CR-067 phase 1: ``INFO`` as the field it names (where that is
  one of these), ``SECTION`` (the main story's, counted at the walk),
  ``NOTEREF`` (the number of the note whose reference the bookmark holds),
  ``USERNAME``, ``USERINITIALS`` and ``USERADDRESS`` where the caller supplies
  the user (``TextOptions(field_user=...)``; never by default, as docx4j's
  extraction has none).

Nothing else (``FORMTEXT`` is the walk's, from its form field data): not
``MERGEFIELD`` (no data is supplied), ``DATE``, ``TIME``, ``PRINTDATE`` (a
"now" would make the text change with the clock; CR-025 D14), the layout fields
or the external ones, and never a field with ``w:fldLock``. A field whose
value cannot be found keeps its cached result, and so does one that would be a
number in the words of another language than English (CR-053). A ``\\*`` switch
changes letters, and a ``\\@`` picture names months and days, by the language
of the field's own runs. What only a write-back shows
is not here: a ``REF``'s result in the bookmark's formatting, ``NOTEREF \\f``'s
character style, ``\\h``'s hyperlink.

A property field whose property has no value (CR-034 Phase A, docx4j
``6e6483a0f``; the WD's NOTE of 7 November 2026 to 0.72 (4)) reads as Word
reads it, the part gone or holding nothing for it alike: ``TITLE``,
``SUBJECT``, ``KEYWORDS``, ``COMMENTS``, ``LASTSAVEDBY`` and ``INFO`` of them
empty; ``DOCPROPERTY`` of those, of Author and of a name that is no property
Word's "Error! Unknown document property name."; ``DOCPROPERTY`` Company,
Manager, HyperlinkBase, LastSavedTime and LastPrinted empty; ``REVNUM`` and
``DOCPROPERTY RevisionNumber`` ``1``, ``DOCPROPERTY TotalEditingTime`` ``0``;
no switch applied to it (Q4). ``AUTHOR``, the date fields and Word's own
values keep their cached result: an extractor has no user or clock
(REQ-506). A properties part whose content can't be read is read as absent,
and :attr:`FieldValues.unreadable_parts` names it for the walk's
``part.not_read`` (REQ-801).
"""

from __future__ import annotations

from collections.abc import Callable
from typing import Any

__all__ = ["COMPUTED", "FieldValues"]

#: The names computed here: the WD's set, which docx4j CR-067's phases widen through the WD (docx4j ``COMPUTED``).
COMPUTED: frozenset[str] = frozenset(
    {
        "DOCPROPERTY",
        "DOCVARIABLE",
        "SEQ",
        "REF",
        "QUOTE",
        "AUTHOR",
        "TITLE",
        "SUBJECT",
        "COMMENTS",
        "LASTSAVEDBY",
        "REVNUM",
        "CREATEDATE",
        "SAVEDATE",
        "KEYWORDS",
        # docx4j CR-067 phase 1
        "INFO",
        "SECTION",
        "NOTEREF",
        "USERNAME",
        "USERINITIALS",
        "USERADDRESS",
    }
)


class FieldValues:
    """The computed results of one reading: its context, with its sequences and its bookmarks' text."""

    __slots__ = ("context",)

    def __init__(self, package: Any, *, document: Any = None, user: Any = None) -> None:
        """A reader over a package; `document` is the ``w:document`` the walk reads, `user` the user fields' user."""
        from docx4j_py.model.fields.context import FieldContext

        #: This reading's context (docx4j ``FieldContext.of(pkg)``), or None with no package.
        self.context: Any = (
            None if package is None else FieldContext(package, user=user, document=document, computes=COMPUTED)
        )

    @property
    def bookmarks(self) -> dict[str, str]:
        """Bookmarks' text by name (lower case): from a first reading, then as this one reads them."""
        return self.context.bookmarks if self.context is not None else {}

    @property
    def sequences(self) -> dict[str, int]:
        """``SEQ`` counters by identifier (upper case), this reading's."""
        return self.context.sequences if self.context is not None else {}

    @property
    def unreadable_parts(self) -> list[Any]:
        """The properties parts a field read and could not, in the order met; empty where no property was asked."""
        context = self.context
        properties = getattr(context, "_properties", None) if context is not None else None
        return properties.unreadable_parts if properties is not None else []

    def compute(
        self, instr: str | None, section: int | None = None, language: Callable[[], str | None] | None = None
    ) -> str | None:
        """A field's computed result, or None to keep its cached one.

        `section` is the main story's (from 1), or None; `language` gives the
        language of the field's own runs, asked only where a ``\\*`` or ``\\@``
        switch may go by it (CR-053).
        """
        from docx4j_py.model.fields import FieldInstruction, apply_formatting_switch
        from docx4j_py.model.fields import evaluators as registry
        from docx4j_py.model.fields.formatting import FieldValueError, PropertyAbsentError

        context = self.context
        if context is None or instr is None:
            return None
        context.section = section
        instruction = FieldInstruction(instr)
        name = instruction.name
        if name is None or name not in COMPUTED:
            return None
        evaluator = registry.get(name)
        if evaluator is None:
            return None
        by_language = instruction.has_switch("\\*") or instruction.has_switch("\\@")
        context.language = language() if language is not None and by_language else None
        try:
            value = evaluator(instruction, context)
        except PropertyAbsentError as absent:
            return absent.result  # as Word reads it, no switch on it (CR-034 section 11.2, Q4)
        except Exception:  # noqa: BLE001 - a field whose value cannot be found keeps its cached result
            return None
        if value is None or registry.formats_itself(instruction):
            return value
        try:
            return apply_formatting_switch(context.package, instruction, value, context.language)
        except FieldValueError:
            return None  # a number in the words of a language not known here keeps its cached result
        except Exception:  # noqa: BLE001 - a switch docx4j refuses leaves the value as it is
            return value
