"""The field evaluators by name, and the one way to evaluate a field through them. CR-025 Phase B, D5.

docx4j's ``org.docx4j.model.fields.FieldEvaluators`` at ``c3e9920e5`` (its CR-067
D1, phase 1): an evaluator's result with the formatting switches applied, or
None where the field keeps its cached result (docx4j's D5). A caller may
:func:`register` one of its own, for a field this does not compute or to
replace one it does::

    from docx4j_py.model.fields import FieldContext, FieldUser, evaluate

    context = FieldContext(pkg, user=FieldUser("Jo", "J"))
    evaluate(" USERNAME \\\\* Upper ", context)       # 'JO'
    evaluate(" CREATEDATE ", context)                # '2/3/2024 3:05:00 PM', in the package's zone

Registered here, as docx4j registers them:

* ``DOCPROPERTY`` and ``DOCVARIABLE``; since CR-034 Phase A, ``DOCPROPERTY``
  of a built-in date (CreateTime, LastSavedTime, LastPrinted) with a ``\\@``
  picture reads the instant as ``CREATEDATE`` reads its own, to the minute in
  the context's zone, the picture applied (section 11.4, Q9); since CR-053
  (section 3.6) with none it is ``12/8/2027 4:04 PM``, and a custom property
  that is a date is its day there, ``12/8/2027`` or in its picture;
* the document-information fields ``AUTHOR``, ``COMMENTS``, ``KEYWORDS``,
  ``LASTSAVEDBY``, ``SUBJECT``, ``TITLE`` and ``REVNUM`` (one given a text
  argument shows that text, as Word sets the property from it);
* ``CREATEDATE`` and ``SAVEDATE``: the core property's instant, to the
  minute, in the context's zone; with ``\\@`` its picture, without one Word's
  default, the short date and the long time (``2/3/2024 3:05:00 PM``,
  measured in Word 365, docx4j CR-067 section 11.3); a date alone or a time
  with no offset UTC, as Word reads them (CR-025 D8, D9 as Phase B2 made it;
  docx4j's D13); the ``\\*`` switches of these and of the clock's fields are
  applied since CR-053, a number format only to a date with a picture;
* ``SEQ`` (counted in the context's pass; ``\\r``, ``\\c``, ``\\h``; not
  ``\\s``); ``REF`` to a bookmark the context has read (with ``\\n``,
  ``\\r``, ``\\w``, ``\\p`` or ``\\f``, which need numbering or layout, the
  cached result); ``QUOTE`` (no argument is empty, measured);
* ``DATE`` and ``TIME`` at the context's clock in its zone; ``PRINTDATE`` as
  ``cp:lastPrinted``, as ``CREATEDATE`` reads its property, the cached result
  where the document was never printed (docx4j's D14, CR-025 section 13.10);
* ``INFO <name>`` as the field it names, where the context's consumer
  evaluates that field (CR-025 D12), a property with no value passed on as
  that field's (docx4j ``evaluateOrAbsent``); ``SECTION`` where the context says which;
  ``NOTEREF`` to a bookmark on a note reference; ``USERNAME``,
  ``USERINITIALS`` and ``USERADDRESS`` from the context's user.

Not here: ``MERGEFIELD``, ``FORMTEXT``, the layout fields (``PAGE``,
``NUMPAGES``, ``PAGEREF``, ``STYLEREF``, ``TOC``) and the external ones.

A property with no value (CR-034 Phase A, docx4j ``6e6483a0f``): the resolver
raises :class:`~docx4j_py.model.fields.formatting.PropertyAbsentError` with
Word's result where Word shows one of its own; the document-information
fields carry ``""`` for it (``REVNUM`` its ``"1"``; ``AUTHOR`` keeps the cached
result, as Word shows its user), and a date field keeps the cached result.
:func:`evaluate` turns it into None, the cached result (docx4j's D5), so Word's
result reaches only the text model, whose ``fields: update`` shows it.
"""

from __future__ import annotations

import datetime
import re
import threading
from collections.abc import Callable
from typing import Any

from docx4j_py.model.fields.formatting import (
    FieldFormattingError,
    FieldValueError,
    PropertyAbsentError,
    apply_formatting_switch,
    apply_switches_to_date,
    convert_date_pattern,
    find_first_switch_value,
    format_date,
    uses_date_names,
)
from docx4j_py.model.fields.instruction import FieldInstruction
from docx4j_py.model.java_text import simple_date_format
from docx4j_py.model.letter_case import primary_language_of

__all__ = ["DOC_INFO", "Evaluator", "evaluate", "formats_itself", "get", "has", "names", "register"]

#: An evaluator: the field's result, or None to keep its cached one.
Evaluator = Callable[[FieldInstruction, Any], "str | None"]
#: Whether an evaluator reads its own switches: always (True), never (False), or by the instruction.
FormatsItself = bool | Callable[[FieldInstruction], bool]

#: The document-information fields and the property each shows, as ``DOCPROPERTY`` names it (docx4j ``DOC_INFO``).
DOC_INFO: dict[str, str] = {
    "AUTHOR": "Author",
    "COMMENTS": "Comments",
    "KEYWORDS": "Keywords",
    "LASTSAVEDBY": "LastSavedBy",
    "SUBJECT": "Subject",
    "TITLE": "Title",
    "REVNUM": "RevisionNumber",
    "CREATEDATE": "CreateTime",
    "SAVEDATE": "LastSavedTime",
}

_REF_UNSUPPORTED = frozenset({"\\n", "\\r", "\\w", "\\p", "\\f"})

_REGISTRY: dict[str, tuple[Evaluator, FormatsItself]] = {}
_LOCK = threading.Lock()


def register(name: str, evaluator: Evaluator, *, formats_itself: FormatsItself = False) -> None:
    """Register (or replace) the evaluator for a field name, in any case.

    `formats_itself`: the evaluator reads its own switches (the date fields'
    ``\\@``), so :func:`evaluate` applies none after it; or a test of the
    instruction saying whether it does (``DOCPROPERTY``'s, a built-in date
    with a picture).
    """
    if not name or evaluator is None:
        raise ValueError("a name and an evaluator")
    with _LOCK:
        _REGISTRY[name.upper()] = (evaluator, formats_itself)


def get(name: str | None) -> Evaluator | None:
    """The evaluator for the field name, or None."""
    entry = _REGISTRY.get(name.upper()) if name else None
    return entry[0] if entry is not None else None


def formats_itself(field: str | FieldInstruction | None) -> bool:
    """Whether the evaluator reads its own switches: for a name, whether it always does; for an instruction, for it.

    ``DOCPROPERTY`` reads its own only for a built-in date with a ``\\@``
    picture, so ``formats_itself("DOCPROPERTY")`` is False and
    ``formats_itself(FieldInstruction(' DOCPROPERTY CreateTime \\@ "yyyy" '))``
    True.
    """
    instruction = field if isinstance(field, FieldInstruction) else None
    name = instruction.name if instruction is not None else field
    entry = _REGISTRY.get(name.upper()) if name else None
    if entry is None:
        return False
    test = entry[1]
    if isinstance(test, bool):
        return test
    return instruction is not None and bool(test(instruction))


def has(name: str | None) -> bool:
    """Whether a field of that name is evaluated here."""
    return get(name) is not None


def names() -> frozenset[str]:
    """The names evaluated here, upper case."""
    return frozenset(_REGISTRY)


def evaluate(instruction: FieldInstruction | str | None, context: Any) -> str | None:
    """The field's result as it is to be shown, or None where it keeps its cached result.

    None for no evaluator of its name, or an evaluator that could not compute
    it (a property that does not exist, a bookmark not read). The switches
    are applied after the evaluator, unless it formats itself. A property
    with no value is None too, where the text model shows Word's result
    (docx4j's D5; CR-034 Phase A): what this returns may be written into a
    document, and Word's error text must not be.

    Raises:
        FieldFormattingError: a picture docx4j refuses (``\\# x#.#x``), as
            docx4j's ``FormattingSwitchHelper`` throws it.
    """
    try:
        return _evaluate_or_absent(instruction, context)
    except PropertyAbsentError:
        return None  # D5


def _evaluate_or_absent(instruction: FieldInstruction | str | None, context: Any) -> str | None:
    """:func:`evaluate`, with a property that has no value left for the caller. docx4j ``evaluateOrAbsent``.

    Raises:
        PropertyAbsentError: the field shows a property with no value, and Word shows a result of its own.
        FieldFormattingError: as :func:`evaluate`.
    """
    if instruction is None or context is None:
        return None
    if not isinstance(instruction, FieldInstruction):
        instruction = FieldInstruction(instruction)
    entry = _REGISTRY.get(instruction.name or "")
    if entry is None:
        return None
    evaluator = entry[0]
    try:
        value = evaluator(instruction, context)
    except (FieldFormattingError, PropertyAbsentError):
        raise
    except FieldValueError:
        return None
    except Exception:  # noqa: BLE001 - a field whose value cannot be found keeps its cached result
        return None
    if value is None or formats_itself(instruction):
        return value
    try:
        return apply_formatting_switch(context.package, instruction, value, context.language)
    except FieldValueError:
        return None  # a number in the words of a language not known here: the cached result


# ---------------------------------------------------------------------------
# the evaluators
# ---------------------------------------------------------------------------


def _doc_property(instruction: FieldInstruction, context: Any) -> str | None:
    from docx4j_py.model.fields.resolvers import built_in_date

    key = instruction.argument
    if key is None:
        return None
    value = context.properties().value(key)
    if _dated_picture(instruction):
        # a built-in date with a picture: the instant, as CREATEDATE reads its own (CR-034 section 11.4)
        return _instant_shown(instruction, context, value)
    if built_in_date(key):
        clock = _property_clock(value, context)
        return simple_date_format("M/d/yyyy h:mm a", clock) if clock is not None else value
    return _custom_date_shown(instruction, context, key) or value


def _property_clock(value: str | None, context: Any) -> datetime.datetime | None:
    """A property's instant, to the minute, on the clock of the context's zone; None where it is no date."""
    from docx4j_py.model.dates import to_the_minute, wall_clock
    from docx4j_py.model.fields.sources import parse_w3cdtf

    when = parse_w3cdtf(value)
    return wall_clock(to_the_minute(when), context.zone) if when is not None else None


def _custom_date_shown(instruction: FieldInstruction, context: Any, key: str) -> str | None:
    """A custom property that is a date, as its day; None for any other. CR-053 section 3.6.

    Word has no time in one: the day is the one it falls on where Word runs, here
    in the context's zone, and a picture's hours are 00 (docx4j-core-ts's round
    ``core-ts-japanese-2``). With a ``\\@`` picture it is given as ``yyyy-MM-dd``,
    for the switches to write; with none as ``M/d/yyyy``, where Word goes by its
    computer's own short date.

    Raises:
        FieldValueError: a picture that names a month or a weekday where the field's language isn't English, or one with no
            part of a date in it: the field keeps its stored result, as it does where the picture can't be written.
    """
    from docx4j_py.model.fields.sources import parse_w3cdtf

    value = context.properties().custom_date(key)
    clock = _property_clock(value, context)
    if value is None or clock is None:
        return None
    if "T" not in value.upper():  # a vt:date is a day already, in no zone
        clock = parse_w3cdtf(value) or clock
    day = datetime.datetime(clock.year, clock.month, clock.day)  # noqa: DTZ001 - a day, in no zone
    picture = find_first_switch_value("\\@", instruction.parameters, True)
    if not picture:
        return simple_date_format("M/d/yyyy", day)
    if not re.search("[dDmMyYhHsS]", re.sub("'[^']*'", "", picture)):
        raise FieldValueError(f"no part of a date in {picture!r}")
    if uses_date_names(picture) and primary_language_of(context.language or "en") != "en":
        raise FieldValueError(f"{picture!r} names a month or a day in {context.language}")
    simple_date_format(convert_date_pattern(picture), day)  # one that can't be written raises here
    return f"{day:%Y-%m-%d}" if day.year > 999 else None


def _dated_picture(instruction: FieldInstruction) -> bool:
    """``DOCPROPERTY`` of a built-in date with a ``\\@`` picture, which its evaluator formats itself (Q9).

    A ``\\@`` with no picture is left to the switches, as before: Word's
    "Error! Switch argument not specified.".
    """
    from docx4j_py.model.fields.resolvers import built_in_date

    return built_in_date(instruction.argument) and bool(find_first_switch_value("\\@", instruction.parameters, True))


def _doc_variable(instruction: FieldInstruction, context: Any) -> str | None:
    key = instruction.argument
    return None if key is None else context.variables().value(key)


def _doc_info(name: str, property_name: str) -> Evaluator:
    def evaluator(instruction: FieldInstruction, context: Any) -> str | None:
        argument = instruction.argument
        if argument is not None:
            return argument  # AUTHOR "Jo": Word sets the property from it, and shows it
        try:
            return context.properties().value(property_name)
        except PropertyAbsentError as absent:
            if name == "AUTHOR":
                raise FieldValueError(str(absent)) from None  # Word's user: the cached result, as USERNAME's
            if name == "REVNUM":
                raise  # 1, as DOCPROPERTY RevisionNumber
            # empty, where DOCPROPERTY of the same property is Word's error (docx4j 6e6483a0f)
            raise PropertyAbsentError(str(absent), "") from None

    return evaluator


def _sequence(instruction: FieldInstruction, context: Any) -> str | None:
    identifier = instruction.argument
    if identifier is None:
        return None
    key = identifier.upper()
    n = context.sequences.get(key, 0)
    parameters = instruction.parameters
    reset = instruction.switch_value("\\r") if instruction.has_switch("\\r") else None
    if reset:
        try:
            n = int(reset.strip())
        except ValueError:
            return None
    elif "\\c" not in parameters:
        n += 1
    context.sequences[key] = n
    if "\\h" in parameters:
        return ""
    return str(n)


def _ref(instruction: FieldInstruction, context: Any) -> str | None:
    bookmark = instruction.argument
    if bookmark is None:
        return None
    if any(p.lower() in _REF_UNSUPPORTED for p in instruction.parameters):
        return None
    return context.bookmarks.get(bookmark.lower())


def _quote(instruction: FieldInstruction, context: Any) -> str | None:
    # no argument: empty, as Word 365 shows it (docx4j CR-067 section 11.3, case 12)
    argument = instruction.argument
    return "" if argument is None else argument


def _clock_date(instruction: FieldInstruction, context: Any) -> str | None:
    from docx4j_py.model.dates import wall_clock

    shown = format_date(instruction, wall_clock(context.now(), context.zone))
    return apply_switches_to_date(context.package, instruction, shown, context.language)


#: Word's default for ``CREATEDATE`` and ``SAVEDATE`` with no ``\\@``: the short date and the long time, US English.
WORD_DEFAULT_DATE_TIME = "M/d/yyyy h:mm:ss a"


def _instant_shown(instruction: FieldInstruction, context: Any, value: str | None) -> str | None:
    """A core property's instant (:func:`~docx4j_py.model.fields.sources.parse_w3cdtf`), cut to the minute and
    shown in the context's zone: in the field's ``\\@`` picture, else Word's default, its ``\\*`` switches applied; None
    where it is no date."""
    # to the minute, as Word reads a file's time (04:05:06Z shows as :05:00), then the zone (D12)
    clock = _property_clock(value, context)
    if clock is None:
        return None
    if instruction.has_switch("\\@"):
        shown = format_date(instruction, clock)
    else:
        shown = simple_date_format(WORD_DEFAULT_DATE_TIME, clock)
    return apply_switches_to_date(context.package, instruction, shown, context.language)


def _core_date(property_name: str) -> Evaluator:
    """``CREATEDATE``, ``SAVEDATE`` and ``PRINTDATE``: docx4j's ``CoreDate`` (CR-025 D8; ``PRINTDATE`` its D14).

    The core property is an instant (:func:`~docx4j_py.model.fields.sources.parse_w3cdtf`:
    a value with no offset, or a date alone, is UTC, as Word reads it; docx4j's
    D13, CR-025 Phase B2), cut to the minute and shown in the context's zone.
    A property with no value is the cached result: Word shows its zero date or
    its clock there, which an extractor hasn't (docx4j ``6e6483a0f``, WD REQ-506).
    """

    def evaluator(instruction: FieldInstruction, context: Any) -> str | None:
        try:
            value = context.properties().value(property_name)
        except PropertyAbsentError:
            return None  # Word's zero date in its locale, or the clock: the cached result
        return _instant_shown(instruction, context, value)

    return evaluator


def _info(instruction: FieldInstruction, context: Any) -> str | None:
    # INFO <name> [switches]: the named document-information field itself
    text = instruction.parameter_text
    if instruction.argument is None or text is None:
        return None
    named = FieldInstruction(text)
    if named.name is None or named.name == "INFO" or not has(named.name):
        return None
    evaluates = getattr(context, "evaluates", None)
    if evaluates is not None and not evaluates(named.name):
        return None  # only a field the consumer computes (CR-025 D12; docx4j asks the whole registry)
    return _evaluate_or_absent(named, context)  # an absent property as the field it names, for the text model


def _section(instruction: FieldInstruction, context: Any) -> str | None:
    section = getattr(context, "section", None)
    return None if section is None else str(section)


def _note_ref(instruction: FieldInstruction, context: Any) -> str | None:
    bookmark = instruction.argument
    return None if bookmark is None else context.note_numbers().get(bookmark.lower())


def _user_name(instruction: FieldInstruction, context: Any) -> str | None:
    user = context.user
    return None if user is None else user.name


def _user_initials(instruction: FieldInstruction, context: Any) -> str | None:
    # a user supplied without initials or an address shows them empty, as Word shows a blank one
    user = context.user
    return None if user is None else (user.initials or "")


def _user_address(instruction: FieldInstruction, context: Any) -> str | None:
    user = context.user
    return None if user is None else (user.address or "")


register("DOCPROPERTY", _doc_property, formats_itself=_dated_picture)
register("DOCVARIABLE", _doc_variable)
for _name, _property in DOC_INFO.items():
    register(_name, _doc_info(_name, _property))
register("SEQ", _sequence)
register("REF", _ref)
register("QUOTE", _quote)
register("DATE", _clock_date, formats_itself=True)
register("TIME", _clock_date, formats_itself=True)
# tier 1 (docx4j CR-067 phase 1): CREATEDATE and SAVEDATE replace the document-information rule
register("CREATEDATE", _core_date("CreateTime"), formats_itself=True)
register("SAVEDATE", _core_date("LastSavedTime"), formats_itself=True)
# docx4j CR-067 D14 (c58e36e64): PRINTDATE on F9 is cp:lastPrinted, not the clock (CR-025 section 13.10 item 1)
register("PRINTDATE", _core_date("LastPrinted"), formats_itself=True)
register("INFO", _info, formats_itself=True)  # the field it names has its switches applied already
register("SECTION", _section)
register("NOTEREF", _note_ref)
register("USERNAME", _user_name)
register("USERINITIALS", _user_initials)
register("USERADDRESS", _user_address)
del _name, _property
