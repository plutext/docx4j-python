"""A field's instruction and its formatting switches. CR-011 section 6, risk 5.

docx4j's ``FldSimpleModel``, ``FormattingSwitchHelper``,
``DateFormatInferencer`` and ``NumberExtractor`` at ``198d015a3``, ported for
what ``fields: update`` computes (WD REQ-506); since CR-025 Phase B,
``FldSimpleModel`` a subclass of docx4j's ``FieldInstruction``
(:mod:`~docx4j_py.model.fields.instruction`, ``c3e9920e5``) and
:func:`format_date` its ``formatDate(instruction, date, lang, zone)`` for a
date field's instant. The switches, in docx4j's order:

* ``\\@`` (date and time): a value in one of the formats docx4j infers
  (international day-first, ISO 8601, ``dd MMM yyyy`` ...) written in Word's
  pattern, in the names of the field's own language
  (:mod:`~docx4j_py.model.fields.word_dates`, CR-053), the pattern converted to Java's (``MMMM``, ``dddd``, ``h``/``H``, ``am/pm``,
  ``'text'``; ``h`` 1 to 12, as Word 365 showed it, docx4j ``9b9d053cb``); a value
  it cannot infer is left as it is;
* ``\\#`` (number), where the value is no date: Word's picture (:func:`_format_number`),
  in the document's symbols, applied to what the text is worth
  (:func:`worth_of`), so ``€180,000.00 EUR`` is a number and ``3 and 4`` is 7;
  a text with no number is left as it is, and a picture docx4j refuses (two
  points, Word's anomalous fraction-only results) raises
  :class:`FieldFormattingError`, and the caller keeps the value;
* ``\\*`` (general), every one in order since CR-053, as docx4j-core-ts applies
  them: ``Caps``, ``FirstCap``, ``Upper`` and ``Lower`` by the language of the
  field's own runs, each on what the one before it gave; and the number formats
  (``Arabic``, ``ArabicDash``, ``Roman``, ``Alphabetic``, ``Hex``, ``CardText``,
  ``OrdText``, ``Ordinal``, ``DollarText``) on the field's own number, a text's
  worked out as a formula (:func:`worth_of`). Any other (``MERGEFORMAT``) leaves
  the value. A ``\\@`` or ``\\#`` after a ``\\*`` is Word's "Error! Picture switch
  must be first formatting switch.".

An empty ``\\@`` or ``\\#`` argument is Word's ``Error! Switch argument not
specified.``. What Java's date formats here do not take raises, and the caller
keeps the value.
"""

from __future__ import annotations

import datetime
import re
import unicodedata
from collections.abc import Callable
from decimal import Decimal
from fractions import Fraction
from typing import Any, NamedTuple

from docx4j_py.model.fields.date_texts import is_date_text
from docx4j_py.model.fields.instruction import (
    MERGEFORMAT,
    FieldInstruction,
    split_parameters,
)
from docx4j_py.model.fields.word_dates import date_in_picture, short_date
from docx4j_py.model.java_text import (
    MONTHS,
    UnsupportedFormat,
)
from docx4j_py.model.letter_case import (
    capitalised,
    lower_case,
    primary_language_of,
    title_case,
    upper_case,
)

__all__ = [
    "FieldFormattingError",
    "FieldValueError",
    "FldSimpleModel",
    "NumberSymbols",
    "PropertyAbsentError",
    "UnsupportedFormat",
    "apply_formatting_switch",
    "apply_switches_to_date",
    "convert_date_pattern",
    "date_in_word_picture",
    "determine_date_format",
    "extract_number",
    "find_first_switch_value",
    "format_date",
    "format_word_date",
    "split_parameters",
    "uses_date_names",
    "worth_of",
]

SWITCH_ARGUMENT_MISSING = "Error! Switch argument not specified."
#: Word's result where a field's ``\\@`` or ``\\#`` comes after a ``\\*``, ``\\* MERGEFORMAT`` among them.
PICTURE_FIRST = "Error! Picture switch must be first formatting switch."
#: Word's result for a number a ``\\*`` format has no form of.
NO_FORM = "Error! Number cannot be represented in specified format."


class FieldFormattingError(Exception):
    """A switch docx4j refuses to apply. docx4j ``FieldFormattingException``."""


class FieldValueError(Exception):
    """A field with no value to give. docx4j ``FieldValueException``."""


class PropertyAbsentError(FieldValueError):
    """A property field whose property has no value, its part gone or holding nothing for it alike.

    docx4j ``PropertyAbsentException`` (its CR-067 section 16, ``6e6483a0f``;
    CR-034 Phase A). A :class:`FieldValueError`, so that the public
    :func:`~docx4j_py.model.fields.evaluate` keeps the cached result, as
    docx4j's D5 has it; it carries what Word shows there, :attr:`result`, for
    the text model under ``fields: update`` to read, with no switch applied
    (WD 0.72 (4)'s NOTE of 7 November 2026).
    """

    def __init__(self, message: str, result: str) -> None:
        """An error saying why, and Word's result for the field."""
        super().__init__(message)
        #: What Word gives for the field: ``""``, ``"1"``, ``"0"`` or "Error! Unknown document property name.".
        self.result = result


# ---------------------------------------------------------------------------
# the instruction (docx4j FldSimpleModel)
# ---------------------------------------------------------------------------


class FldSimpleModel(FieldInstruction):
    """A field instruction: its name (upper case) and its parameters, a quoted one kept with its quotes.

    docx4j's ``FldSimpleModel``, which its CR-067 D2 deprecated in favour of
    ``FieldInstruction``; here a subclass of
    :class:`~docx4j_py.model.fields.instruction.FieldInstruction` that reads
    every instruction as it always did (``FieldInstructionTest``'s 31 shapes,
    ``tests/text/test_field_instruction.py``), with its own name for the text
    after the field's name, :attr:`parameter_string`. Kept, not deprecated
    with a warning: it is public in 0.2.0 (CR-025 D6).
    """

    __slots__ = ()

    @property
    def parameter_string(self) -> str | None:
        """The text after the name, trimmed, or None: :attr:`parameter_text`."""
        return self.parameter_text


def _find_switch(switch: str, start: int, parameters: list[str]) -> int:
    for i in range(start, len(parameters)):
        if parameters[i] == switch:
            return i
    return -1


def _switch_value(position: int, parameters: list[str]) -> str | None:
    value = parameters[position] if 0 <= position < len(parameters) else None
    if value is not None and len(value) > 1 and value[0] == '"' and value[-1] == '"':
        value = value[1:-1]
    if value and value[0] == "\\":
        return None  # a switch is no switch's value
    return value


def find_first_switch_value(switch: str, parameters: list[str], ignore_mergeformat: bool) -> str | None:
    """A switch's value: None where it is absent, ``""`` where it has none. docx4j ``findFirstSwitchValue``."""
    position = _find_switch(switch, 0, parameters)
    if position < 0:
        return None
    value = _switch_value(position + 1, parameters)
    if value == MERGEFORMAT and ignore_mergeformat:
        value = None
        position = _find_switch(switch, position + 1, parameters)
        if position > -1:
            value = _switch_value(position + 1, parameters)
    return "" if value is None else value


# ---------------------------------------------------------------------------
# dates: docx4j's DateFormatInferencer (its international formats) and SimpleDateFormat's parse
# ---------------------------------------------------------------------------

_DATE_FORMAT_REGEXPS = (
    (r"^\d{8}$", "yyyyMMdd"),
    (r"^\d{1,2}-\d{1,2}-\d{4}$", "dd-MM-yyyy"),
    (r"^\d{4}-\d{1,2}-\d{1,2}$", "yyyy-MM-dd"),
    (r"^\d{4}-\d{1,2}-\d{1,2}t\d{1,2}:\d{2}$", "yyyy-MM-dd'T'HH:mm"),
    (r"^\d{4}-\d{1,2}-\d{1,2}t\d{1,2}:\d{2}:\d{2}$", "yyyy-MM-dd'T'HH:mm:ss"),
    # a Z is no zone to Word in a text: its clock is written as it stands (core-ts-japanese-2, T0)
    (r"^\d{4}-\d{1,2}-\d{1,2}t\d{1,2}:\d{2}:\d{2}z$", "yyyy-MM-dd'T'HH:mm:ss"),
    (r"^\d{1,2}/\d{1,2}/\d{4}$", "dd/MM/yyyy"),
    (r"^\d{1,2}\s[a-z]{3}\s\d{4}$", "dd MMM yyyy"),
    (r"^\d{1,2}\s[a-z]{4,}\s\d{4}$", "dd MMMM yyyy"),
    (r"^\d{1,2}-\d{1,2}-\d{4}\s\d{1,2}:\d{2}$", "dd-MM-yyyy HH:mm"),
    (r"^\d{4}-\d{1,2}-\d{1,2}\s\d{1,2}:\d{2}$", "yyyy-MM-dd HH:mm"),
    (r"^\d{1,2}\s[a-z]{3}\s\d{4}\s\d{1,2}:\d{2}$", "dd MMM yyyy HH:mm"),
    (r"^\d{1,2}\s[a-z]{4,}\s\d{4}\s\d{1,2}:\d{2}$", "dd MMMM yyyy HH:mm"),
    (r"^\d{1,2}-\d{1,2}-\d{4}\s\d{1,2}:\d{2}:\d{2}$", "dd-MM-yyyy HH:mm:ss"),
    (r"^\d{4}-\d{1,2}-\d{1,2}\s\d{1,2}:\d{2}:\d{2}$", "yyyy-MM-dd HH:mm:ss"),
    (r"^\d{4}-\d{1,2}-\d{1,2}\s\d{1,2}:\d{2}:\d{2}\.\d{1,3}$", "yyyy-MM-dd HH:mm:ss.S"),
    (r"^\d{1,2}/\d{1,2}/\d{4}\s\d{1,2}:\d{2}:\d{2}$", "dd/MM/yyyy HH:mm:ss"),
    (r"^\d{1,2}\s[a-z]{3}\s\d{4}\s\d{1,2}:\d{2}:\d{2}$", "dd MMM yyyy HH:mm:ss"),
    (r"^\d{1,2}\s[a-z]{4,}\s\d{4}\s\d{1,2}:\d{2}:\d{2}$", "dd MMMM yyyy HH:mm:ss"),
)
_INFERENCE = tuple((re.compile(r, re.ASCII), f) for r, f in _DATE_FORMAT_REGEXPS)


def determine_date_format(value: str) -> str | None:
    """The ``SimpleDateFormat`` pattern a date's text is in; None for none (docx4j's international set)."""
    lowered = value.lower()
    for regex, pattern in _INFERENCE:
        if regex.match(lowered):
            return pattern
    return None


def _parse_date(value: str, pattern: str) -> datetime.datetime:
    """``SimpleDateFormat.parse``, leniently, for the patterns :func:`determine_date_format` gives.

    A number field takes every digit there is, but one that abuts another
    (``yyyyMMdd``) takes as many as its letters; a month name, either form.
    """
    fields: dict[str, int] = {}
    p = pattern.replace("'T'", "T")
    i = j = 0
    while i < len(p):
        c = p[i]
        run = i
        while run < len(p) and p[run] == c:
            run += 1
        count = run - i
        if c == "M" and count >= 3:
            found = re.match(r"[A-Za-z]+", value[j:])
            word = found.group(0).lower() if found else ""
            month = next((k for k, name in enumerate(MONTHS, 1) if word in (name.lower(), name[:3].lower())), None)
            if month is None:
                raise ValueError(f"no month in {value!r}")
            fields["M"] = month
            j += len(word)
        elif c in "yMdHmsS":
            abutting = run < len(p) and p[run] in "yMdHmsS"
            found = re.match(rf"\d{{{count}}}" if abutting else r"\d+", value[j:])
            if not found:
                raise ValueError(f"no number in {value!r}")
            fields[c] = int(found.group(0))
            j += len(found.group(0))
        elif c.isspace():
            while j < len(value) and value[j].isspace():
                j += 1
        elif j < len(value) and value[j].lower() == c.lower():
            j += 1
        else:
            raise ValueError(f"{value!r} is not in {pattern!r}")
        i = run if c in "yMdHmsS" else i + 1
    month = fields.get("M", 1) - 1
    start = datetime.datetime(fields.get("y", 1970) + month // 12, month % 12 + 1, 1)  # noqa: DTZ001 - no time zone
    return start + datetime.timedelta(
        days=fields.get("d", 1) - 1,
        hours=fields.get("H", 0),
        minutes=fields.get("m", 0),
        seconds=fields.get("s", 0),
        milliseconds=fields.get("S", 0),
    )


def convert_date_pattern(word: str | None) -> str:
    """Word's date and time pattern as Java's. docx4j ``FormattingSwitchHelper.convertDatePattern``.

    But a letter that stands on both sides of a quoted text is kept, where
    docx4j's loses the second: ``dddd', den 'd. MMMM`` had no day.
    """
    out: list[str] = []
    start = -1
    last = "\0"
    quoted = False
    i = 0
    text = word or ""
    while i < len(text):
        c = text[i]
        if c == "'":
            if quoted:
                out.append(text[start:i])  # the closing quote left out
                k = i + 1
                while k < len(text) and text[k] == " ":
                    out.append(" ")
                    k += 1
                out.append("'")
                i = k - 1
                quoted = False
                start = -1
                last = "\0"  # the letter before the quote may come again after it: dddd', den 'd
            else:
                if start > -1:
                    out.append(_date_item(text[start:i]))
                quoted = True
                start = i
        elif not quoted:
            if last != c:
                if start > -1:
                    out.append(_date_item(text[start:i]))
                start = i
                last = c
            if c in "aA" and _is_am_pm(text, i):
                out.append("a")
                i += 4
                last = "\0"
                start = -1
        i += 1
    if start > -1:
        out.append(_date_item(text[start:]))
    return "".join(out)


_DATE_ITEMS = {
    "M": "M", "MM": "MM", "MMM": "MMM", "MMMM": "MMMM",
    "d": "d", "D": "d", "dd": "dd", "DD": "dd", "ddd": "EEE", "DDD": "EEE", "dddd": "EEEE", "DDDD": "EEEE",
    "Y": "y", "yy": "yy", "YY": "yy", "yyyy": "yyyy", "YYYY": "yyyy",
    "h": "h", "H": "H", "hh": "hh", "HH": "HH",
    "m": "m", "mm": "mm", "s": "s", "ss": "ss",
}  # fmt: skip


def _date_item(item: str) -> str:
    return _DATE_ITEMS.get(item, item)


def _is_am_pm(text: str, i: int) -> bool:
    return (
        i + 4 < len(text)
        and text[i + 1] in "mM"
        and text[i + 2] == "/"
        and text[i + 3] in "pP"
        and text[i + 4] in "mM"
    )


#: The languages a date control is written in English for, where a field is written in their own.
_ENGLISH_IN_A_CONTROL = frozenset({"ja", "ko", "zh", "ii"})


def format_word_date(picture: str, when: datetime.datetime, lang: str | None = None) -> str:
    """A date control's date in its ``w:dateFormat``, as Word writes it in a language. docx4j ``formatDate(String, Date, String)``.

    A DATE field's ``\\@`` switch and a date control's ``w:dateFormat`` are one
    language (ECMA-376 17.16.4.1 and 17.5.2.9; docx4j CR-058 D1), and so are
    their names and punctuation (:func:`date_in_word_picture`), but that a
    control in Japanese, Korean, Chinese or Yi is in English, as in Word
    (docx4j-core-ts CR-042 section 13.1; CR-053 section 3.8). `lang` is a
    ``w:lid`` or ``w:lang`` tag; none is US English.

    Raises:
        UnsupportedFormat, FieldValueError: as :func:`date_in_word_picture`.
    """
    return date_in_word_picture(picture, when, "en-US" if primary_language_of(lang) in _ENGLISH_IN_A_CONTROL else lang)


#: What of a Java pattern writes a name: a month's, a weekday's, AM or PM's, quoted text aside.
_NAMED = re.compile(r"M{3,}|E|a")
_QUOTED = re.compile(r"'[^']*'?")


def uses_date_names(picture: str) -> bool:
    """Whether a picture writes a name at all, so whether its language's names matter (CR-014 Q10)."""
    return _NAMED.search(_QUOTED.sub("", convert_date_pattern(picture))) is not None


#: The letters of a Word picture that are written here.
_WORDS_OWN = re.compile("[aA][mM]/[pP][mM]|[dDmMyYhHs]")


def date_in_word_picture(picture: str, when: datetime.datetime, lang: str | None = None) -> str:
    """A date in a field's ``\\@`` picture, in the names and punctuation Word has for a language. CR-053 section 3.7.

    `lang` is the language of the field's own runs; none is US English.

    Raises:
        UnsupportedFormat: a letter of the picture that isn't written here.
        FieldValueError: a picture in another script with no part of a date in it, Thai Word's ``\u0e27 \u0e14\u0e14\u0e14\u0e14``,
            which is a date where it was written: the field keeps its stored result.
    """
    unquoted = _QUOTED.sub("", picture)
    if not re.search("[dDmMyYhHsS]", unquoted) and any(c.isalpha() and not c.isascii() for c in unquoted):
        raise FieldValueError(f"no part of a date in {picture!r}")
    if other := re.search("[A-Za-z]", _WORDS_OWN.sub("", unquoted)):  # an East Asian part, E or aaa, is no E or a of Java's
        raise UnsupportedFormat(f"{picture!r}: the letter {other[0]!r}")
    return date_in_picture(convert_date_pattern(picture), when, lang)


def format_date(instruction: FieldInstruction, when: datetime.datetime, lang: str | None = None) -> str:
    """A date field's wall-clock time in its ``\\@`` picture, or the field's default where it has none.

    `when` is the wall clock, the zone already applied. Both go by `lang`, the
    language of the field's own runs (:func:`date_in_word_picture`; none is US
    English). With no picture, or ``\\@`` with no value, a field whose name holds
    ``DATE`` is the language's short date, ``01.01.2027``, and any other
    ``h:mm am/pm``, as Word writes ``DATE`` and ``TIME`` (docx4j-core-ts CR-042
    section 9.3; CR-053 section 3.7). docx4j's are Java's short forms.

    Raises:
        UnsupportedFormat, FieldValueError: as :func:`date_in_word_picture`.
    """
    picture = find_first_switch_value("\\@", instruction.parameters, True)
    if picture:
        return date_in_word_picture(picture, when, lang)
    if "DATE" in (instruction.name or ""):
        return short_date(when, lang)
    return date_in_picture("h:mm a", when, lang)


# ---------------------------------------------------------------------------
# numbers: docx4j's NumberExtractor, and what a text is worth
# ---------------------------------------------------------------------------

_NUMBER_IN_TEXT = re.compile(r"([\+-]?(\.\d+))|([\+-]?[0](\.\d+))|([\+-]?(\d+)(\.\d*)?)")


def extract_number(value: str, decimal_symbol: str | None = None) -> str:
    """The first number in a text, its grouping separators taken out; the text where there is none. docx4j ``NumberExtractor``."""
    symbol = decimal_symbol or "."
    prepared = value.replace(",", "")
    if symbol != ".":
        prepared = prepared.replace(symbol, ".")
    found = _NUMBER_IN_TEXT.search(prepared)
    return found.group(0) if found else value


class NumberSymbols(NamedTuple):
    """The decimal symbol and the group separator a document's numbers use. docx4j ``Formula.Symbols``, core-ts ``NumberSymbols``."""

    decimal: str = "."
    grouping: str = ","

    @classmethod
    def of(cls, package: Any) -> NumberSymbols:
        """A document's: ``w:decimalSymbol`` where it is one character, else ``.``; the group separator the other of ``.`` and ``,``."""
        decimal = _decimal_symbol(package)
        if decimal is None or len(decimal) != 1:
            decimal = "."
        return cls(decimal, "." if decimal == "," else ",")

    def groups(self, c: str) -> bool:
        """Whether a character groups digits: the separator, and U+00A0, U+202F and U+2019 wherever they are typed."""
        return c == self.grouping or c in "\u00a0\u202f\u2019"


#: What a formula in a text is made of: a number, an operator or a bracket, or a separator between two digits that groups
#: none (:func:`_plain`). Anything else, a word or a colon, is passed over.
#: And digits right after a letter of A to Z on its own are a name, no number: ``T20`` in ``2027-12-08T20:05:06``.
_TOKEN = re.compile(r"(?<![^\W\d_])[A-Za-z][0-9]+(?:\.[0-9]*)?|[0-9]+(?:\.[0-9]*)?|\.[0-9]+|[-+*/^%()\x00]")
_THREE_DIGITS_ALONE = re.compile(r"[0-9]{3}(?![0-9])")
#: What Word leaves alone wherever it stands: a currency sign with the number's own sign after it, and a power of ten.
_LEFT_ALONE = re.compile(r"(?:^|[^0-9.\s])\s*\$\s*[-+]|[0-9.][eE][-+]?[0-9]")
#: A text is no number past so many items, brackets so deep or a power so large: this package's own limits.
_MOST_TOKENS, _DEEPEST, _LARGEST_POWER = 1000, 50, 1000


class _NoFormulaError(Exception):
    """A text that Word doesn't work out: an operator with no number, or a division by zero."""


def worth_of(text: str, symbols: NumberSymbols | None = None) -> Fraction | None:
    """What a text is worth to a number format: None where it holds no number, or is a formula that can't be worked out.

    Word works it out as a formula (CR-053 section 3.3; docx4j-core-ts's rounds
    ``core-ts-names``, ``core-ts-names-2`` and ``core-ts-japanese-2``):

    * numbers with words, commas or colons between them are added: ``3 and 4`` is 7,
      ``10:30`` 40, ``12,5`` 17; but a group separator before three digits alone
      groups, so ``1,234`` is one number;
    * ``+ - * / ^`` act, as in any formula, with whatever else stands between
      passed over (``$5 - $3`` is 2), and ``%`` is a hundredth;
    * brackets group, ``2 * (3 + 4)`` 14, but round a number alone they make it
      negative: ``(5)`` is -5 and ``5 - (2)`` 7;
    * digits right after a letter of A to Z on its own don't count, ``T20``, which
      docx4j-core-ts takes for a cell's name; those of ``USD14.55`` do;
    * an operator with no number after it (``5 -``), a division by zero, a
      separator between digits that groups none beside an operator (``12 * 1,5``),
      a sign after a currency sign (``$-5``, where ``-$5`` is -5) and a power of ten
      (``1e3``) leave the text as it is (the last two docx4j's round ``hash-w1``).

    But a text that is wholly a date is worth nothing here, where Word makes 2007
    of ``2027-12-08`` (:func:`~docx4j_py.model.fields.date_texts.is_date_text`, by the user's decision).
    """
    if is_date_text(text):
        return None
    plain = _plain(text, symbols or NumberSymbols())
    if _LEFT_ALONE.search(plain):
        return None
    tokens = [t for t in _TOKEN.findall(plain) if not t[0].isalpha()]
    if len(tokens) > _MOST_TOKENS or not any(_is_number(t) for t in tokens):
        return None
    if "\x00" in tokens:
        if any(t in "+-*/^" for t in tokens):
            return None
        tokens = [t for t in tokens if t != "\x00"]
    try:
        value, _ = _sum_of(_without_odd_brackets(tokens), 0, 0)
    except (_NoFormulaError, OverflowError):
        return None
    return value


def _plain(text: str, symbols: NumberSymbols) -> str:
    """A text with ``.`` for its decimal symbol, no group separators, and ``$`` for any currency sign.

    A separator between two digits that groups none is ``\\0``.
    """
    out: list[str] = []
    for at, c in enumerate(text):
        if c == symbols.decimal:
            out.append(".")
        elif symbols.groups(c):
            within = at > 0 and text[at - 1] in "0123456789" and text[at + 1 : at + 2] in tuple("0123456789")
            out.append("" if within and _THREE_DIGITS_ALONE.match(text, at + 1) else "\x00" if within else " ")
        elif c in ".\x00":
            out.append(" ")
        else:
            out.append("$" if unicodedata.category(c) == "Sc" else c)
    return "".join(out)


def _is_number(token: str) -> bool:
    return token[:1] in tuple("0123456789.")


def _without_odd_brackets(tokens: list[str]) -> list[str]:
    """The tokens less a bracket that has no other, as in ``1) 5``, and less a pair with no number in it."""
    kept = list(tokens)
    opened: list[int] = []
    for at, token in enumerate(tokens):
        if token == "(":
            opened.append(at)
        elif token == ")":
            start = opened.pop() if opened else None
            if start is None or not any(_is_number(t) for t in tokens[start:at]):
                kept[at] = ""
                if start is not None:
                    kept[start] = ""
    for at in opened:
        kept[at] = ""
    return [t for t in kept if t]


def _sum_of(tokens: list[str], at: int, depth: int) -> tuple[Fraction, int]:
    """The sum from a token to the end or the closing bracket, and where that is. What has no operator before it is added too."""
    total = Fraction(0)
    while at < len(tokens) and tokens[at] != ")":
        if tokens[at] == "%":
            at += 1  # with no number before it
            continue
        value, at = _signed(tokens, at, depth)
        while at < len(tokens) and tokens[at] in "*/":
            operator = tokens[at]
            factor, at = _signed(tokens, at + 1, depth)
            if operator == "/" and factor == 0:
                raise _NoFormulaError
            value = value * factor if operator == "*" else value / factor
        total += value
    return total, at


def _signed(tokens: list[str], at: int, depth: int) -> tuple[Fraction, int]:
    """A number or a pair of brackets with the signs before it and the ``%`` or the power after it: ``--5``, ``50%``, ``2 ^ 3``."""
    if depth > _DEEPEST:
        raise _NoFormulaError
    negative = False
    while at < len(tokens) and tokens[at] in "+-":
        negative ^= tokens[at] == "-"
        at += 1
    if at == len(tokens) or not (_is_number(tokens[at]) or tokens[at] == "("):
        raise _NoFormulaError  # an operator with no number after it
    if tokens[at] != "(":
        value = Fraction(Decimal(tokens[at]))
        at += 1
    elif _is_number(tokens[at + 1]) and tokens[at + 2] == ")":
        value = -Fraction(Decimal(tokens[at + 1]))
        at += 3
    else:
        value, at = _sum_of(tokens, at + 1, depth + 1)
        at += 1
    while at < len(tokens) and tokens[at] in "%^":
        if tokens[at] == "%":
            value /= 100
            at += 1
        else:
            power, at = _signed(tokens, at + 1, depth + 1)
            value = _to_the_power(value, power)
    return (-value if negative else value), at


def _to_the_power(value: Fraction, power: Fraction) -> Fraction:
    if abs(power) > _LARGEST_POWER or (value == 0 and power < 0) or (value < 0 and power.denominator != 1):
        raise _NoFormulaError
    if power.denominator == 1 and max(value.numerator.bit_length(), value.denominator.bit_length()) <= 64:
        return value**power.numerator
    return Fraction(float(value) ** float(power))


def _half_up(number: Fraction, places: int = 0) -> int:
    """A number to so many places, a half away from zero, as a whole number of the last place."""
    scaled = abs(number) * 10**places + Fraction(1, 2)
    whole = scaled.numerator // scaled.denominator
    return -whole if number < 0 else whole


# ---------------------------------------------------------------------------
# the switches (docx4j FormattingSwitchHelper)
# ---------------------------------------------------------------------------


#: What stands in a picture for its ``-`` or ``+`` before or after the number, until it is known whether there is a sign.
_SIGN = "\ue000"
#: A number a picture isn't applied to: past a double, where Word's own numbers end.
_TOO_LARGE = 10**308
#: And the most places after the point: this package's own limit.
_MOST_DECIMALS = 1000


class _Item(NamedTuple):
    """A character of a picture's number: a place, `kind` ``0`` or ``#``, or a literal, with no `kind`."""

    kind: str
    text: str = ""


def _format_number(picture: str, number: Fraction, symbols: NumberSymbols) -> str:
    """A ``\\#`` picture applied to a number, in the document's symbols. docx4j ``formatNumber`` (``5bb246c52``); CR-053 section 3.5.

    A picture in sections, ``positive;negative;zero``, is read by the number's
    sign: a negative number takes the second, which writes it without one, and
    zero the third where there is one.

    Raises:
        FieldFormattingError: a picture this doesn't write (:func:`_format_section`), or a number past a double's range.
    """
    if picture.count("'") % 2:
        return "Error! Picture string contains unmatched quotes."
    if abs(number) >= _TOO_LARGE:
        raise FieldFormattingError("a number too large for a picture")
    sections = _sections(picture)
    if len(sections) == 1:
        return _format_section(picture, number, symbols)
    if number < 0:
        return _format_section(sections[1], -number, symbols)
    return _format_section(sections[2 if number == 0 and len(sections) > 2 else 0], number, symbols)


def _unquoted(picture: str) -> list[bool]:
    """For each character of a picture, whether it stands outside a ``'literal'``; False for a quote itself."""
    out, outside = [], True
    for c in picture:
        if c == "'":
            outside = not outside
        out.append(outside and c != "'")
    return out


def _sections(picture: str) -> list[str]:
    """A picture's sections, split at each ``;`` outside a quoted literal."""
    cuts = [at for at, outside in enumerate(_unquoted(picture)) if outside and picture[at] == ";"]
    return [picture[start:end] for start, end in zip([0, *(at + 1 for at in cuts)], [*cuts, len(picture)])]


def _format_section(picture: str, number: Fraction, symbols: NumberSymbols) -> str:
    """One section of a picture, applied to a number.

    The number runs from the section's first place to its last. Before the point
    each ``0`` is a digit and each ``#`` a digit or a space; the digits beyond the
    places go before the first, unless that is an ``x``, which drops them. After
    the point a ``#`` on a trailing zero is a space, those at the end not written,
    and an ``x`` is a place like the one before it. A group separator anywhere
    groups by threes, and any other character among the places stands at its own,
    counted from the point: ``#,##0/00`` of 1234568 is ``1,234,5/68``. A half is
    rounded away from zero. A negative number's sign is the picture's own ``-`` or
    ``+``, else goes before the first place, spaces and all: ``-   5.00``.

    Raises:
        FieldFormattingError: two points, or too many places after one; an ``x`` before the point that isn't the first place, or that the number doesn't
            reach; or no place before the point where Word's result loses the sign or the whole part.
    """
    negative = number < 0
    outside = _unquoted(picture)
    places = [at for at, c in enumerate(picture) if outside[at] and c in "0#x"]
    if not places:
        return _signed_text(_literal_text(picture), negative)
    start, end = places[0], places[-1] + 1
    while start > 0 and _is_mark(picture[start - 1], symbols):
        start -= 1
    while end < len(picture) and _is_mark(picture[end], symbols):
        end += 1

    whole: list[_Item] = []
    fraction: list[_Item] = []
    point = drops = False
    grouping = ""
    for at in range(start, end):
        c = picture[at]
        items = fraction if point else whole
        if not outside[at]:
            if c != "'":
                items.append(_Item("", c))
        elif c == symbols.decimal:
            if point:
                raise FieldFormattingError(f"two decimal points in {picture}")
            point = True
        elif symbols.groups(c):
            grouping = grouping or c
        elif c == "x" and point:
            fraction.append(_Item(next((i.kind for i in reversed(fraction) if i.kind), "#")))
        elif c == "x":
            if any(i.kind for i in whole):
                raise FieldFormattingError("an x before the decimal point that isn't the first place")
            drops = True
            whole.append(_Item("#"))
        elif c in "0#":
            items.append(_Item(c))
        else:
            items.append(_Item("", c))
    if not any(i.kind for i in whole) and not 0 <= number < 1:
        raise FieldFormattingError("Word loses the sign or the whole part here")

    fraction_places = sum(1 for i in fraction if i.kind)
    if fraction_places > _MOST_DECIMALS:
        raise FieldFormattingError("too many places after the decimal point")
    rounded = str(_half_up(abs(number), fraction_places)).rjust(fraction_places + 1, "0")
    digits = rounded[: len(rounded) - fraction_places].lstrip("0")
    decimals = rounded[len(rounded) - fraction_places :]
    if drops and len(digits) < sum(1 for i in whole if i.kind):
        raise FieldFormattingError("an x before the decimal point that the number doesn't reach")

    text = _before_the_point(whole, digits, grouping, drops)
    after = _after_the_point(fraction, decimals)
    if point and (after or not fraction_places):
        text += symbols.decimal + after
    before, rest = _literal_text(picture[:start]), _literal_text(picture[end:])
    if negative and _SIGN not in before + rest:
        text = "-" + text
    return _signed_text(before + text + rest, negative)


def _is_mark(c: str, symbols: NumberSymbols) -> bool:
    return c == symbols.decimal or symbols.groups(c)


def _before_the_point(items: list[_Item], digits: str, grouping: str, drops: bool) -> str:
    """The places before the point filled from the right, each literal at its own; what digits are left go first."""
    out: list[str] = []  # from the right
    written = used = 0

    def write(digit: str) -> None:
        nonlocal written
        if grouping and written and written % 3 == 0:
            out.append(grouping)
        out.append(digit)
        written += 1

    for item in reversed(items):
        if not item.kind:
            out.append(item.text)
            continue
        used += 1
        if used <= len(digits):
            write(digits[-used])
        elif item.kind == "0":
            write("0")
        else:
            out.append(" ")
    if not drops:
        for digit in reversed(digits[: max(len(digits) - used, 0)]):
            write(digit)
    return "".join(reversed(out))


def _after_the_point(items: list[_Item], decimals: str) -> str:
    """The places after the point, a ``#`` on a trailing zero a space; spaces at the end are not written."""
    significant = len(decimals.rstrip("0"))
    out: list[str] = []
    at = 0
    for item in items:
        if item.kind:
            out.append(" " if item.kind == "#" and at >= significant else decimals[at])
            at += 1
        else:
            out.append(item.text)
    return "".join(out).rstrip(" ")


def _literal_text(picture: str) -> str:
    """A picture's text before or after its number: no quotes, and :data:`_SIGN` for a ``-`` or ``+`` outside them."""
    return "".join(_SIGN if outside and c in "-+" else c for c, outside in zip(picture, _unquoted(picture)) if c != "'")


def _signed_text(text: str, negative: bool) -> str:
    """The picture's first ``-`` or ``+`` a negative number's sign, and the others nothing."""
    return (text.replace(_SIGN, "-", 1) if negative else text).replace(_SIGN, "")


#: What stops ``\\* FirstCap``, besides a letter, a mark and a decimal digit.
_APOSTROPHES = "'\u2019"


def _first_cap(value: str, language: str | None = None) -> str:
    """``\\* FirstCap``: the first letter alone a capital, as Word has it (CR-053 section 3.2).

    A digit, an apostrophe or a loose accent before it stops it, ``2nd`` and
    ``'usa'``, where a bracket, an opening quotation mark or a fraction doesn't:
    ``(One)``, ``\u2018Usa\u2019``, ``\u00bdUsa``.
    """
    for at, c in enumerate(value):
        category = unicodedata.category(c)
        if c in _APOSTROPHES or category[0] in "LM" or category == "Nd":
            return value[:at] + capitalised(c, language) + value[at + 1 :]
    return value


#: An apostrophe within a word of ``\\* Caps``: U+02BC is one too, though a letter to Unicode.
_IN_WORD = "'\u2019\u02bc"


def _words(value: str) -> list[tuple[int, int]]:
    """Where each word of ``\\* Caps`` begins and ends: letters, marks and numbers, with an apostrophe between two of them."""

    def holds(at: int) -> bool:
        return at < len(value) and value[at] != "\u02bc" and unicodedata.category(value[at])[0] in "LMN"

    words: list[tuple[int, int]] = []
    at = 0
    while at < len(value):
        start = at
        while holds(at) or (at > start and at < len(value) and value[at] in _IN_WORD and holds(at + 1)):
            at += 1
        if at > start:
            words.append((start, at))
        else:
            at += 1
    return words


def _stays(word: str, followed: bool) -> bool:
    """Whether ``\\* Caps`` leaves a word alone, in a text with a small letter somewhere (docx4j-core-ts ``staysAsItIs``).

    No letter before its first apostrophe is small, and a capital after its
    first letter has something after it that is no letter, which may be what
    follows the word (`followed`): ``DON'T`` stays wherever it is, ``USA`` all
    but at the text's end, and ``O'NEIL`` not there either. A capital that is its
    only letter stays too, ``1A2``; at the text's end, where nothing follows,
    only one that ends the word and comes after no letter: ``1990S``, ``A12B``.
    """
    plain = re.sub(f"[{_IN_WORD}]", "'", word) + (" " if followed else "")
    kinds = [unicodedata.category(c) for c in plain]
    head = plain.find("'")
    if "Ll" in kinds[: head if head >= 0 else len(kinds)]:
        return False
    letters = [i for i, kind in enumerate(kinds) if kind[0] == "L"]
    capitals = [i for i in letters if kinds[i] == "Lu"]
    if any(i > letters[0] and i + 1 < len(kinds) and kinds[i + 1][0] not in "LM" for i in capitals):
        return True
    if followed:
        return len(letters) == 1 and len(capitals) == 1
    return len(kinds) > 1 and kinds[-1] == "Lu" and kinds[-2][0] != "L"


def _caps(value: str, language: str | None = None) -> str:
    """``\\* Caps``, as Word has it in all 267 texts of five rounds (CR-053 section 3.1; docx4j-core-ts ``caps``).

    Each word's first letter a capital and the rest small, but for the words in
    capitals Word leaves alone in a text that has a small letter somewhere
    (:func:`_stays`): ``one TWO three`` is ``One TWO Three``, where ``one TWO`` is
    ``One Two``, and ``ONE TWO`` is too. That the last word goes by another rule
    is Word's own, kept by the user's decision of 2027-01-02. A word that begins
    with a digit gets no capital, ``12abc``, but after another word keeps one that
    a small letter follows: ``the 12Abc``.
    """
    mixed = any(unicodedata.category(c) == "Ll" for c in value)
    out: list[str] = []
    done = 0
    for start, end in _words(value):
        word = value[start:end]
        out.append(value[done:start])
        done = end
        if mixed and _stays(word, end < len(value)):
            out.append(word)
            continue
        digits = 0
        if mixed and start > 0:
            kinds = [unicodedata.category(c) for c in word]
            digits = next((i for i, kind in enumerate(kinds) if kind[0] != "N"), len(kinds))
            if kinds[digits : digits + 2] != ["Lu", "Ll"]:
                digits = 0
        out.append(word[:digits] + title_case(word[digits:], language))
    return "".join([*out, value[done:]])


def _change_case(format_: str, value: str, language: str | None) -> str:
    """A ``\\*`` switch that changes letters, in any case, by a language; any other changes nothing. docx4j ``formatGeneral``."""
    upper = format_.upper()
    if "CAPS" in upper:
        return _caps(value, language)
    if "FIRSTCAP" in upper:
        return _first_cap(value, language)
    if "UPPER" in upper:
        return upper_case(value, language, field=True)
    if "LOWER" in upper:
        return lower_case(value, language)
    return value


#: The number formats, by name in capitals: the least and the most each writes, beyond which Word gives an error
#: (docx4j-core-ts's round ``core-ts-names``), and the list format that writes it.
_WHOLE_FORMATS: dict[str, tuple[int, int, str]] = {
    "ARABIC": (-2147483647, 2147483647, "decimal"),
    "ARABICDASH": (-2147483647, 2147483647, "numberInDash"),
    "ROMAN": (0, 32767, "upperRoman"),
    "ALPHABETIC": (0, 780, "upperLetter"),
    "HEX": (0, 65535, "hex"),
    "CARDTEXT": (0, 999999, "cardinalText"),
    "ORDTEXT": (0, 999999, "ordinalText"),
    "ORDINAL": (-2147483647, 2147483647, "ordinal"),
}
#: Those written in English words, which Word writes in the field's own language: only English's are known here.
_IN_WORDS = frozenset({"CARDTEXT", "ORDTEXT", "ORDINAL", "DOLLARTEXT"})


def _number_format(format_: str, language: str | None) -> Callable[[Fraction], str | None] | None:
    """A ``\\*`` switch that is a number format, in any case, as what it writes of a number; None for any other.

    All but ``DollarText`` write a whole number, 2.5 as 3. ``Roman`` and
    ``Alphabetic`` are in the case of their first letter. One in words writes
    None where the field's language isn't English.
    """
    name = format_.upper()
    if name not in _WHOLE_FORMATS and name != "DOLLARTEXT":
        return None
    if name in _IN_WORDS and primary_language_of(language or "en") != "en":
        return lambda number: None
    return lambda number: _write_number(name, format_, number)


def _write_number(name: str, format_: str, number: Fraction) -> str:
    from docx4j_py.model.listnumbering.formats import format_value

    if name == "DOLLARTEXT":
        # the amount to the cent, where Word cuts the dollars and rounds the cents apart: fourteen and 00/100 for 14.999
        cents = _half_up(number, 2)
        if not 0 <= cents <= 99999999:
            return NO_FORM
        return f"{format_value('cardinalText', cents // 100).lower()} and {cents % 100:02d}/100"
    least, most, num_fmt = _WHOLE_FORMATS[name]
    value = _half_up(number)  # 0.5 is 1, where Word has an error from there up to 1
    if not least <= value <= most:
        return NO_FORM
    if value == 0 and name in ("ROMAN", "ALPHABETIC"):
        return " "
    text = format_value(num_fmt, value)
    return text.lower() if name in ("CARDTEXT", "ORDTEXT") or (name in ("ROMAN", "ALPHABETIC") and format_[0].islower()) else text


def apply_formatting_switch(package: Any, model: FieldInstruction, value: str, lang: str | None = None) -> str:
    """A field's value with its ``\\@``, ``\\#`` and ``\\*`` switches applied. docx4j ``applyFormattingSwitch``.

    `lang` is the language of the field's own runs, which its capitals and a
    date's names go by; none is US English.

    Raises:
        FieldFormattingError: a picture docx4j refuses; the caller keeps the value.
        FieldValueError: a number to be written in words of another language
            than English, or a date's picture that :func:`date_in_word_picture`
            refuses; the field keeps its stored result.
    """
    parameters = model.parameters
    symbols = NumberSymbols.of(package)
    date = None
    date_format = find_first_switch_value("\\@", parameters, True)
    if date_format is not None:
        if not date_format:
            return SWITCH_ARGUMENT_MISSING
        pattern = determine_date_format(value)
        if pattern is not None:
            try:
                date = _parse_date(value, pattern)
            except ValueError:
                date = None  # not a date: the switch has no effect
        if model.name == "=":
            date = datetime.datetime.now()  # noqa: DTZ005 - Word's = takes today
        if date is not None:
            shown = PICTURE_FIRST if _is_late("\\@", parameters) else date_in_word_picture(date_format, date, lang)
            return _apply_general(parameters, shown, symbols, lang, after="\\@")
    number_format = find_first_switch_value("\\#", parameters, True)
    if number_format is None:
        return _apply_general(parameters, value, symbols, lang)
    if not number_format:
        return SWITCH_ARGUMENT_MISSING
    if _is_late("\\#", parameters):
        return _apply_general(parameters, PICTURE_FIRST, symbols, lang, after="\\#", own=value)
    worth = _own_number(model, value, symbols)
    if worth is None:  # no number, or a formula that can't be worked out: the text, as Word leaves it
        return _apply_general(parameters, value, symbols, lang)
    return _apply_general(parameters, _format_number(number_format, worth, symbols), symbols, lang, after="\\#", own=value)


def _own_number(model: FieldInstruction, value: str, symbols: NumberSymbols) -> Fraction | None:
    """The number a ``\\#`` picture writes: what the text is worth, or None.

    But a plain number with a point that its document would read as two, ``12.5``
    where the decimal symbol is ``,``, is that number, as docx4j has it; not a
    ``DOCPROPERTY``'s or ``MERGEFIELD``'s.
    """
    if symbols.decimal != "." and model.name not in ("DOCPROPERTY", "MERGEFIELD") and _PLAIN_NUMBER.fullmatch(value.strip()):
        return Fraction(Decimal(value.strip()))
    return worth_of(value, symbols)


#: A plain number with a point that groups no digits.
_PLAIN_NUMBER = re.compile(r"[-+]?[0-9]{1,300}\.(?![0-9]{3}$)[0-9]{1,300}")


def apply_switches_to_date(package: Any, model: FieldInstruction, shown: str, lang: str | None = None) -> str:
    """The ``\\*`` switches of a date field applied to the date as its picture, or Word's default, writes it. CR-053 section 3.4.

    docx4j ``applyGeneralSwitchToDate`` (``e50b3c88e``): with no picture a
    number format changes nothing, as in Word. With one after a ``\\*`` it is
    Word's error.

    Raises:
        FieldValueError: as :func:`apply_formatting_switch`.
    """
    parameters = model.parameters
    symbols = NumberSymbols.of(package)
    if not find_first_switch_value("\\@", parameters, True):
        return _apply_general(parameters, shown, symbols, lang, own="")
    if _is_late("\\@", parameters):
        shown = PICTURE_FIRST
    return _apply_general(parameters, shown, symbols, lang, after="\\@")


def _is_late(picture: str, parameters: list[str]) -> bool:
    """Whether a ``\\*`` comes before the field's picture, which Word refuses."""
    return 0 <= _find_switch("\\*", 0, parameters) < _find_switch(picture, 0, parameters)


def _apply_general(
    parameters: list[str],
    value: str,
    symbols: NumberSymbols,
    language: str | None = None,
    *,
    after: str | None = None,
    own: str | None = None,
) -> str:
    """Every ``\\*`` switch in order, each on what the one before it gave, as Word applies them. core-ts ``applyGeneralSwitches``.

    But a number format writes the number of `own`, the field's own value (by
    default `value`), whatever came before it: ``\\* roman \\* Arabic`` of 121 is
    ``121``, and so is ``\\# "0.00" \\* Arabic``. Where a picture, `after`, comes
    after a ``\\*``, only the switches past it are applied.

    Raises:
        FieldValueError: what is left to show is a number in words this package doesn't know.
    """
    start = _find_switch(after, 0, parameters) if after is not None and _is_late(after, parameters) else 0
    own = value if own is None else own
    shown: str | None = value
    first = True
    position = _find_switch("\\*", start, parameters)
    while position > -1:
        format_ = _switch_value(position + 1, parameters) or ""
        if first and not format_:
            return SWITCH_ARGUMENT_MISSING
        first = False
        write = _number_format(format_, language)
        if write is not None:
            if (number := worth_of(own, symbols)) is not None:
                shown = write(number)
        elif shown is not None:
            shown = _change_case(format_, shown, language)
        position = _find_switch("\\*", position + 1, parameters)
    if shown is None:
        raise FieldValueError(f"a number in words in {language}, which aren't known here")
    return shown


def _decimal_symbol(package: Any) -> str | None:
    main = getattr(package, "main_document_part", None) if package is not None else None
    part = getattr(main, "document_settings_part", None) if main is not None else None
    if part is None:
        return None
    try:
        symbol = part.read_contents().decimal_symbol
    except Exception:  # noqa: BLE001 - no settings: the default symbol
        return None
    return getattr(symbol, "val", None) if symbol is not None else None
