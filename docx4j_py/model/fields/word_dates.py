"""A field's date as Word 365 writes it in a language. CR-053 section 3.7.

A picture's month and day names, its AM or PM, and the punctuation between its
parts go by the language of the field's own runs (:func:`date_in_picture`). A
date with no picture is in a language's own short form
(:func:`short_date`, :func:`short_date_long_time`). docx4j-core-ts's ``dates.mts``
at ``8b460e0`` and docx4j's ``WindowsDateFormats`` at ``7f76463f4``, measured in
Word's rounds ``core-ts-names`` to ``-3`` and ``cr089-at3`` and ``-at4``.

The names are Word's own, and Windows' where Word has none for the region; the
short forms are Windows'. Both tables are in ``docx4j_py/resources/``, written by
``scripts/generate_word_dates.py``. A date control's are another table's
(:mod:`~docx4j_py.model.fields.date_names`).

Not copied from Word (the portfolio's ``words_mistakes_across_ports.md``): a
region it doesn't know (``de-BE``, ``el-CY``), and Thailand, in the language of
whoever's Word it is; four Belarusian months, three Turkmen and Azeri ones and
Croatian's, misspelt or in the wrong form; the Pashto months of another calendar.
"""

from __future__ import annotations

import datetime
import re
from dataclasses import dataclass
from functools import cache

from docx4j_py.model.java_text import pattern_items, simple_date_format
from docx4j_py.model.letter_case import primary_language_of

__all__ = [
    "WINDOWS_DATE_FORMATS_RESOURCE",
    "WORD_DATE_NAMES_RESOURCE",
    "WindowsDateFormat",
    "WordDateNames",
    "date_in_picture",
    "short_date",
    "short_date_long_time",
    "windows_date_format",
    "word_date_names",
]

WORD_DATE_NAMES_RESOURCE = "word-date-names.tsv"
WINDOWS_DATE_FORMATS_RESOURCE = "windows-date-time-formats.tsv"


@dataclass(frozen=True, slots=True)
class WordDateNames:
    """One language's names: the months from January, the days from Sunday."""

    months: tuple[str, ...]
    #: The months as they are written after their day, Polish ``lutego`` where alone it is ``luty``.
    dated: tuple[str, ...]
    months_short: tuple[str, ...]
    days: tuple[str, ...]
    days_short: tuple[str, ...]


@dataclass(frozen=True, slots=True)
class WindowsDateFormat:
    """One of Windows' cultures: its short date and long time, in Windows' patterns, and its AM and PM, empty in many."""

    name: str
    short_date: str
    long_time: str
    am: str
    pm: str


_EN_US = WindowsDateFormat("en-US", "M/d/yyyy", "h:mm:ss tt", "AM", "PM")


def _rows(resource: str) -> list[list[str]]:
    from importlib.resources import files

    lines = files("docx4j_py.resources").joinpath(resource).read_text("utf-8").split("\n")
    return [line.split("\t") for line in lines if line and not line.startswith("#")]


def _key(language: str | None) -> str:
    return (language or "").strip().replace("_", "-").lower()


@cache
def _tables() -> tuple[dict[str, WordDateNames], dict[str, str]]:
    """The names by language tag and the scripts by language, or language and region, all in small letters."""
    names: dict[str, WordDateNames] = {}
    scripts: dict[str, str] = {}
    for tags, *columns in _rows(WORD_DATE_NAMES_RESOURCE):
        if tags.startswith("="):
            scripts.update(dict.fromkeys(columns[0].split(" "), tags[1:].lower()))
            continue
        months, dated, *rest = (tuple(column.split("|")) for column in columns)
        row = WordDateNames(months, months if dated == ("",) else dated, *rest)
        names.update((_key(tag), row) for tag in tags.split(" "))
    return names, scripts


def _script_of(key: str) -> str | None:
    """The script a language is written in: the one its tag states, else its usual one there; None where nobody can tell."""
    language, *others = key.split("-")
    if stated := next((s for s in others if re.fullmatch("[a-z]{4}", s)), None):
        return stated
    scripts = _tables()[1]
    region = next((s for s in others if re.fullmatch("[a-z]{2}|[0-9]{3}", s)), "")
    return scripts.get(f"{language}-{region}") or scripts.get(language)


@cache
def _names_of(key: str) -> WordDateNames | None:
    names = _tables()[0]
    if key in names:
        return names[key]
    subtags = key.split("-")
    starts = ["-".join(subtags[:n]) for n in range(len(subtags), 0, -1)]
    relatives = [tag for start in starts for tag in (start, *(t for t in names if t.startswith(f"{start}-"))) if tag in names]
    script = _script_of(key)
    return next((names[tag] for tag in relatives if script is None or _script_of(tag) == script), None)


def word_date_names(language: str | None) -> WordDateNames | None:
    """A language's names: its tag's own, else those of the tag that shares most of it in the same script (``de-XX`` has ``de``'s).

    None where neither Word nor Windows has the language in that script.
    """
    return _names_of(_key(language)) if _key(language) else None


@cache
def _formats() -> dict[str, WindowsDateFormat]:
    return {row[0].lower(): WindowsDateFormat(*row) for row in _rows(WINDOWS_DATE_FORMATS_RESOURCE)}


def windows_date_format(language: str | None) -> WindowsDateFormat | None:
    """Windows' culture for a language tag. docx4j ``WindowsDateFormats.find``.

    That culture; else the language's own country's, ``de-DE`` for ``de``; else
    its first; None where Windows has none of the language.
    """
    key = _key(language)
    if not key:
        return None
    formats = _formats()
    own = primary_language_of(key)
    found = formats.get(key) or formats.get(f"{own}-{own}")
    return found or next((each for name, each in formats.items() if name.startswith(f"{own}-")), None)


def _half_day(when: datetime.datetime, culture: WindowsDateFormat) -> str:
    return culture.am if when.hour < 12 else culture.pm


#: The languages whose comma in a date is the Arabic one; Sindhi, Kurdish and Punjabi where they are in Arabic letters.
_ARABIC_COMMA = re.compile(r"(?:ar|fa|prs|ps|ur|ug|syr|dv)(?:-|$)|(?:sd|ku|pa)-arab(?:-|$)")
_LONG_HYPHEN = re.compile(r"(?:he|yi)(?:-|$)")


def _punctuated(text: str, key: str) -> str:
    """What a picture has between its parts: ``\u060c`` for a comma in Arabic and its like, a dash for a hyphen in Hebrew."""
    if _ARABIC_COMMA.match(key):
        return text.replace(",", "\u060c")
    return text.replace("-", "\u2013") if _LONG_HYPHEN.match(key) else text


def date_in_picture(pattern: str, when: datetime.datetime, language: str | None = None) -> str:
    """A date in a picture, as Word writes it in a language; None is US English. core-ts ``writeItems``.

    `pattern` is Word's picture as
    :func:`~docx4j_py.model.fields.formatting.convert_date_pattern` gives it. A
    month is in the form it has beside its day only where the day comes before
    it, whatever stands between (Polish ``1 lutego 2027``, but ``luty 1``), and
    in Lithuanian on either side. French has ``1er avril``, for one space and
    the long name alone. A language neither Word nor Windows has is written in
    English, Kashmiri in Devanagari say.

    Raises:
        UnsupportedFormat: a letter of the picture that isn't written here.
    """
    key = _key(language)
    names = word_date_names(key) or word_date_names("en-US")
    assert names is not None  # the table has English
    culture = windows_date_format(key) or _EN_US
    own = primary_language_of(key)
    items = pattern_items(pattern)
    first_day = next((i for i, (letter, count) in enumerate(items) if letter == "d" and count in (1, 2)), None)
    out: list[str] = []
    for i, (item, count) in enumerate(items):
        if count == 0:
            out.append(_punctuated(item, key))
        elif item == "M" and count >= 3:
            after_day = first_day is not None and (first_day < i or own == "lt")
            months = names.months_short if count == 3 else names.dated if after_day else names.months
            out.append(months[when.month - 1])
        elif item == "E":
            out.append((names.days if count >= 4 else names.days_short)[when.isoweekday() % 7])
        elif item == "a":
            out.append(_half_day(when, culture))
        elif item == "d" and count == 1 and when.day == 1 and own == "fr" and _is_long_month_next(items[i + 1 : i + 3]):
            out.append("1er")
        else:
            out.append(simple_date_format(item * count, when))
    return "".join(out)


def _is_long_month_next(items: list[tuple[str, int]]) -> bool:
    return len(items) == 2 and items[0] == (" ", 0) and items[1][0] == "M" and items[1][1] >= 4


_WINDOWS_ITEM = re.compile(r"'([^']*)(?:'|$)|\"([^\"]*)(?:\"|$)|\\(.)|(d+|M+|y+|h+|H+|m+|s+|t+|g+)", re.DOTALL)


def _in_windows_pattern(pattern: str, when: datetime.datetime, culture: WindowsDateFormat) -> str:
    """One of Windows' own date or time patterns applied, in ASCII digits and our calendar. docx4j ``WindowsDateFormats.format``."""
    names = word_date_names(culture.name) or word_date_names("en-US")
    assert names is not None  # the table has English

    def write(found: re.Match[str]) -> str:
        run = found[4]
        if run is None:
            return next(text for text in found.groups() if text is not None)
        letter, count = run[0], len(run)
        if letter == "t":
            return _half_day(when, culture)[: 1 if count == 1 else None]
        if letter == "g":
            return "AD"
        if letter in "dM" and count >= 3:
            if letter == "d":
                return (names.days if count >= 4 else names.days_short)[when.isoweekday() % 7]
            return (names.months if count >= 4 else names.months_short)[when.month - 1]
        if letter == "y":
            return f"{when.year % 100 if count <= 2 else when.year:0{count}d}"
        value = {"d": when.day, "M": when.month, "h": when.hour % 12 or 12, "H": when.hour, "m": when.minute, "s": when.second}[letter]
        return f"{value:0{min(count, 2)}d}"

    return _WINDOWS_ITEM.sub(write, pattern)


def short_date(when: datetime.datetime, language: str | None, *, timed: bool = False) -> str:
    """A date in a language's short form, ``08.12.2027``, and where `timed` its time to the minute. docx4j ``shortDate``.

    US English where no language is given, or Windows has none of it.
    """
    culture = windows_date_format(language) or _EN_US
    day = _in_windows_pattern(culture.short_date, when, culture)
    if not timed:
        return day
    return f"{day} {_in_windows_pattern(re.sub('[:.]s+', '', culture.long_time, count=1), when, culture)}"


def short_date_long_time(when: datetime.datetime, language: str | None) -> str:
    """A date in a language's short form and its time in the long one, ``08.12.2027 16:04:00``. docx4j ``shortDateLongTime``."""
    culture = windows_date_format(language) or _EN_US
    return f"{_in_windows_pattern(culture.short_date, when, culture)} {_in_windows_pattern(culture.long_time, when, culture)}"
