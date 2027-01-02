"""Whether a text is wholly a date. CR-053 section 3.6; docx4j ``TextWorth.isDate`` (``510ad47ef``).

Word works a text out as a sum for a number format or a ``\\\\#`` picture, and makes
2007 of ``2027-12-08``. The user decided on 2 January 2027 that a date is left as
it is instead, in docx4j and here.
"""

from __future__ import annotations

import re
import unicodedata
from functools import cache

__all__ = ["MONTH_NAMES_RESOURCE", "is_date_text"]

#: The months' names in every language, in ``docx4j_py/resources/``, written by ``scripts/generate_word_dates.py``.
MONTH_NAMES_RESOURCE = "month-names.txt"

_TIME = (
    r"(?:(?:\s*T|,?\s+)[0-9]{1,2}:[0-9]{2}(?::[0-9]{2}(?:[.,][0-9]{1,9})?)?"
    r"(?:\s?[AaPp]\.?[Mm]\.?)?\s?(?:Z|[-+][0-9]{2}:?[0-9]{2})?)?"
)
_WEEKDAY = r"(?:[^\W\d_]{2,20}\.?,?\s)?"
_ORDINAL = r"(?:\.|st|nd|rd|th|er|\u00ba)?"
_OF = r"(?:\sde)?"
_NAME = r"([^\s\d.,-]{2,21})"

_YEAR_FIRST = re.compile(r"[0-9]{4}([-/.])([0-9]{1,2})\1([0-9]{1,2})" + _TIME)
_YEAR_LAST = re.compile(r"([0-9]{1,2})([-/.])([0-9]{1,2})\2[0-9]{4}" + _TIME)
_EAST_ASIAN = re.compile(
    r"[0-9]{4}\s?[\u5e74\ub144]\s?([0-9]{1,2})\s?[\u6708\uc6d4]\s?([0-9]{1,2})\s?[\u65e5\uc77c]" + _TIME
)
_DAY_MONTH = re.compile(
    _WEEKDAY + "([0-9]{1,2})" + _ORDINAL + _OF + r"[\s-]" + _NAME + r"\.?,?" + _OF + r"[\s-][0-9]{4}" + _TIME
)
_MONTH_DAY = re.compile(_WEEKDAY + _NAME + r"\.?\s([0-9]{1,2})" + _ORDINAL + r",?\s[0-9]{4}" + _TIME)


def is_date_text(text: str) -> bool:
    """Whether a text is a date and nothing else, with a time or not.

    ``2027-12-08T20:05:06``, ``8/12/2027``, ``8.12.2027``, ``8 December 2027`` and
    ``Dec 8, 2027`` are. Its year has four digits, and its month's name is one in
    some language. ``8/12/27`` and ``10:30`` could be something else, and a date
    among other words is no date.
    """
    text = unicodedata.normalize("NFC", text.strip())  # an accent typed apart is the name's own
    if not 8 <= len(text) <= 80:
        return False
    if found := _YEAR_FIRST.fullmatch(text):
        return _month_and_day(found[2], found[3])
    if found := _YEAR_LAST.fullmatch(text):
        return _month_and_day(found[1], found[3]) or _month_and_day(found[3], found[1])
    if found := _EAST_ASIAN.fullmatch(text):
        return _month_and_day(found[1], found[2])
    if found := _DAY_MONTH.fullmatch(text):
        return _month_and_day("1", found[1]) and found[2].lower() in _month_names()
    if found := _MONTH_DAY.fullmatch(text):
        return _month_and_day("1", found[2]) and found[1].lower() in _month_names()
    return False


def _month_and_day(month: str, day: str) -> bool:
    return 1 <= int(month) <= 12 and 1 <= int(day) <= 31


@cache
def _month_names() -> frozenset[str]:
    """Every month's name, in small letters with no trailing period, read when a text first looks like a date with one."""
    from importlib.resources import files

    lines = files("docx4j_py.resources").joinpath(MONTH_NAMES_RESOURCE).read_text("utf-8").splitlines()
    return frozenset(line for line in lines if not line.startswith("#"))
