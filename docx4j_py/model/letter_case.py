"""Capital and small letters by a language, as Word 365 has them. CR-053 section 4.

docx4j-core-ts's ``letterCase.mts`` at ``73b94e5`` (its CR-042 sections 13 and
14), measured letter by letter in Word's rounds ``core-ts-names`` and
``core-ts-names-2``: of Unicode 15.0's 1,450 small letters Word changes 605, and
of its 1,488 capitals 636. One letter for one letter always, so Python's own
``str.upper`` and ``str.lower`` won't do: they write ``ß`` as ``SS`` and ``İ`` as
two characters, and know no language.

Here a field's ``\\* Upper``, ``Lower``, ``Caps`` and ``FirstCap`` read it
(:mod:`docx4j_py.model.fields.formatting`). ``w:caps`` in the text model is
CR-029's, and is why :func:`upper_case` says whether it is a field's.

Not copied from Word (the portfolio's ``words_mistakes_across_ports.md``): it
drops the accent of a Latin letter in France's French and Greece's Greek
(``ECOLE``), which a reader couldn't get back; it writes a last sigma at the
very end of a text ``σ``; and it has no language's rules in a region it doesn't
know (``tr-CY``, ``el-CY``), nor in the bare tag ``el``.
"""

from __future__ import annotations

import re
import unicodedata

__all__ = ["capitalised", "lower_case", "primary_language_of", "title_case", "upper_case"]

#: The small letters Word leaves as they are where Unicode has a capital for them: the older and rarer alphabets (Coptic,
#: Glagolitic, Cherokee, Georgian, polytonic Greek, anything past U+FFFF) and here and there in Latin, Greek and Cyrillic.
#: U+019B and U+0264 have one since Unicode 16.0 (Python 3.14), past what Word was asked about.
_NO_CAPITAL = re.compile(
    "[\u00b5\u017f\u019b\u023f\u0240\u0250-\u0252\u025c\u0261\u0264-\u0266\u026a\u026c\u0271\u0282\u0287\u029d\u029e\u0345\u0371"
    "\u0373\u0377\u037b-\u037d\u03d7\u03d9\u03f2\u03f3\u03f5\u03f8\u03fb\u0515-\u052f\u10d0-\u10ff\u13f8-\u13fd\u1c80-\u1c8a"
    "\u1d79\u1d8e\u1e9b\u1efb-\u1fff\u2170-\u217f\u2c30-\u2c5f\u2c73\u2c81-\u2cf3\u2d00-\u2d2d\ua641-\ua7f6\uab53"
    "\uab70-\uabbf\U00010000-\U0010ffff]"
)

#: The capitals Word leaves as they are where Unicode has a small letter for them, alike.
_NO_SMALL = re.compile(
    "[\u0370\u0372\u0376\u037f\u03cf\u03d8\u03f4\u03f7\u03f9\u03fa\u03fd-\u03ff\u0514-\u052e\u10c7\u10cd\u13a0-\u13f5"
    "\u1c89-\u1cbf\u1e9e\u1efa-\u1ffc\u2126\u212a\u212b\u2160-\u216f\u24b6-\u24cf\u2c00-\u2c2f\u2c6d-\u2c70\u2c72"
    "\u2c7e-\u2cf2\ua640-\ua7f5\U00010000-\U0010ffff]"
)

#: Each small Greek letter whose capital has no accent in Greek.
_WITHOUT_ACCENT = dict(zip("άέήίόύώ", "ΑΕΗΙΟΥΩ", strict=True))

#: The letters that are two letters in one, whose capital at the head of a word is the first's alone.
_TITLE = {c: title for letters, title in (("ǆǅ", "ǅ"), ("ǉǈ", "ǈ"), ("ǌǋ", "ǋ"), ("ǳǲ", "ǲ")) for c in letters}


def primary_language_of(language: str | None) -> str:
    """A tag's first subtag, in small letters: ``tr`` for ``tr-TR``; empty where there is none."""
    return re.split("[-_]", (language or "").strip(), maxsplit=1)[0].lower()


def _has_dotted_i(language: str | None) -> bool:
    """Whether a language's ``i`` and ``I`` are two letters, ``i İ`` and ``ı I``: Turkish and Azeri."""
    return primary_language_of(language) in ("tr", "az")


def _capital_of(c: str) -> str:
    """One small letter's capital in any language, but for ``i``'s and the Greek accents'; itself where Word has none."""
    if c in "ΐΰ":
        return "Ϊ" if c == "ΐ" else "Ϋ"  # which have no capital of their own: the dialytika is kept
    if _NO_CAPITAL.match(c):
        return c
    capital = c.upper()
    return capital if len(capital) == 1 else c


def _small_of(c: str) -> str:
    """One capital's small letter in any language, but for ``I``'s and the last sigma's; itself where Word has none."""
    if "\u10a0" <= c <= "\u10c5":
        return chr(ord(c) + 0x30)  # an old Georgian capital: the modern letter
    if c == "İ":
        return "i"
    return c if _NO_SMALL.match(c) else c.lower()


def _is_letter(c: str) -> bool:
    return c != "" and unicodedata.category(c)[0] == "L"


def _is_circled(c: str) -> bool:
    return "ⓐ" <= c <= "ⓩ"


def upper_case(text: str, language: str | None = None, *, field: bool = False) -> str:
    """A text in capitals by a language, each letter to one letter.

    ``i`` is ``İ`` in Turkish and Azeri. In Greek a small letter loses its
    accent (``άνοιξη`` is ``ΑΝΟΙΞΗ``), where one that is a capital already keeps
    it. ``ß`` stays, but a `field`'s ``\\* Upper`` has ``SS`` for it after a letter
    in German, if not in Austria's, and leaves ``ⓐ``.
    """
    dotted = _has_dotted_i(language)
    primary = primary_language_of(language)
    greek = primary == "el"
    german = field and primary == "de" and (language or "").strip().replace("_", "-").lower() != "de-at"
    out: list[str] = []
    before = ""
    for c in text:
        if c == "i" and dotted:
            out.append("İ")
        elif c == "ß":
            out.append("SS" if german and _is_letter(before) else c)
        elif field and _is_circled(c):
            out.append(c)
        elif greek and c in _WITHOUT_ACCENT:
            out.append(_WITHOUT_ACCENT[c])
        else:
            out.append(_capital_of(c))
        before = c
    return "".join(out)


def lower_case(text: str, language: str | None = None) -> str:
    """A text in small letters by a language, each letter to one letter.

    ``İ`` is ``i`` in every language, ``I`` is ``ı`` in Turkish and Azeri, and a
    word's last ``Σ`` is ``ς`` in Greek, at the text's end too.
    """
    dotted = _has_dotted_i(language)
    greek = primary_language_of(language) == "el"
    out: list[str] = []
    for at, c in enumerate(text):
        if c == "I" and dotted:
            out.append("ı")
        elif c == "Σ" and greek and not _is_letter(text[at + 1 : at + 2]):
            out.append("ς")
        else:
            out.append(_small_of(c))
    return "".join(out)


def capitalised(word: str, language: str | None = None) -> str:
    """A word with its first letter a capital and the rest as it is; a Greek capital keeps its accent there (``Άνοιξη``)."""
    first = word[:1]
    if first == "i" and _has_dotted_i(language):
        first = "İ"
    elif first in _TITLE:
        first = _TITLE[first]
    elif first and not _is_circled(first):
        first = _capital_of(first)
    return first + word[1:]


def title_case(word: str, language: str | None = None) -> str:
    """A word with its first letter a capital and the rest small; a first letter that is one already stays (``İzmir``)."""
    return capitalised(word[:1], language) + lower_case(word, language)[1:]
