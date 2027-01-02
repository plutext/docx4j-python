#!/usr/bin/env python3
"""Write the tables a date is written and known by: ``word-date-names.tsv``, ``windows-date-time-formats.tsv`` and ``month-names.txt`` in ``docx4j_py/resources/``.

CR-053 sections 3.6 and 3.7. The first two are the sibling checkouts' own, read from what is
committed there, so that the three packages write one date alike:

* the month and day names are docx4j-core-ts's ``WORD_DATE_NAMES``, which its
  script makes from what Word 365 wrote in 649 languages and regions, Windows' own
  names where Word has none for the region, and the corrections of Word's
  misspellings the user approved (its CR-042 sections 13 and 14);
* the short date, the long time and the AM and PM of each of Windows' cultures
  are docx4j's file, as it stands (its CR-089 phase 10).

To the first is added the script each language is written in, CLDR's through
Babel, by which a region the table hasn't finds its nearest relative. Babel is
this script's alone. A language neither Word nor Windows has names for isn't in
it, and is written in English.

``month-names.txt`` is every month's name, long and short, in every language CLDR
has, in small letters with no trailing period, one a line. No date is written
from it: it is how ``8 décembre 2027`` is known for a date.

Usage::

    python3 scripts/generate_word_dates.py            # any Python with Babel
    python3 scripts/generate_word_dates.py --check    # the tables as they would be written, compared
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import subprocess
import sys
import unicodedata
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "docx4j_py" / "resources"
CORE_TS = ROOT.parent / "docx4j-core-ts"
DOCX4J = ROOT.parent / "docx4j"
NAMES = "src/model/fields/wordDateNames.generated.mts"
FORMATS = "docx4j-core/src/main/resources/org/docx4j/model/fields/windows-date-time-formats.tsv"


def committed(repository: Path, path: str) -> bytes:
    """A file as its repository's ``HEAD`` has it."""
    return subprocess.run(["git", "-C", str(repository), "show", f"HEAD:{path}"], check=True, capture_output=True).stdout


def scripts_of(languages: set[str]) -> list[str]:
    """``=Arab`` and the languages usually written so, and those so written in one region alone, CLDR's likely subtags."""
    from babel.core import get_global

    likely = get_global("likely_subtags")
    usual = {language: likely[language].split("_")[1] for language in languages if language in likely}
    found: dict[str, list[str]] = {}
    for tag, whole in sorted(likely.items()):
        parts = tag.split("_")
        script = whole.split("_")[1]
        if parts[0] not in usual or len(parts) > 2 or (len(parts) == 2 and (len(parts[1]) == 4 or usual[parts[0]] == script)):
            continue
        found.setdefault(script, []).append("-".join(parts).lower())
    return [f"={script}\t{' '.join(tags)}" for script, tags in sorted(found.items())]


def render_names() -> bytes:
    from babel import __version__ as babel_version
    from babel.core import get_cldr_version

    source = committed(CORE_TS, NAMES)
    found = re.search(r'WORD_DATE_NAMES: string = (".*");', source.decode("utf-8"))
    if found is None:
        raise SystemExit(f"no table in {NAMES}")
    rows = json.loads(found.group(1)).split("\n")
    languages = {tag.split("-")[0].lower() for row in rows for tag in row.split("\t")[0].split(" ")}
    head = f"""\
# The month and day names a date field is written in, by language, by scripts/generate_word_dates.py. Do not edit.
# A row: the languages, the months, the months beside their day where they differ, the short months, the days from Sunday, the short days.
# docx4j-core-ts's {NAMES} (SHA-256 {hashlib.sha256(source).hexdigest()}):
# what Word 365 writes, or Windows where Word has none for the region. The scripts are CLDR {get_cldr_version()}'s (Babel {babel_version}).
# A row that begins with = is a script, and the languages usually written in it, or in it in that region.
"""
    return (head + "\n".join([*rows, *scripts_of(languages)]) + "\n").encode("utf-8")


def render_month_names() -> bytes:
    """The months' names that are one word, of letters alone."""
    from babel import Locale, dates
    from babel import __version__ as babel_version
    from babel.core import get_cldr_version
    from babel.localedata import locale_identifiers

    names = set()
    for identifier in locale_identifiers():
        locale = Locale.parse(identifier)
        for width in ("wide", "abbreviated"):
            for context in ("format", "stand-alone"):
                names.update(n.lower().rstrip(".") for n in dates.get_month_names(width, context, locale).values())
    words = [n for n in names if 2 <= len(n) <= 21 and all(unicodedata.category(c)[0] in "LM" for c in n)]
    head = f"# The months' names in every language of CLDR {get_cldr_version()} (Babel {babel_version}), by scripts/generate_word_dates.py."
    return ("\n".join([head, *sorted(words)]) + "\n").encode("utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--check", action="store_true", help="compare, write nothing")
    check = parser.parse_args().check
    differs = 0
    tables = {
        "word-date-names.tsv": render_names(),
        "windows-date-time-formats.tsv": committed(DOCX4J, FORMATS),
        "month-names.txt": render_month_names(),
    }
    for name, data in tables.items():
        path = OUT / name
        if not check:
            path.write_bytes(data)
            print(f"wrote {path.relative_to(ROOT)}: {len(data):,} bytes, {len(data.splitlines())} lines")
        elif not path.is_file() or path.read_bytes() != data:
            differs = 1
            print(f"{path.relative_to(ROOT)} differs", file=sys.stderr)
        else:
            print(f"{path.relative_to(ROOT)}: as generated")
    return differs


if __name__ == "__main__":
    raise SystemExit(main())
