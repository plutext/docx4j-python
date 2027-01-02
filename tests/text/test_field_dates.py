r"""A field's date in the names, the punctuation and the short form of a language, as Word 365 writes them, and a date control's. CR-053 sections 3.7 and 3.8.

Held to Word's answers in docx4j-core-ts's rounds (``tests/fixtures/field-switches/``), each place this package differs from
Word on purpose named here (CR-053 section 5).
"""

from __future__ import annotations

import datetime
import re
from collections import Counter
from importlib.resources import files
from pathlib import Path

import pytest

from docx4j_py import create_package, load
from docx4j_py.model.fields import (
    FieldContext,
    convert_date_pattern,
    evaluate,
    format_word_date,
)
from docx4j_py.model.fields.formatting import (
    FieldValueError,
    UnsupportedFormat,
    date_in_word_picture,
)
from docx4j_py.model.fields.word_dates import (
    short_date,
    short_date_long_time,
    windows_date_format,
    word_date_names,
)
from docx4j_py.model.text import extract, plain_text

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures" / "field-switches"
FIRST = datetime.datetime(2027, 2, 1, 15, 5)  # noqa: DTZ001 - a wall clock
#: The twelve dates of ``names.tsv``, one a month.
DATES = [FIRST.replace(month=m, day=d) for m, d in enumerate((4, 2, 3, 1, 7, 5, 4, 2, 7, 6, 4, 3), 1)]


def _read(name: str) -> dict[str, str]:
    package = load(FIXTURES / f"{name}.docx")
    package.date_time_zone = "Australia/Sydney"
    return dict(re.findall(r"^(C\d+) \[(.*)\]$", plain_text(extract(package, {"fields": "update"})), re.MULTILINE))


def _rows(file: str) -> list[list[str]]:
    lines = [line.split("\t") for n in ("answers.tsv", "answers-2.tsv") for line in (FIXTURES / n).read_text("utf-8").splitlines()]
    return [[r[1], r[3], r[4], r[5]] for r in lines if r[0] == file]


def test_the_tables() -> None:
    names = [line for line in files("docx4j_py.resources").joinpath("word-date-names.tsv").read_text("utf-8").splitlines() if line[0] not in "#="]
    assert len(names) == 289 and sum(len(line.split("\t")[0].split(" ")) for line in names) == 630
    formats = files("docx4j_py.resources").joinpath("windows-date-time-formats.tsv").read_text("utf-8").splitlines()
    assert sum(not line.startswith("#") for line in formats) == 574


#: The languages whose names Word has wrong, and how many of the 72 texts that changes (CR-053 section 5).
CORRECTED = {"be-BY": 4, "tk-TM": 8, "az-Cyrl-AZ": 2, "hr-HR": 12, "hr-BA": 12, "hr": 12, "ps-AF": 48}


@pytest.mark.parametrize(
    ("write", "other", "unknown"), [(date_in_word_picture, "control", 234), (format_word_date, "field", 231)], ids=["field", "control"]
)
def test_every_name_in_every_language_is_words(write, other: str, unknown: int) -> None:
    """All 46,728 that Word wrote in a field, and as many in a date control: 649 languages and regions, 12 dates, six pictures."""
    asked, differs, english = 0, Counter(), set()
    for name in ("names.tsv", "names-2.tsv"):
        for line in (FIXTURES / "dates" / name).read_text("utf-8").splitlines():
            languages, kind, picture, *texts = line.split("\t")
            if kind == other:
                continue
            as_english = [write(picture, when) for when in DATES]
            for language in languages.split(" "):
                ours = [write(picture, when, language) for when in DATES]
                asked += 12
                if ours != texts:
                    differs[language] += sum(a != b for a, b in zip(ours, texts, strict=True))
                    if texts == as_english:
                        english.add(language)
    assert asked == 46728
    assert {language: n for language, n in differs.items() if language not in english} == CORRECTED
    # a region Word doesn't know, which it writes in the language of whoever's Word it is, and Thailand; a control in Chinese is in
    # English in any region
    assert len(english) == unknown and {"th-TH", "de-BE", "el-CY", "fr-BF"} <= english


@pytest.mark.parametrize(
    ("name", "asked", "differs"),
    [
        ("o1-pictures-fields", 280, {"hr-HR": 9, "be-BY": 7}),
        ("e1-first-fields", 468, {}),
        ("k1-punctuation", 330, {"ps-AF": 5, "ks-Arab-IN": 5, "uz-Arab-AF": 5, "nqo-GN": 5, "th-TH": 5}),
    ],
)
def test_a_picture_is_written_as_word_writes_it(name: str, asked: int, differs: dict[str, int]) -> None:
    """The form of a month beside its day, ``1er``, the comma and the hyphen, each in its language."""
    ours = _read(name if name.startswith("k1") else f"dates/{name}")
    rows = [r for r in _rows(name) if "\\@" in r[2] and "\\*" not in r[2]]
    assert len(rows) == asked
    assert Counter(language for case, language, _, word in rows if ours[case] != word) == differs


#: Croatian's month alone, and Thai, which Word has in English.
IN_FIFTEEN = ["C044", "C047", "C085", "C086", "C087", "C088", "C089"]


def _word(name: str) -> dict[str, str]:
    return dict(re.findall(r"^(C\d+) \[(.*)\]$", (FIXTURES / "dates" / f"{name}-word365.txt").read_text("utf-8-sig"), re.MULTILINE))


def test_a_month_a_day_and_the_half_day_in_fifteen_languages_are_words() -> None:
    word, ours = _word("w3-fields"), _read("dates/w3-fields")
    assert len(word) == 90
    assert [case for case in word if ours[case] != word[case]] == IN_FIFTEEN


def _controls(name: str) -> tuple[dict[str, str], dict[str, str]]:
    """What a document's date controls show as they are read, and as the binding pass fills them."""
    package = load(FIXTURES / "dates" / f"{name}.docx")
    shown = []
    for _ in range(2):
        shown.append(dict(re.findall(r"^(C\d+) \[(.*)\]$", plain_text(extract(package)), re.MULTILINE)))
        package.custom_xml_parts.apply_bindings()
        shown.append({c: t for c, t in re.findall(r"^(C\d+) \[(.*)\]$", package.body.text.replace("\r", "\n"), re.MULTILINE)})
    assert shown[1] == shown[3], "a second pass changes nothing"
    return shown[0], shown[1]


@pytest.mark.parametrize(
    ("name", "asked", "differs"),
    [("o1-pictures-controls", 280, {"hr-HR": 9, "be-BY": 7}), ("e1-first-controls", 468, {})],
)
def test_a_date_control_is_read_and_filled_as_word_fills_it(name: str, asked: int, differs: dict[str, int]) -> None:
    """Section 3.8: in its own language, where any but English, German, French and Turkish was in English."""
    read, filled = _controls(name)
    rows = _rows(name)
    assert len(rows) == asked and read == filled
    assert Counter(language for case, language, _, word in rows if filled[case] != word) == differs


def test_a_date_control_in_fifteen_languages_is_words() -> None:
    word = _word("w2-controls")
    read, filled = _controls("w2-controls")
    assert len(word) == 90 and read == filled
    assert [case for case in word if filled[case] != word[case]] == IN_FIFTEEN


def test_word_keeps_the_dates_this_package_put_in_linked_controls() -> None:
    """Word's saves of this package's own documents, round ``cr053-c`` (CR-053 section 3.8)."""
    rows = [line.split("\t") for line in (FIXTURES / "dates" / "cr053-c.tsv").read_text("utf-8").splitlines()]
    asked, differs, without_date = Counter(), Counter(), Counter()
    for name, _, language, picture, date, ours, word, _, words_picture, full_date in rows:
        when = datetime.datetime.fromisoformat(date)
        shown = format_word_date(picture, when, language or "de-DE")  # default-de's controls name none
        assert ours == (shown or date)
        assert shown == format_word_date(words_picture, when, language or "de-DE"), "Word puts a language's own comma in the picture"
        asked[name] += 1
        differs[name, language] += ours != word
        without_date[name] += not full_date
    assert asked == {"names": 129, "formats": 30, "default-de": 4, "departures": 22, "unlinked": 30}
    # Thai, and a control with no language, which Word writes by its computer's region; a date with no name in it is the same
    assert {k: n for k, n in differs.items() if n and k[0] != "departures"} == {("formats", "th-TH"): 2, ("default-de", ""): 3}
    assert sum(n for (name, _), n in differs.items() if name == "departures") == 16
    # w:fullDate, which Word drops where it can't read the text back: seldom from a linked control
    assert without_date == {"names": 2, "formats": 0, "default-de": 0, "departures": 0, "unlinked": 9}


@pytest.mark.parametrize("language", ["ja-JP", "ko", "zh-TW", "ii-CN"])
def test_a_date_control_in_an_east_asian_language_is_in_english(language: str) -> None:
    assert format_word_date("dddd d MMMM, h:mm am/pm", FIRST, language) == "Monday 1 February, 3:05 PM"
    assert date_in_word_picture("d MMMM", FIRST, language) != "1 February"


@pytest.mark.parametrize(
    ("picture", "language", "shown"),
    [
        ("d MMMM yyyy", None, "1 February 2027"),
        ("dddd', den 'd. MMMM yyyy", "de-DE", "Montag, den 1. Februar 2027"),  # a letter on both sides of a quoted text
        ("d' de 'MMMM' de 'yyyy", "es-ES", "1 de febrero de 2027"),
        ("d MMMM yyyy", "pl-PL", "1 lutego 2027"),
        ("MMMM d", "pl-PL", "luty 1"),
        ("MMMM d", "lt-LT", "vasario 1"),
        ("d MMMM", "fr-CA", "1er f\u00e9vrier"),
        ("d MMM", "fr-CA", "1 f\u00e9vr."),
        ("d/MMMM", "fr-FR", "1/f\u00e9vrier"),
        ("dddd, d", "ar-EG", "\u0627\u0644\u0625\u062b\u0646\u064a\u0646\u060c 1"),
        ("d-M-yyyy", "he-IL", "1\u20132\u20132027"),
        ("h:mm am/pm", "de-DE", "3:05 "),
        ("h:mm AM/PM", "cs-CZ", "3:05 odp."),
        ("d MMMM", "de-XX", "1 Februar"),  # a region nobody has
        ("d MMMM", "DE_be", "1 Februar"),
        ("d MMMM", "sr-Cyrl", "1 \u0444\u0435\u0431\u0440\u0443\u0430\u0440"),  # the nearest in the same script
        ("d MMMM", "sr-Latn", "1 februar"),
        ("d MMMM", "ks-Deva-IN", "1 February"),  # no names in that script
        ("d MMMM h:mm am/pm", "tlh", "1 February 3:05 PM"),  # no names at all
        ("D Y", "en-US", "1 2027"),
    ],
)
def test_a_date_in_a_picture(picture: str, language: str | None, shown: str) -> None:
    assert date_in_word_picture(picture, FIRST, language) == shown


@pytest.mark.parametrize("picture", ["ggge", "E", "aaa", "O", "A", "w", "AMPM", "Kd"])
def test_a_letter_of_another_kind_of_date_is_refused(picture: str) -> None:
    """Word's East Asian parts (docx4j-core-ts CR-042 section 14.6), which were read as Java's ``E`` and ``a``."""
    with pytest.raises(UnsupportedFormat):
        date_in_word_picture(picture, FIRST, "ja-JP")


def test_a_picture_with_no_part_of_a_date() -> None:
    with pytest.raises(FieldValueError):
        date_in_word_picture("\u0e27 \u0e14\u0e14\u0e14\u0e14 \u0e1b\u0e1b\u0e1b\u0e1b", FIRST, "th-TH")
    assert date_in_word_picture("'\u0e27' /", FIRST) == "\u0e27 /"


def test_a_letter_after_a_quoted_one_is_kept() -> None:
    assert convert_date_pattern("dddd', den 'd. MMMM") == "EEEE', den 'd. MMMM"
    assert convert_date_pattern("dddd 'the' d") == "EEEE 'the 'd"


@pytest.mark.parametrize(
    ("language", "day", "timed", "long"),
    [
        (None, "2/1/2027", "2/1/2027 3:05 PM", "2/1/2027 3:05:00 PM"),
        ("en-AU", "1/02/2027", "1/02/2027 3:05 PM", "1/02/2027 3:05:00 PM"),
        ("en-GB", "01/02/2027", "01/02/2027 15:05", "01/02/2027 15:05:00"),
        ("de", "01.02.2027", "01.02.2027 15:05", "01.02.2027 15:05:00"),
        ("de-XX", "01.02.2027", "01.02.2027 15:05", "01.02.2027 15:05:00"),
        ("ja-JP", "2027/02/01", "2027/02/01 15:05", "2027/02/01 15:05:00"),
        ("hu-HU", "2027. 02. 01.", "2027. 02. 01. 15:05", "2027. 02. 01. 15:05:00"),
        ("bg-BG", "1.2.2027 \u0433.", "1.2.2027 \u0433. 15:05", "1.2.2027 \u0433. 15:05:00"),
        ("tlh", "2/1/2027", "2/1/2027 3:05 PM", "2/1/2027 3:05:00 PM"),
    ],
)
def test_the_short_form_of_a_date(language: str | None, day: str, timed: str, long: str) -> None:
    assert short_date(FIRST, language) == day
    assert short_date(FIRST, language, timed=True) == timed
    assert short_date_long_time(FIRST, language) == long


def test_every_culture_of_windows_writes_a_date() -> None:
    """In each, the year, the day and the time are there, and no letter of a pattern is left."""
    for line in files("docx4j_py.resources").joinpath("windows-date-time-formats.tsv").read_text("utf-8").splitlines():
        if not line.startswith("#"):
            name, _, long_time, _, pm = line.split("\t")
            shown = short_date_long_time(FIRST, name)
            assert "27" in shown and re.search("[:.]0?5", shown) and (pm in shown) == ("tt" in long_time or not pm), name
            assert not re.search("yy|MM|dd|HH|hh|mm|ss|tt", shown.replace(pm, "") if pm else shown), name
            assert windows_date_format(name) is not None


def test_a_date_with_no_picture_goes_by_the_documents_language() -> None:
    """Word's answers in a German document (``q2-fields-de``), the same in a run in English."""
    ours = _read("property-dates/q2-fields-de")
    rows = [line.split("\t") for line in (FIXTURES / "property-dates" / "answers-2.tsv").read_text("utf-8").splitlines()]
    asked = {r[1]: r[5] for r in rows if r[0] == "q2-fields-de" and r[4] in ("CREATEDATE", "SAVEDATE", "PRINTDATE")}
    assert len(asked) == 6 and asked["C018"] == "08.12.2027 16:04:00"
    # PRINTDATE keeps its stored result in the text model (CR-025 D14)
    assert {case: ours[case] for case in asked if ours[case] != "stale"} == {c: w for c, w in asked.items() if c not in ("C009", "C020")}
    # DOCPROPERTY, which Word writes by its own computer's settings, is in the document's short form
    assert [ours[case] for case in ("C001", "C004", "C012", "C015")] == ["08.12.2027", "08.12.2027 16:04"] * 2


def test_date_and_time_with_no_picture_go_by_their_runs_language() -> None:
    """Word's answers on 1 January 2027 at 7:14 in a German document (docx4j-core-ts CR-042 section 9.3)."""
    german, clock = load(FIXTURES / "property-dates" / "q2-fields-de.docx"), lambda: datetime.datetime(2027, 1, 1, 7, 14, tzinfo=datetime.UTC)
    shown = {
        language: [evaluate(f" {name} ", FieldContext(german, clock=clock, zone="UTC", language=language)) for name in ("DATE", "TIME")]
        for language in (None, "en-US", "pl-PL")
    }
    assert shown == {None: ["01.01.2027", "7:14 "], "en-US": ["1/1/2027", "7:14 AM"], "pl-PL": ["01.01.2027", "7:14 AM"]}


def test_a_caller_who_names_no_language_has_the_documents() -> None:
    german = load(FIXTURES / "property-dates" / "q2-fields-de.docx")
    context = FieldContext(german, zone="Australia/Sydney")
    assert (context.language, context.document_language) == ("de-DE", "de-DE")
    assert evaluate(r' CREATEDATE \@ "d. MMMM yyyy" ', context) == "8. Dezember 2027"
    assert evaluate(r' QUOTE "2027-12-08" \@ "dddd" ', context) == "Mittwoch"
    context.language = "fr-FR"
    assert evaluate(r' CREATEDATE \@ "d MMMM yyyy" \* Upper ', context) == "8 D\u00c9CEMBRE 2027"
    context.language = " "
    assert context.language == "de-DE"
    assert FieldContext().language is None and FieldContext(create_package()).language == "en-US"


def test_names_are_looked_up_by_any_spelling_of_a_tag() -> None:
    assert word_date_names("PL_pl") is word_date_names("pl-PL") is not None
    assert word_date_names("") is word_date_names(None) is word_date_names("xx") is None
    assert word_date_names("de-Latn-DE-1996") is word_date_names("de")
