r"""A field's ``\*`` switches as Word 365 applies them: words, letters by a language, numbers, and their order. CR-053.

Held to Word's answers in docx4j-core-ts's rounds (``tests/fixtures/field-switches/``), each place this package differs
from Word on purpose named here with its cause (CR-053 section 5).
"""

from __future__ import annotations

import hashlib
import re
import unicodedata
from collections import Counter
from fractions import Fraction
from pathlib import Path
from xml.sax.saxutils import quoteattr

import pytest
from mini_docx import MiniDocx

from docx4j_py import create_package, load
from docx4j_py.fragments import wml
from docx4j_py.model.fields import (
    FieldContext,
    FldSimpleModel,
    apply_formatting_switch,
    evaluate,
)
from docx4j_py.model.fields.date_texts import is_date_text
from docx4j_py.model.fields.formatting import (
    NO_FORM,
    PICTURE_FIRST,
    FieldFormattingError,
    FieldValueError,
    NumberSymbols,
    _format_number,
    worth_of,
)
from docx4j_py.model.letter_case import lower_case, title_case, upper_case
from docx4j_py.model.text import extract, plain_text
from docx4j_py.wml import CtSettingsDecimalSymbol

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures" / "field-switches"
ANSWERS = [
    line.split("\t")
    for name in ("answers.tsv", "answers-2.tsv")
    for line in (FIXTURES / name).read_text(encoding="utf-8").splitlines()
]


def _rows(file: str, *kinds: str) -> list[list[str]]:
    """The answers for one document: its case, language, content and Word's text, for some kinds of field or all."""
    return [[r[1], r[3], r[4], r[5]] for r in ANSWERS if r[0] == file and (not kinds or r[2] in kinds)]


def _read(name: str) -> dict[str, str]:
    """One of the documents as this package reads it, its fields computed, by case."""
    package = load(FIXTURES / f"{name}.docx")
    package.date_time_zone = "Australia/Sydney"  # where the Windows that made the answers is
    return dict(re.findall(r"^(C\d+) \[(.*)\]$", plain_text(extract(package, {"fields": "update"})), re.MULTILINE))


def _switch(switches: str, value: str, language: str | None = None) -> str:
    return apply_formatting_switch(None, FldSimpleModel(f'QUOTE "" {switches}'), value, language)


def test_the_fixtures_are_the_rounds() -> None:
    lines = (FIXTURES / "SHA1SUMS").read_text().splitlines()
    assert len(lines) == 23
    for line in lines:
        digest, name = line.split()
        assert hashlib.sha1((FIXTURES / name).read_bytes()).hexdigest() == digest, name


# -- words: \* Caps and \* FirstCap ----------------------------------------------------------------------------------


def test_caps_and_first_cap_are_words_beside_digits_and_apostrophes() -> None:
    """All 154, the text's last word as Word has it (the user's decision, 2027-01-02)."""
    ours, rows = _read("d1-digits"), _rows("d1-digits")
    assert len(rows) == 154
    assert [(content, word, ours[case]) for case, _, content, word in rows if ours[case] != word] == []


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("the DON'T", "The DON'T"),
        ("the NASA's", "The NASA's"),
        ("the O'NEIL end", "The O'NEIL End"),
        ("the O'NEIL", "The O'neil"),
        ("in the USA", "In The Usa"),
        ("in the USA.", "In The USA."),
        ("the 1990S", "The 1990S"),
        ("def 12ABC", "Def 12abc"),
        ("the 1A2", "The 1a2"),
        ("the 1A2 end", "The 1A2 End"),
        ("the A'B", "The A'B"),
        ("the 12Abc end", "The 12Abc End"),
        ("the 12aBC", "The 12abc"),
        ("12Abc", "12abc"),
        ("DON'T", "Don't"),
        ("USA", "Usa"),
        ("IN THE USA", "In The Usa"),
    ],
)
def test_caps(text: str, expected: str) -> None:
    assert _switch(r"\* Caps", text) == expected


@pytest.mark.parametrize(
    ("text", "expected"),
    [("\u00bdusa", "\u00bdUsa"), ("(usa", "(Usa"), ("\u2018usa", "\u2018Usa"), ("'usa", "'usa"), ("\u0301usa", "\u0301usa"), ("\u0663usa", "\u0663usa")],
)
def test_first_cap(text: str, expected: str) -> None:
    assert _switch(r"\* FirstCap", text) == expected


# -- letters by a language ---------------------------------------------------------------------------------------------


def _bare(c: str) -> str:
    """A letter with no mark, as Word's capital in France's French or Greece's Greek has it."""
    return {"Đ": "D", "Ħ": "H", "Ł": "L", "Ŀ": "L", "Ŋ": "N", "Ŧ": "T"}.get(c, unicodedata.normalize("NFD", c)[0])


def _marks_kept(ours: str, word: str) -> bool:
    """Whether a text is Word's but for the marks Word drops from capitals."""
    return len(ours) == len(word) and all(o == w or _bare(o) == w for o, w in zip(ours, word, strict=True))


@pytest.mark.parametrize(("file", "count", "marks"), [("c1-letters", 663, 19), ("f1-french", 198, 26)])
def test_every_letter_is_words_but_for_the_marks_it_drops(file: str, count: int, marks: int) -> None:
    """Every letter of Unicode 15.0 that has another case; Word's ``ECOLE`` in France's French isn't copied."""
    ours, rows = _read(file), _rows(file, "case switch")
    assert len(rows) == count
    differ = [(language, ours[case], word) for case, language, _, word in rows if ours[case] != word]
    assert all(language in ("fr-FR", "el-GR") and _marks_kept(mine, word) for language, mine, word in differ), differ
    assert len(differ) == marks


def test_the_capitals_of_24_languages_are_words_but_for_three_things() -> None:
    """The marks it drops, a last sigma at a text's end, and Greek outside Greece, which has no rules in Word."""
    ours, rows, why = _read("g1-capitals"), _rows("g1-capitals", "case switch"), {}
    assert len(rows) == 196
    for case, language, content, word in rows:
        mine = ours[case]
        if mine == word:
            continue
        if language in ("el", "el-CY") and _marks_kept(word, mine):
            why[case] = "greek"
        elif language in ("fr-FR", "el-GR") and _marks_kept(mine, word):
            why[case] = "marks"
        elif mine.replace("ς", "σ") == word.replace("ς", "σ"):
            why[case] = "sigma"
        else:
            pytest.fail(f"{case} {language} {content}: {mine}, Word {word}")
    assert Counter(why.values()) == {"marks": 7, "sigma": 4, "greek": 3}


def test_a_region_word_does_not_know_has_its_languages_letters() -> None:
    """649 tags: the same letters by each, as Word has them but where it knows no rules for the region, or drops a mark."""
    differ = set()
    rows = _rows("l1-tags")
    assert sum(len(tags.split()) for _, tags, _, _ in rows) == 1298
    for _, tags, content, word in rows:
        text, how = re.fullmatch(r'QUOTE "(.*)" \\\* (\w+)', content).groups()
        for tag in tags.split():
            ours = upper_case(text, tag, field=True) if how == "Upper" else lower_case(text, tag)
            if ours != word:
                differ.add((tag, how, ours))
    greek = "I I ß É Ê Ü Ñ Η Ϋ Ϊ"
    assert differ == {
        *((tag, "Lower", "i i ẞ é ή ας") for tag in ("el", "el-CY", "el-GR")),
        *((tag, "Upper", greek) for tag in ("el", "el-CY", "el-GR")),
        ("fr-FR", "Upper", "I I ß É Ê Ü Ñ Ή Ϋ Ϊ"),
        ("tr-CY", "Lower", "ı i ẞ é ή ασ"),
        ("tr-CY", "Upper", "İ I ß É Ê Ü Ñ Ή Ϋ Ϊ"),
    }


def test_letters_past_what_the_rounds_ask_in_a_text() -> None:
    assert [upper_case("aß", tag, field=True) for tag in ("de-DE", "de-CH", "de", "de-AT", "en-US", None)] == ["ASS", "ASS", "ASS", "Aß", "Aß", "Aß"]
    assert [upper_case(text, "de-DE", field=True) for text in ("ß", "a ß b", "ßa")] == ["ß", "A ß B", "ßA"]
    assert upper_case("aß", "de-DE") == "Aß"  # w:caps's, when CR-029 comes
    assert (upper_case("ⓐ", field=True), upper_case("ⓐ")) == ("ⓐ", "Ⓐ")
    for tag in ("el-GR", "el", "el-CY", "EL_gr"):
        assert [lower_case(t, tag) for t in ("ΟΔΟΣ", "Σ", "ΣΣ", "ΣΑΣ’Σ", "ΟΔΟΣ2")] == ["οδος", "ς", "σς", "σας’ς", "οδος2"]
    assert lower_case("ΟΔΟΣ ΟΔΟΣ", "en-US") == "οδοσ οδοσ"
    assert lower_case("\u10a0\u10a5") == "\u10d0\u10d5"
    assert [title_case(t, "hr-HR") for t in ("ǆep", "ǳep", "ǅep", "")] == ["ǅep", "ǲep", "ǅep", ""]
    assert [title_case(t, "tr-TR") for t in ("istanbul", "ISPARTA")] == ["İstanbul", "Isparta"]


def test_every_character_is_the_same_in_every_python() -> None:
    """Python's own tables grow with Unicode, 3.14's with capitals for U+019B and U+0264; Word's letters don't."""
    every = [chr(c) for c in range(0x110000) if not 0xD800 <= c < 0xE000]
    assert sum(upper_case(c) != c for c in every) == 633
    assert sum(lower_case(c) != c for c in every) == 636
    assert all(len(upper_case(c)) == len(lower_case(c)) == 1 for c in every)


_UPPER = r'<w:fldSimple w:instr="QUOTE &quot;istanbul&quot; \* Upper"><w:r>{}<w:t>stored</w:t></w:r></w:fldSimple>'
_TURKISH = '<w:rPr><w:lang w:val="tr-TR"/></w:rPr>'


@pytest.mark.parametrize("form", ["simple", "complex"])
@pytest.mark.parametrize("stated", ["run", "character style", "paragraph style", "defaults", "nowhere"])
def test_the_language_is_the_fields_own_runs(form: str, stated: str) -> None:
    """Its run's, its styles', or the document's: of the first run of a ``w:fldSimple``, or the run a complex field begins in."""
    package = create_package()
    styles = package.style_definitions_part.contents
    lang = '<w:lang w:val="tr-TR"/>' if stated == "defaults" else '<w:lang w:val="en-US"/>'
    styles.doc_defaults.r_pr_default.r_pr.lang = wml(f"<w:rPr>{lang}</w:rPr>").lang
    for kind in ("character", "paragraph"):
        styles.style.append(wml(f'<w:style w:type="{kind}" w:customStyle="1" w:styleId="T{kind}"><w:name w:val="T {kind}"/>{_TURKISH}</w:style>'))
    r_pr = {"run": _TURKISH, "character style": '<w:rPr><w:rStyle w:val="Tcharacter"/></w:rPr>'}.get(stated, "")
    p_pr = '<w:pPr><w:pStyle w:val="Tparagraph"/></w:pPr>' if stated == "paragraph style" else ""
    field = _UPPER.format(r_pr)
    if form == "complex":
        field = (
            f'<w:r>{r_pr}<w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>QUOTE "istanbul" \\* Upper</w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>stored</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
        )
    package.main_document_part.contents.body.content.insert(0, wml(f"<w:p>{p_pr}{field}</w:p>"))
    assert plain_text(extract(package, {"fields": "update"})).strip() == ("ISTANBUL" if stated == "nowhere" else "İSTANBUL")
    assert plain_text(extract(package)).strip() == "stored"


# -- numbers -------------------------------------------------------------------------------------------------------------

#: A number from 0.5 up to 1, which Word gives an error for (CR-053 section 5).
ONE = {
    "CardText": "one", "OrdText": "first", "Ordinal": "1st", "Arabic": "1", "ArabicDash": "- 1 -", "roman": "i", "Roman": "I",
    "alphabetic": "a", "Alphabetic": "A", "Hex": "1",
}  # fmt: skip
#: An amount Word cuts into dollars and cents apart: Word's, and here.
DOLLARS = {
    "-0.5": ("zero and 50/100", NO_FORM),
    "0.995": ("zero and 00/100", "one and 00/100"),
    "0.999": ("zero and 00/100", "one and 00/100"),
    "14.999": ("fourteen and 00/100", "fifteen and 00/100"),
    "999999.999": ("nine hundred ninety-nine thousand nine hundred ninety-nine and 00/100", NO_FORM),
}


@pytest.mark.parametrize(("file", "count", "corrected"), [("n1-words", 328, 20), ("n2-numerals", 511, 35)])
def test_every_number_format_is_words_but_for_its_mistakes(file: str, count: int, corrected: int) -> None:
    """60 numbers and 11 texts in each of the eleven formats: words, numerals, the limits past which each is an error."""
    rows, departures = _rows(file), 0
    assert len(rows) == count
    for case, language, content, word in rows:
        value, switches = re.fullmatch(r'(?:=(?=-?[\d.]+ )|QUOTE ")(.*?)"? (\\\*.*)', content).groups()
        format_ = switches[3:]
        expected = word
        if format_ == "DollarText" and value in DOLLARS:
            was, expected = DOLLARS[value]
            assert word == was, content
        elif format_ in ONE and re.fullmatch(r"0\.(5|55|99|995|999)", value):
            assert word == NO_FORM, content
            expected = ONE[format_]
        departures += expected != word
        assert _switch(switches, value, language) == expected, f"{case} {content}"
    assert departures == corrected


def _sums() -> list[tuple[str, str, str]]:
    lines = (FIXTURES / "sums.tsv").read_text(encoding="utf-8").splitlines()
    return [(*re.fullmatch(r'C\d+\tQUOTE "(.*?)" (.*?)\t(.*)', line).groups(),) for line in lines]


@pytest.mark.parametrize(("text", "switch", "word"), _sums())
def test_a_text_of_several_numbers_is_worked_out_as_a_formula(text: str, switch: str, word: str) -> None:
    """But for the two that are dates, which Word adds up too, ``2007`` and ``0``: left as they are (section 3.6)."""
    assert _switch(switch, text) == (text if text in ("2027-12-08", "8/12/2027") else word)


def test_the_sums_are_all_there() -> None:
    assert len(_sums()) == 89


# -- pictures: \\# ---------------------------------------------------------------------------------------------------


def test_every_picture_of_docx4js_round_is_words() -> None:
    """The 599 fields of ``hash-w1``, read from its own document: the texts, the spaces, the sections, the typed properties.

    All but the 12 of a picture on ``2027-12-08``, a date, which Word makes 2007 of (section 3.6).
    """
    rows = [line.split("\t") for line in (FIXTURES / "hash-w1.tsv").read_text(encoding="utf-8").splitlines()]
    ours = _read("hash-w1")
    assert len(rows) == len(ours) == 599
    differs = [(text, ours[case]) for case, _, code, text, word in rows if ours[case] != word]
    assert differs == [("2027-12-08", "2027-12-08")] * 12


_POINT, _COMMA = NumberSymbols(".", ","), NumberSymbols(",", ".")
_Q, _R, _N = Fraction(52000000) / Fraction("3.4528"), Fraction(52000000, 34528), Fraction("1234567.891")


@pytest.mark.parametrize(
    ("symbols", "number", "picture", "word"),
    [
        (_POINT, _Q, "#.##0,00", "15,060,240.96386"),
        (_POINT, _Q, "#,##0.00", "15,060,240.96"),
        (_POINT, _R, "#.##0,00", "1,506.02410"),
        (_POINT, _N, "#.##0", "1234567.891"),
        (_POINT, _N, "##,##,##0.00", "1,234,567.89"),
        (_POINT, _N, "#'##0.00", "Error! Picture string contains unmatched quotes."),
        (_POINT, _N, "#,##0/00", "1,234,5/68"),
        (_POINT, Fraction(1234567, 891), "#,##0/00", "  1,3/86"),
        (_POINT, _N, "#,##0~~00", "1,234,5~~68"),
        (_POINT, Fraction("-1234.5"), "#,##0.00;(#,##0.00)", "(1,234.50)"),
        (_POINT, Fraction("-1234.5"), "$#,##0.00", "$-1,234.50"),
        (_COMMA, _Q, "#.##0,00", "15.060.240,96"),
        (_COMMA, _R, "#,##0.00", "1.506,02410"),
        (_COMMA, _N, "0,00", "1234567,89"),
        (_COMMA, Fraction(1234567891), "0.00", "1.234.567.891"),
        (_COMMA, Fraction(1234567891), "#,##0", "1234567891,  0"),
        (_COMMA, _N, "#\u00a0##0,00", "1\u00a0234\u00a0567,89"),
        (_POINT, _N, "#\u2019##0.00", "1\u2019234\u2019567.89"),
    ],
)
def test_pictures_in_a_documents_symbols(symbols: NumberSymbols, number: Fraction, picture: str, word: str) -> None:
    """docx4j's rounds ``cr089-at2`` to ``at4``, Word under en-AU and de-DE; the last two under lt-LT and de-CH, whose separators they are."""
    assert _format_number(picture, number, symbols) == word


def test_an_x_before_the_point_drops_the_digits_to_its_left() -> None:
    """Microsoft's rule and its example; a number that doesn't reach the ``x``, and an ``x`` past the first place, are refused."""
    assert _switch(r"\# x##", "111053 + 111439") == "492"
    for picture, text in (("x##", "5"), ("#x#", "1234")):
        with pytest.raises(FieldFormattingError):
            _switch(rf"\# {picture}", text)


def test_a_picture_that_cant_be_written_is_refused() -> None:
    for picture, text in (("0.0.0", "5"), (".00", "95.4"), (".00", "-0.5"), ("0", "9" * 400), ("0", "10^1000"), ("0." + "0" * 5000, "5")):
        with pytest.raises(FieldFormattingError):
            _switch(rf"\# {picture}", text)
    assert _switch(r"\# 0", "9" * 300) == "9" * 300


def test_a_plain_number_with_a_point_is_itself_in_a_document_of_commas() -> None:
    """docx4j's rule, for a picture and not for a ``DOCPROPERTY``: in a text Word takes ``.`` for a group separator there."""
    package = create_package()
    package.main_document_part.document_settings_part.contents.decimal_symbol = CtSettingsDecimalSymbol(val=",")
    for field, text, shown in (("REF", "12.5", "12,5"), ("REF", "1.234", "1234,0"), ("DOCPROPERTY", "12.5", "17,0")):
        assert apply_formatting_switch(package, FldSimpleModel(rf'{field} x \# "0,0"'), text) == shown


def _with_property(value: str, code: str = "DOCPROPERTY Total", language: str = "en-US"):
    """A field stored as ``stored``, in a document whose decimal symbol is a comma, and the value of its property ``Total``."""
    office = "application/vnd.openxmlformats-officedocument."
    relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
    w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    types = "http://schemas.openxmlformats.org/officeDocument/2006/"
    return (
        MiniDocx.body(
            f'<w:p><w:fldSimple w:instr={quoteattr(f" {code} ")}><w:r><w:rPr><w:lang w:val="{language}"/></w:rPr>'
            "<w:t>stored</w:t></w:r></w:fldSimple></w:p>"
        )
        .part(
            "settings.xml",
            office + "wordprocessingml.settings+xml",
            relationship + "settings",
            "rIdSettings",
            f'<w:settings {w}><w:decimalSymbol w:val=","/></w:settings>',
        )
        .package_part(
            "docProps/custom.xml",
            office + "custom-properties+xml",
            relationship + "custom-properties",
            "rIdCustom",
            f'<Properties xmlns="{types}custom-properties" xmlns:vt="{types}docPropsVTypes">'
            f'<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="2" name="Total">{value}</property></Properties>',
        )
        .load()
    )


@pytest.mark.parametrize(
    ("value", "text"),
    [
        ("<vt:r8>14.5</vt:r8>", "14,5"),
        ("<vt:r8>14.0</vt:r8>", "14"),
        ("<vt:i4>-7</vt:i4>", "-7"),
        ("<vt:bool>true</vt:bool>", "Y"),
        ("<vt:bool>0</vt:bool>", "N"),
        ("<vt:r8>1e300</vt:r8>", "stored"),
        ("<vt:i4>seven</vt:i4>", "stored"),
    ],
)
def test_a_property_that_is_a_number_or_a_yes_or_no(value: str, text: str) -> None:
    """In the document's own decimal symbol; one whose form in Word isn't known keeps the field's stored result."""
    package = _with_property(value)
    assert plain_text(extract(package, {"fields": "update"})).strip() == text


@pytest.mark.parametrize(
    ("text", "worth"),
    [
        ("dogs 12", 12),
        ("$14.55", Fraction("14.55")),
        ("1,234", 1234),
        ("12,5", 17),
        ("1\u00a0234", 1234),
        ("10:30", 40),
        ("(5) and 7", 2),
        ("5%", Fraction(1, 20)),
        ("-$5", -5),
        ("$-5", None),
        ("£-5", None),
        ("1e3", None),
        # not asked of Word: this package's own readings
        ("1) 5", 6),
        ("(1 + 2", 3),
        ("f() 5", 5),
        ("% 5", 5),
        ("5 € - 3 €", 2),
        ("12 eggs", 12),
        ("on 2027-12-08T20:05:06", 2018),  # Word's for the date alone, which is left as it is here (section 3.6)
        ("USD14.55", Fraction("14.55")),
        ("2027-12-08T20:05:06", None),
        ("A12", None),
        ("v2.5 of 3", 3),
        ("合計1,234円", 1234),
        ("* 5", None),
        ("3 * * 2", None),
        ("", None),
        ("no number", None),
        ("-", None),
        ("0 ^ -1", None),
        ("(0 - 8) ^ 0.5", None),
    ],
)
def test_worth_of(text: str, worth: Fraction | int | None) -> None:
    assert worth_of(text) == worth


def test_the_documents_own_symbols() -> None:
    german = NumberSymbols(",", ".")
    assert worth_of("1.234,5 - 0,5", german) == 1234
    assert worth_of("12.5", german) == 17
    package = create_package()
    assert NumberSymbols.of(package) == NumberSymbols(".", ",") == NumberSymbols.of(None)
    package.main_document_part.document_settings_part.contents.decimal_symbol = wml('<w:decimalSymbol w:val=","/>')
    assert NumberSymbols.of(package) == german


@pytest.mark.parametrize(
    "text", ["9" * 50_000, "1/3 " * 20_000, "9^999 " * 300, "1/" + "7" * 20_000, "(" * 100_000, "(" * 300 + "5 + 5" + ")" * 300, "9^9^9^9", "2^1000000", "1^" * 499 + "1"]
)
def test_a_hostile_text_is_left_alone_or_an_error(text: str) -> None:
    """No recursion past a limit, and no sum without end: what it gives is the text, or Word's error for a number too large."""
    assert _switch(r"\* ARABIC", text) in (text, NO_FORM, "0")


def test_a_value_that_is_no_whole_number_is_never_one() -> None:
    """The fault of 0.2.0 and 0.3.0, docx4j's too: each was ``1``."""
    values = ["2.5", "12.75", "1,234", "0.2", "hello", "-2.5", ""]
    assert [_switch(r"\* ARABIC", v) for v in values] == ["3", "13", "1234", "0", "hello", "-3", ""]
    assert [_switch(r"\* Roman", v) for v in values] == ["III", "XIII", "MCCXXXIV", " ", "hello", NO_FORM, ""]


@pytest.mark.parametrize("language", ["de-DE", "fr-FR", "ja-JP"])
@pytest.mark.parametrize("format_", ["CardText", "OrdText", "Ordinal", "DollarText"])
def test_a_number_in_another_languages_words_keeps_the_stored_result(language: str, format_: str) -> None:
    """Word writes them in the field's language, whose words this package doesn't have (docx4j-core-ts's CR-042 section 12)."""
    with pytest.raises(FieldValueError):
        _switch(rf"\* {format_} \* Upper", "5", language)
    assert _switch(rf"\* {format_} \* Upper", "no number", language) == "NO NUMBER"
    assert _switch(rf"\* {format_} \* roman", "5", language) == "v"
    assert evaluate(f'QUOTE "5" \\* {format_}', FieldContext(create_package(), language=language)) is None
    assert evaluate(f'QUOTE "5" \\* {format_}', FieldContext(create_package(), language="en-AU")) is not None
    package = create_package()
    package.main_document_part.contents.body.content.insert(
        0,
        wml(f'<w:p><w:fldSimple w:instr="QUOTE 5 \\* {format_}"><w:r><w:rPr><w:lang w:val="{language}"/></w:rPr><w:t>stored</w:t></w:r></w:fldSimple></w:p>'),
    )
    assert plain_text(extract(package, {"fields": "update"})).strip() == "stored"


# -- the order of the switches -------------------------------------------------------------------------------------------


def test_the_order_of_a_fields_switches_is_words() -> None:
    """All 123: ``=`` fields, which aren't computed yet (CR-026), through their switches alone, the rest as the text reads them."""
    ours, rows = _read("s1-switches"), _rows("s1-switches")
    assert len(rows) == 123
    for case, language, content, word in rows:
        found = re.fullmatch(r"=(-?[\d.]+) (.*)", content)
        mine = ours[case] if found is None else _switch(found[2], found[1], language)
        if content == r'CREATEDATE \@ "d MMMM yyyy" \* CardText':
            word = {"two thousand twenty-eight": "1 February 2027"}[word]  # a date isn't added up (section 3.6)
        assert mine == word, f"{case} {content}"


def test_a_date_goes_by_its_own_rules() -> None:
    """With no picture a number format changes nothing; with one, the numbers of what it writes are worked out, unless that
    is a date (section 3.6)."""
    ours, rows = _read("k1-punctuation"), _rows("k1-punctuation", "numbers of a date", "numbers", "other field")
    assert len(rows) == 61
    computed = [r for r in rows if not r[2].startswith("=") and not (r[2].endswith("CardText") and not r[1].startswith("en"))]
    differs = [(ours[case], word) for case, _, _, word in computed if ours[case] != word]
    assert len(computed) == 54
    assert [pair for pair in differs if not is_date_text(pair[0])] == [("1", NO_FORM), ("one", NO_FORM)]  # 1/2
    assert [word for mine, word in differs if is_date_text(mine)] == ["2024", "two thousand twenty-four", "0", "zero", "0", "-2028", "2028"]


# -- dates --------------------------------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    "date",
    [
        "2027-12-08T20:05:06", "2027-12-08T20:05:06Z", "2027-12-08T20:05:06.123+11:00", "2027-12-08", "2027/12/08",
        "2027-12-08 20:05", "8/12/2027", "13/04/2013", "04/13/2013", "8/12/2027 1:05:00 PM", "8-12-2027", "8.12.2027",
        "8 December 2027", "8 Dec 2027", "8-Dec-2027", "8th December 2027", "December 8, 2027", "Wednesday, 8 December 2027",
        "Wednesday, December 8, 2027 8:05 PM", "8. Dezember 2027", "8 d\u00e9cembre 2027", "8 de diciembre de 2027",
        "2027\u5e7412\u67088\u65e5", " 8 December 2027 ", "8 \u0434\u0435\u043a\u0430\u0431\u0440\u044f 2027", "8\u00a0d\u00e9cembre 2027",
        "8\u00a0d\u00e9cembre\u202f2027", "8 de\u0301cembre 2027",
    ],
)  # fmt: skip
def test_a_text_that_is_wholly_a_date_is_left_as_it_is(date: str) -> None:
    """docx4j's list (``510ad47ef``, ``7f76463f4``) and some more; Word adds its numbers up, and the user decided not to (2 January 2027)."""
    package = create_package()
    package.main_document_part.document_settings_part.contents.decimal_symbol = CtSettingsDecimalSymbol(val=",")
    for switch in (r"\* Arabic", r"\* Roman", r"\* CardText", r"\* DollarText", r"\* Hex", r'\# "#,##0.00"'):
        for pkg in (None, package):
            for field in ("QUOTE", "DOCPROPERTY"):
                assert apply_formatting_switch(pkg, FldSimpleModel(f"{field} x {switch}"), date) == date, switch
    assert _switch(r"\* Arabic \* Upper", date) == date.upper()


@pytest.mark.parametrize(
    ("text", "arabic"),
    [
        ("12 dogs 2027", "2039"), ("10:30", "40"), ("12-5", "7"), ("1 February", "1"), ("2027", "2027"), ("13/13/2027", "0"),
        ("2027-13-45", "1969"), ("20-12-5", "3"), ("due 8 December 2027 or 9", "2044"), ("8/12/27", "0"),
    ],
)  # fmt: skip
def test_what_may_not_be_a_date_is_added_up_as_word_does(text: str, arabic: str) -> None:
    assert _switch(r"\* Arabic", text) == arabic


def _property_dates() -> tuple[list[tuple[str, str, str, str]], dict[str, int]]:
    """Each ``DOCPROPERTY`` of core-ts's round ``core-ts-japanese-2`` that isn't as Word has it, and how many there are."""
    rows = [line.split("\t") for line in (FIXTURES / "property-dates" / "answers-2.tsv").read_text(encoding="utf-8").splitlines()]
    differs, counts = [], Counter()
    for name in ("q1-fields", "q2-fields-de", "q4-fields-odd"):
        ours = _read(f"property-dates/{name}")
        for case, language, code, word in [(r[1], r[3], r[4], r[5]) for r in rows if r[0] == name and "DOCPROPERTY" in r[4]]:
            if "\\@" not in code and not re.search(" T[0-3]", code):
                # no picture: Word's own day/month/year, its computer's, where this has the document's language's (section 3.7)
                day, *time = word.split(" ", 1)
                if re.fullmatch(r"\d+/\d+/\d+", day):
                    d, m, y = day.split("/")
                    word = " ".join([f"{int(m)}/{d}/{y}", *time])
                    if name == "q2-fields-de":
                        clock = [{"4:04 PM": "16:04", "7:05 AM": "07:05", "12:02 PM": "12:02"}[t] for t in time]
                        word = " ".join([f"{int(d):02d}.{m}.{y}", *clock])
            counts[name] += 1
            if ours[case] != word:
                differs.append((language, code, word, ours[case]))
    return differs, counts


def test_a_date_property_is_shown_as_word_shows_it() -> None:
    differs, counts = _property_dates()
    assert counts == {"q1-fields": 281, "q2-fields-de": 16, "q4-fields-odd": 6}
    # a picture this can't write: Japanese, Chinese and Korean letters, one unquoted
    kept = [d for d in differs if d[3] == "stale"]
    assert len(kept) == 185
    for _, code, _, _ in kept:
        picture = code.split("\\@ ", 1)[1].strip('"')
        assert re.search("[A-Za-z]", re.sub("'[^']*'|[aA][mM]/[pP][mM]|[dMyHhms]", "", picture)), code
    others = [d for d in differs if d[3] != "stale"]
    # a number format, for which a date is 0 to Word, or its numbers added up: left as the date
    numbers = [d for d in others if re.search(r'CardText|# "0"', d[1])]
    assert len(numbers) == 28 and all(is_date_text(d[3]) for d in numbers)
    # before 1900 Word ignores the picture; here it is applied, as docx4j-core-ts does
    early = [d for d in others if re.search(" D1[2-6] ", d[1])]
    assert len(early) == 15
    # a vt:date, which Word doesn't read and no Word writes
    odd = [d[2:] for d in others if d not in numbers and d not in early]
    assert odd == [("Error! Unknown document property name.", "12/9/2027"), ("Error! Unknown document property name.", "9 December 2027 00:00:00")]


@pytest.mark.parametrize(
    ("code", "language", "shown"),
    [
        ("DOCPROPERTY Total", "en-US", "12/9/2027"),  # 13:00 UTC on the 8th, in Sydney
        (r'DOCPROPERTY Total \@ "d MMMM yyyy, HH:mm"', "en-GB", "9 December 2027, 00:00"),
        (r'DOCPROPERTY Total \@ "d.MM.yyyy"', "de-DE", "9.12.2027"),
        (r'DOCPROPERTY Total \@ "d MMMM yyyy"', "de-DE", "9 Dezember 2027"),
        ('DOCPROPERTY Total \\@ "\u0e27 \u0e14\u0e14\u0e14\u0e14 \u0e1b\u0e1b\u0e1b\u0e1b"', "en-US", "stored"),  # no part of a date
        (r'DOCPROPERTY Total \@ "d MMMM yyyy" \* Upper', "en-US", "9 DECEMBER 2027"),
        (r"DOCPROPERTY total \* CardText", "en-US", "12/9/2027"),
        (r"DOCPROPERTY Total \@ ", "en-US", "Error! Switch argument not specified."),
    ],
)
def test_a_custom_property_that_is_a_date(code: str, language: str, shown: str) -> None:
    package = _with_property("<vt:filetime>2027-12-08T13:00:00Z</vt:filetime>", code, language)
    package.date_time_zone = "Australia/Sydney"
    assert plain_text(extract(package, {"fields": "update"})).strip() == shown


@pytest.mark.parametrize(
    ("switches", "value", "expected"),
    [
        (r'\* Upper \# "0.00"', "5", PICTURE_FIRST),
        (r'\* MERGEFORMAT \# "0.00" \* Upper', "5", PICTURE_FIRST.upper()),
        (r'\# "0.00" \* Arabic', "5.6", "6"),
        (r'\* Upper \@ "d MMMM"', "2027-02-01", PICTURE_FIRST),
        (r'\@ "d MMMM" \* Upper', "2027-02-01", "1 FEBRUARY"),
        (r'\* Upper \@ "d MMMM"', "no date", "NO DATE"),
        (r"\* roman \* Arabic", "121", "121"),
        (r"\* CardText \* Caps", "121", "One Hundred Twenty-One"),
        (r"\* Roman \* Lower", "14", "xiv"),
        (r'\# "0.0"', "1,234.5", "1234.5"),
        (r'\# "0.0" \* Upper', "one", "ONE"),
    ],
)
def test_switches_in_order(switches: str, value: str, expected: str) -> None:
    assert _switch(switches, value) == expected


def test_info_applies_the_switches_once() -> None:
    context = FieldContext(create_package())
    assert evaluate(r' TITLE "15.00" \* DollarText ', context) == "fifteen and 00/100"
    assert evaluate(r' INFO Title "15.00" \* DollarText ', context) == "fifteen and 00/100"  # twice would be: zero and 00/100
