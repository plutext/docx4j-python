"""A count of 0, a legal-style number and a start of -1, as Word draws them. CR-033 section 17.3.

Held to Word's text saves of three files of its round ``wd116`` (``tests/fixtures/list-zero/``).
"""

from __future__ import annotations

import hashlib

import pytest
from conftest import FIXTURES
from test_list_start import NONE, _labels, _lvl

from docx4j_py import load
from docx4j_py.model.listnumbering import CUSTOM_FORMATS, FORMATS, format_value
from docx4j_py.model.text import extract, plain_text

WORD = FIXTURES / "list-zero"


def _lines(text: str) -> list[str]:
    """Without spaces: Word writes one for a label's empty numeral. Nor a zero-width non-joiner, which it puts after an Arabic letter."""
    return ["".join(line.split()).replace("\u200c", "") for line in text.splitlines()]


def _word(name: str) -> list[str]:
    return _lines((WORD / f"{name}-word365.txt").read_text(encoding="utf-8-sig"))


def _ours(name: str) -> list[str]:
    """By the text model, held to the content API's reader."""
    package = load(WORD / f"{name}.docx")
    lines = _lines(plain_text(extract(package)))
    assert lines == _lines(
        "\n".join(f"{p.list_item.list_string} {p.text}" if p.is_list_item else p.text for p in package.body.paragraphs)
    )
    return lines


def test_the_fixtures_are_words() -> None:
    for line in (WORD / "SHA1SUMS").read_text().splitlines():
        digest, name = line.split("  ")
        assert hashlib.sha1((WORD / name).read_bytes()).hexdigest() == digest, name


@pytest.mark.parametrize("name", ["zero-inherited", "st4-minus"])
def test_words_labels(name: str) -> None:
    assert _ours(name) == _word(name)


def test_zero_in_every_format_with_a_formatter() -> None:
    """A caption, then the items ``zero``, ``one`` and ``two``, for each of 59 formats."""
    word, ours = _word("zero-formats"), _ours("zero-formats")
    assert len(word) == len(ours) == 1 + 59 * 4 + 1
    held = 0
    for at in range(1, 1 + 59 * 4, 4):
        name = word[at]
        assert ours[at] == name
        if name in FORMATS or name.startswith("custom"):
            assert ours[at + 1 : at + 4] == word[at + 1 : at + 4], name
            held += 1
    assert held == 27


def test_the_formatter_itself_answers_as_docx4j_does() -> None:
    """What Word draws for 0 is a list label's; ``format_value`` serves the field switches too, which weren't asked."""
    assert format_value("russianUpper", 0) == "0"
    assert format_value("chineseCounting", 0) == "\u96f6"


@pytest.mark.parametrize("custom", CUSTOM_FORMATS)
def test_a_custom_format_from_zero(custom: str) -> None:
    level = _lvl(0, "custom", "%1.", 0).replace('w:val="custom"', f'w:val="custom" w:format="{custom}"')
    first, second = _labels(level, NONE, 0, 0).split()
    assert second == f"{CUSTOM_FORMATS[custom](1)}."
    expected = {"0": ".", "a": ".", "A": ".", "\u0430": ".", "\u4e00": "\u3007."}
    if custom.startswith("0"):
        assert first == f"{CUSTOM_FORMATS[custom](0)}."
    elif custom[0] in "\u03b1\u0391":
        assert first == "0."  # the Greek numerals': not measured
    else:
        assert first == expected[custom[0]]


def _legal(num_fmt: str, first: str = "upperRoman") -> str:
    own = _lvl(1, num_fmt, "%1.%2", 1).replace("<w:lvlText", "<w:isLgl/><w:lvlText")
    return _labels(_lvl(0, first, "%1.", 1) + own, NONE, 0, 1, 1)


def test_a_legal_level_shows_its_own_number_in_decimal_too() -> None:
    for num_fmt in ("decimal", "upperLetter", "lowerRoman"):
        assert _legal(num_fmt) == "I. 1.1 1.2"


def test_a_decimal_zero_level_keeps_its_own() -> None:
    """Word's Article / Section numbering: ``Section 1.01``."""
    assert _legal("decimalZero") == "I. 1.01 1.02"


def test_a_negative_start_leaves_the_level_no_label() -> None:
    package = load(WORD / "st4-minus.docx")
    items = [p.list_item for p in package.body.paragraphs if p.is_list_item]
    assert [item.list_string for item in items] == ["(III)", "(IV)", "", ""]
    # an instance's own level, which states a start it can read, is that level
    good = f'<w:lvlOverride w:ilvl="0">{_lvl(0, "decimal", "%1)", 4)}</w:lvlOverride>'
    assert _labels(_lvl(0, "upperLetter", "%1.", -1), good, 0, 0) == "4) 5)"
