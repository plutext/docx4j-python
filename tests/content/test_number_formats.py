"""A list's numbers in letters, words and counting characters, as Word writes them to 32766. CR-033 section 17.4.

Held to Word's text saves of two files of docx4j-core-ts's rounds ``core-ts-number-formats`` and ``core-ts-language``
(``tests/fixtures/number-formats/``), through the text model and the content API's reader.
"""

from __future__ import annotations

import hashlib
import re

import pytest
from conftest import FIXTURES

from docx4j_py import load
from docx4j_py.model.listnumbering import format_value
from docx4j_py.model.text import extract, plain_text

WORD = FIXTURES / "number-formats"
#: ``[label] 21`` or ``[label] C011``, a field's ``C127 [..]`` not among them.
_ITEM = re.compile(r"^\[(.*)\] (C?\d+)$", re.M)


def _word(name: str) -> list[tuple[str, str]]:
    return _ITEM.findall((WORD / f"{name}-word365.txt").read_text(encoding="utf-8-sig"))


def _ours(name: str) -> list[tuple[str, str]]:
    package = load(WORD / f"{name}.docx")
    items = _ITEM.findall(plain_text(extract(package)))
    listed = [p for p in package.body.paragraphs if p.is_list_item]
    assert items == _ITEM.findall("\n".join(f"{p.list_item.list_string} {p.text}" for p in listed))
    return items


def test_the_fixtures_are_words() -> None:
    lines = [line.split("  ") for line in (WORD / "SHA1SUMS").read_text().splitlines()]
    assert {name for _digest, name in lines} == {p.name for p in WORD.iterdir()} - {"README.md", "SHA1SUMS"}
    for digest, name in lines:
        assert hashlib.sha1((WORD / name).read_bytes()).hexdigest() == digest, name


def test_every_label_to_32766_is_words() -> None:
    """Six formats of 230 values; Word writes a space for a letter's 0, and this package nothing."""
    word = [(label.strip(), value) for label, value in _word("nf7-control")]
    assert len(word) == 6 * 230
    assert _ours("nf7-control") == word


def test_english_words_and_ordinals_are_words() -> None:
    word = _word("w5-en-us")
    assert len(word) == 3 * 42
    assert _ours("w5-en-us") == word


@pytest.mark.parametrize(
    ("num_fmt", "value", "expected"),
    [
        ("cardinalText", 1234, "One thousand two hundred thirty-four"),
        ("ordinalText", 101, "One hundred first"),
        ("chineseCounting", 10, "\u5341"),
        ("chineseCounting", 21, "\u4e8c\u5341\u4e00"),
        ("chineseCounting", 100, "\u4e00\u25cb\u25cb"),
        ("thaiLetters", 4, "\u0e07"),
        ("thaiLetters", 1231, "\u0e01"),
        ("hebrew1", 393, "\u05d0"),
        ("lowerLetter", 780, "z" * 30),
        ("lowerLetter", 781, "a"),
        ("upperLetter", 781, "A"),
        # not measured: as docx4j has them
        ("chineseCountingThousand", 10, "\u4e00\u5341"),
        ("russianLower", 29 * 31, "\u0432" * 33),
        ("chineseCounting", -1, "-1"),
    ],
)
def test_a_value(num_fmt: str, value: int, expected: str) -> None:
    assert format_value(num_fmt, value) == expected
