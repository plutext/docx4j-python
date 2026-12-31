"""A list's numbers in letters, words and counting characters, as Word writes them to 32766. CR-033 section 17.4.

Held to Word's text saves of files of docx4j-core-ts's rounds ``core-ts-number-formats`` and ``core-ts-language`` and
docx4j's ``cr043-tw1`` (``tests/fixtures/number-formats/``), through the text model and the content API's reader.
"""

from __future__ import annotations

import hashlib
import re

import pytest
from conftest import FIXTURES

from docx4j_py import load
from docx4j_py.model.listnumbering import FORMATS, format_value
from docx4j_py.model.text import extract, plain_text

WORD = FIXTURES / "number-formats"
#: ``[label] 21`` or ``[label] C011``, a field's ``C127 [..]`` not among them.
_ITEM = re.compile(r"^\[(.*)\] (C?\d+)$", re.MULTILINE)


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


def _by_format(text: str) -> dict[str, list[tuple[str, str]]]:
    """Each format's items; a document's lists follow a line naming the format."""
    parts = re.split(r"^FORMAT (\w+)$", text, flags=re.MULTILINE)
    return {name: _ITEM.findall(body) for name, body in zip(parts[1::2], parts[2::2], strict=True)}


@pytest.mark.parametrize("name", ["nf1-counting-a", "nf2-counting-b"])
def test_the_ideographs_counting_formats_are_words(name: str) -> None:
    word = _by_format((WORD / f"{name}-word365.txt").read_text(encoding="utf-8-sig"))
    ours = _by_format(plain_text(extract(load(WORD / f"{name}.docx"))))
    assert list(ours) == list(word) and len(word) == 7
    held = [fmt for fmt in word if fmt in FORMATS]
    assert held == {"nf1-counting-a": ["ideographDigital"]}.get(name, ["ideographLegalTraditional", "taiwaneseCountingThousand"])
    for fmt in held:
        assert len(word[fmt]) == 347
        assert ours[fmt] == word[fmt], fmt


def test_every_legal_style_line_is_words() -> None:
    """``w:isLgl``: every number decimal, whatever its level's format, but ``decimalZero``, own or taken from above (``01.1.``)."""
    word = (WORD / "lg-own-formats-word365.txt").read_text(encoding="utf-8-sig").splitlines()
    assert len(word) == 138 and "01.1. under a" in word
    ours = plain_text(extract(load(WORD / "lg-own-formats.docx"))).replace("\t", " ")  # Word's save has a space for the label's tab
    assert ours.splitlines() == word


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
        ("taiwaneseCountingThousand", 11, "\u5341\u4e00"),
        ("taiwaneseCountingThousand", 110, "\u4e00\u767e\u4e00\u5341"),
        ("taiwaneseCountingThousand", 100000, "100000"),
        ("ideographLegalTraditional", 10, "\u58f9\u62fe"),
        ("ideographLegalTraditional", 1001, "\u58f9\u4edf\u96f6\u58f9"),
        ("ideographDigital", 10, "\u4e00\u3007"),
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
