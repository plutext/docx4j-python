r"""A field's ``\* FirstCap`` changes the first letter alone, as in Word. CR-033 section 17.4.

Held to Word's save of docx4j-core-ts's round ``core-ts-numfmt-2`` (``tests/fixtures/field-capitals/``).
"""

from __future__ import annotations

import hashlib
import re
from pathlib import Path
from typing import Any

import pytest

from docx4j_py import load
from docx4j_py.fragments import to_xml
from docx4j_py.model.fields import FldSimpleModel, apply_formatting_switch
from docx4j_py.model.text import extract, plain_text

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures" / "field-capitals"


def _results(package: Any, fields: str) -> dict[str, str]:
    return dict(re.findall(r"^(C\d+) \[(.*?)\]$", plain_text(extract(package, {"fields": fields})), re.MULTILINE))


def test_the_fixtures_are_words() -> None:
    for line in (FIXTURES / "SHA1SUMS").read_text().splitlines():
        digest, name = line.split("  ")
        assert hashlib.sha1((FIXTURES / name).read_bytes()).hexdigest() == digest, name


def test_first_cap_is_words() -> None:
    """Every ``QUOTE`` and ``REF`` with the switch; the ``=`` fields need ``\\* CardText``, which isn't computed."""
    source = load(FIXTURES / "nw6-caps.docx")
    ours, word = _results(source, "update"), _results(load(FIXTURES / "nw6-caps.word.docx"), "cached")
    assert len(ours) == len(word) == 231
    held = 0
    for paragraph in source.body.paragraphs:
        xml = to_xml(paragraph.element)
        code = "".join(re.findall(r"<w:instrText[^>]*>([^<]*)<", xml)).strip()
        case = re.search(r">(C\d+) \[", xml)
        if case and "firstcap" in code.lower() and not code.startswith("="):
            assert ours[case[1]] == word[case[1]], code
            held += 1
    assert held == 108


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        ("mary SMITH-Jones", "Mary SMITH-Jones"),
        ("(one) TWO", "(One) TWO"),
        ("2nd place", "2nd place"),
        ("\u00dfe", "\u00dfe"),
        ("...", "..."),
        ("", ""),
    ],
)
def test_a_value(value: str, expected: str) -> None:
    model = FldSimpleModel(r"MERGEFIELD x \* FirstCap")
    assert apply_formatting_switch(None, model, value) == expected
