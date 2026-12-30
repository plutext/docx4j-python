"""A list's custom number format is kept, and numbered as Word numbers it. CR-033 section 17.

Word writes ``w:numFmt w:val="custom"`` with its ``w:format`` in an ``mc:AlternateContent`` in the ``w:lvl``. The model
had no place for either, so a save that changed the numbering part, such as one after adding a list, was refused
(``SaveLossError``), and 0.2.0 dropped them; the labels were plain decimal. Schema patch 11 and the formats are docx4j's
(``6ccfaaa53`` and ``936cc3ccb``, its CR-088 part 3), whose ``CustomNumberFormatTest`` these cases follow. The labels are
Word's own (``word-labels.tsv``).
"""

from __future__ import annotations

import csv
import hashlib
import io
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest

from docx4j_py import load
from docx4j_py.fragments import to_xml, wml
from docx4j_py.model.content.api_script import to_api_script
from docx4j_py.model.listnumbering import CUSTOM_FORMATS, format_value, num_fmt_of
from docx4j_py.model.listnumbering.formats import reset_warnings, warned
from docx4j_py.model.text import extract, markdown, plain_text
from docx4j_py.openpackaging import LoadOptions
from docx4j_py.openpackaging.save_gate import SaveLossError
from docx4j_py.wml import NumberFormat

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures" / "custom-num-fmt"
W14_FORM = FIXTURES / "custom-w14.docx"
BARE = FIXTURES / "custom-bare.docx"
UNKNOWN = FIXTURES / "custom-unknown-w14.docx"
THREE_DIGITS = "001, 002, 003, ..."

#: Word's labels for ``custom-w14.docx``'s eleven lists.
W14_LABELS = [
    "001.", "002.", "003.", "009.", "010.", "011.", "099.", "100.", "101.", "999.", "1000.", "1001.",
    "001.", "002.", "003.", "01.", "02.", "03.", "99.", "100.", "101.",
    "0001.", "0002.", "0003.", "0999.", "1000.", "1001.",
    "00001.", "00002.", "00003.", "09999.", "10000.", "10001.",
]  # fmt: skip


def word_labels() -> dict[str, list[tuple[int, str]]]:
    found: dict[str, list[tuple[int, str]]] = {}
    with (FIXTURES / "word-labels.tsv").open(encoding="utf-8", newline="") as handle:
        for row in csv.DictReader(handle, delimiter="\t", quoting=csv.QUOTE_NONE):
            found.setdefault(row["format"], []).append((int(row["value"]), row["label"]))
    return found


WORD = word_labels()


def labels(package: Any) -> list[str]:
    return [p.list_item.list_string for p in package.body.paragraphs if p.is_list_item]


def numbering_of(package: Any) -> Any:
    return package.main_document_part.numbering_definitions_part


def numbering_xml(data: bytes) -> str:
    return zipfile.ZipFile(io.BytesIO(data)).read("word/numbering.xml").decode()


def levels_of(data: bytes) -> list[str]:
    """What stands between each level's ``w:start`` and ``w:lvlText``, whitespace between elements gone."""
    xml = re.sub(r">\s+<", "><", numbering_xml(data))
    return re.findall(r"<w:lvl [^>]*><w:start [^>]*/>(.*?)<w:lvlText", xml)


def with_numbering(source: Path, change: Any) -> bytes:
    """`source`'s bytes with its numbering part's XML changed."""
    out = io.BytesIO()
    with zipfile.ZipFile(source) as zin, zipfile.ZipFile(out, "w") as zout:
        for info in zin.infolist():
            content = zin.read(info.filename)
            if info.filename == "word/numbering.xml":
                content = change(content.decode()).encode()
            zout.writestr(info, content)
    return out.getvalue()


def test_the_fixtures_are_docx4js_and_words() -> None:
    lines = [line.split() for line in (FIXTURES / "SHA1SUMS").read_text().splitlines()]
    assert {name for _digest, name in lines} == {p.name for p in FIXTURES.iterdir()} - {"README.md", "SHA1SUMS"}
    for digest, name in lines:
        assert hashlib.sha1((FIXTURES / name).read_bytes()).hexdigest() == digest, name


# -- the labels ---------------------------------------------------------------


@pytest.mark.parametrize("name", sorted(WORD))
def test_every_label_is_words(name: str) -> None:
    """705 labels in 20 formats. One Word doesn't know is decimal, however plain it is."""
    built_in = name == "japaneseCounting"
    for value, label in WORD[name]:
        drawn = format_value(name, value) if built_in else format_value("custom", value, None, name)
        assert drawn == label, (name, value)
    if not built_in and name not in CUSTOM_FORMATS:
        assert all(label == str(value) for value, label in WORD[name])


def test_every_custom_format_known_here_was_measured() -> None:
    assert set(CUSTOM_FORMATS) <= set(WORD)


def test_a_custom_format_stated_nowhere_and_the_two_money_formats_are_decimal() -> None:
    """Rounds ``cr088-w1`` p07b, p08a and p08b."""
    assert format_value("custom", 21) == "21"
    assert format_value("bahtText", 21) == "21"
    assert format_value("dollarText", 21) == "21"


def test_a_count_a_format_cannot_say_is_decimal() -> None:
    assert format_value("custom", 0, None, "\u03b1, \u03b2, \u03b3, ...") == "0"
    assert format_value("custom", 0, None, "a, \u00e7, \u011d, ...") == "0"
    assert format_value("japaneseCounting", 100000) == "100000"


def test_each_unknown_format_is_warned_about_once_and_no_more_than_a_hundred(caplog: pytest.LogCaptureFixture) -> None:
    reset_warnings()
    try:
        for value in (1, 2):
            format_value("custom", value, "numId 1 ilvl 0", "x, y, z, ...")
        [record] = [record for record in caplog.records if record.levelname == "WARNING"]
        assert "'x, y, z, ...'" in record.getMessage() and "numId 1 ilvl 0" in record.getMessage()
        for number in range(150):
            format_value("custom", 1, None, f"any text {number}")
        assert len(warned) == 100
    finally:
        reset_warnings()


# -- kept, and numbered -------------------------------------------------------


@pytest.mark.parametrize("mode", ["preserve", "word"])
def test_words_form_is_kept_by_an_edit_and_numbered_in_both_load_modes(mode: str) -> None:
    """``CustomNumberFormatTest.wordsFormIsKeptAndNumberedInBothLoadModes``, the numbering part changed between."""
    options = LoadOptions(strict=True, mc_load_mode=mode)
    data = W14_FORM.read_bytes()
    before = levels_of(data)
    assert len(before) == 11 and all(level.startswith("<mc:AlternateContent>") for level in before)
    for _pass in range(2):  # as read, then as saved
        package = load(data, options=options)
        lvl = numbering_of(package).contents.abstract_num[0].lvl[0]
        assert lvl.num_fmt is None
        [choice] = lvl.alternate_content.choice
        [custom] = choice.any_element
        [fallback] = lvl.alternate_content.fallback.any_element
        assert (custom.val, custom.format) == (NumberFormat.CUSTOM, THREE_DIGITS)
        assert (fallback.val, fallback.format) == (NumberFormat.DECIMAL, None)
        assert num_fmt_of(lvl) is custom
        assert labels(package)[: len(W14_LABELS)] == W14_LABELS
        assert numbering_of(package).skipped == []
        package.body.insert_markdown("1. added\n")
        data = package.save()
        assert package.last_save.dropped == [] and package.last_save.lost == []
        assert levels_of(data)[:11] == before, "in its place in the level, both branches"
        assert "xmlns:w14=" in numbering_xml(data), "declared, for Requires"


@pytest.mark.parametrize("normalise", [True, False])
def test_a_bare_custom_format_is_kept_and_numbered(normalise: bool) -> None:
    """``bareCustomIsKeptAndNumbered``: Word reads it alike, and saves it in the other form."""
    package = load(BARE, options=LoadOptions(strict=True))
    lvl = numbering_of(package).contents.abstract_num[0].lvl[0]
    assert (lvl.num_fmt.val, lvl.num_fmt.format, lvl.alternate_content) == (NumberFormat.CUSTOM, THREE_DIGITS, None)
    assert num_fmt_of(lvl) is lvl.num_fmt
    assert labels(package) == ["001.", "002.", "003.", "099.", "100.", "101."]
    package.body.insert_markdown("- added\n")
    saved = package.save(normalise=normalise)
    assert numbering_xml(saved).count(f'<w:numFmt w:val="custom" w:format="{THREE_DIGITS}"/>') == 2


def test_an_unknown_format_is_decimal_and_not_the_fallbacks() -> None:
    """``anUnknownFormatIsDecimal``: the Fallback is ``upperRoman`` here. The fourth list's is the CJK one, which Word knows."""
    found = labels(load(UNKNOWN))
    assert len(found) == 30
    for index in range(10):
        wanted = ["\u4e00.", "\u4e8c.", "\u4e09."] if index == 3 else ["1.", "2.", "3."]
        assert found[3 * index : 3 * index + 3] == wanted, index


def test_the_preprocessor_leaves_the_custom_format_bare() -> None:
    """``mce_preprocess`` replaces the element with the branch Word takes, whose format is now read."""
    package = load(W14_FORM, options=LoadOptions(mce_preprocess=True))
    lvl = numbering_of(package).contents.abstract_num[0].lvl[0]
    assert (lvl.num_fmt.val, lvl.num_fmt.format, lvl.alternate_content) == (NumberFormat.CUSTOM, THREE_DIGITS, None)
    assert labels(package) == W14_LABELS


def test_the_branch_word_takes_is_read() -> None:
    """A Choice requiring what Word doesn't understand: the Fallback's format, and in the typed reading too."""
    data = with_numbering(W14_FORM, lambda xml: xml.replace('Requires="w14"', 'xmlns:zz="urn:zz" Requires="zz"')
                          .replace('<w:numFmt w:val="decimal"/>', '<w:numFmt w:val="upperRoman"/>'))
    package = load(data)
    assert labels(package)[:3] == ["I.", "II.", "III."]
    assert num_fmt_of(numbering_of(package).contents.abstract_num[0].lvl[0]).val is NumberFormat.UPPER_ROMAN


def test_an_overriding_level_has_either_form() -> None:
    """``anOverridingLevel``: the instance's own ``w:lvl``, four digits over three, then a plain one over that."""
    levels = re.findall(r"<w:lvl .*?</w:lvl>", numbering_xml(W14_FORM.read_bytes()), re.S)
    four = next(found for found in levels if '"0001, 0002, 0003, ..."' in found)

    def overridden(by: str) -> bytes:
        return with_numbering(W14_FORM, lambda xml: re.sub(
            r'(<w:num w:numId="1">.*?)(</w:num>)', rf'\1<w:lvlOverride w:ilvl="0">{by}</w:lvlOverride>\2', xml, count=1, flags=re.S))

    package = load(overridden(four), options=LoadOptions(strict=True))
    assert labels(package)[:3] == ["0001.", "0002.", "0003."]
    package.body.insert_markdown("1. added\n")
    saved = package.save()
    assert labels(load(saved))[:3] == ["0001.", "0002.", "0003."]
    plain = re.sub(r"<mc:AlternateContent>.*?</mc:AlternateContent>", '<w:numFmt w:val="lowerLetter"/>', four, flags=re.S)
    assert labels(load(overridden(plain)))[:3] == ["a.", "b.", "c."]


def test_a_level_with_no_format_is_as_before() -> None:
    lvl = wml('<w:lvl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:ilvl="0"/>')
    assert num_fmt_of(lvl) is None and lvl.alternate_content is None


# -- edits --------------------------------------------------------------------


@pytest.mark.parametrize("source", [W14_FORM, BARE, UNKNOWN], ids=lambda path: path.stem)
@pytest.mark.parametrize("edit", ["markdown", "start_new_list", "set_level_indents"])
def test_every_way_of_changing_the_lists_saves(source: Path, edit: str) -> None:
    """The defect: each was refused with ``SaveLossError``."""
    package = load(source)
    first = next(p for p in package.body.paragraphs if p.is_list_item)
    before = labels(package)
    if edit == "markdown":
        package.body.insert_markdown("1. one\n2. two\n")
    elif edit == "start_new_list":
        package.body.insert_paragraph("new", location="End").start_new_list()
    else:
        first.list.set_level_indents(0, 36, -18)
    again = load(package.save())
    assert labels(again)[: len(before)] == before


def test_setting_a_levels_numbering_replaces_the_custom_format() -> None:
    """Neither form is left beside the new one, as Word's ``w:lvl`` holds one or the other."""
    for source in (W14_FORM, BARE):
        package = load(source)
        first = next(p for p in package.body.paragraphs if p.is_list_item)
        first.list.set_level_numbering(0, "UpperRoman")
        lvl = numbering_of(package).contents.abstract_num[0].lvl[0]
        assert lvl.alternate_content is None and lvl.num_fmt.format is None
        assert labels(package)[:3] == ["I.", "II.", "III."]
        assert labels(load(package.save()))[:3] == ["I.", "II.", "III."]
        first.list.set_level_bullet(0, "Solid")
        assert to_xml(lvl).count("numFmt") == 1


def test_a_second_alternate_content_is_still_listed_and_refused() -> None:
    """The model holds one, as docx4j's does; no document of the portfolio's count has another (docx4j CR-088 section 2)."""
    def twice(xml: str) -> str:
        found = re.search(r"<mc:AlternateContent>.*?</mc:AlternateContent>", xml, re.S)
        assert found
        return xml[: found.end()] + found.group(0) + xml[found.end():]

    package = load(with_numbering(W14_FORM, twice))
    package.body.insert_markdown("- added\n")
    with pytest.raises(SaveLossError) as raised:
        package.save()
    assert raised.value.losses[0].items == ("mc:AlternateContent",)


# -- the text -----------------------------------------------------------------


def test_the_text_shows_words_labels_and_a_markdown_list_its_own_numbers() -> None:
    result = extract(load(W14_FORM))
    numbered = [block.numbering for block in result.blocks if block.numbering is not None]
    assert numbered[0].format == "custom"
    assert "001.\titem 1\n" in plain_text(result)
    assert "\n1. item 1\n2. item 2\n3. item 3\n" in markdown(result), "Markdown's own marker, as for a roman list"


def test_the_api_script_names_the_format_it_cannot_make() -> None:
    [paragraph, *_rest] = [p for p in load(W14_FORM).body.paragraphs if p.is_list_item]
    assert f"level 0's w:numFmt 'custom' ('{THREE_DIGITS}')" in to_api_script(paragraph)
