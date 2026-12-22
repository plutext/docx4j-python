"""Word's emoji, ``w16se:symEx``, as text: WD REQ-601 since 0.104 (the user, 2026-12-22: "do the emoji fix (no need
for a CR)").

Word writes an emoji as an ``mc:AlternateContent`` whose ``Choice Requires="w16se"`` holds a ``w16se:symEx``
(``w16se:char``, the code point in hex) and whose ``Fallback`` holds the character as text. A reader of text takes the
Choice (REQ-302), and until this fix read nothing from it, so the emoji was lost from ``extract``, ``plain_text``,
``markdown``, ``text_of`` and a tracked change's text. docx4j's fix is ``e84af0b92`` (``Extractor.symExText``).

What is held:

* :func:`~docx4j_py.traversal.symex_character`: the hex in either case with leading zeros, nothing where the value
  names no character (missing, empty, not hex, a surrogate, past 10FFFF), a private-use code point as it is;
* docx4j's ``MarkupCompatibilityTest.symExGivesItsCharacter``, ported by name, its cases built in memory;
* the portfolio's ``symex1`` round (``tests/fixtures/symex1/``): each input and Word's save of it, by each load route,
  read as Word's own text save reads it, in every view, by ``extract``, ``plain_text``, ``text_of`` and
  ``Body.text``; Word's saves loading under ``strict=True`` with nothing skipped and no warning;
* the readers beside the text model: ``text_of`` (each ``mce`` mode), ``rtrees.item_text`` (a typed and a wildcard
  element, and the element Word writes it in) and a tracked insertion's text;
* each run's ``office_offset`` agreeing with ``Paragraph.text``, the element one item of its run;
* ``symbols: unicode`` still refused, as docx4j refuses it.

The content API's reading and its edits over an emoji are ``tests/content/test_emoji_items.py``'s.
"""

from __future__ import annotations

import hashlib

import pytest
from conformance import ROOT
from mini_docx import MiniDocx

from docx4j_py import load
from docx4j_py.model import revisions
from docx4j_py.model.content.text_model import office_as_model, segments_of
from docx4j_py.model.revisions import trees as rtrees
from docx4j_py.model.text import (
    TextOptionError,
    TextWarning,
    extract,
    markdown,
    plain_text,
)
from docx4j_py.openpackaging.load import LoadOptions
from docx4j_py.traversal import (
    SYMEX,
    W16SE_NS,
    emoji_text,
    symex_character,
    symex_text,
    text_of,
)

FIXTURES = ROOT / "tests" / "fixtures" / "symex1"
ROUND = ("s01-resave-plain", "s02-resave-emojifont", "s03-read-choice")

W16SE = f' xmlns:w16se="{W16SE_NS}"'
EMOJI_FONT = (
    '<w:rFonts w:ascii="Segoe UI Emoji" w:eastAsia="Segoe UI Emoji" w:hAnsi="Segoe UI Emoji" w:cs="Segoe UI Emoji"/>'
)
#: Word's own ``w:rPr`` on an emoji run: its fonts in an element of their own, which CR-042's pass resolves on load.
WORDS_RPR = (
    f'<w:rPr><mc:AlternateContent><mc:Choice Requires="w16se">{EMOJI_FONT}</mc:Choice><mc:Fallback>{EMOJI_FONT}'
    "</mc:Fallback></mc:AlternateContent></w:rPr>"
)


def symex_run(r_pr: str, codes: str, fallback: str) -> str:
    """A run in Word's form for an emoji: a w16se Choice holding a w16se:symEx for each code, a Fallback holding text.

    docx4j ``MarkupCompatibilityTest.symExRun``.
    """
    choice = "".join(
        f'<w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="{code}"/>' for code in codes.split(" ")
    )
    return (
        f'<w:r>{r_pr}<mc:AlternateContent><mc:Choice Requires="w16se">{choice}</mc:Choice>'
        f"<mc:Fallback><w:t>{fallback}</w:t></mc:Fallback></mc:AlternateContent></w:r>"
    )


def bracketed(run: str) -> str:
    """docx4j ``MarkupCompatibilityTest.bracketed``: ``[`` + the run + ``]``."""
    return f"<w:p{W16SE}><w:r><w:t>[</w:t></w:r>{run}<w:r><w:t>]</w:t></w:r></w:p>"


def text(pkg) -> str:
    """docx4j's ``text(pkg)``: ``PlainText.of(Texts.of(pkg, new TextOptions()))``."""
    return plain_text(extract(pkg))


def words_text(name: str) -> str:
    """Word's UTF-8 text save of a round file, read as a text model's plain text: its BOM gone, CRLF as LF."""
    data = (FIXTURES / f"{name}.utf8.txt").read_bytes().decode("utf-8")
    assert data.startswith("﻿")
    return data[1:].replace("\r\n", "\n")


def office_lines(name: str) -> list[str]:
    """Each paragraph's ``Paragraph.text``: Word's text save's line, each ``w16se:symEx`` Office JS's ``12``.

    core-ts CR-040 D1 (a), its round ``core-ts-emoji``. Only s03 writes the emoji in Word's form (s01 and s02 hold it
    as plain text, which Word's resave keeps, REQ-601's NOTE): each case's brackets hold one code, ``12``, but E's two,
    ``1212``, one element in the input and two in Word's save.
    """
    lines = words_text(name).splitlines()
    if name != "s03-read-choice":
        return lines
    return [lines[0], *(f"{line[:2]}{'12' * len(line[2:-1])}]" for line in lines[1:])]


# ---------------------------------------------------------------------------
# the character a w16se:char names
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("code", "expected"),
    [
        ("1F600", "\U0001f600"),
        ("1f600", "\U0001f600"),
        ("0001F600", "\U0001f600"),
        ("000000001F600", "\U0001f600"),  # leading zeros, however many (docx4j strips them first)
        ("2764", "❤"),
        ("F04A", ""),  # a private-use code point as it is, whatever the font
        ("10FFFF", "\U0010ffff"),
        ("41", "A"),
        ("D800", ""),
        ("DFFF", ""),
        ("D83D", ""),
        ("110000", ""),
        ("1000000", ""),
        ("ZZ", ""),
        ("1F60G", ""),
        (" 1F600", ""),
        ("+1F600", ""),
        ("0x1F600", ""),
        ("", ""),
        (None, ""),
    ],
)
def test_symex_character(code, expected: str) -> None:
    assert symex_character(code) == expected


# ---------------------------------------------------------------------------
# docx4j's test, ported
# ---------------------------------------------------------------------------


def test_sym_ex_gives_its_character() -> None:
    """docx4j ``MarkupCompatibilityTest.symExGivesItsCharacter`` (``e84af0b92``).

    A w16se:symEx gives the code point of its w16se:char, as a w:sym does (REQ-601). Word's own text of the symex1
    round's s03 (2026-11-28), whose Fallbacks held other text: the Choice every time, the hex in either case and with
    leading zeros, two in one Choice in order, a symbol font's private-use code point as it is. docx4j's last assertion
    (drawing takes the Fallback, ``McPurpose.DRAW``) has no counterpart here: this package has no drawing purpose.
    """
    measured = [
        ("1F600", "\U0001f600"),
        ("1f600", "\U0001f600"),
        ("0001F600", "\U0001f600"),
        ("2764", "❤"),
        ("1F44D 1F3FD", "\U0001f44d\U0001f3fd"),
        ("F04A", ""),
        # no character: nothing (a surrogate, past 10FFFF, not hex, empty)
        ("D800", ""),
        ("DFFF", ""),
        ("110000", ""),
        ("ZZ", ""),
        ("", ""),
    ]
    for code, expected in measured:
        pkg = MiniDocx.body(bracketed(symex_run(f"<w:rPr>{EMOJI_FONT}</w:rPr>", code, "fb"))).load()
        assert text(pkg) == f"[{expected}]\n", code
    # no w16se:char at all: nothing
    no_char = symex_run("", "1F600", "fb").replace(' w16se:char="1F600"', "")
    assert text(MiniDocx.body(bracketed(no_char)).load()) == "[]\n"
    # Word's own save of one (s03's): the Fallback the same character, and the run's fonts in an
    # mc:AlternateContent of their own in w:rPr, which the load resolves; the branches agree, so no warning
    pkg = MiniDocx.body(bracketed(symex_run(WORDS_RPR, "1F600", "\U0001f600"))).load()
    assert text(pkg) == "[\U0001f600]\n"
    assert extract(pkg).warnings == []
    # a Fallback with other text differs, as any other branch with text would (REQ-307)
    pkg = MiniDocx.body(bracketed(symex_run("", "1F600", "fb"))).load()
    (warning,) = extract(pkg).warnings
    assert warning.kind == TextWarning.MCE_BRANCHES_DIFFER
    assert warning.branch == 'mc:Choice Requires="w16se"'


@pytest.mark.parametrize("route", ["preserve", "mce_preprocess", "word"])
def test_each_load_route_reads_the_same_character(route: str) -> None:
    """The element kept whole (the default), replaced by Word's branch on load, or read in ``mc_load_mode="word"``."""
    data = MiniDocx.body(bracketed(symex_run(WORDS_RPR, "1F600 1F3FD", "\U0001f600\U0001f3fd"))).save()
    options = {
        "preserve": LoadOptions(),
        "mce_preprocess": LoadOptions(mce_preprocess=True),
        "word": LoadOptions(mc_load_mode="word"),
    }[route]
    pkg = load(data, options=options)
    for view in ("accepted", "original", "markup"):
        assert plain_text(extract(pkg, view=view)) == "[\U0001f600\U0001f3fd]\n", view
    assert "\U0001f600\U0001f3fd" in markdown(extract(pkg))
    assert text_of(pkg.main_document_part.contents.body) == "[\U0001f600\U0001f3fd]"


def test_symbols_unicode_is_still_refused() -> None:
    """docx4j refuses ``symbols: unicode`` (no glyph tables), so the WD's clause for a symbol font's ``w16se:symEx``
    under it has no reading to port: the font a ``w16se:symEx`` names is never consulted (REQ-601's NOTE, 0.104)."""
    pkg = MiniDocx.body(bracketed(symex_run("", "F04A", "fb"))).load()
    with pytest.raises(TextOptionError):
        extract(pkg, symbols="unicode")


# ---------------------------------------------------------------------------
# the symex1 round
# ---------------------------------------------------------------------------


def test_the_round_is_the_one_copied() -> None:
    """Every file ``SHA1SUMS`` lists, byte for byte, and nothing else beside it but the README."""
    listed = {}
    for line in (FIXTURES / "SHA1SUMS").read_text(encoding="utf-8").splitlines():
        digest, name = line.split("  ", 1)
        listed[name] = digest
    assert len(listed) == 9
    for name, digest in listed.items():
        assert hashlib.sha1((FIXTURES / name).read_bytes()).hexdigest() == digest, name
    assert {path.name for path in FIXTURES.iterdir()} == {*listed, "SHA1SUMS", "README.md"}


@pytest.mark.parametrize("saved_by", ["input", "word"])
@pytest.mark.parametrize("name", ROUND)
@pytest.mark.parametrize("route", ["preserve", "mce_preprocess", "strict"])
def test_each_round_file_reads_as_words_own_text_save(name: str, saved_by: str, route: str) -> None:
    """The text model's plain text of each file is Word's UTF-8 text save of it, character for character.

    s03's Fallbacks hold other text (``fbA`` to ``fbF``): Word's text gives the Choice every time, and so does this.
    """
    path = FIXTURES / (f"{name}.docx" if saved_by == "input" else f"{name}.word.docx")
    options = {
        "preserve": LoadOptions(),
        "mce_preprocess": LoadOptions(mce_preprocess=True),
        "strict": LoadOptions(strict=True),
    }[route]
    pkg = load(path, options=options)
    expected = words_text(name)
    for view in ("accepted", "original", "markup"):
        assert plain_text(extract(pkg, view=view)) == expected, view
    body = pkg.main_document_part.contents.body
    assert text_of(body) + "\n" == expected
    # the content API's Office JS readers give 12 for each w16se:symEx, the text model the character (CR-040 D1)
    assert [paragraph.text for paragraph in pkg.body.paragraphs] == office_lines(name)
    assert pkg.main_document_part.skipped == []


def test_words_saves_load_cleanly_and_warn_of_nothing() -> None:
    """Word's save of s03 holds its seven ``w16se:symEx`` runs, each with Word's ``w:rPr`` pair: ``strict=True``
    loads it (CR-042), nothing is skipped, and the branches agree, so the text model warns of nothing. The input's
    Fallbacks differ from its Choices, one ``mce.branches_differ`` a paragraph (REQ-307)."""
    for name in ROUND:
        pkg = load(FIXTURES / f"{name}.word.docx", options=LoadOptions(strict=True))
        part = pkg.main_document_part
        assert part.contents is not None
        assert part.skipped == [] and part.warnings == []
        assert extract(pkg).warnings == []
    part = load(FIXTURES / "s03-read-choice.word.docx").main_document_part
    assert part.contents is not None
    assert len(part.resolved_alternate_content) == 7, "Word's w:rPr pair on each emoji run, resolved"
    source = extract(load(FIXTURES / "s03-read-choice.docx"))
    kinds = [warning.kind for warning in source.warnings]
    assert kinds == [TextWarning.MCE_BRANCHES_DIFFER] * 6


def test_s03_by_case() -> None:
    """The six cases of s03 one by one, the input's and Word's save's alike."""
    expected = ["\U0001f600", "\U0001f600", "\U0001f600", "❤", "\U0001f44d\U0001f3fd", ""]
    for file in ("s03-read-choice.docx", "s03-read-choice.word.docx"):
        lines = plain_text(extract(load(FIXTURES / file))).splitlines()
        assert lines[0] == "symex1 s03-read-choice.docx"
        assert lines[1:] == [f"{label}[{character}]" for label, character in zip("ABCDEF", expected, strict=True)]


# ---------------------------------------------------------------------------
# the readers beside the text model
# ---------------------------------------------------------------------------


def _wildcard(qname: str, attributes: dict | None = None, children: list | None = None):
    from docx4j_xsdata.formats.dataclass.models.generics import AnyElement

    return AnyElement(qname=qname, attributes=attributes or {}, children=children or [])


def test_a_typed_and_a_wildcard_element_read_alike() -> None:
    pkg = MiniDocx.body(bracketed(symex_run("", "1F600", "fb"))).load()
    (element,) = [item for item in pkg.main_document_part.contents.body.content[0].content[1].content]
    assert type(element).__name__ == "AlternateContent"
    (typed,) = element.choice[0].any_element
    assert symex_text(typed) == "\U0001f600"
    assert emoji_text(element) == "\U0001f600"
    assert rtrees.item_text(typed) == rtrees.item_text(element) == "\U0001f600"
    wildcard = _wildcard(SYMEX, {f"{{{W16SE_NS}}}char": "1f44d"})
    assert symex_text(wildcard) == "\U0001f44d"
    assert rtrees.item_text(wildcard) == "\U0001f44d"
    # an unqualified char is not w16se:char, as the typed parse reads it
    assert symex_text(_wildcard(SYMEX, {"char": "1F600"})) == ""
    # not a w16se:symEx: None, so that a reader goes on to its other rules
    assert symex_text(_wildcard("{urn:x}symEx", {f"{{{W16SE_NS}}}char": "1F600"})) is None
    assert symex_text(element) is None


def test_the_element_is_emoji_only_where_words_branch_holds_nothing_else() -> None:
    """A branch with anything beside its ``w16se:symEx`` is no emoji: the general rule for a kept element reads it."""
    mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    symex = _wildcard(SYMEX, {f"{{{W16SE_NS}}}char": "1F600"})
    other = _wildcard(f"{{{rtrees.W_NS}}}t", children=["x"])

    def element(*children):
        choice = _wildcard(f"{{{mc}}}Choice", {"Requires": "w16se"}, list(children))
        return _wildcard(f"{{{mc}}}AlternateContent", children=[choice])

    assert emoji_text(element(symex)) is not None
    assert emoji_text(element(symex, other)) is None
    assert emoji_text(element()) is None


def test_text_of_in_each_mce_mode() -> None:
    """``resolve`` reads Word's branch once; ``all`` reads every branch, so twice (its documented double count)."""
    pkg = MiniDocx.body(bracketed(symex_run(WORDS_RPR, "1F600", "\U0001f600"))).load()
    body = pkg.main_document_part.contents.body
    assert text_of(body) == "[\U0001f600]"
    assert text_of(body, mce="all") == "[\U0001f600\U0001f600]"
    assert text_of(body, mce="none") == "[]"


@pytest.mark.parametrize("preprocess", [False, True], ids=["kept", "mce_preprocess"])
def test_a_tracked_insertion_of_an_emoji_lists_it_as_its_text(preprocess: bool) -> None:
    """``rtrees.item_text`` reads the emoji, so a change's text holds it (docx4j's ``Trees.itemText`` reads neither)."""
    inserted = (
        f'<w:p{W16SE}><w:r><w:t xml:space="preserve">Smile </w:t></w:r>'
        '<w:ins w:id="1" w:author="A" w:date="2026-12-22T00:00:00Z">'
        f"{symex_run(WORDS_RPR, '1F600', chr(0x1F600))}</w:ins></w:p>"
    )
    pkg = load(MiniDocx.body(inserted).save(), options=LoadOptions(mce_preprocess=preprocess))
    (change,) = revisions.tracked_changes(pkg)
    assert change.text == "\U0001f600"
    (api,) = pkg.body.get_tracked_changes()
    assert api.text == "\U0001f600"
    assert plain_text(extract(pkg, view="original")) == "Smile \n"
    assert plain_text(extract(pkg)) == "Smile \U0001f600\n"


def test_each_runs_office_offset_agrees_with_paragraph_text() -> None:
    """The element is one item of its run to the text model as to the content API. Its character is shorter than
    Office JS's ``12`` (one code point, or two against ``1212``), so its run takes no ``office_offset`` and stands
    alone (core-ts CR-040 section 3.4, where a BMP emoji does the same); every other run keeps its offset."""
    for file in ("s03-read-choice.docx", "s03-read-choice.word.docx"):
        pkg = load(FIXTURES / file)
        paragraphs = pkg.main_document_part.contents.body.content
        result = extract(pkg)
        for index, block in enumerate(result.blocks):
            runs = [run for run in block.runs if run.kind == "TEXT"]
            source = runs[0].source.paragraph
            office = office_as_model(segments_of(source))
            assert source in paragraphs
            for run in runs:
                if index and run.text not in "[]" and not run.text.endswith("["):
                    assert run.office_offset is None, (file, run.text)
                    continue
                assert run.office_offset is not None, (file, run.text)
                assert office[run.office_offset : run.office_offset + len(run.text)] == run.text
            if index:
                assert [run.text for run in runs][-1] == "]", "the emoji's run stands alone"
