"""Word's emoji in the content API: Office JS's ``12``, and one item of its run, as a ``w:sym`` is (WD REQ-601).

The user, 2026-12-22: "do the emoji fix (no need for a CR)", then "follow core-ts's CR-040 D1, which keeps the real
character in text extraction and tracked changes". Word writes an emoji as a run-level ``mc:AlternateContent`` whose
``Choice Requires="w16se"`` holds a ``w16se:symEx`` and whose ``Fallback`` holds the character as text. The element,
where the branch Word reads (REQ-302) holds ``w16se:symEx`` and nothing else (:func:`~docx4j_py.traversal.emoji_text`),
is one segment of its run, not editable in place, its item the element itself, so that an edit moves, deletes or
replaces it whole and never changes one branch alone. Any other kept element keeps CR-011 Phase F's rule (read-only,
``tests/content/test_word_branch_text.py``).

Its text in Office JS's characters is ``12`` for each ``w16se:symEx`` (core-ts CR-040 D1 (a), measured by its round
``core-ts-emoji``, Word 16.0.20326.20440; ``tests/content/test_emoji_office_js.py`` holds the round's cases), so it is
two offsets long; the text model and the tracked changes keep the character (``tests/text/test_symex.py``). A span
holding either unit takes it whole, a range widened so when it is made, and a non-empty insertion at a point strictly
inside it is refused (D2 and core-ts CR-040 section 6.2, ``range.cuts_emoji``; ``test_emoji_office_js.py``).

What is held, the element kept whole (the default load) and, where it says, ``mce_preprocess=True``'s run of a bare
``w16se:symEx``:

* ``Paragraph.text``, ``Body.text``, one segment of two units for the element, and ``get_text`` in docx4j's
  characters the emoji;
* an insertion before it and after it, which goes beside it, both branches as they were;
* a search hit that holds it;
* a deletion over it, which takes the whole ``mc:AlternateContent``, and a replacement over it;
* a font write over it, its run's properties written, the element kept;
* tracked: a deletion takes its run into the ``w:del`` whole, as a ``w:sym``'s, the Choice as it stands and the
  Fallback's text ``w:delText``, as Word writes a deleted emoji (round symex5, ``tests/content/test_emoji_deletion.py``);
  the change lists the emoji's character; reject restores the run, its Fallback ``w:t``, and accept removes it;
* Word's own save of the round's s03, read and edited.
"""

from __future__ import annotations

import io

import pytest
from conftest import FIXTURES

from docx4j_py import create_package, load
from docx4j_py.child import link_parents
from docx4j_py.model.content.range import Range
from docx4j_py.model.content.text_model import segments_of, text_of_view
from docx4j_py.model.text import extract, plain_text
from docx4j_py.openpackaging.load import LoadOptions
from docx4j_py.wml import to_xml, wml

W16SE_NS = "http://schemas.microsoft.com/office/word/2015/wordml/symex"
SMILE = "\U0001f600"
EMOJI_RUN = (
    '<w:r><w:rPr><w:rFonts w:ascii="Segoe UI Emoji" w:hAnsi="Segoe UI Emoji"/></w:rPr><mc:AlternateContent>'
    '<mc:Choice Requires="w16se"><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F600"/></mc:Choice>'
    f"<mc:Fallback><w:t>{SMILE}</w:t></mc:Fallback></mc:AlternateContent></w:r>"
)
#: Office JS's text for one ``w16se:symEx`` (core-ts CR-040 D1).
TWELVE = "12"
#: "A[", the emoji, "]B": the emoji at offsets 2 to 4, ``A[12]B``.
BODY = (
    f'<w:body><w:p xmlns:w16se="{W16SE_NS}"><w:r><w:t xml:space="preserve">A[</w:t></w:r>{EMOJI_RUN}'
    "<w:r><w:t>]B</w:t></w:r></w:p>"
    f'<w:p xmlns:w16se="{W16SE_NS}">{EMOJI_RUN}</w:p><w:sectPr/></w:body>'
)


def built(*, preprocess: bool = False):
    pkg = create_package()
    pkg.main_document_part.contents.body = wml(BODY)
    link_parents(pkg.main_document_part.contents)
    if preprocess:
        pkg = load(saved(pkg), options=LoadOptions(mce_preprocess=True))
    return pkg


def saved(pkg) -> bytes:
    out = io.BytesIO()
    pkg.save(out)
    return out.getvalue()


def xml_of(paragraph) -> str:
    return to_xml(paragraph.element)


def symexes(paragraph) -> int:
    return xml_of(paragraph).count("<w16se:symEx ")


# ---------------------------------------------------------------------------
# reading
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("preprocess", [False, True], ids=["kept", "mce_preprocess"])
def test_paragraph_and_body_text_read_office_js_twelve(preprocess: bool) -> None:
    """Office JS's ``12`` (core-ts CR-040 D1 (a)); docx4j's characters, which a bound control writes back, the emoji."""
    pkg = built(preprocess=preprocess)
    first, alone = pkg.body.paragraphs
    assert first.text == f"A[{TWELVE}]B"
    assert alone.text == TWELVE
    assert pkg.body.text == f"A[{TWELVE}]B\r{TWELVE}"
    assert first.get_range("Whole").text == f"A[{TWELVE}]B\r"
    assert text_of_view(first.element, characters="docx4j") == f"A[{SMILE}]B"
    segments = segments_of(first.element)
    assert [(s.text, s.start, s.end, s.editable, s.branch, s.emoji) for s in segments] == [
        ("A[", 0, 2, True, None, False),
        (TWELVE, 2, 4, False, None, True),
        ("]B", 4, 6, True, None, False),
    ]
    item = segments[1].item
    expected = "SymEx" if preprocess else "AlternateContent"
    assert type(item).__name__ == expected, "one item of its run: the element, or the bare w16se:symEx"
    assert segments[1].owner is segments[1].run.content
    docx4j = segments_of(first.element, characters="docx4j")
    assert [(s.text, s.start, s.end) for s in docx4j] == [("A[", 0, 2), (SMILE, 2, 3), ("]B", 3, 5)]


def test_two_in_one_choice_are_one_item_of_four_units() -> None:
    """docx4j wrote s03's case E so: a thumb and its skin tone, ``1212`` to Office JS (core-ts's ``e01``), one item."""
    body = BODY.replace('w16se:char="1F600"/>', 'w16se:char="1F44D"/><w16se:symEx w16se:char="1F3FD"/>', 1)
    pkg = create_package()
    pkg.main_document_part.contents.body = wml(body)
    link_parents(pkg.main_document_part.contents)
    paragraph = pkg.body.paragraphs[0]
    assert paragraph.text == "A[1212]B"
    assert [s.text for s in segments_of(paragraph.element)] == ["A[", "1212", "]B"]
    assert text_of_view(paragraph.element, characters="docx4j") == "A[\U0001f44d\U0001f3fd]B"
    Range(paragraph, 2, 6).delete()
    assert paragraph.text == "A[]B" and symexes(paragraph) == 0


# ---------------------------------------------------------------------------
# edits
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("preprocess", [False, True], ids=["kept", "mce_preprocess"])
def test_an_insertion_before_and_after_it_goes_beside_it(preprocess: bool) -> None:
    pkg = built(preprocess=preprocess)
    first, alone = pkg.body.paragraphs
    Range(first, 2, 2).insert_text("<")
    Range(first, 5, 5).insert_text(">")
    assert first.text == f"A[<{TWELVE}>]B"
    assert symexes(first) == 1
    if not preprocess:
        assert f"<mc:Fallback><w:t>{SMILE}</w:t></mc:Fallback>" in xml_of(first), "both branches as they were"
    # alone in its paragraph: no text beside it to extend, so a run of its own each side
    Range(alone, 0, 0).insert_text("(")
    Range(alone, 3, 3).insert_text(")")
    alone.insert_text("^", location="Start")
    alone.insert_text("$", location="End")
    assert alone.text == f"^({TWELVE})$"
    assert symexes(alone) == 1
    assert pkg.body.paragraphs[1].text == f"^({TWELVE})$"


@pytest.mark.parametrize("preprocess", [False, True], ids=["kept", "mce_preprocess"])
def test_a_search_hit_holds_it(preprocess: bool) -> None:
    pkg = built(preprocess=preprocess)
    first = pkg.body.paragraphs[0]
    (hit,) = first.search(f"[{TWELVE}]")
    assert (hit.start, hit.end, hit.text) == (1, 5, f"[{TWELVE}]")
    hits = pkg.body.search(TWELVE)
    assert [(h.paragraph.ordinal, h.start, h.end) for h in hits] == [("body/0", 2, 4), ("body/1", 0, 2)]
    assert all(h.text == TWELVE for h in hits)
    assert pkg.body.search(SMILE) == [], "Office JS's search finds no emoji in Word's form by its character (e01)"


@pytest.mark.parametrize("preprocess", [False, True], ids=["kept", "mce_preprocess"])
def test_a_deletion_over_it_takes_the_whole_element(preprocess: bool) -> None:
    pkg = built(preprocess=preprocess)
    first, alone = pkg.body.paragraphs
    Range(first, 1, 5).delete()
    assert first.text == "AB"
    assert symexes(first) == 0 and "AlternateContent" not in xml_of(first) and SMILE not in xml_of(first)
    Range(alone, 0, 2).delete()
    assert alone.text == ""
    assert "AlternateContent" not in xml_of(alone) and "symEx" not in xml_of(alone)
    again = load(saved(pkg))
    assert [p.text for p in again.body.paragraphs] == ["AB", ""]


def test_a_deletion_of_the_emoji_alone_takes_its_run() -> None:
    pkg = built()
    first = pkg.body.paragraphs[0]
    (hit,) = first.search(TWELVE)
    hit.delete()
    assert first.text == "A[]B"
    assert "AlternateContent" not in xml_of(first)
    assert "Segoe UI Emoji" not in xml_of(first), "its run, emptied, went with it"


@pytest.mark.parametrize("preprocess", [False, True], ids=["kept", "mce_preprocess"])
def test_a_replacement_over_it(preprocess: bool) -> None:
    pkg = built(preprocess=preprocess)
    first, alone = pkg.body.paragraphs
    first.search(TWELVE)[0].insert_text("smile", location="Replace")
    assert first.text == "A[smile]B"
    assert symexes(first) == 0 and "AlternateContent" not in xml_of(first)
    Range(alone, 0, 2).insert_text(":)", location="Replace")
    assert alone.text == ":)" and symexes(alone) == 0
    assert pkg.body.replace_text("smile", SMILE) == 1, "and text replaced by an emoji is plain text (D5)"
    assert pkg.body.paragraphs[0].text == f"A[{SMILE}]B"


def test_replace_text_over_it() -> None:
    pkg = built()
    assert pkg.body.replace_text(f"[{TWELVE}]", "<>") == 1
    first = pkg.body.paragraphs[0]
    assert first.text == "A<>B"
    assert symexes(first) == 0


def test_a_font_write_over_it_writes_its_run_and_keeps_the_element() -> None:
    pkg = built()
    first = pkg.body.paragraphs[0]
    first.search(f"[{TWELVE}]")[0].font.bold = True
    assert first.text == f"A[{TWELVE}]B"
    xml = xml_of(first)
    assert symexes(first) == 1 and f"<mc:Fallback><w:t>{SMILE}</w:t></mc:Fallback>" in xml
    emoji_run = next(r for r in first.element.content if "AlternateContent" in to_xml(r))
    assert emoji_run.r_pr.b is not None and emoji_run.r_pr.r_fonts.ascii == "Segoe UI Emoji"


# ---------------------------------------------------------------------------
# tracked
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("verb", ["reject", "accept"])
def test_a_tracked_deletion_takes_its_run_into_the_del_whole(verb: str) -> None:
    """As a ``w:sym``'s run goes: the element whole, its Choice as it stands and its Fallback's text ``w:delText``,
    as Word's save of a deleted emoji has it (round symex5, 2026-12-22; until then the Fallback kept its ``w:t``,
    Word's form unmeasured). Reject restores the run with its Fallback ``w:t``."""
    pkg = built()
    pkg.change_tracking_mode = "TrackAll"
    first = pkg.body.paragraphs[0]
    Range(first, 1, 5).delete()
    assert first.text == "AB"
    xml = xml_of(first)
    deleted = xml[xml.index("<w:del ") : xml.index("</w:del>")]
    assert "<w16se:symEx " in deleted and f"<mc:Fallback><w:delText>{SMILE}</w:delText></mc:Fallback>" in deleted
    again = load(saved(pkg))
    (change,) = again.body.get_tracked_changes()
    # the change's text keeps the character, where Office JS's reads [12] (core-ts CR-040 section 3.5, e05)
    assert (change.type, change.text) == ("Deleted", f"[{SMILE}]")
    getattr(change, verb)()
    assert again.body.paragraphs[0].text == (f"A[{TWELVE}]B" if verb == "reject" else "AB")
    assert symexes(again.body.paragraphs[0]) == (1 if verb == "reject" else 0)
    if verb == "reject":
        assert f"<mc:Fallback><w:t>{SMILE}</w:t></mc:Fallback>" in xml_of(again.body.paragraphs[0])
        assert "delText" not in xml_of(again.body.paragraphs[0])


def test_a_tracked_insertion_beside_it() -> None:
    pkg = built()
    pkg.change_tracking_mode = "TrackAll"
    first = pkg.body.paragraphs[0]
    Range(first, 4, 4).insert_text(">")
    assert first.text == f"A[{TWELVE}>]B"
    (change,) = pkg.body.get_tracked_changes()
    assert (change.type, change.text) == ("Added", ">")
    assert (change.get_range().start, change.get_range().end) == (4, 5), "offsets after the emoji count two"
    assert symexes(first) == 1


# ---------------------------------------------------------------------------
# Word's own save
# ---------------------------------------------------------------------------


def test_words_save_of_s03_reads_and_edits() -> None:
    """Word's save of the ``symex1`` round's s03: each paragraph Word's line in Office JS's characters, ``12`` for
    each code (case E, two codes, ``1212``), and each emoji deleted whole."""
    path = FIXTURES / "symex1" / "s03-read-choice.word.docx"
    words = (FIXTURES / "symex1" / "s03-read-choice.utf8.txt").read_bytes().decode("utf-8")
    lines = words.lstrip("﻿").split("\r\n")[:-1]
    office = [lines[0], *(f"{line[:2]}{TWELVE * len(line[2:-1])}]" for line in lines[1:])]
    assert office[1:] == ["A[12]", "B[12]", "C[12]", "D[12]", "E[1212]", "F[12]"]
    pkg = load(path)
    assert [p.text for p in pkg.body.paragraphs] == office
    assert plain_text(extract(pkg)).splitlines() == lines, "the text model keeps Word's text save's characters"
    for paragraph in pkg.body.paragraphs[1:]:
        start = paragraph.text.index("[") + 1
        Range(paragraph, start, len(paragraph.text) - 1).delete()
    assert [p.text for p in pkg.body.paragraphs[1:]] == [f"{label}[]" for label in "ABCDEF"]
    data = saved(pkg)
    assert b"symEx" not in data
    assert [p.text for p in load(data).body.paragraphs][1:] == [f"{label}[]" for label in "ABCDEF"]
