"""Word's emoji in the content API's characters: one item of its run, as a ``w:sym`` is (WD REQ-601 since 0.104).

The user, 2026-12-22: "do the emoji fix (no need for a CR)". Word writes an emoji as a run-level
``mc:AlternateContent`` whose ``Choice Requires="w16se"`` holds a ``w16se:symEx`` and whose ``Fallback`` holds the
character as text. Until this fix the content API read nothing from it: ``Paragraph.text`` and ``Body.text`` left the
emoji out, an edit over its place left it standing, and a search never found it. Now the element, where the branch
Word reads (REQ-302) holds ``w16se:symEx`` and nothing else (:func:`~docx4j_py.traversal.emoji_text`), is one
segment of its run: its text the characters each ``w16se:char`` names, not editable in place, its item the element
itself, so that an edit moves, deletes or replaces it whole and never changes one branch alone. Any other kept
element keeps CR-011 Phase F's rule (read-only, ``tests/content/test_word_branch_text.py``). No Office JS check has
measured Word's character for it; Word's own text save gives the emoji (the ``symex1`` round,
``tests/text/test_symex.py``).

What is held, the element kept whole (the default load) and, where it says, ``mce_preprocess=True``'s run of a bare
``w16se:symEx``:

* ``Paragraph.text``, ``Body.text``, ``get_text`` in docx4j's characters, and one segment for the element;
* an insertion before it and after it, which goes beside it, both branches as they were;
* a search hit that holds it;
* a deletion over it, which takes the whole ``mc:AlternateContent``, and a replacement over it;
* a font write over it, its run's properties written, the element kept;
* tracked: a deletion takes its run into the ``w:del`` whole, as a ``w:sym``'s, the Choice as it stands and the
  Fallback's text ``w:delText``, as Word writes a deleted emoji (round symex5, ``tests/content/test_emoji_deletion.py``);
  the change lists the emoji; reject restores the run, its Fallback ``w:t``, and accept removes it;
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
from docx4j_py.openpackaging.load import LoadOptions
from docx4j_py.wml import to_xml, wml

W16SE_NS = "http://schemas.microsoft.com/office/word/2015/wordml/symex"
SMILE = "\U0001f600"
EMOJI_RUN = (
    '<w:r><w:rPr><w:rFonts w:ascii="Segoe UI Emoji" w:hAnsi="Segoe UI Emoji"/></w:rPr><mc:AlternateContent>'
    '<mc:Choice Requires="w16se"><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F600"/></mc:Choice>'
    f"<mc:Fallback><w:t>{SMILE}</w:t></mc:Fallback></mc:AlternateContent></w:r>"
)
#: "A[", the emoji, "]B": the emoji at offset 2.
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
def test_paragraph_and_body_text_read_the_emoji(preprocess: bool) -> None:
    pkg = built(preprocess=preprocess)
    first, alone = pkg.body.paragraphs
    assert first.text == f"A[{SMILE}]B"
    assert alone.text == SMILE
    assert pkg.body.text == f"A[{SMILE}]B\r{SMILE}"
    assert text_of_view(first.element, characters="docx4j") == f"A[{SMILE}]B"
    segments = segments_of(first.element)
    assert [(s.text, s.start, s.end, s.editable, s.branch) for s in segments] == [
        ("A[", 0, 2, True, None),
        (SMILE, 2, 3, False, None),
        ("]B", 3, 5, True, None),
    ]
    item = segments[1].item
    expected = "SymEx" if preprocess else "AlternateContent"
    assert type(item).__name__ == expected, "one item of its run: the element, or the bare w16se:symEx"
    assert segments[1].owner is segments[1].run.content


def test_two_in_one_choice_are_one_item_of_two_code_points() -> None:
    """docx4j wrote s03's case E so: a thumb and its skin tone, one grapheme cluster, one item."""
    body = BODY.replace('w16se:char="1F600"/>', 'w16se:char="1F44D"/><w16se:symEx w16se:char="1F3FD"/>', 1)
    pkg = create_package()
    pkg.main_document_part.contents.body = wml(body)
    link_parents(pkg.main_document_part.contents)
    paragraph = pkg.body.paragraphs[0]
    assert paragraph.text == "A[\U0001f44d\U0001f3fd]B"
    assert [s.text for s in segments_of(paragraph.element)] == ["A[", "\U0001f44d\U0001f3fd", "]B"]
    Range(paragraph, 2, 4).delete()
    assert paragraph.text == "A[]B" and symexes(paragraph) == 0


# ---------------------------------------------------------------------------
# edits
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("preprocess", [False, True], ids=["kept", "mce_preprocess"])
def test_an_insertion_before_and_after_it_goes_beside_it(preprocess: bool) -> None:
    pkg = built(preprocess=preprocess)
    first, alone = pkg.body.paragraphs
    Range(first, 2, 2).insert_text("<")
    Range(first, 4, 4).insert_text(">")
    assert first.text == f"A[<{SMILE}>]B"
    assert symexes(first) == 1
    if not preprocess:
        assert f"<mc:Fallback><w:t>{SMILE}</w:t></mc:Fallback>" in xml_of(first), "both branches as they were"
    # alone in its paragraph: no text beside it to extend, so a run of its own each side
    Range(alone, 0, 0).insert_text("(")
    Range(alone, 2, 2).insert_text(")")
    alone.insert_text("^", location="Start")
    alone.insert_text("$", location="End")
    assert alone.text == f"^({SMILE})$"
    assert symexes(alone) == 1
    assert pkg.body.paragraphs[1].text == f"^({SMILE})$"


@pytest.mark.parametrize("preprocess", [False, True], ids=["kept", "mce_preprocess"])
def test_a_search_hit_holds_it(preprocess: bool) -> None:
    pkg = built(preprocess=preprocess)
    first = pkg.body.paragraphs[0]
    (hit,) = first.search(f"[{SMILE}]")
    assert (hit.start, hit.end, hit.text) == (1, 4, f"[{SMILE}]")
    hits = pkg.body.search(SMILE)
    assert [(h.paragraph.ordinal, h.start, h.end) for h in hits] == [("body/0", 2, 3), ("body/1", 0, 1)]
    assert all(h.text == SMILE for h in hits)


@pytest.mark.parametrize("preprocess", [False, True], ids=["kept", "mce_preprocess"])
def test_a_deletion_over_it_takes_the_whole_element(preprocess: bool) -> None:
    pkg = built(preprocess=preprocess)
    first, alone = pkg.body.paragraphs
    Range(first, 1, 4).delete()
    assert first.text == "AB"
    assert symexes(first) == 0 and "AlternateContent" not in xml_of(first) and SMILE not in xml_of(first)
    Range(alone, 0, 1).delete()
    assert alone.text == ""
    assert "AlternateContent" not in xml_of(alone) and "symEx" not in xml_of(alone)
    again = load(saved(pkg))
    assert [p.text for p in again.body.paragraphs] == ["AB", ""]


def test_a_deletion_of_the_emoji_alone_takes_its_run() -> None:
    pkg = built()
    first = pkg.body.paragraphs[0]
    (hit,) = first.search(SMILE)
    hit.delete()
    assert first.text == "A[]B"
    assert "AlternateContent" not in xml_of(first)
    assert "Segoe UI Emoji" not in xml_of(first), "its run, emptied, went with it"


@pytest.mark.parametrize("preprocess", [False, True], ids=["kept", "mce_preprocess"])
def test_a_replacement_over_it(preprocess: bool) -> None:
    pkg = built(preprocess=preprocess)
    first, alone = pkg.body.paragraphs
    first.search(SMILE)[0].insert_text("smile", location="Replace")
    assert first.text == "A[smile]B"
    assert symexes(first) == 0 and "AlternateContent" not in xml_of(first)
    Range(alone, 0, 1).insert_text(":)", location="Replace")
    assert alone.text == ":)" and symexes(alone) == 0
    assert pkg.body.replace_text("smile", SMILE) == 1, "and text replaced by an emoji is plain text"
    assert pkg.body.paragraphs[0].text == f"A[{SMILE}]B"


def test_replace_text_over_it() -> None:
    pkg = built()
    assert pkg.body.replace_text(f"[{SMILE}]", "<>") == 1
    first = pkg.body.paragraphs[0]
    assert first.text == "A<>B"
    assert symexes(first) == 0


def test_a_font_write_over_it_writes_its_run_and_keeps_the_element() -> None:
    pkg = built()
    first = pkg.body.paragraphs[0]
    first.search(f"[{SMILE}]")[0].font.bold = True
    assert first.text == f"A[{SMILE}]B"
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
    Range(first, 1, 4).delete()
    assert first.text == "AB"
    xml = xml_of(first)
    deleted = xml[xml.index("<w:del ") : xml.index("</w:del>")]
    assert "<w16se:symEx " in deleted and f"<mc:Fallback><w:delText>{SMILE}</w:delText></mc:Fallback>" in deleted
    again = load(saved(pkg))
    (change,) = again.body.get_tracked_changes()
    assert (change.type, change.text) == ("Deleted", f"[{SMILE}]")
    getattr(change, verb)()
    assert again.body.paragraphs[0].text == (f"A[{SMILE}]B" if verb == "reject" else "AB")
    assert symexes(again.body.paragraphs[0]) == (1 if verb == "reject" else 0)
    if verb == "reject":
        assert f"<mc:Fallback><w:t>{SMILE}</w:t></mc:Fallback>" in xml_of(again.body.paragraphs[0])
        assert "delText" not in xml_of(again.body.paragraphs[0])


def test_a_tracked_insertion_beside_it() -> None:
    pkg = built()
    pkg.change_tracking_mode = "TrackAll"
    first = pkg.body.paragraphs[0]
    Range(first, 3, 3).insert_text(">")
    assert first.text == f"A[{SMILE}>]B"
    (change,) = pkg.body.get_tracked_changes()
    assert (change.type, change.text) == ("Added", ">")
    assert symexes(first) == 1


# ---------------------------------------------------------------------------
# Word's own save
# ---------------------------------------------------------------------------


def test_words_save_of_s03_reads_and_edits() -> None:
    """Word's save of the ``symex1`` round's s03: each paragraph Word's line, and each emoji deleted whole."""
    path = FIXTURES / "symex1" / "s03-read-choice.word.docx"
    words = (FIXTURES / "symex1" / "s03-read-choice.utf8.txt").read_bytes().decode("utf-8")
    lines = words.lstrip("﻿").split("\r\n")[:-1]
    pkg = load(path)
    assert [p.text for p in pkg.body.paragraphs] == lines
    for paragraph in pkg.body.paragraphs[1:]:
        start = paragraph.text.index("[") + 1
        Range(paragraph, start, len(paragraph.text) - 1).delete()
    assert [p.text for p in pkg.body.paragraphs[1:]] == [f"{label}[]" for label in "ABCDEF"]
    data = saved(pkg)
    assert b"symEx" not in data
    assert [p.text for p in load(data).body.paragraphs][1:] == [f"{label}[]" for label in "ABCDEF"]
