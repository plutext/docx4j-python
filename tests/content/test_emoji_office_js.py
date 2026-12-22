"""Word's emoji as Office JS reads, searches and writes it: core-ts's rounds ``core-ts-emoji`` and ``core-ts-emoji-search``.

The user, 2026-12-22: "follow core-ts's CR-040 D1, which keeps the real character in text extraction and tracked
changes". core-ts's CR-040 (``../docx4j-core-ts/docs/change-requests/CR-040-word-emoji.md``, sections 3.4 to 3.6, 4.1
and 5) is decided, and its phase 0 round ``core-ts-emoji`` (2026-12-22, Word 16.0.20326.20440, 12 jobs, all silent)
measured how Office JS reads Word's emoji. Its D7 round ``core-ts-emoji-search`` (2026-12-22, 16:37 to 16:40, the same
Word, 5 of 5 silent; core-ts's ``test/emoji/results-search/`` at ``5458739``) measured search over one, on the same
template. The results are in the scratch archive, ``~/claude-scratch-archive/core-ts/emoji-results/`` (jobs
``e01-read`` to ``e12-bold-span``) and ``emoji-search-results/`` (jobs ``s01-search-12`` to ``s03-search-2``), each
with its ``check-result.json``, cited here and copied nowhere: the rounds' templates ``em-read.docx`` and
``em-bare.docx`` are built in code below, paragraph for paragraph.

What Office JS did, and what this package now does:

* **D1, the readers** (``e01``, ``e02``): each ``w16se:symEx`` reads as the two characters ``12`` (U+0031 U+0032):
  ``[😀]`` reads ``[12]``, two codes in one Choice ``[1212]``, ``a😀b😀c`` ``a12b12c``, a Fallback holding ``#``
  ``[12]`` (the Choice read), and a bare ``w16se:symEx`` as a run's own child ``[12]``. An emoji as plain ``w:t`` reads
  as itself. ``search("😀")`` finds only that one, and a wildcard ``\\[?\\]`` doesn't match ``[12]``. The text model,
  ``rtrees.item_text`` and :attr:`TrackedChange.text` keep the character, as core-ts's section 3.5 has it.
* **D7, search** (``core-ts-emoji-search``): an emoji is atomic. ``search("12")`` finds four hits, each in Segoe UI
  Emoji: the first paragraph's, the ``#`` Fallback's and ``a12b12c``'s two, and none in ``[1212]``, where either hit
  would cut the one element; ``"1"``, ``"2"`` and ``"21"`` find nothing. Deleting the first paragraph's hit (``s01``)
  leaves ``[]``, the emoji's run gone whole, and ``"12"`` then finds the other three. What the rule predicts and no
  round measured, ``"1212"`` and ``"[12]"`` among them, is held as predicted. Under ``mce_preprocess=True`` a two-code
  Choice is two bare ``w16se:symEx``, each a whole ``12``, so ``"12"`` finds two there (core-ts's route note).
* **D2, the writers** (``e04``, ``e05``, ``e12``): a delete of ``[😀]`` takes all three runs; tracked, one ``w:del``
  holds them, the Fallback ``w:delText``; bold formats all three.
* **Ranges Office JS can't make** (core-ts CR-040 section 6.2; aligned 2026-12-22, the user: "align all three with
  core-ts"). A range made by address with an edge between the ``1`` and the ``2`` is widened **when it is made**, its
  start to the emoji's start and its end to its end, each in its own paragraph, so it reads the emoji whole
  (``Range(p, 2, 3)`` on ``[12]`` is ``[1, 3)``, ``12``; it read ``2`` until then) and a delete, a replacement or a
  format over it takes the whole emoji. A collapsed range inside one is left: a non-empty insertion there is refused,
  ``range.cuts_emoji`` (core-ts's ``InvalidArgument``), while an empty write and a font write there change nothing, as
  at any other point (both were refused until then). Word's answer is unmeasured: Office JS can make no such range.
"""

from __future__ import annotations

import io
import zipfile

import pytest
from conftest import FIXTURES, ROOT

from docx4j_py import load
from docx4j_py.model.content.errors import SpanError
from docx4j_py.model.content.range import Range
from docx4j_py.model.content.text_model import holds_emoji, segments_of, text_of_view
from docx4j_py.model.revisions import trees as rtrees
from docx4j_py.model.text import extract, markdown, plain_text
from docx4j_py.openpackaging.load import LoadOptions
from docx4j_py.wml import to_xml, wml
from tests.text.mini_docx import MiniDocx

W16SE_NS = "http://schemas.microsoft.com/office/word/2015/wordml/symex"
GRIN = "\U0001f600"
THUMB = "\U0001f44d\U0001f3fd"
FONTS = '<w:rFonts w:ascii="Segoe UI Emoji" w:eastAsia="Segoe UI Emoji" w:hAnsi="Segoe UI Emoji" w:cs="Segoe UI Emoji"/>'
#: Word's ``w:rPr`` on an emoji's run, its fonts in an element of their own (CR-042 resolves it on load).
WORDS_RPR = (
    f'<w:rPr><mc:AlternateContent><mc:Choice Requires="w16se">{FONTS}</mc:Choice><mc:Fallback>{FONTS}</mc:Fallback>'
    "</mc:AlternateContent></w:rPr>"
)


def text_run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


def emoji_run(codes: tuple[str, ...] = ("1F600",), fallback: str = GRIN) -> str:
    """Word's emoji run, as the round's template writes it: a ``w16se:symEx`` for each code, a Fallback ``w:t``."""
    choice = "".join(f'<w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="{code}"/>' for code in codes)
    return (
        f'<w:r>{WORDS_RPR}<mc:AlternateContent><mc:Choice Requires="w16se">{choice}</mc:Choice>'
        f"<mc:Fallback><w:t>{fallback}</w:t></mc:Fallback></mc:AlternateContent></w:r>"
    )


def paragraph(*runs: str) -> str:
    return f'<w:p xmlns:w16se="{W16SE_NS}">{"".join(runs)}</w:p>'


#: ``em-read.docx``, phase 0's template (core-ts CR-040 section 4), paragraph for paragraph.
EM_READ = (
    paragraph(text_run("core-ts emoji em-read.docx")),
    paragraph(text_run("["), emoji_run(), text_run("]")),  # 1: Word's form
    paragraph(text_run("["), emoji_run(("1F44D", "1F3FD"), THUMB), text_run("]")),  # 2: two codes in one Choice
    paragraph(text_run("["), emoji_run(fallback="#"), text_run("]")),  # 3: a Fallback holding other text
    paragraph(text_run("a"), emoji_run(), text_run("b"), emoji_run(), text_run("c")),  # 4: two in one paragraph
    paragraph(text_run("["), f"<w:r><w:rPr>{FONTS}</w:rPr><w:t>{GRIN}</w:t></w:r>", text_run("]")),  # 5: plain w:t
    paragraph(text_run("["), text_run("]")),  # 6: empty, for the inserts
)
#: ``em-bare.docx``: a ``w16se:symEx`` as a run's own child.
EM_BARE = (
    paragraph(text_run("core-ts emoji em-bare.docx")),
    paragraph(
        text_run("["), '<w:r><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F600"/></w:r>', text_run("]")
    ),
)
ROUTES = {"kept": LoadOptions(), "mce_preprocess": LoadOptions(mce_preprocess=True)}

#: What Office JS read in ``e01``: ``Body.text`` and each paragraph's text.
E01_TEXTS = ["core-ts emoji em-read.docx", "[12]", "[1212]", "[12]", "a12b12c", f"[{GRIN}]", "[]"]


def em_read(route: str = "kept"):
    return load(MiniDocx.body("".join(EM_READ) + "<w:sectPr/>").save(), options=ROUTES[route])


def saved(pkg) -> bytes:
    out = io.BytesIO()
    pkg.save(out)
    return out.getvalue()


def document_xml(pkg) -> str:
    with zipfile.ZipFile(io.BytesIO(saved(pkg))) as zf:
        return zf.read("word/document.xml").decode("utf-8")


def tree_xml(pkg) -> str:
    """The main part's tree as marshalled: a part read and not changed is saved from its bytes, so a save says less."""
    return to_xml(pkg.main_document_part.contents)


def bracket_range(pkg, index: int = 1) -> Range:
    """The round's ``bracketRange``: paragraph `index`'s range from ``[`` to ``]``."""
    p = pkg.body.paragraphs[index]
    return Range(p, p.text.index("["), p.text.index("]") + 1)


def span_of(span) -> tuple[int, int, str]:
    """A range's two offsets and its text."""
    return span.start, span.end, span.text


def hits(pkg, query: str, **options) -> list[str]:
    """``text@paragraph text`` for each hit of ``Body.search``, as core-ts's ``hits`` lists them."""
    return [f"{hit.text}@{hit.paragraph.text}" for hit in pkg.body.search(query, **options)]


# ---------------------------------------------------------------------------
# D1: the Office JS readers (e01, e02)
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("route", list(ROUTES))
def test_e01_reads_as_office_js_read_it(route: str) -> None:
    pkg = em_read(route)
    assert [p.text for p in pkg.body.paragraphs] == E01_TEXTS
    assert pkg.body.text == "\r".join(E01_TEXTS)
    assert pkg.body.paragraphs[1].get_range("Whole").text == "[12]\r"
    assert bracket_range(pkg).text == "[12]"
    # search: the emoji's character finds only the plain one, in its font; nothing finds the thumb or the "#"
    (grin,) = pkg.body.search(GRIN)
    assert (grin.paragraph.ordinal, grin.text, grin.font.name) == ("body/5", GRIN, "Segoe UI Emoji")
    assert pkg.body.search(THUMB) == [] and pkg.body.search("#") == []
    # a wildcard ? is one character, and Word's emoji is two to Office JS
    assert hits(pkg, "\\[?\\]", match_wildcards=True) == [f"[{GRIN}]@[{GRIN}]"]


@pytest.mark.parametrize("route", list(ROUTES))
def test_e01_the_text_model_and_tracked_changes_keep_the_character(route: str) -> None:
    """core-ts CR-040 D1 (a) and section 3.5: the character in the text model and the revisions' text, not ``12``."""
    pkg = em_read(route)
    words = ["core-ts emoji em-read.docx", f"[{GRIN}]", f"[{THUMB}]", f"[{GRIN}]", f"a{GRIN}b{GRIN}c", f"[{GRIN}]", "[]"]
    assert plain_text(extract(pkg)).splitlines() == words, "the Choice read, so the '#' Fallback gives the emoji too"
    assert markdown(extract(pkg)).replace("\\[", "[").replace("\\]", "]").split("\n\n")[1].strip() == f"[{GRIN}]"
    first = pkg.body.paragraphs[1]
    assert first.get_text(view="markup") == f"[{GRIN}]", "get_text's markup view is the text model's"
    assert text_of_view(first.element, characters="docx4j") == f"[{GRIN}]"
    (emoji,) = [segment for segment in first.segments() if segment.emoji]
    assert rtrees.item_text(emoji.item) == GRIN


@pytest.mark.parametrize("route", list(ROUTES))
def test_e02_a_bare_symex_reads_12(route: str) -> None:
    pkg = load(MiniDocx.body("".join(EM_BARE) + "<w:sectPr/>").save(), options=ROUTES[route])
    p = pkg.body.paragraphs[1]
    assert p.text == "[12]"
    assert pkg.body.text == "core-ts emoji em-bare.docx\r[12]"
    (emoji,) = [segment for segment in p.segments() if segment.emoji]
    assert (emoji.text, emoji.start, emoji.end, type(emoji.item).__name__) == ("12", 1, 3, "SymEx")
    assert plain_text(extract(pkg)).splitlines()[1] == f"[{GRIN}]"
    assert hits(pkg, GRIN) == [] and hits(pkg, "12") == ["12@[12]"]


def test_offsets_after_an_emoji_count_two_per_code() -> None:
    pkg = em_read()
    one, two, _, four = pkg.body.paragraphs[1:5]
    assert [(s.text, s.start, s.end) for s in four.segments()] == [
        ("a", 0, 1),
        ("12", 1, 3),
        ("b", 3, 4),
        ("12", 4, 6),
        ("c", 6, 7),
    ]
    assert [(s.text, s.start, s.end) for s in two.segments()] == [("[", 0, 1), ("1212", 1, 5), ("]", 5, 6)]
    assert [(h.start, h.end) for h in four.search("c")] == [(6, 7)]
    assert [(h.start, h.end) for h in two.search("]")] == [(5, 6)]
    # a tracked insertion after the emoji, its range in Office JS's offsets
    pkg.change_tracking_mode = "TrackAll"
    Range(one, 3, 3).insert_text("x")
    assert one.text == "[12x]"
    (change,) = pkg.body.get_tracked_changes()
    assert (change.type, change.text, change.get_range().start, change.get_range().end) == ("Added", "x", 3, 4)


@pytest.mark.parametrize("route", list(ROUTES))
def test_a_cell_and_a_control_read_12(route: str) -> None:
    cell = paragraph(text_run("["), emoji_run(), text_run("]"))
    control = f'<w:p xmlns:w16se="{W16SE_NS}"><w:sdt><w:sdtPr/><w:sdtContent>{emoji_run()}</w:sdtContent></w:sdt></w:p>'
    body = f"<w:tbl><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>{control}<w:sectPr/>"
    pkg = load(MiniDocx.body(body).save(), options=ROUTES[route])
    (table,) = pkg.body.tables
    assert table.values == [["[12]"]]
    (sdt,) = pkg.body.content_controls
    assert sdt.text == "12"
    assert plain_text(extract(pkg)).splitlines() == [f"[{GRIN}]", GRIN]


# ---------------------------------------------------------------------------
# D7: search, measured by core-ts-emoji-search
# ---------------------------------------------------------------------------


def test_search_12_finds_each_single_code_emoji_and_none_in_a_two_code_choice() -> None:
    """The round's ``s01``: four hits, each in Segoe UI Emoji, and none in ``[1212]``."""
    pkg = em_read()
    found = pkg.body.search("12")
    assert [f"{h.text}@{h.paragraph.text}" for h in found] == ["12@[12]", "12@[12]", "12@a12b12c", "12@a12b12c"]
    assert [h.paragraph.ordinal for h in found] == ["body/1", "body/3", "body/4", "body/4"]
    assert all(h.font.name == "Segoe UI Emoji" for h in found)


@pytest.mark.parametrize("query", ["1", "2", "21"])
def test_search_for_part_of_an_emoji_finds_nothing(query: str) -> None:
    """The round's ``s02`` and ``s03`` (``"1"``, ``"2"``), and ``"21"``: nothing anywhere."""
    pkg = em_read()
    assert hits(pkg, query) == []
    assert pkg.body.paragraphs[2].search(query) == []
    assert pkg.body.replace_text(query, "x") == 0
    assert [p.text for p in pkg.body.paragraphs] == E01_TEXTS


def test_s01_deleting_the_12_hit_takes_the_emojis_run_whole() -> None:
    """``s01``: the first paragraph's hit deleted, tracking off, leaves ``[]``; the save has the emoji's run gone
    whole, its ``w:rPr`` with it; ``"12"`` then finds the other three."""
    pkg = em_read()
    first = pkg.body.paragraphs[1]
    first.search("12")[0].delete()
    assert first.text == "[]"
    xml = to_xml(first.element)
    assert "symEx" not in xml and "AlternateContent" not in xml and "Segoe UI Emoji" not in xml
    assert [f"{h.text}@{h.paragraph.text}" for h in pkg.body.search("12")] == ["12@[12]", "12@a12b12c", "12@a12b12c"]
    again = load(saved(pkg))
    assert again.body.paragraphs[1].text == "[]"
    assert len(again.body.search("12")) == 3


def test_predicted_a_query_holding_an_emojis_units_whole_matches_it() -> None:
    """Predicted by the rule, unmeasured: a hit taking every unit of an element matches, by every kind of query."""
    pkg = em_read()
    assert hits(pkg, "1212") == ["1212@[1212]"]
    assert hits(pkg, "[12]") == ["[12]@[12]", "[12]@[12]"]
    assert hits(pkg, "a12b") == ["a12b@a12b12c"]
    assert hits(pkg, "\\[??\\]", match_wildcards=True) == ["[12]@[12]", "[12]@[12]"]
    assert hits(pkg, "[0-9]", match_wildcards=True) == [], "a class matches no half"
    whole = pkg.body.paragraphs[4].get_range("Whole")
    assert [h.text for h in whole.search("b12")] == ["b12"], "Range.search"
    assert whole.search("b1") == []
    assert [h.match for h in pkg.body.paragraphs[1].find("12")] == ["12"], "find, a hit for a tool"


def test_predicted_replace_text_takes_each_whole_hit() -> None:
    """Predicted, unmeasured: ``"1"`` cuts every emoji and replaces nothing; ``"12"`` takes each single-code one whole."""
    pkg = em_read()
    assert pkg.body.replace_text("1", "x") == 0
    assert pkg.body.replace_text("12", "x") == 4
    assert [p.text for p in pkg.body.paragraphs] == [E01_TEXTS[0], "[x]", "[1212]", "[x]", "axbxc", f"[{GRIN}]", "[]"]
    assert document_xml(pkg).count("<w16se:symEx ") == 2, "only paragraph 2's emoji is left, its two codes"


def test_a_wildcard_hit_across_a_mark_cuts_no_emoji() -> None:
    """A wildcard search across paragraphs' marks drops a hit cutting an emoji, at its start or its end."""
    pkg = em_read()
    one, three = pkg.body.paragraphs[1], pkg.body.paragraphs[3]
    span = Range(one, 0, len(three.text), end_paragraph=three, mark=False)
    assert [h.text for h in span.search("2]^13", match_wildcards=True)] == []
    assert [h.text for h in span.search("12]^13", match_wildcards=True)] == ["12]\r"]
    assert [h.text for h in span.search("^13[1", match_wildcards=True)] == []
    assert [h.text for h in span.search("^13[12", match_wildcards=True)] == ["\r[12"]


def test_the_mce_preprocess_route_makes_two_codes_two_emoji() -> None:
    """core-ts's route note: resolved, a two-code Choice is two bare ``w16se:symEx`` in the run, each a whole ``12``,
    as Word's own save writes two codes (symex1), so ``"12"`` finds two in ``[1212]``."""
    pkg = em_read("mce_preprocess")
    two = pkg.body.paragraphs[2]
    assert [(s.text, s.start, s.end) for s in two.segments()] == [("[", 0, 1), ("12", 1, 3), ("12", 3, 5), ("]", 5, 6)]
    assert hits(pkg, "12") == ["12@[12]", "12@[1212]", "12@[1212]", "12@[12]", "12@a12b12c", "12@a12b12c"]
    assert hits(pkg, "21") == [] and hits(pkg, "1212") == ["1212@[1212]"]


# ---------------------------------------------------------------------------
# D2: the writers (e04, e05, e12), and ranges Office JS can't make
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("route", list(ROUTES))
def test_e04_deleting_the_bracket_range_takes_all_three(route: str) -> None:
    pkg = em_read(route)
    bracket_range(pkg).delete()
    first = pkg.body.paragraphs[1]
    assert first.text == ""
    assert [p.text for p in pkg.body.paragraphs][2:] == E01_TEXTS[2:]
    again = load(saved(pkg))
    assert not again.body.paragraphs[1].element.content, "an empty w:p, as Word's save holds"


@pytest.mark.parametrize("route", list(ROUTES))
def test_e05_a_tracked_delete_is_one_deletion_its_fallback_deleted_text(route: str) -> None:
    """``e05``: one ``Deleted`` change over the three runs, the Fallback ``w:delText`` (the kept route). Its text is
    the character here, where Office JS's reads ``[12]``: core-ts CR-040 section 3.5's departure, which the user's
    D1 keeps ("keeps the real character in text extraction and tracked changes")."""
    pkg = em_read(route)
    pkg.change_tracking_mode = "TrackAll"
    bracket_range(pkg).delete()
    first = pkg.body.paragraphs[1]
    assert first.text == "" and first.get_text(view="original") == "[12]"
    xml = to_xml(first.element)
    assert xml.count("<w:del ") == 1 and xml.count("<w:r>") == 3
    if route == "kept":
        assert f"<mc:Fallback><w:delText>{GRIN}</w:delText></mc:Fallback>" in xml
    again = load(saved(pkg), options=ROUTES[route])
    (change,) = again.body.get_tracked_changes()
    assert (change.type, change.text) == ("Deleted", f"[{GRIN}]")
    change.reject()
    assert again.body.paragraphs[1].text == "[12]"


@pytest.mark.parametrize("route", list(ROUTES))
def test_e12_bold_over_the_bracket_range_formats_all_three_runs(route: str) -> None:
    pkg = em_read(route)
    bracket_range(pkg).font.bold = True
    first = pkg.body.paragraphs[1]
    runs = first.element.content
    assert len(runs) == 3 and all(run.r_pr is not None and run.r_pr.b is not None for run in runs)
    assert runs[1].r_pr.r_fonts.ascii == "Segoe UI Emoji", "the emoji's fonts kept beside its w:b"
    assert first.text == "[12]"


# ---------------------------------------------------------------------------
# Ranges Office JS can't make: core-ts CR-040 section 6.2, aligned 2026-12-22
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("route", list(ROUTES))
@pytest.mark.parametrize(
    ("index", "start", "end", "kept", "resolved"),
    [
        (1, 2, 3, (1, 3, "12"), (1, 3, "12")),
        (1, 1, 2, (1, 3, "12"), (1, 3, "12")),
        (1, 2, 4, (1, 4, "12]"), (1, 4, "12]")),
        (1, 0, 2, (0, 3, "[12"), (0, 3, "[12")),
        (1, 1, 3, (1, 3, "12"), (1, 3, "12")),
        # [1212]: two codes in one Choice kept whole are one item; resolved, two bare w16se:symEx, two items
        (2, 2, 3, (1, 5, "1212"), (1, 3, "12")),
        (2, 3, 4, (1, 5, "1212"), (3, 5, "12")),
        (2, 2, 4, (1, 5, "1212"), (1, 5, "1212")),
        (2, 4, 6, (1, 6, "1212]"), (3, 6, "12]")),
        (4, 2, 5, (1, 6, "12b12"), (1, 6, "12b12")),
    ],
)
def test_a_range_with_an_edge_inside_an_emoji_takes_it_whole_when_made(
    route: str, index: int, start: int, end: int, kept: tuple, resolved: tuple
) -> None:
    """core-ts CR-040 section 6.2 (the user, 2026-12-22: "align all three with core-ts"): a range made with an edge
    strictly inside an emoji has its start moved to the emoji's start and its end to its end, so it reads the emoji
    whole, as Office JS, which can make no such range, never shows half of one. Until then it widened at a write
    only, and ``Range(p, 2, 3).text`` read ``"2"``."""
    pkg = em_read(route)
    p = pkg.body.paragraphs[index]
    span = Range(p, start, end)
    assert (span.start, span.end, span.text) == (kept if route == "kept" else resolved)
    assert p.text == E01_TEXTS[index], "a range made changes nothing"


@pytest.mark.parametrize("route", list(ROUTES))
def test_a_range_across_paragraphs_widens_each_edge_in_its_own_paragraph(route: str) -> None:
    pkg = em_read(route)
    one, two, three = pkg.body.paragraphs[1:4]
    span = Range(one, 2, 3, end_paragraph=two)
    end = 5 if route == "kept" else 3
    assert (span.start, span.end) == (1, end)
    assert span.text == "12]\r" + "[1212"[:end]
    # a start and an end at the same offset in two paragraphs are no collapsed range: both widen
    span = Range(one, 2, 2, end_paragraph=three)
    assert (span.start, span.end, span.text) == (1, 3, "12]\r[1212]\r[12")
    # edges outside an emoji are left
    assert span_of(Range(one, 1, 3, end_paragraph=three))[:2] == (1, 3)


#: Word's emoji in each run holder a paragraph keeps runs in, and bare.
_HELD = {
    "a hyperlink": f'<w:hyperlink w:anchor="a">{text_run("[")}{emoji_run()}</w:hyperlink>{text_run("]")}',
    "an insertion": f'{text_run("[")}<w:ins w:id="1" w:author="A">{emoji_run()}</w:ins>{text_run("]")}',
    "a run-level control": f"{text_run('[')}<w:sdt><w:sdtPr/><w:sdtContent>{emoji_run()}</w:sdtContent></w:sdt>"
    f"{text_run(']')}",
    "a smart tag": f'{text_run("[")}<w:smartTag w:uri="u" w:element="e">{emoji_run()}</w:smartTag>{text_run("]")}',
    "a bare w16se:symEx": text_run("[")
    + '<w:r><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F600"/></w:r>'
    + text_run("]"),
}


@pytest.mark.parametrize("route", list(ROUTES))
@pytest.mark.parametrize("where", list(_HELD))
def test_a_range_widens_over_an_emoji_in_any_run_holder(where: str, route: str) -> None:
    """The fast path (:func:`holds_emoji`, core-ts's ``holdsSymEx``) finds an emoji wherever the segments do."""
    pkg = load(MiniDocx.body(paragraph(_HELD[where]) + "<w:sectPr/>").save(), options=ROUTES[route])
    p = pkg.body.paragraphs[0]
    assert p.text == "[12]"
    assert holds_emoji(p.element)
    assert span_of(Range(p, 2, 4)) == (1, 4, "12]")
    with pytest.raises(SpanError):
        Range(p, 2, 2).insert_text("x")


def test_the_fast_path_says_no_only_where_the_segments_hold_no_emoji() -> None:
    """:func:`holds_emoji` answers a paragraph holding no ``w16se:symEx`` without its segments, and errs only towards
    them: over em-read, em-bare, Word's own save of ``symex1``'s s03 and every ``samples/`` document."""
    packages = [em_read(), em_read("mce_preprocess"), load(MiniDocx.body("".join(EM_BARE) + "<w:sectPr/>").save())]
    packages.append(load(FIXTURES / "symex1" / "s03-read-choice.word.docx"))
    packages.extend(load(path) for path in sorted((ROOT / "samples").glob("*.docx")))
    held = 0
    for pkg in packages:
        for p in pkg.body.paragraphs:
            emoji = any(segment.emoji for segment in p.segments())
            assert holds_emoji(p.element) or not emoji, p.text
            held += emoji
    assert held == 4 + 4 + 1 + 6
    assert [holds_emoji(p.element) for p in em_read().body.paragraphs] == [False, True, True, True, True, False, False]


def test_a_collapsed_range_inside_an_emoji_is_left_where_it_is() -> None:
    pkg = em_read()
    one, two = pkg.body.paragraphs[1:3]
    assert [(r.start, r.end, r.text) for r in (Range(one, 2, 2), Range(two, 3, 3))] == [(2, 2, ""), (3, 3, "")]


@pytest.mark.parametrize("route", list(ROUTES))
@pytest.mark.parametrize(
    ("start", "end", "left", "landed"), [(0, 2, "]", 0), (2, 4, "[", 1), (2, 3, "[]", 1), (1, 2, "[]", 1)]
)
def test_a_delete_over_a_range_made_inside_an_emoji_takes_it_whole(
    route: str, start: int, end: int, left: str, landed: int
) -> None:
    """A range made by address with an edge between the ``1`` and the ``2``, widened when made: the delete takes the
    whole emoji, and the range is left collapsed where the emoji was (D2; Word's answer for such a range unmeasured)."""
    pkg = em_read(route)
    first = pkg.body.paragraphs[1]
    span = Range(first, start, end)
    span.delete()
    assert first.text == left
    assert "symEx" not in to_xml(first.element)
    assert (span.start, span.end) == (landed, landed)


@pytest.mark.parametrize("tracked", [False, True], ids=["untracked", "tracked"])
def test_a_replacement_over_a_range_made_inside_an_emoji_takes_it_whole(tracked: bool) -> None:
    pkg = em_read()
    if tracked:
        pkg.change_tracking_mode = "TrackAll"
    first = pkg.body.paragraphs[1]
    span = Range(first, 2, 4)
    assert (span.start, span.end) == (1, 4)
    out = span.insert_text("x")
    assert first.text == "[x"
    assert (out.start, out.end) == (1, 2)
    if tracked:
        assert [(c.type, c.text) for c in pkg.body.get_tracked_changes()] == [("Added", "x"), ("Deleted", f"{GRIN}]")]
    else:
        assert "symEx" not in to_xml(first.element)


@pytest.mark.parametrize(
    ("write", "left"),
    [
        (lambda span: span.insert_text("X", location="Replace"), "[X]"),
        (lambda span: setattr(span, "text", "X"), "[X]"),
        (lambda span: span.delete(), "[]"),
    ],
    ids=["insert_text Replace", "text =", "delete"],
)
def test_the_writes_over_range_2_3_take_the_emoji(write, left: str) -> None:
    """The probe's ``Range(p, 2, 3)`` on ``[12]``: ``[1, 3)`` once made, so a replacement and a delete take the
    emoji whole, as they did when the range widened at the write."""
    pkg = em_read()
    first = pkg.body.paragraphs[1]
    write(Range(first, 2, 3))
    assert first.text == left
    assert "symEx" not in to_xml(first.element)


def test_a_range_whose_offsets_are_set_inside_an_emoji_still_writes_it_whole() -> None:
    """A delete and a replacement widen again, for offsets set after the range was made."""
    pkg = em_read()
    first = pkg.body.paragraphs[1]
    span = Range(first, 0, 1)
    span.start, span.end = 2, 3
    assert span.text == "2", "a read of offsets set by hand reads them"
    span.delete()
    assert first.text == "[]"


def test_a_format_over_a_range_made_inside_an_emoji_formats_its_run() -> None:
    pkg = em_read()
    first = pkg.body.paragraphs[1]
    span = Range(first, 2, 4)
    assert (span.start, span.end) == (1, 4)
    span.font.bold = True
    assert (span.start, span.end) == (1, 4)
    opening, emoji, closing = first.element.content
    assert opening.r_pr is None or opening.r_pr.b is None
    assert emoji.r_pr.b is not None and closing.r_pr.b is not None
    first_four = pkg.body.paragraphs[4]
    Range(first_four, 0, 2).font.italic = True
    assert [run.r_pr is not None and run.r_pr.i is not None for run in first_four.element.content] == [
        True,
        True,
        False,
        False,
        False,
    ]


@pytest.mark.parametrize("tracked", [False, True], ids=["untracked", "tracked"])
@pytest.mark.parametrize(
    ("make", "location", "left"),
    [
        (lambda p: Range(p, 0, 2), "After", "[12x]"),
        (lambda p: Range(p, 0, 2), "End", "[12x]"),
        (lambda p: Range(p, 2, 3), "Before", "[x12]"),
        (lambda p: Range(p, 2, 3), "Start", "[x12]"),
    ],
    ids=["0:2 After", "0:2 End", "2:3 Before", "2:3 Start"],
)
def test_an_insertion_at_the_end_of_a_range_made_inside_an_emoji_goes_beside_it(make, location: str, left: str, tracked: bool) -> None:
    """A range with width never has an edge inside an emoji, so text put at its start or end goes beside the emoji,
    where until 2026-12-22 the edge stayed inside and the insertion was refused."""
    pkg = em_read()
    if tracked:
        pkg.change_tracking_mode = "TrackAll"
    first = pkg.body.paragraphs[1]
    make(first).insert_text("x", location=location)
    assert first.text == left
    assert to_xml(first.element).count("<w16se:symEx ") == 1


def _run() -> object:
    return wml("<w:r><w:t>x</w:t></w:r>")


def _insert_text(text: str, location: str):
    """``Range(p, at, at).insert_text(text, location)``, giving the range it returns as :func:`span_of` reads it."""
    return lambda p, at: span_of(Range(p, at, at).insert_text(text, location=location))


LOCATIONS = ("Replace", "Start", "Before", "After", "End")

_INSERTIONS = {
    **{f"insert_text {location}": _insert_text("x", location) for location in LOCATIONS},
    "text =": lambda p, at: setattr(Range(p, at, at), "text", "x"),
    "splice": lambda p, at: p.splice(at, at, "x"),
    "a paragraph break": lambda p, at: p.splice(at, at, "\n"),
    "a text with a break": lambda p, at: p.splice(at, at, "x\ny"),
    "insert_paragraph After": lambda p, at: Range(p, at, at).insert_paragraph("x", location="After"),
    "insert_paragraph Before": lambda p, at: Range(p, at, at).insert_paragraph("x", location="Before"),
    "an empty insert_paragraph": lambda p, at: Range(p, at, at).insert_paragraph("", location="After"),
    "insert_comment": lambda p, at: Range(p, at, at).insert_comment("note"),
    "insert_content_control": lambda p, at: Range(p, at, at).insert_content_control(),
    "insert_ooxml After": lambda p, at: Range(p, at, at).insert_ooxml("<w:r><w:t>x</w:t></w:r>", location="After"),
    "insert_ooxml Replace": lambda p, at: Range(p, at, at).insert_ooxml("<w:r><w:t>x</w:t></w:r>"),
    "insert_items_at": lambda p, at: p.insert_items_at(at, [_run()]),
}


@pytest.mark.parametrize("tracked", [False, True], ids=["untracked", "tracked"])
@pytest.mark.parametrize("name", list(_INSERTIONS))
def test_an_insertion_inside_an_emoji_is_refused(name: str, tracked: bool) -> None:
    """D2 and core-ts's section 6.2: a non-empty write at a point strictly inside the item, between its ``1`` and
    ``2`` or between two codes, is refused before anything changes; a paragraph, a fragment, a comment and a control
    are never empty. Office JS makes no such point, and Word's answer is unmeasured (core-ts throws
    ``InvalidArgument``)."""
    pkg = em_read()
    if tracked:
        pkg.change_tracking_mode = "TrackAll"
    for index, at in ((1, 2), (2, 2), (2, 3), (2, 4)):
        p = pkg.body.paragraphs[index]
        before = to_xml(p.element)
        with pytest.raises(SpanError) as raised:
            _INSERTIONS[name](p, at)
        assert raised.value.code == "range.cuts_emoji", (name, index, at)
        assert to_xml(p.element) == before
    assert [p.text for p in pkg.body.paragraphs] == E01_TEXTS


_EMPTY_WRITES = {
    **{f"insert_text '' {location}": _insert_text("", location) for location in LOCATIONS},
    "text = ''": lambda p, at: setattr(Range(p, at, at), "text", ""),
    "delete": lambda p, at: Range(p, at, at).delete(),
    "splice ''": lambda p, at: span_of(p.splice(at, at, "")),
    "insert_items_at []": lambda p, at: p.insert_items_at(at, []),
}


@pytest.mark.parametrize("tracked", [False, True], ids=["untracked", "tracked"])
@pytest.mark.parametrize("name", list(_EMPTY_WRITES))
def test_an_empty_write_inside_an_emoji_changes_nothing(name: str, tracked: bool) -> None:
    """core-ts CR-040 section 6.2: an empty write at a point inside an emoji is no insertion, and changes nothing, as
    at any other point; ``insert_text("")`` returns the collapsed range. Until 2026-12-22 each was refused."""
    pkg = em_read()
    if tracked:
        pkg.change_tracking_mode = "TrackAll"
    before = tree_xml(pkg)
    for index, at in ((1, 2), (2, 2), (2, 3), (2, 4), (1, 1), (1, 3), (6, 1)):
        out = _EMPTY_WRITES[name](pkg.body.paragraphs[index], at)
        if name.startswith(("insert_text", "splice")):
            assert out == (at, at, ""), (name, index, at)
    assert tree_xml(pkg) == before, "byte for byte"
    assert pkg.body.get_tracked_changes() == []


_FONT_WRITES = {
    "bold": True,
    "italic": True,
    "name": "Arial",
    "color": "#FF0000",
    "size": 20,
    "underline": "Single",
    "highlight_color": "Yellow",
    "strike_through": True,
    "double_strike_through": True,
    "superscript": True,
    "subscript": True,
}


@pytest.mark.parametrize("tracked", [False, True], ids=["untracked", "tracked"])
@pytest.mark.parametrize("prop", list(_FONT_WRITES))
def test_a_font_write_on_a_collapsed_range_inside_an_emoji_changes_nothing(prop: str, tracked: bool) -> None:
    """core-ts CR-040 section 6.2: a font write on a collapsed range changes nothing, wherever the range is, an
    emoji's inside and its edges included, as at any other point. Until 2026-12-22 one inside was refused."""
    pkg = em_read()
    if tracked:
        pkg.change_tracking_mode = "TrackAll"
    before = tree_xml(pkg)
    for index, at in ((1, 2), (2, 2), (2, 3), (2, 4), (1, 1), (1, 3), (6, 1)):
        setattr(Range(pkg.body.paragraphs[index], at, at).font, prop, _FONT_WRITES[prop])
    assert tree_xml(pkg) == before, "byte for byte"


def test_the_mce_preprocess_route_has_a_place_between_two_codes() -> None:
    """Resolved, a two-code Choice is two bare ``w16se:symEx``, two items: offset 3 of ``[1212]`` is between them, a
    place an insertion is taken at, where kept whole it is inside the one item and refused. The text stands there, the
    run cut between the two, untracked too: until 2026-12-22 an untracked one went after the run holding both, as it
    went after any run of items with no ``w:t`` to extend (CR-013 section 14.14)."""
    pkg = em_read("mce_preprocess")
    two = pkg.body.paragraphs[2]
    out = Range(two, 3, 3).insert_text("x")
    assert (two.text, out.text) == ("[12x12]", "x") and to_xml(two.element).count("<w16se:symEx ") == 2
    two = em_read("mce_preprocess").body.paragraphs[2]
    for at in (2, 4):
        with pytest.raises(SpanError) as raised:
            Range(two, at, at).insert_text("y")
        assert raised.value.code == "range.cuts_emoji"
    kept = em_read().body.paragraphs[2]
    with pytest.raises(SpanError):
        Range(kept, 3, 3).insert_text("x")


def test_an_insertion_at_either_end_goes_beside_it() -> None:
    pkg = em_read()
    two = pkg.body.paragraphs[2]
    Range(two, 1, 1).insert_text("<")
    Range(two, 6, 6).insert_text(">")
    assert two.text == "[<1212>]"
    assert [s.text for s in segments_of(two.element)].count("1212") == 1
