"""A deleted emoji's Fallback is ``w:delText``, as Word writes it, and a live one's ``w:t``: the revisions engine's half.

The user, 2026-12-22: "do it" (no CR; recorded in CR-042 section 10.6). Word writes an emoji as a run-level
``mc:AlternateContent``: a ``w16se:symEx`` in its ``Choice Requires="w16se"``, the character as text in its
``Fallback``. The portfolio's round ``symex5`` (``tests/fixtures/symex5/``, its ``README.md``) measured Word's save of
each tracked form: in a ``w:del`` the Fallback is ``w:delText`` (E2, E4 and E7), in a ``w:moveFrom``, a ``w:ins`` or
untracked it is ``w:t`` (E5, E1, E0), and the Choice is kept as it is. The engine's renamers,
``resolver.restore_text`` and ``delete_text``, renamed a run's own children alone, so Reject All of Word's save
brought each deleted emoji back with its Fallback still ``w:delText``, and a broken move's ``w:moveFrom`` made a
plain ``w:del`` whose Fallback was still ``w:t``. They now rename in each branch of an ``mc:AlternateContent`` in the
run, as docx4j's ``Resolver.restoreRunText`` and ``deleteRunText`` do (``d9ed3e000``); a move's halves are not
renamed, as Word renames neither.

What is held:

* Reject All of Word's save: E2, E3 and E4 back as Word's own E0 run, E7's insertion gone, E5's ``w:moveFrom`` back
  with its ``w:t``, no ``w:delText`` left in the saved part; and Accept All as before the fix;
* E5's halves resolved one at a time, each way: the Fallback ``w:t`` throughout;
* a broken move's ``w:moveFrom`` made the plain ``w:del`` (check 20's rule): its Fallback ``w:delText``, Word's E2 run,
  and that deletion rejected, Word's E0 run;
* an element holding no emoji (Choice ``w14``, Fallback ``w:delText``) in a ``w:del``: reject renames in both
  branches, and a broken move's ``w:delText`` in both;
* two insertions either side of an untracked emoji listed apart (docx4j ``2238db2f2``'s case, which this package
  already held);
* the round's input and Word's save read as before by ``extract`` in the three views.

The content API's half, its tracked deletions and the renamers on each form a branch holds, is
``tests/content/test_emoji_deletion.py``'s.
"""

from __future__ import annotations

import io
import zipfile

import canon
import pytest
from lxml import etree
from revision_helpers import ROOT

from docx4j_py import create_package, load
from docx4j_py.child import is_alternate_content, link_parents
from docx4j_py.model import revisions
from docx4j_py.model.text import extract, plain_text
from docx4j_py.traversal import iter_nodes
from docx4j_py.wml import R, RunDel, to_xml, wml

ROUND = ROOT / "tests" / "fixtures" / "symex5"
INPUT = ROUND / "symex5-deleted-emoji.docx"
WORDS_SAVE = ROUND / "symex5-deleted-emoji.word.docx"
SMILE = "\U0001f600"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W16SE_NS = "http://schemas.microsoft.com/office/word/2015/wordml/symex"

#: Each case's paragraph in the round's files: the round's title first, then E0 to E7, E5 two paragraphs.
E0, E1, E2, E3, E4, E5_FROM, E5_TO, E6, E7 = range(1, 10)

CHOICE = '<mc:Choice Requires="w16se"><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F600"/></mc:Choice>'
DELETED_FALLBACK = f"<mc:Fallback><w:delText>{SMILE}</w:delText></mc:Fallback>"
LIVE_FALLBACK = f"<mc:Fallback><w:t>{SMILE}</w:t></mc:Fallback>"
EMOJI_RUN = (
    '<w:r><w:rPr><w:rFonts w:ascii="Segoe UI Emoji" w:eastAsia="Segoe UI Emoji" w:hAnsi="Segoe UI Emoji" '
    f'w:cs="Segoe UI Emoji"/></w:rPr><mc:AlternateContent>{CHOICE}{LIVE_FALLBACK}</mc:AlternateContent></w:r>'
)

_ASIDE = frozenset(
    {
        f"{{{W}}}id",
        f"{{{W}}}author",
        f"{{{W}}}date",
        "{http://schemas.microsoft.com/office/word/2023/wordml/word16du}dateUtc",
    }
)


def canonical(node) -> bytes:
    """`node` in ``canon``'s normal form, its ids, dates, authors and rsids set aside."""
    root = etree.fromstring(to_xml(node).encode("utf-8"))
    for element in root.iter():
        for name in list(element.attrib):
            if name in _ASIDE or etree.QName(name).localname.startswith("rsid"):
                del element.attrib[name]
    return canon.normalize(etree.tostring(root))


def emoji_runs(element) -> list[R]:
    return [
        node
        for node in iter_nodes(element, mce="all")
        if isinstance(node, R) and any(is_alternate_content(item) for item in node.content)
    ]


def saved(pkg) -> bytes:
    out = io.BytesIO()
    pkg.save(out)
    return out.getvalue()


def document_xml(data: bytes) -> str:
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        return zf.read("word/document.xml").decode("utf-8")


@pytest.fixture(scope="module")
def words() -> dict[str, bytes]:
    """Word's own E0 and E2 runs, as this package reads Word's save (CR-042 resolving their ``w:rPr``)."""
    paragraphs = load(WORDS_SAVE).body.paragraphs
    ((e0,), (e2,)) = (emoji_runs(paragraphs[E0].element), emoji_runs(paragraphs[E2].element))
    return {"E0 run": canonical(e0), "E2 run": canonical(e2)}


# ---------------------------------------------------------------------------
# Reject All and Accept All of Word's save
# ---------------------------------------------------------------------------


def test_reject_all_of_words_save_brings_each_deleted_emoji_back_as_words_e0_run(words: dict[str, bytes]) -> None:
    pkg = load(WORDS_SAVE)
    revisions.reject_all(pkg)
    paragraphs = pkg.body.paragraphs
    for case in (E0, E2, E3, E4, E5_FROM):
        (run,) = emoji_runs(paragraphs[case].element)
        assert canonical(run) == words["E0 run"], case
        # Office JS's characters, 12 for Word's emoji (core-ts CR-040 D1); the text model keeps the character
        assert paragraphs[case].text.endswith("[12]"), case
        assert plain_text(extract(paragraphs[case])).rstrip("\n").endswith(f"[{SMILE}]"), case
    for case in (E1, E5_TO, E7):
        assert not emoji_runs(paragraphs[case].element), case
        assert paragraphs[case].text.endswith("[]"), case
    assert paragraphs[E6].text.endswith(f"[{SMILE}]")
    assert not revisions.tracked_changes(pkg)
    document = document_xml(saved(pkg))
    assert "<w:delText" not in document
    assert document.count(LIVE_FALLBACK) == 5 and document.count(CHOICE) == 5


def test_accept_all_of_words_save_is_as_before(words: dict[str, bytes]) -> None:
    pkg = load(WORDS_SAVE)
    revisions.accept_all(pkg)
    paragraphs = pkg.body.paragraphs
    for case in (E0, E1, E5_TO):
        (run,) = emoji_runs(paragraphs[case].element)
        assert canonical(run) == words["E0 run"], case
    for case in (E2, E3, E4, E5_FROM, E6, E7):
        assert not emoji_runs(paragraphs[case].element), case
        assert paragraphs[case].text.endswith("[]"), case
    document = document_xml(saved(pkg))
    assert "<w:delText" not in document and document.count(LIVE_FALLBACK) == 3


@pytest.mark.parametrize("accept", [True, False], ids=["accept", "reject"])
@pytest.mark.parametrize("half", [E5_FROM, E5_TO], ids=["from", "to"])
def test_e5s_move_keeps_its_fallback_w_t_either_way(half: int, accept: bool, words: dict[str, bytes]) -> None:
    """Word's E5: neither half renamed; so a move resolved from either half, either way, leaves ``w:t``."""
    pkg = load(WORDS_SAVE)
    paragraphs = pkg.body.paragraphs
    (change,) = paragraphs[half].get_tracked_changes()
    change.accept() if accept else change.reject()
    kept = E5_TO if accept else E5_FROM
    gone = E5_FROM if accept else E5_TO
    (run,) = emoji_runs(paragraphs[kept].element)
    assert canonical(run) == words["E0 run"]
    assert not emoji_runs(paragraphs[gone].element)


# ---------------------------------------------------------------------------
# a broken move: its w:moveFrom made a plain w:del
# ---------------------------------------------------------------------------

DATED = 'w:author="A" w:date="2026-12-22T00:00:00Z"'


def broken_moves(content: str):
    """Two moves with no destination: ``a`` holding "x" and ``b`` holding `content`. Resolving ``a`` dissolves ``b``."""
    pkg = create_package()
    pkg.main_document_part.contents.body = wml(
        f'<w:body><w:p xmlns:w16se="{W16SE_NS}">'
        f'<w:moveFromRangeStart w:id="1" {DATED} w:name="a"/><w:moveFrom w:id="2" {DATED}><w:r><w:t>x</w:t></w:r>'
        '</w:moveFrom><w:moveFromRangeEnd w:id="1"/>'
        f'<w:moveFromRangeStart w:id="3" {DATED} w:name="b"/><w:moveFrom w:id="4" {DATED}>{content}</w:moveFrom>'
        '<w:moveFromRangeEnd w:id="3"/></w:p><w:sectPr/></w:body>'
    )
    link_parents(pkg.main_document_part.contents)
    return pkg


@pytest.mark.parametrize("accept", [True, False], ids=["accept", "reject"])
def test_a_broken_moves_plain_deletion_has_its_fallback_w_del_text(accept: bool, words: dict[str, bytes]) -> None:
    """docx4j's ``Resolver.deleteText`` for a broken move half (check 20's rule): the emoji's Fallback renamed too."""
    pkg = broken_moves(EMOJI_RUN)
    (first,) = [change for change in revisions.tracked_changes(pkg) if change.text == "x"]
    first.accept() if accept else first.reject()
    paragraph = pkg.main_document_part.contents.body.content[0]
    (run,) = emoji_runs(paragraph)
    assert isinstance(run.parent, RunDel)
    assert DELETED_FALLBACK in to_xml(run) and CHOICE in to_xml(run)
    assert canonical(run) == words["E2 run"]
    (deletion,) = revisions.tracked_changes(pkg)
    assert (deletion.kind, deletion.text) == ("run_deletion", SMILE)
    deletion.reject()
    assert canonical(run) == words["E0 run"]


# ---------------------------------------------------------------------------
# an element holding no emoji: every branch renamed, as docx4j renames it
# ---------------------------------------------------------------------------


def not_an_emoji(tag: str) -> str:
    return (
        f'<w:r><mc:AlternateContent><mc:Choice Requires="w14"><w:{tag}>x</w:{tag}></mc:Choice>'
        f"<mc:Fallback><w:{tag}>y</w:{tag}></mc:Fallback></mc:AlternateContent></w:r>"
    )


def test_reject_renames_in_both_branches_of_an_element_holding_no_emoji() -> None:
    pkg = create_package()
    pkg.main_document_part.contents.body = wml(
        f'<w:body><w:p><w:del w:id="1" {DATED}>{not_an_emoji("delText")}</w:del></w:p><w:sectPr/></w:body>'
    )
    link_parents(pkg.main_document_part.contents)
    assert revisions.reject_all(pkg) == 1
    xml = to_xml(pkg.main_document_part.contents.body.content[0])
    assert not_an_emoji("t") in xml and "w:del" not in xml


def test_a_broken_moves_plain_deletion_renames_both_branches_of_an_element_holding_no_emoji() -> None:
    pkg = broken_moves(not_an_emoji("t"))
    (first,) = [change for change in revisions.tracked_changes(pkg) if change.text == "x"]
    first.reject()
    xml = to_xml(pkg.main_document_part.contents.body.content[0])
    assert f'<w:del w:id="4" {DATED}>{not_an_emoji("delText")}</w:del>' in xml


def test_an_untracked_emoji_separates_changes() -> None:
    """docx4j ``TrackedChangesEmojiTest.anUntrackedEmojiSeparatesChanges`` (``2238db2f2``), held here since ``af97529``.

    docx4j's ``Trees.itemText`` read no text from the element until 17.3.10, so two insertions either side of an
    untracked emoji were listed as one change; ``rtrees.item_text`` reads the emoji, so they are two.
    """
    pkg = create_package()
    pkg.main_document_part.contents.body = wml(
        f'<w:body><w:p xmlns:w16se="{W16SE_NS}">'
        f'<w:ins w:id="1" {DATED}><w:r><w:t>a</w:t></w:r></w:ins>{EMOJI_RUN}'
        f'<w:ins w:id="2" {DATED}><w:r><w:t>b</w:t></w:r></w:ins></w:p><w:sectPr/></w:body>'
    )
    link_parents(pkg.main_document_part.contents)
    assert [(change.kind, change.text) for change in revisions.tracked_changes(pkg)] == [
        ("run_insertion", "a"),
        ("run_insertion", "b"),
    ]


# ---------------------------------------------------------------------------
# the round's files read as before
# ---------------------------------------------------------------------------

_TITLE = "symex5: an emoji in a tracked change\n"
_LABELS = (
    "E0 untracked",
    "E1 inserted",
    "E2 deleted, Fallback t",
    "E3 deleted, Fallback delText",
    "E4 deleted, Fallback t #",
    "E5 moved from",
    "E5 moved to",
    "E6 plain text deleted",
    "E7 inserted then deleted",
)
_HELD = {
    "accepted": (SMILE, SMILE, "", "", "", "", SMILE, "", ""),
    "original": (SMILE, "", SMILE, SMILE, SMILE, SMILE, "", SMILE, ""),
    "markup": (
        SMILE,
        f"{{++{SMILE}++}}",
        *[f"{{--{SMILE}--}}"] * 4,
        f"{{++{SMILE}++}}",
        *[f"{{--{SMILE}--}}"] * 2,
    ),
}


@pytest.mark.parametrize("view", list(_HELD))
@pytest.mark.parametrize("path", [INPUT, WORDS_SAVE], ids=["input", "word"])
def test_the_rounds_files_read_as_before(path, view: str) -> None:
    """Each case's text in each view; the input's E4, a Fallback ``"#"``, differs from its Choice (REQ-307)."""
    result = extract(load(path), view=view)
    expected = _TITLE + "".join(f"{label} [{held}]\n" for label, held in zip(_LABELS, _HELD[view], strict=True))
    assert plain_text(result) == expected
    differ = [(warning.kind, warning.address) for warning in result.warnings]
    assert differ == ([("mce.branches_differ", "body/5")] if path == INPUT and view != "accepted" else [])
