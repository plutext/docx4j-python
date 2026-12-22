"""A deleted emoji's Fallback is ``w:delText``, as Word writes it, and a live one's ``w:t``: the content API's half.

The user, 2026-12-22: "do it" (no CR; recorded in CR-042 section 10.6). Word writes an emoji as a run-level
``mc:AlternateContent``: a ``w16se:symEx`` in its ``Choice Requires="w16se"``, the character as text in its
``Fallback``. The portfolio's round ``symex5`` (``tests/fixtures/symex5/``) measured Word's save of each tracked form:
in a ``w:del`` the Fallback is ``w:delText`` (E2, E4 and E7, Word rewriting E4's ``"#"`` from the Choice), in a
``w:moveFrom``, a ``w:ins`` or untracked it is ``w:t`` (E5, E1, E0), and the Choice is kept as it is. The content API's
renamers, ``tracking.to_deleted_text`` and ``to_restored_text``, renamed a run's own children alone, so a tracked
deletion of an emoji left its Fallback's ``w:t``. They now rename in each branch of an ``mc:AlternateContent`` in the
run, as docx4j's ``Resolver.deleteRunText`` and ``restoreRunText`` do (``d9ed3e000``).

What is held:

* a tracked deletion of the emoji alone (``Range.delete``), of a span ``[😀]`` across three runs and of the whole
  paragraph: the deleted run is Word's E2 run, canonically, its ``w:del`` Word's E2 ``w:del`` where it holds that run
  alone (ids, dates, authors and rsids aside), and the save writes it so;
* the content API's reject of each of Word's deletions (E2, E3, E4, and E7's in its ``w:ins``): the Fallback ``w:t``,
  the run Word's E0 run;
* a tracked deletion of the emoji, saved, read and rejected: the paragraph as it was;
* both renamers, the content API's and the revisions engine's, on what a branch can hold: a typed ``w:t`` and
  ``w:delText``, a wildcard of each of the four names (``xml:space`` kept), an ``mc:AlternateContent`` in a branch and
  an ``m:t``, which neither renames;
* a tracked deletion over a kept element holding no emoji still refused (``address.read_only``, CR-011 Phase F), since
  Word's tracked form of one is unmeasured.

Reject All and Accept All of Word's save, the move halves, a broken move's plain ``w:del``, and the reading of the
round's two files are ``tests/revisions/test_emoji_resolution.py``'s.
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import canon
import pytest
from docx4j_xsdata.formats.dataclass.models.generics import AnyElement
from lxml import etree

from docx4j_py import create_package, load
from docx4j_py.child import is_alternate_content, link_parents
from docx4j_py.model.content.errors import AddressError
from docx4j_py.model.content.range import Range
from docx4j_py.model.content.tracking import to_deleted_text, to_restored_text
from docx4j_py.model.revisions.resolver import delete_text, restore_text
from docx4j_py.traversal import iter_nodes
from docx4j_py.wml import R, RunDel, RunIns, to_xml, wml

#: Read from this file's place, not ``conftest``'s ``FIXTURES``: run beside ``tests/revisions/``, whose ``conftest``
#: names another folder ``FIXTURES``, the module ``conftest`` can be that one.
WORDS_SAVE = Path(__file__).resolve().parent.parent / "fixtures" / "symex5" / "symex5-deleted-emoji.word.docx"
SMILE = "\U0001f600"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W16SE_NS = "http://schemas.microsoft.com/office/word/2015/wordml/symex"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

#: Each case's paragraph in the round's files: the round's title first, then E0 to E7, E5 two paragraphs.
E0, E1, E2, E3, E4, E5_FROM, E5_TO, E6, E7 = range(1, 10)

CHOICE = '<mc:Choice Requires="w16se"><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F600"/></mc:Choice>'
DELETED_FALLBACK = f"<mc:Fallback><w:delText>{SMILE}</w:delText></mc:Fallback>"
LIVE_FALLBACK = f"<mc:Fallback><w:t>{SMILE}</w:t></mc:Fallback>"

#: What a change's markup varies in, set aside when a run or a ``w:del`` is compared with Word's.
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


def emoji_run(element) -> R:
    """The one run under `element` holding an ``mc:AlternateContent``."""
    (run,) = [
        node
        for node in iter_nodes(element, mce="all")
        if isinstance(node, R) and any(is_alternate_content(item) for item in node.content)
    ]
    return run


def deletions(element) -> list[RunDel]:
    return [node for node in iter_nodes(element, mce="all") if isinstance(node, RunDel)]


def document_xml(data: bytes) -> str:
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        return zf.read("word/document.xml").decode("utf-8")


def saved(pkg) -> bytes:
    out = io.BytesIO()
    pkg.save(out)
    return out.getvalue()


@pytest.fixture(scope="module")
def words() -> dict[str, bytes]:
    """Word's own E0 and E2 runs and E2's ``w:del``, as this package reads Word's save (CR-042 resolving the ``w:rPr``)."""
    paragraphs = load(WORDS_SAVE).body.paragraphs
    (e2_deletion,) = deletions(paragraphs[E2].element)
    return {
        "E0 run": canonical(emoji_run(paragraphs[E0].element)),
        "E2 run": canonical(emoji_run(paragraphs[E2].element)),
        "E2 w:del": canonical(e2_deletion),
    }


def test_words_save_holds_the_forms_the_round_measured(words: dict[str, bytes]) -> None:
    """The oracle: E2's run is E0's with its Fallback ``w:delText``, the Choice the same."""
    paragraphs = load(WORDS_SAVE).body.paragraphs
    live, deleted = to_xml(emoji_run(paragraphs[E0].element)), to_xml(emoji_run(paragraphs[E2].element))
    assert CHOICE in live and LIVE_FALLBACK in live
    assert CHOICE in deleted and DELETED_FALLBACK in deleted
    assert deleted.replace(DELETED_FALLBACK, LIVE_FALLBACK) == live
    assert words["E2 run"] != words["E0 run"]


# ---------------------------------------------------------------------------
# tracked deletions
# ---------------------------------------------------------------------------


def _the_emoji(paragraph) -> None:
    """The emoji's own range, its ``12`` in Office JS's characters (core-ts CR-040 D1)."""
    (emoji,) = [segment for segment in paragraph.segments() if segment.emoji]
    assert emoji.text == "12"
    Range(paragraph, emoji.start, emoji.end).delete()


_DELETIONS = {
    "the emoji alone": _the_emoji,
    "a span across three runs": lambda paragraph: paragraph.search("[12]")[0].delete(),
    "the paragraph": lambda paragraph: paragraph.delete(),
}


@pytest.mark.parametrize("name", list(_DELETIONS))
def test_a_tracked_deletion_of_an_emoji_writes_its_fallback_as_word_does(name: str, words: dict[str, bytes]) -> None:
    pkg = load(WORDS_SAVE)
    pkg.change_tracking_mode = "TrackAll"
    element = pkg.body.paragraphs[E0].element
    _DELETIONS[name](pkg.body.paragraphs[E0])
    run = emoji_run(element)
    assert isinstance(run.parent, RunDel)
    xml = to_xml(run)
    assert CHOICE in xml and DELETED_FALLBACK in xml, "the Choice untouched, the Fallback w:delText"
    assert canonical(run) == words["E2 run"]
    if name == "the emoji alone":
        (deletion,) = deletions(element)
        assert canonical(deletion) == words["E2 w:del"]
    document = document_xml(saved(pkg))
    assert document.count(DELETED_FALLBACK) == 5, "E0's, and Word's own E2, E3, E4 and E7"
    again = load(saved(pkg))
    assert canonical(emoji_run(again.body.paragraphs[E0].element)) == words["E2 run"]
    changes = again.body.paragraphs[E0].get_tracked_changes()
    assert all(change.type == "Deleted" for change in changes)
    assert SMILE in "".join(change.text for change in changes)


@pytest.mark.parametrize("case", [E2, E3, E4, E7], ids=["E2", "E3", "E4", "E7"])
def test_the_content_apis_reject_of_words_deletion_gives_the_fallback_w_t(case: int, words: dict[str, bytes]) -> None:
    pkg = load(WORDS_SAVE)
    paragraph = pkg.body.paragraphs[case]
    (change,) = [change for change in paragraph.get_tracked_changes() if change.type == "Deleted"]
    assert change.text == SMILE
    change.reject()
    run = emoji_run(paragraph.element)
    assert LIVE_FALLBACK in to_xml(run) and "delText" not in to_xml(run)
    assert canonical(run) == words["E0 run"]
    assert not deletions(paragraph.element)
    if case == E7:
        assert isinstance(run.parent, RunIns), "E7's insertion stays, the run in it"
    assert paragraph.text.endswith("[12]"), "Office JS's characters (core-ts CR-040 D1)"


def test_a_tracked_deletion_rejected_gives_back_words_e0_form(words: dict[str, bytes]) -> None:
    pkg = load(WORDS_SAVE)
    before = canonical(pkg.body.paragraphs[E0].element)
    pkg.change_tracking_mode = "TrackAll"
    _the_emoji(pkg.body.paragraphs[E0])
    again = load(saved(pkg))
    paragraph = again.body.paragraphs[E0]
    (change,) = paragraph.get_tracked_changes()
    assert (change.type, change.text) == ("Deleted", SMILE)
    change.reject()
    assert canonical(emoji_run(paragraph.element)) == words["E0 run"]
    assert canonical(paragraph.element) == before
    assert document_xml(saved(again)).count(DELETED_FALLBACK) == 4, "Word's own E2, E3, E4 and E7 alone"


# ---------------------------------------------------------------------------
# the renamers, on what a branch holds
# ---------------------------------------------------------------------------

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
#: A run whose element holds, in its Choice, a typed ``w:t`` and a wildcard ``w:instrText``; in its Fallback a
#: ``w:t``, an ``m:t`` (a wildcard here) and an element of its own, whose Choice holds a ``w:t``.
BRANCHES = (
    f'<w:p xmlns:m="{M_NS}"><w:r><mc:AlternateContent><mc:Choice Requires="w14">'
    '<w:t xml:space="preserve"> x </w:t><w:instrText xml:space="preserve"> PAGE </w:instrText></mc:Choice>'
    '<mc:Fallback><w:t>y</w:t><m:t>m</m:t><mc:AlternateContent><mc:Choice Requires="w15"><w:t>z</w:t></mc:Choice>'
    "</mc:AlternateContent></mc:Fallback></mc:AlternateContent></w:r></w:p>"
)
BRANCHES_DELETED = (
    '<mc:Choice Requires="w14"><w:delText xml:space="preserve"> x </w:delText>'
    '<w:delInstrText xml:space="preserve"> PAGE </w:delInstrText></mc:Choice>'
    '<mc:Fallback><w:delText>y</w:delText><m:t>m</m:t><mc:AlternateContent><mc:Choice Requires="w15">'
    "<w:delText>z</w:delText></mc:Choice></mc:AlternateContent>"
)

RENAMERS = {
    "content API": (to_deleted_text, to_restored_text),
    "revisions engine": (lambda run: delete_text([run]), lambda run: restore_text([run])),
}


def _branches():
    paragraph = wml(BRANCHES)
    link_parents(paragraph)
    run = paragraph.content[0]
    return paragraph, run, run.content[0]


@pytest.mark.parametrize("renamers", list(RENAMERS))
def test_each_renamer_renames_in_every_branch_and_back(renamers: str) -> None:
    deleting, restoring = RENAMERS[renamers]
    paragraph, run, ac = _branches()
    before = to_xml(paragraph)
    deleting(run)
    xml = to_xml(paragraph)
    assert BRANCHES_DELETED in xml
    choice, fallback = ac.choice[0].any_element, ac.fallback.any_element
    assert [type(item).__name__ for item in choice] == ["DelText", "AnyElement"]
    assert choice[0].parent is ac.choice[0] and fallback[0].parent is ac.fallback
    assert choice[1].attributes == {XML_SPACE: "preserve"}
    assert type(fallback[1]).__name__ == "AnyElement" and fallback[1].qname == f"{{{M_NS}}}t", "an m:t stays"
    nested = fallback[2].choice[0].any_element[0]
    assert type(nested).__name__ == "DelText" and nested.parent is fallback[2].choice[0]
    again = wml(xml)
    assert to_xml(again) == xml, "read back, the same: each item what the parser makes of its name in a branch"
    restoring(run)
    assert to_xml(paragraph) == before
    assert [type(item).__name__ for item in choice] == ["RT", "AnyElement"]
    assert choice[0].parent is ac.choice[0]


@pytest.mark.parametrize("renamers", list(RENAMERS))
def test_each_renamer_renames_a_wildcard_in_a_branch_by_its_name(renamers: str) -> None:
    """docx4j's first renamer missed a branch's ``w:t``, held another way there; here a wildcard of each name."""
    deleting, restoring = RENAMERS[renamers]
    paragraph, run, ac = _branches()
    fallback = ac.fallback.any_element
    text = AnyElement(qname=f"{{{W}}}t", text=" w ", attributes={XML_SPACE: "preserve"})
    deleted = AnyElement(qname=f"{{{W}}}delText", text="d")
    fallback[:] = [text, deleted]
    deleting(run)
    renamed, kept = fallback
    assert (renamed.qname, renamed.text, renamed.attributes) == (f"{{{W}}}delText", " w ", {XML_SPACE: "preserve"})
    assert kept is deleted, "already deleted text: left as it is"
    assert '<mc:Fallback><w:delText xml:space="preserve"> w </w:delText><w:delText>d</w:delText></mc:Fallback>' in (
        to_xml(paragraph)
    )
    restoring(run)
    assert [(item.qname, item.text) for item in fallback] == [(f"{{{W}}}t", " w "), (f"{{{W}}}t", "d")]
    assert fallback[0].attributes == {XML_SPACE: "preserve"}
    assert '<mc:Fallback><w:t xml:space="preserve"> w </w:t><w:t>d</w:t></mc:Fallback>' in to_xml(paragraph)


def test_a_typed_field_instruction_put_in_a_branch_is_renamed_to_what_the_parser_reads_there() -> None:
    """Only code puts a typed ``w:instrText`` in a branch; renamed, it is the wildcard a parse makes of the name."""
    from docx4j_py.wml import el

    paragraph, run, ac = _branches()
    ac.choice[0].any_element[1] = el.instrText(" PAGE ")
    to_deleted_text(run)
    item = ac.choice[0].any_element[1]
    assert (type(item).__name__, item.qname, item.text) == ("AnyElement", f"{{{W}}}delInstrText", " PAGE ")
    assert BRANCHES_DELETED in to_xml(paragraph)


# ---------------------------------------------------------------------------
# a kept element that holds no emoji
# ---------------------------------------------------------------------------

NOT_AN_EMOJI = (
    '<w:r><mc:AlternateContent><mc:Choice Requires="w14"><w:t>x</w:t></mc:Choice>'
    "<mc:Fallback><w:t>y</w:t></mc:Fallback></mc:AlternateContent></w:r>"
)


def test_a_tracked_deletion_over_an_element_holding_no_emoji_is_still_refused() -> None:
    """CR-011 Phase F: Word's tracked form of such an element is unmeasured, so the content API refuses to make one."""
    pkg = create_package()
    pkg.main_document_part.contents.body = wml(
        f"<w:body><w:p><w:r><w:t>A</w:t></w:r>{NOT_AN_EMOJI}<w:r><w:t>B</w:t></w:r></w:p><w:sectPr/></w:body>"
    )
    link_parents(pkg.main_document_part.contents)
    pkg.change_tracking_mode = "TrackAll"
    paragraph = pkg.body.paragraphs[0]
    assert paragraph.text == "AxB"
    before = to_xml(paragraph.element)
    for edit in (lambda: Range(paragraph, 0, 3).delete(), paragraph.delete):
        with pytest.raises(AddressError) as caught:
            edit()
        assert caught.value.code == "address.read_only"
    assert to_xml(paragraph.element) == before


def test_an_emoji_built_in_code_is_not_refused_and_its_fallback_is_renamed() -> None:
    """Beside the refusal: Word's emoji run, built in code, is one item, and a tracked deletion takes and renames it."""
    pkg = create_package()
    emoji = (
        f'<w:r><mc:AlternateContent>{CHOICE}<mc:Fallback><w:t>{SMILE}</w:t></mc:Fallback></mc:AlternateContent></w:r>'
    )
    pkg.main_document_part.contents.body = wml(
        f'<w:body><w:p xmlns:w16se="{W16SE_NS}"><w:r><w:t>A</w:t></w:r>{emoji}</w:p><w:sectPr/></w:body>'
    )
    link_parents(pkg.main_document_part.contents)
    pkg.change_tracking_mode = "TrackAll"
    paragraph = pkg.body.paragraphs[0]
    paragraph.delete()
    assert DELETED_FALLBACK in to_xml(paragraph.element) and LIVE_FALLBACK not in to_xml(paragraph.element)
