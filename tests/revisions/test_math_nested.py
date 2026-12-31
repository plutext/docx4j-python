"""Maths one author inserted and another deleted: a ``w:del`` in a ``w:ins``, in an equation's run and in a structure. CR-050.

docx4j's ``MathNestedRevisionTest`` and ``MathStructureNestedRevisionTest``, and Word's own saves of its rounds
``mathrev-w1`` and ``mathrev-w2`` (``fixtures/math-nested/``). Before, the load skipped the ``w:del`` with what it held.
"""

from __future__ import annotations

import hashlib
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

import pytest
from lxml import etree
from revision_helpers import round_trip, unresolved

from docx4j_py import create_package, load
from docx4j_py.fragments import to_xml, wml
from docx4j_py.model.revisions import accept_all, reject_all, tracked_changes
from docx4j_py.model.text import extract, markdown, plain_text
from docx4j_py.openpackaging.load import LoadOptions

ROOT = Path(__file__).resolve().parents[2]
FIXTURES = ROOT / "tests" / "fixtures" / "math-nested"
SAVES = sorted(p.name for p in FIXTURES.glob("*.docx"))
#: The nested deletions in each of Word's saves: in a run, in a structure's ``m:ctrlPr``.
NESTED = {
    "resaved__mathrev-wrappers.docx": (1, 0),
    "resaved__mathrev2-nested.docx": (3, 3),
    "resaved__mathrev2-outer.docx": (5, 3),
}
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS = (
    'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
)
RPR = '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>'
DATE = 'w:date="2026-12-20T00:00:00Z"'
A, B = "Probe A", "Probe B"


def r(text: str) -> str:
    return f"<m:r>{RPR}<m:t>{text}</m:t></m:r>"


def by(kind: str, author: str, inner: str, identifier: int = 5) -> str:
    return f'<w:{kind} w:id="{identifier}" w:author="{author}" {DATE}>{inner}</w:{kind}>'


def ins_del(inner: str, identifier: int = 5) -> str:
    """Inserted by Probe B, then deleted by Probe A."""
    return by("ins", B, by("del", A, inner, identifier + 1), identifier)


def frac(ctrl: str, num: str, den: str) -> str:
    return f"<m:f><m:fPr><m:ctrlPr>{ctrl}</m:ctrlPr></m:fPr><m:num>{num}</m:num><m:den>{den}</m:den></m:f>"


#: ``x=`` and ``+1`` as they were; ``y`` inserted, then deleted.
RUN = r("x=") + f"<m:r>{ins_del(RPR + '<m:t>y</m:t>', 16)}</m:r>" + r("+1")
#: Word's save of S1: the fraction and its runs, each inserted and then deleted.
S1 = r("q=") + frac(
    ins_del(RPR), f"<m:r>{ins_del(RPR + '<m:t>a</m:t>', 7)}</m:r>", f"<m:r>{ins_del(RPR + '<m:t>b</m:t>', 9)}</m:r>"
)
#: Word's save of S2: the fraction alone, its runs plain.
S2 = r("q=") + frac(ins_del(RPR), r("a"), r("b"))


def package(math: str) -> Any:
    out = create_package()
    out.body.container.content[:] = [
        wml(f'<w:p {NS}><w:r><w:t xml:space="preserve">Case: </w:t></w:r><m:oMath>{math}</m:oMath></w:p>')
    ]
    return out


def xml(pkg: Any) -> str:
    return re.sub(r">\s+<", "><", to_xml(pkg.body.container))


def change(pkg: Any, author: str) -> Any:
    return next(c for c in tracked_changes(pkg) if c.author == author)


def texts(pkg: Any) -> dict[str, str]:
    return {v: plain_text(extract(pkg, view=v)).replace(" ", "") for v in ("accepted", "original", "markup")}


# -- in a run ------------------------------------------------------------------------------------------


def test_a_load_and_a_save_keep_the_deletion_in_a_run() -> None:
    """docx4j's ``loadAndSaveKeepTheDeletion``."""
    form = rf'<w:ins [^>]*w:author="{B}"[^>]*><w:del [^>]*w:author="{A}"[^>]*>.*<m:t>y</m:t></w:del></w:ins>'
    assert re.search(form, xml(package(RUN)))
    assert re.search(form, xml(round_trip(package(RUN))))


@pytest.mark.parametrize("resolve", [accept_all, reject_all])
def test_accept_all_and_reject_all_remove_it(resolve: Any) -> None:
    """docx4j's ``acceptAllAndRejectAllRemoveIt``: ``y`` was inserted, then deleted. No wrapper and no empty ``m:r`` is left."""
    pkg = package(RUN)
    resolve(pkg)
    out = xml(round_trip(pkg))
    assert ">y<" not in out and "<w:ins" not in out and "<w:del" not in out
    assert out.count("<m:r>") == 2
    assert unresolved(pkg) == []


def test_the_deletion_in_a_run_is_listed_apart() -> None:
    """docx4j's ``theDeletionIsListedApart``."""
    changes = tracked_changes(package(RUN))
    assert [(c.author, str(c.type), c.text) for c in changes] == [(B, "Added", ""), (A, "Deleted", "y")]


def test_each_change_in_a_run_resolves_alone() -> None:
    """docx4j's ``eachChangeResolvesAlone``."""
    pkg = package(RUN)
    change(pkg, A).accept()  # the deletion accepted: y goes with its run
    assert ">y<" not in xml(pkg) and "<w:ins" not in xml(pkg) and xml(pkg).count("<m:r>") == 2

    pkg = package(RUN)
    change(pkg, A).reject()  # rejected: y is back as Probe B's insertion
    assert re.search(rf'<m:r><w:ins [^>]*w:author="{B}"[^>]*>.*<m:t>y</m:t></w:ins></m:r>', xml(pkg))
    assert "<w:del" not in xml(pkg)

    pkg = package(RUN)
    change(pkg, B).accept()  # the insertion accepted: the deletion is left in the run
    assert re.search(rf'<m:r><w:del [^>]*w:author="{A}"[^>]*>.*<m:t>y</m:t></w:del></m:r>', xml(pkg))
    assert "<w:ins" not in xml(pkg)
    change(pkg, A).accept()
    assert ">y<" not in xml(pkg) and "<w:del" not in xml(pkg) and xml(pkg).count("<m:r>") == 2

    pkg = package(RUN)
    change(pkg, B).reject()  # the insertion rejected: y goes with its run
    assert ">y<" not in xml(pkg) and "<w:ins" not in xml(pkg) and "<w:del" not in xml(pkg)
    assert xml(pkg).count("<m:r>") == 2


@pytest.mark.parametrize("math", [RUN, S1, S2], ids=["run", "s1", "s2"])
@pytest.mark.parametrize("first", [A, B])
@pytest.mark.parametrize("does", [accept_all, reject_all])
@pytest.mark.parametrize("then", [accept_all, reject_all])
def test_one_author_then_the_other(math: str, first: str, does: Any, then: Any) -> None:
    """One author's changes, then the other's: what was inserted stays only where B's is accepted and A's rejected."""
    pkg = package(math)
    second = B if first == A else A
    does(pkg, lambda c: c.author == first)
    assert first not in {c.author for c in tracked_changes(pkg)}
    then(pkg, lambda c: c.author == second)
    out = xml(round_trip(pkg))
    stays = {first: does, second: then} == {A: reject_all, B: accept_all}
    assert (">y<" in out if math is RUN else "<m:f>" in out) is stays
    assert not re.search(r"<w:(ins|del) |<m:r/>", out)
    assert unresolved(pkg) == []


def test_no_view_has_what_was_inserted_and_deleted_in_a_run() -> None:
    """docx4j's ``neitherViewHasIt``: not the accepted view (it was deleted), nor the original (it was inserted)."""
    pkg = package(RUN)
    assert texts(pkg) == dict.fromkeys(("accepted", "original", "markup"), "Case:$x=+1$\n")
    paragraph = pkg.body.paragraphs[0]
    for view in ("accepted", "original"):
        assert "y" not in paragraph.get_text(view=view) and "\U0001d466" not in paragraph.get_text(view=view)


# -- in a structure ----------------------------------------------------------------------------------


@pytest.mark.parametrize("math", [S1, S2], ids=["s1", "s2"])
def test_a_load_and_a_save_keep_the_deletion_in_a_structure(math: str) -> None:
    """docx4j's ``MathStructureNestedRevisionTest.loadAndSaveKeepTheDeletion``."""
    form = (
        rf'<m:ctrlPr><w:ins [^>]*w:author="{B}"[^>]*><w:del [^>]*w:author="{A}"[^>]*><w:rPr>.*?</w:rPr></w:del></w:ins>'
        "</m:ctrlPr>"
    )
    assert re.search(form, xml(package(math)))
    assert re.search(form, xml(round_trip(package(math))))


@pytest.mark.parametrize("math", [S1, S2], ids=["s1", "s2"])
@pytest.mark.parametrize("resolve", [accept_all, reject_all])
def test_accept_all_and_reject_all_take_the_structure(math: str, resolve: Any) -> None:
    """docx4j's ``acceptAllAndRejectAllRemoveIt``: the fraction was inserted, then deleted."""
    pkg = package(math)
    resolve(pkg)
    out = xml(round_trip(pkg))
    assert "<m:f>" not in out and "<w:ins" not in out and "<w:del" not in out
    assert "<m:t>q=</m:t>" in out
    assert unresolved(pkg) == []


def test_the_deletion_of_a_structure_is_listed_apart() -> None:
    """docx4j's ``theDeletionIsListedApart``."""
    assert [(c.author, str(c.type)) for c in tracked_changes(package(S2))] == [(B, "Added"), (A, "Deleted")]


def test_each_change_to_a_structure_resolves_alone() -> None:
    """docx4j's ``eachChangeResolvesAlone``."""
    pkg = package(S2)
    change(pkg, A).accept()  # the deletion accepted: the fraction goes
    assert "<m:f>" not in xml(pkg) and "<w:ins" not in xml(pkg) and "<w:del" not in xml(pkg)

    pkg = package(S2)
    change(pkg, A).reject()  # rejected: Probe B's insertion again, with the run properties the deletion held
    form = rf'<m:ctrlPr><w:ins [^>]*w:author="{B}"[^>]*><w:rPr>.*?</w:rPr></w:ins></m:ctrlPr>'
    assert re.search(form, xml(round_trip(pkg))) and "<w:del" not in xml(pkg)
    assert len(tracked_changes(pkg)) == 1

    pkg = package(S2)
    change(pkg, B).accept()  # the insertion accepted: the deletion is the structure's own
    form = rf'<m:ctrlPr><w:del [^>]*w:author="{A}"[^>]*><w:rPr>.*?</w:rPr></w:del></m:ctrlPr>'
    assert re.search(form, xml(round_trip(pkg))) and "<w:ins" not in xml(pkg)
    change(pkg, A).accept()
    assert "<m:f>" not in xml(pkg) and "<w:del" not in xml(pkg)

    pkg = package(S2)
    change(pkg, B).reject()  # the insertion rejected: the fraction goes
    assert "<m:f>" not in xml(pkg) and "<w:ins" not in xml(pkg) and "<w:del" not in xml(pkg)


@pytest.mark.parametrize("math", [S1, S2], ids=["s1", "s2"])
def test_no_view_has_the_structure(math: str) -> None:
    """docx4j's ``drawnDeletedAndInNeitherView``, its half that isn't MathML."""
    pkg = package(math)
    assert texts(pkg) == dict.fromkeys(("accepted", "original", "markup"), "Case:$q=$\n")
    paragraph = pkg.body.paragraphs[0]
    plain = package(r("q=")).body.paragraphs[0].get_text()
    assert {paragraph.get_text(view=v) for v in ("accepted", "original")} == {plain}


@pytest.mark.parametrize(
    ("kind", "expected"),
    [
        ("del", {"accepted": "$x=$", "original": r"$x=\frac{a}{b}$", "markup": r"{--$x=\frac{a}{b}$--}{++$x=$++}"}),
        ("ins", {"accepted": r"$x=\frac{a}{b}$", "original": "$x=$", "markup": r"{--$x=$--}{++$x=\frac{a}{b}$++}"}),
    ],
)
def test_a_structures_own_change_is_marked(kind: str, expected: dict[str, str]) -> None:
    """A fraction alone inserted or deleted, its runs plain: the markup view wrote it unmarked."""
    pkg = package(r("x=") + frac(by(kind, A, RPR), r("a"), r("b")))
    assert texts(pkg) == {view: f"Case:{text}\n" for view, text in expected.items()}
    revisions = [run.revision for run in extract(pkg, view="markup").blocks[0].runs if run.math]
    assert {getattr(rev, "author", None) for rev in revisions} >= {A}
    assert markdown(extract(pkg, view="markup")).count("{") >= 2


def sup(base: str) -> str:
    return f"<m:sSup><m:e>{base}</m:e><m:sup>{r('2')}</m:sup></m:sSup>"


#: What an equation holds in a script's base, a bracket or under an arrow, tracked; its accepted and original LaTeX.
COUNTED = {
    "a tracked base": (sup(f"<m:r>{by('ins', A, RPR + '<m:t>c</m:t>')}</m:r>"), "c^{2}", "{}^{2}"),
    "a hidden neighbour": (sup(r("c") + f"<m:r>{by('del', A, RPR + '<m:t>d</m:t>')}</m:r>"), "c^{2}", "{cd}^{2}"),
    "a nested neighbour": (sup(r("c") + f"<m:r>{ins_del(RPR + '<m:t>d</m:t>')}</m:r>"), "c^{2}", "c^{2}"),
    "a matrix in brackets": (
        f"<m:d><m:e><m:m><m:mr><m:e>{r('a')}</m:e></m:mr></m:m><m:r>{by('del', A, RPR + '<m:t>d</m:t>')}</m:r></m:e></m:d>",
        r"\begin{pmatrix}a\end{pmatrix}",
        r"(\begin{matrix}a\end{matrix}d)",
    ),
    "an arrow": (
        f"<m:limUpp><m:e><m:r>{by('ins', A, RPR + '<m:t>\u27f6</m:t>')}</m:r></m:e><m:lim>{r('f')}</m:lim></m:limUpp>",
        r"\xrightarrow{f}",
        r"\overset{f}{}",
    ),
}


@pytest.mark.parametrize("name", COUNTED)
def test_latex_counts_what_the_view_keeps(name: str) -> None:
    """A view's LaTeX is its resolved copy's, braces too; docx4j counts a neighbour the view hides."""
    math, *expected = COUNTED[name]
    for view, resolve, latex in zip(("accepted", "original"), (accept_all, reject_all), expected, strict=True):
        pkg = package(math)
        read = texts(pkg)[view]
        resolve(pkg)
        assert read == texts(pkg)["accepted"] == f"Case:${latex}$\n"


# -- Word's own saves -------------------------------------------------------------------------------


def test_the_fixtures_are_words() -> None:
    lines = [line.split() for line in (FIXTURES / "SHA1SUMS").read_text().splitlines()]
    assert sorted(name for _digest, name in lines) == sorted(str(p.relative_to(FIXTURES)) for p in FIXTURES.rglob("*.docx"))
    assert sorted(NESTED) == SAVES
    for digest, name in lines:
        assert hashlib.sha1((FIXTURES / name).read_bytes()).hexdigest() == digest, name


@pytest.mark.parametrize("name", SAVES)
def test_words_save_is_read_whole(name: str) -> None:
    """Nothing skipped, strict too; every nested deletion listed; an untouched save is the source."""
    pkg = load(FIXTURES / name)
    assert tracked_changes(pkg) and pkg.skipped == []
    load(FIXTURES / name, options=LoadOptions(strict=True)).main_document_part.contents  # noqa: B018 - the read is the test
    in_runs, in_structures = NESTED[name]
    out = to_xml(pkg.main_document_part.contents)
    assert len(re.findall(r"<w:ins [^>]*>\s*<w:del ", out)) == in_runs + in_structures
    sys.path.insert(0, str(ROOT / "scripts"))
    try:
        import canon
    finally:
        sys.path.pop(0)
    with zipfile.ZipFile(FIXTURES / name) as archive:
        source = archive.read("word/document.xml")
    report = canon.compare(source, pkg.main_document_part.xml, normalise=True)
    assert report.identical, report


@pytest.mark.parametrize("name", SAVES)
@pytest.mark.parametrize("resolve", [accept_all, reject_all])
def test_words_save_resolves_and_agrees_with_its_view(name: str, resolve: Any) -> None:
    view = "accepted" if resolve is accept_all else "original"
    before = extract(load(FIXTURES / name), view=view)
    pkg = load(FIXTURES / name)
    resolve(pkg)
    again = round_trip(pkg)
    assert unresolved(again) == []
    out = to_xml(again.main_document_part.contents)
    assert "<w:ins" not in out and "<w:del" not in out and "<m:r/>" not in out
    assert plain_text(extract(again)) == plain_text(before)
    assert markdown(extract(again)) == markdown(before)


def _equations(pkg: Any) -> list[str]:
    """Each equation's structures and text, without properties."""

    def shape(element: Any) -> str:
        name = etree.QName(element)
        if name.namespace != M or name.localname.endswith("Pr"):
            return ""
        if name.localname == "t":
            return element.text or ""
        inner = "".join(shape(child) for child in element)
        return inner if name.localname == "r" else f"{name.localname}[{inner}]"

    return [shape(e) for e in etree.fromstring(pkg.main_document_part.xml).iter(f"{{{M}}}oMath")]


@pytest.mark.parametrize("name", SAVES)
@pytest.mark.parametrize("resolve", [accept_all, reject_all])
def test_resolved_as_word_resolves_it(name: str, resolve: Any) -> None:
    """Word's own Accept All and Reject All (round ``cr050-b``): the same text and the same equations."""
    ours = load(FIXTURES / name)
    resolve(ours)
    op = "accept-all" if resolve is accept_all else "reject-all"
    word = load(FIXTURES / "word" / name.replace(".docx", f".{op}.docx"))
    assert _equations(ours) == _equations(word) and any(_equations(word))
    assert [p.text for p in ours.body.paragraphs] == [p.text for p in word.body.paragraphs]


@pytest.mark.parametrize("name", SAVES)
def test_an_edited_save_of_words_file_loses_nothing(name: str) -> None:
    """``SaveLossError`` before: the load had skipped the deletion."""
    pkg = load(FIXTURES / name)
    pkg.body.insert_paragraph("Edited")
    out = to_xml(round_trip(pkg).main_document_part.contents)
    assert len(re.findall(r"<w:ins [^>]*>\s*<w:del ", out)) == sum(NESTED[name])
