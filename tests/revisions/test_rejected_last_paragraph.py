"""An inserted last paragraph rejected, and an emptied one before a table or a control. CR-010 section 16.

Held to Word 365's Accept All and Reject All of sixteen files
(``tests/fixtures/last-mark/``), then the cases round them, docx4j's
``RejectedLastParagraphTest`` (``2ad9245bb``) among them.
"""

from __future__ import annotations

import json

import pytest
from revision_helpers import ROOT, with_body
from word_shapes import shape

from docx4j_py import load
from docx4j_py.fragments import to_xml
from docx4j_py.model.revisions import accept_all, reject_all, tracked_changes
from docx4j_py.model.text import extract, extract_resolved, plain_text

FIXTURES = ROOT / "tests" / "fixtures" / "last-mark"
WORD = json.loads((FIXTURES / "word365.json").read_text(encoding="utf-8"))


@pytest.mark.parametrize("state", ["accepted", "rejected"])
@pytest.mark.parametrize("name", WORD)
def test_it_is_resolved_as_word_does(name: str, state: str) -> None:
    document = FIXTURES / f"{name}.docx"
    assert shape(document) == WORD[name]["input"]
    package = load(document)
    (accept_all if state == "accepted" else reject_all)(package)
    assert shape(package.save()) == WORD[name][state]
    view = extract(load(document), {"view": "accepted" if state == "accepted" else "original"})
    assert plain_text(view) == plain_text(extract_resolved(package))


_ids = iter(range(100, 100_000))


def _tracked(kind: str, content: str = "", author: str = "A") -> str:
    return f'<w:{kind} w:id="{next(_ids)}" w:author="{author}" w:date="2025-01-01T00:00:00Z">{content}</w:{kind}>'


def _t(text: str) -> str:
    return f"<w:r><w:t>{text}</w:t></w:r>"


def _dt(text: str) -> str:
    return f"<w:r><w:delText>{text}</w:delText></w:r>"


def _plain(text: str) -> str:
    return f'<w:p><w:pPr><w:ind w:left="720"/></w:pPr>{_t(text)}</w:p>'


def _marked(content: str = "", kind: str = "ins", more: str = "") -> str:
    """A centred paragraph whose mark is inserted, or deleted."""
    return f'<w:p><w:pPr><w:jc w:val="center"/><w:rPr>{_tracked(kind)}</w:rPr>{more}</w:pPr>{content}</w:p>'


def _whole(text: str) -> str:
    return _marked(_tracked("ins", _t(text)))


def _table(cell: str = "", row: str = "") -> str:
    grid = '<w:tblGrid><w:gridCol w:w="900"/></w:tblGrid>'
    return f"<w:tbl><w:tblPr/>{grid}<w:tr>{row}<w:tc><w:p>{_t('cell')}</w:p>{cell}</w:tc></w:tr></w:tbl>"


CONTROL = f"<w:sdt><w:sdtContent>{_plain('in it')}</w:sdtContent></w:sdt>"


def _resolved(body: str, accept: bool = False) -> list[str]:
    """What resolving leaves, having held the view to it, its formatting too; as :func:`shape` has it."""
    package = with_body(body)
    (accept_all if accept else reject_all)(package)
    view = extract(with_body(body), {"view": "accepted" if accept else "original"})
    copy = extract_resolved(package)
    assert plain_text(view) == plain_text(copy)
    look = [[(b.alignment, b.indent_left) for b in blocks.blocks] for blocks in (view, copy)]
    assert look[0] == look[1]
    return shape(package.save())


@pytest.mark.parametrize(
    "last",
    [_whole("two"), _marked(), _whole("two") + _whole("three"), _whole("two") + _marked()],
    ids=["text and mark", "a mark", "two of them", "text and mark, then a mark"],
)
def test_it_goes(last: str) -> None:
    assert _resolved(_plain("one") + last) == ["one /ind"]
    assert _resolved(_table() + last) == ["cell:cell"]


def test_with_text_left_it_keeps_a_bare_mark() -> None:
    assert _resolved(_plain("one") + _marked(_t("two"))) == ["one /ind", "two"]
    assert _resolved(_plain("one") + _marked(_t("two")) + _whole("three")) == ["one /ind", "two"]


def test_text_deleted_in_it_comes_back_and_keeps_it() -> None:
    """What is left is judged once the rest is resolved: its mark is resolved before its text."""
    assert _resolved(_plain("one") + _marked(_tracked("del", _dt("two")))) == ["one /ind", "two"]
    nested = _tracked("ins", _t("a") + _tracked("del", _dt("b"), author="B"))
    assert _resolved(_plain("one") + _marked(nested)) == ["one /ind"]


def test_nothing_else_left_the_body_keeps_one() -> None:
    assert _resolved(_whole("one") + _whole("two")) == [" /jc=center"]
    assert _resolved(_table(row=f"<w:trPr>{_tracked('ins')}</w:trPr>") + _whole("two")) == [" /jc=center"]


def test_not_measured_and_left_as_it_was() -> None:
    assert _resolved(CONTROL + _whole("two")) == ["sdt:in it /ind", " /jc=center"]
    assert _resolved(_plain("one") + _marked(_tracked("del", _dt("two")), kind="del"), accept=True) == [
        "one /ind",
        " /jc=center",
    ]
    section = '<w:sectPr><w:pgSz w:w="9000" w:h="9000"/></w:sectPr>'
    assert _resolved(_plain("one") + _marked(more=section)) == ["one /ind", " /jc=center"]


def test_a_bookmark_keeps_its_end() -> None:
    start, end = '<w:bookmarkStart w:id="7" w:name="b"/>', '<w:bookmarkEnd w:id="7"/>'
    for before in (f"<w:p>{start}{_t('one')}</w:p>", start + _table()):
        package = with_body(before + _marked(_tracked("ins", _t("two")) + end))
        reject_all(package)
        xml = to_xml(package.main_document_part.contents)
        assert xml.count("<w:p>") == 1
        assert xml.index("bookmarkStart") < xml.index("bookmarkEnd")
        assert to_xml(load(package.save()).main_document_part.contents) == xml


def test_one_change_rejected_takes_it() -> None:
    package = with_body(_plain("one") + _whole("two"))
    (change,) = tracked_changes(package)
    change.reject()
    assert shape(package.save()) == ["one /ind"]


@pytest.mark.parametrize("block", [CONTROL, _table()], ids=["a control", "a table"])
def test_a_paragraph_emptied_after_its_mark_was_resolved_goes(block: str) -> None:
    """Before a table or a control an emptied paragraph goes (check 54 case 9), whatever order it was emptied in."""
    left = shape(with_body(block + _plain("end")).save())
    body = _plain("one") + _marked(_tracked("del", _dt("a"), author="B"), kind="del") + block + _plain("end")
    assert _resolved(body, accept=True) == ["one /ind", *left]
    body = _plain("one") + _marked(_tracked("ins", _t("a"), author="B")) + block + _plain("end")
    assert _resolved(body) == ["one /ind", *left]
