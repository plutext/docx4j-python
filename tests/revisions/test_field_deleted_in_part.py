"""A complex field deleted in part, which Word deletes whole. CR-010 section 15; WD REQ-409.

Held to Word 365's list, Accept All and Reject All of eleven files
(``tests/fixtures/field-deleted-in-part/``), then the cases round them.
docx4j's ``PartlyDeletedFieldTest`` is the start of the second half.
"""

from __future__ import annotations

import json

import pytest
from revision_helpers import ROOT, with_body
from word_shapes import shape

from docx4j_py import load
from docx4j_py.model.revisions import (
    TrackedChangeFilter,
    accept_all,
    reject_all,
    report,
    tracked_changes,
)
from docx4j_py.model.text import extract, extract_resolved, plain_text

FIXTURES = ROOT / "tests" / "fixtures" / "field-deleted-in-part"
WORD = json.loads((FIXTURES / "word365.json").read_text(encoding="utf-8"))
VIEWS = {"accepted": accept_all, "rejected": reject_all}


@pytest.mark.parametrize("name", WORD)
def test_it_is_listed_and_resolved_as_word_does(name: str) -> None:
    word = WORD[name]
    document = FIXTURES / f"{name}.docx"
    assert shape(document) == word["input"]
    assert [[change.type, change.text] for change in tracked_changes(load(document))] == word["lists"]
    for state, resolve in VIEWS.items():
        package = load(document)
        assert resolve(package) == 1
        assert shape(package.save()) == word[state], state
        view = extract(load(document), {"view": "accepted" if state == "accepted" else "original"})
        assert plain_text(view) == plain_text(extract_resolved(package)), state
        assert view.warnings == []


@pytest.mark.parametrize("name", [name for name in WORD if name not in ("tc4-code-part-deleted", "tc5-marks-inserted")])
def test_markup_shows_its_result_deleted(name: str) -> None:
    result = extract(load(FIXTURES / f"{name}.docx"), {"view": "markup"})
    assert result.warnings == []
    shown = [
        (run.text.strip(), run.revision and (run.revision.type, run.revision.author))
        for block in result.blocks[3 if name.startswith("mp") else 2 :]
        for run in block.runs
    ]
    gone = [text for text, revision in shown if revision == ("DELETION", "Probe")]
    kept = [text for text, revision in shown if revision is None]
    words = {"tc": ["Table 1"], "mp": ["First", "Second"]}[name[:2]]
    assert gone == (["First", "Middle", "Second"] if name.startswith("mp6") else words)
    assert kept[:3] == ["to", "and", "AFTER1"]


# ---------------------------------------------------------------------------
# the cases round them
# ---------------------------------------------------------------------------

_ids = iter(range(100, 100_000))


def _tracked(kind: str, author: str, content: str) -> str:
    return f'<w:{kind} w:id="{next(_ids)}" w:author="{author}" w:date="2025-01-02T03:04:00Z">{content}</w:{kind}>'


def _del(*runs: str, author: str = "A") -> str:
    return _tracked("del", author, "".join(runs))


def _char(kind: str) -> str:
    return f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'


def _t(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


def _dt(text: str) -> str:
    return _t(text).replace("w:t", "w:delText")


def _code(text: str) -> str:
    return f'<w:r><w:instrText xml:space="preserve">{text}</w:instrText></w:r>'


def _p(*content: str, props: str = "") -> str:
    return f"<w:p>{f'<w:pPr>{props}</w:pPr>' if props else ''}{''.join(content)}</w:p>"


B, S, E = _char("begin"), _char("separate"), _char("end")
REF = _code(" REF a ")
END_DELETED = B + REF + S + _t("Table 1") + _del(E)
BEGIN_DELETED = _del(B) + REF + S + _t("Table 1") + E
LAST = _p(_t("last"))


def _resolved(body: str, accept: bool = True, filter: TrackedChangeFilter | None = None) -> list[str]:
    """What accepting or rejecting leaves, having held the view to it; as :func:`shape` has it."""
    package = with_body(body)
    (accept_all if accept else reject_all)(package, filter)
    if filter is None:
        view = plain_text(extract(with_body(body), {"view": "accepted" if accept else "original"}))
        assert view == plain_text(extract_resolved(package))
    return shape(package.save())


def _listed(body: str) -> list[tuple[str, str]]:
    return [(change.author, change.text) for change in tracked_changes(with_body(body))]


def test_what_shares_a_run_with_it_stays() -> None:
    first = '<w:r><w:t xml:space="preserve">x </w:t><w:fldChar w:fldCharType="begin"/><w:instrText> REF a </w:instrText></w:r>'
    last = '<w:r><w:fldChar w:fldCharType="end"/><w:t xml:space="preserve"> y</w:t></w:r>'
    assert _resolved(_p(first, S, _t("Table 1"), _del(E, _dt(" gone"))) + LAST) == ["x ", "last"]
    assert _resolved(_p(_del(_dt("gone "), B), REF, S, _t("Table 1"), last) + LAST) == [" y", "last"]
    # and nothing but the field's is in the change
    assert _listed(_p(first, S, _t("Table 1"), _del(E))) == [("A", "Table 1")]
    assert _listed(_p(_del(_dt("gone "), B), REF, S, _t("Table 1"), last)) == [("A", "gone Table 1")]


def test_a_link_or_a_control_in_it_goes_with_it() -> None:
    link = f'<w:hyperlink w:anchor="a">{_t("Table 1")}</w:hyperlink>'
    control = f"<w:sdt><w:sdtContent>{_t(' two')}</w:sdtContent></w:sdt>"
    body = _p(_t("to "), B, REF, S, link, control, _del(E)) + LAST
    package = with_body(body)
    assert [(c.type, c.text) for c in tracked_changes(package)] == [("Deleted", "Table 1 two")]
    accept_all(package)
    assert [type(item).__name__ for item in package.main_document_part.contents.body.content[0].content] == ["R"]
    assert _resolved(body) == ["to ", "last"]
    # a link round some of it keeps what is not the field's
    around = f'<w:hyperlink w:anchor="a">{_t("in the link ")}{B}{REF}</w:hyperlink>{S}{_t("Table 1")}{_del(E)}'
    assert _resolved(_p(around) + LAST) == ["in the link ", "last"]


def test_a_field_inside_it_goes_with_it_and_one_alone_leaves_the_outer() -> None:
    inner = B + _code(" PAGE ") + S + _t("7") + E
    assert _resolved(_p(_t("to "), B, REF, S, _t("Page "), inner, _del(E)) + LAST) == ["to ", "last"]
    gone = B + _code(" PAGE ") + S + _t("7") + _del(E)
    assert _resolved(_p(_t("to "), B, REF, S, _t("Page "), gone, E) + LAST) == ["to {«REF a»|Page }", "last"]


def test_one_change_accepted_takes_the_field_and_rejected_leaves_it() -> None:
    for field in (END_DELETED, BEGIN_DELETED):
        for accept, left in ((True, "to  and"), (False, "to {«REF a»|Table 1} and")):
            package = with_body(_p(_t("to "), field, _t(" and")) + LAST)
            (change,) = tracked_changes(package)
            assert (change.author, change.type, change.kind, change.text) == ("A", "Deleted", "run_deletion", "Table 1")
            change.accept() if accept else change.reject()
            assert shape(package.save()) == [left, "last"]
            assert tracked_changes(package) == []


def test_any_piece_of_it_accepted_takes_it() -> None:
    body = _p(_t("to "), END_DELETED, _t(" and")) + LAST
    count = len(tracked_changes(with_body(body))[0].pieces)
    assert count == 5  # begin, code, separate, result and the w:del
    for index in range(count):
        package = with_body(body)
        tracked_changes(package)[0].pieces[index].accept()
        assert shape(package.save()) == ["to  and", "last"]


def test_one_authors_changes_take_it() -> None:
    body = _p(_tracked("ins", "B", _t("new ")), BEGIN_DELETED) + LAST
    assert _resolved(body, filter=TrackedChangeFilter(authors=["A"])) == ["[ins new ]", "last"]
    assert _resolved(body, filter=TrackedChangeFilter(authors=["B"])) == ["new [del {]«REF a»|Table 1}", "last"]


@pytest.mark.parametrize("author", ["A", "B"])
def test_two_authors_halves(author: str) -> None:
    """Its begin deleted by one and its end by another: either's deletion accepted takes the whole."""
    body = _p(_t("to "), _del(B), REF, S, _t("Table 1"), _del(E, author="B"), _t(" and")) + LAST
    assert _listed(body) == [("A", "Table 1"), ("B", "")]
    assert _resolved(body, filter=TrackedChangeFilter(authors=[author])) == ["to  and", "last"]
    # deleted whole, by the two of them: nothing is left over to list, and half a field is left by neither
    whole = _p(_del(B, REF.replace("instrText", "delInstrText"), S), _del(_dt("Table 1"), E, author="B")) + LAST
    assert _listed(whole) == [("A", ""), ("B", "Table 1")]
    assert _resolved(whole, filter=TrackedChangeFilter(authors=[author])) == ["", "last"]


def test_an_insertion_in_it_goes_too() -> None:
    body = _p(_t("to "), B, REF, S, _t("Table "), _tracked("ins", "B", _t("1")), _del(E), _t(" and")) + LAST
    assert _listed(body) == [("A", "Table "), ("B", "1"), ("A", "1"), ("A", "")]
    assert _resolved(body) == ["to  and", "last"]
    assert _resolved(body, accept=False) == ["to {«REF a»|Table } and", "last"]


def test_an_equation_in_it_goes_too() -> None:
    math = (
        '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
        "<m:r><m:t>x</m:t></m:r></m:oMath>"
    )
    body = _p(_t("to "), B, REF, S, math, _del(E), _t(" and")) + LAST
    assert _listed(body) == [("A", "x")]
    assert _resolved(body) == ["to  and", "last"]


def test_over_paragraphs_the_last_ones_properties_are_kept() -> None:
    """Not measured: as any deleted mark has it (check 18)."""
    body = (
        _p(_t("to "), B, REF, S, _t("one"), props='<w:jc w:val="center"/>')
        + _p(_t("two"))
        + _p(_t("three"), _del(E), _t(" and"), props='<w:jc w:val="right"/>')
        + LAST
    )
    assert _listed(body) == [("A", "one\rtwo\rthree")]
    assert _resolved(body) == ["to  and /jc=right", "last"]
    assert _resolved(body, accept=False)[0] == "to {«REF a»|one /jc=center"


def test_a_table_between_its_paragraphs_goes_with_it() -> None:
    table = (
        '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid><w:tr><w:tc>'
        f"{_p(_t('cell '), _tracked('ins', 'B', _t('new')))}</w:tc></w:tr></w:tbl>"
    )
    body = _p(_t("to "), B, REF, S, _t("one")) + table + _p(_t("two"), _del(E), _t(" and")) + LAST
    assert _listed(body) == [("A", "one\rcell \r\n"), ("B", "new"), ("A", "two")]
    assert _resolved(body) == ["to  and", "last"]
    assert _resolved(body, accept=False) == ["to {«REF a»|one", "cell:cell ", "two} and", "last"]


def test_a_mark_in_it_is_enough() -> None:
    """All its runs deleted, and not the paragraph mark between them: it goes with the field."""
    body = _p(_t("to "), _del(B, S, _dt("one"))) + _p(_del(_dt("two"), E), _t(" and")) + LAST
    assert _listed(body) == [("A", "one\rtwo")]
    assert _resolved(body) == ["to  and", "last"]


def test_one_from_a_cell_to_the_next_is_left_as_it_was() -> None:
    """Its paragraphs in different lists: nobody has asked Word."""
    table = (
        '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="900"/></w:tblGrid><w:tr>'
        f"<w:tc>{_p(B, REF, S, _t('one'))}</w:tc><w:tc>{_p(_t('two'), _del(E))}</w:tc></w:tr></w:tbl>"
    )
    assert _listed(table + LAST) == [("A", "")]
    package = with_body(table + LAST)
    accept_all(package)
    assert shape(package.save()) == ["cell:{«REF a»|one", "cell:two", "last"]


def test_a_bookmark_round_it_goes_and_one_round_more_stays() -> None:
    start, end = '<w:bookmarkStart w:id="7" w:name="b"/>', '<w:bookmarkEnd w:id="7"/>'
    for body, left in ((_p(_t("to "), start, END_DELETED, end), 0), (_p(start, _t("to "), END_DELETED, end), 1)):
        package = with_body(body + LAST)
        accept_all(package)
        assert _xml(package).count("bookmarkStart") == left


def _xml(package) -> str:
    from docx4j_py.fragments import to_xml

    return to_xml(package.main_document_part.contents)


def test_a_comment_whose_text_is_not_all_in_it_is_kept() -> None:
    """A comment's reference is in no ``w:del``: it goes with its comment, not with the field."""
    package = with_body(_p(_t("to "), B, REF, S, _t("Table 1"), E) + LAST)
    paragraph = package.body.paragraphs[0]
    paragraph.get_range().insert_comment("why")
    xml = _xml(package)
    assert xml.index("<w:commentReference") < xml.index(E)  # the comment, on "to " and the field, has it before the end
    package.main_document_part.set_xml(xml.replace(E, _del(E)))
    accept_all(package)
    assert shape(package.save()) == ["to ", "last"]
    assert [comment.content for comment in package.body.get_comments()] == ["why"]


def test_a_paragraphs_changes_are_those_that_start_in_it() -> None:
    package = load(FIXTURES / "mp2-end-deleted.docx")
    lists = [[change.text for change in p.get_tracked_changes()] for p in package.body.paragraphs]
    assert lists == [[], [], [], ["First\r"], [], [], []]
    (change,) = package.get_tracked_changes()
    assert change.text == "First\rSecond"
    assert change.paragraph.address == package.body.paragraphs[3].address
    assert change.get_range().text == ""  # collapsed where it starts, as any deletion


def test_the_report_counts_it_once() -> None:
    assert report(load(FIXTURES / "mp6-three-paragraphs.docx")).to_dict()["total"] == 1
