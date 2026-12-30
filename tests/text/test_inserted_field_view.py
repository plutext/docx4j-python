"""What is tracked inside a field that was itself inserted, in the views. CR-011 section 21; WD REQ-406.

Word's form of a field inserted under tracking, its instruction and its end each in a ``w:ins`` and its result plain
between them, is one change, and resolving it brings out the changes inside it, which ``accept_all`` finds by listing
again. The views' plan was made from the first listing alone, so the accepted view showed text deleted inside such a
field, and the original an equation's inserted text. Each case is held to its resolved copy.
"""

from __future__ import annotations

import pytest
from mini_docx import MiniDocx

from docx4j_py.model.revisions import accept_all, reject_all, tracked_changes
from docx4j_py.model.text import extract, extract_resolved, plain_text

TRACKED = 'w:id="%d" w:author="A" w:date="2025-01-01T00:00:00Z"'
RESOLVE = {"accepted": accept_all, "original": reject_all}
_ids = iter(range(10, 10_000))


def _char(kind: str) -> str:
    return f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'


def _run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{text} </w:t></w:r>'


def _tracked(kind: str, content: str) -> str:
    return f"<w:{kind} {TRACKED % next(_ids)}>{content}</w:{kind}>"


def _ins(content: str) -> str:
    return _tracked("ins", content)


def _del(text: str) -> str:
    return _tracked("del", f'<w:r><w:delText xml:space="preserve">{text} </w:delText></w:r>')


def _box(content: str) -> str:
    return (
        '<w:r><w:pict><v:shape id="b" type="#_x0000_t202" style="width:100pt;height:50pt"><v:textbox><w:txbxContent>'
        f"<w:p>{content}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>"
    )


def _drawn_box(content: str) -> str:
    """A text box in a drawing with a ``w:pict`` Fallback, a wildcard tree the listing and the walk share."""
    return (
        '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="1" cy="1"/>'
        '<wp:docPr id="1" name="n"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        f'<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent><w:p>{content}</w:p></w:txbxContent></wps:txbx>'
        "<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice></mc:AlternateContent></w:r>"
    )


def _math(content: str) -> str:
    return f"<m:oMath><m:r><m:t>z</m:t></m:r>{content}</m:oMath>"


def _math_run(kind: str, text: str) -> str:
    return _tracked(kind, f"<m:r><m:t>{text}</m:t></m:r>")


CODE = '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
OPEN = _char("begin") + CODE


def _field(result: str, *, first: str = OPEN, last: str = _char("end")) -> str:
    return _ins(first) + _char("separate") + result + _ins(last)


#: Each case, with the accepted view's text and the original's.
CASES = {
    "a deletion in a text box": (_field(_box(_run("kept") + _del("gone"))), "a b \nkept \nlast \n", "a b \nlast \n"),
    "an insertion in a text box": (_field(_box(_run("kept") + _ins(_run("new")))), "a b \nkept new \nlast \n", "a b \nlast \n"),
    "a deletion in a drawing's text box": (
        _field(_drawn_box(_run("kept") + _del("gone"))),
        "a b \nkept \nlast \n",
        "a b \nlast \n",
    ),
    "a text box in the insertion": (
        _field(_run("r"), first=_box(_run("kept") + _del("gone")) + OPEN),
        "a r b \nkept \nlast \n",
        "a b \nlast \n",
    ),
    "an inserted field in a text box in one": (
        _field(_box(_field(_box(_run("kept") + _del("gone")), last=_del("gone") + _char("end")))),
        "a b \n\nkept \nlast \n",
        "a b \nlast \n",
    ),
    "a deletion before the end": (_field(_run("r"), last=_run("x") + _del("gone") + _char("end")), "a r x b \nlast \n", "a b \nlast \n"),
    "a deletion after the end": (_field(_run("r"), last=_char("end") + _run("x") + _del("gone")), "a r x b \nlast \n", "a b \nlast \n"),
    "a deletion before the field": (_field(_run("r"), first=_run("x") + _del("gone") + OPEN), "a x r b \nlast \n", "a b \nlast \n"),
    "a move from it": (
        _field(_run("r"), last=_tracked("moveFrom", _run("gone")) + _char("end")),
        "a r b \nlast \n",
        "a b \nlast \n",
    ),
    "an equation's deletion": (_field(_math(_math_run("del", "gone"))), "a $z$b \nlast \n", "a $zgone$b \nlast \n"),
    "an equation's insertion": (_field(_math(_math_run("ins", "new"))), "a $znew$b \nlast \n", "a $z$b \nlast \n"),
}


def _document(body: str) -> MiniDocx:
    return MiniDocx.body(f"<w:p>{_run('a')}{body}{_run('b')}</w:p><w:p>{_run('last')}</w:p>")


@pytest.mark.parametrize("view", ["accepted", "original"])
@pytest.mark.parametrize("name", CASES)
def test_the_view_is_its_resolved_copy(name: str, view: str) -> None:
    body, accepted, original = CASES[name]
    shown = {"accepted": accepted, "original": original}[view]
    document = _document(body)
    assert plain_text(extract(document.load(), view=view)) == shown
    copy = document.load()
    RESOLVE[view](copy)
    for options in ({}, {"field_codes": True}, {"hidden": True}, {"fields": "update"}):
        assert plain_text(extract(document.load(), {**options, "view": view})) == plain_text(extract_resolved(copy, options))


def test_the_changes_listed_are_as_they_were() -> None:
    """The field is one change to a caller, whatever is in it; accepting it brings out what is."""
    package = _document(CASES["a deletion in a text box"][0]).load()
    (change,) = tracked_changes(package)
    assert change.type == "Added"
    change.accept()
    assert [c.type for c in tracked_changes(package)] == ["Deleted"]
    assert accept_all(_document(CASES["a deletion in a text box"][0]).load()) == 1


def test_a_comment_on_the_text_deleted_goes_with_it() -> None:
    comment = (
        '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:comment w:id="0" w:author="A"><w:p><w:r><w:t>a comment</w:t></w:r></w:p></w:comment></w:comments>'
    )
    marked = '<w:commentRangeStart w:id="0"/>%s<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>'
    office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
    kind = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
    for content, left in ((_del("gone"), 0), (_run("kept") + _del("gone"), 1)):
        document = _document(_field(_run("r"), last=marked % content + _char("end"))).part("comments.xml", kind, office, "rId9", comment)
        copy = document.load()
        accept_all(copy)
        shown = extract(document.load(), comments=True)
        assert len(shown.comments) == len(extract_resolved(copy, comments=True).comments) == left
