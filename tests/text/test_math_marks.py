"""A mark among an equation's elements is skipped by the LaTeX converter: docx4j ``5f1bf4945``'s LaTeX half (no CR, on
the user's word: "the equation fix docx4j already made (5f1bf4945)").

An equation may hold, among its elements and in any argument, what ``w:EG_RunLevelElts`` allows: a bookmark's, a
move's, a comment's and a custom XML range's start and end, a permission's start and end, a proofing error, and the
revisions ``w:ins``, ``w:del``, ``w:moveFrom`` and ``w:moveTo``. The marks have no content, and Word draws nothing
for them. ``OmmlToLatex`` raised ``unsupported OMML element`` for each, and the text model then wrote the equation as
its runs' text: ``$x=p+q2$`` where the equation without the mark is ``$x=p+\\frac{q}{2}$``. docx4j's
``OmmlToLatex.isMarker`` skips them; so does ``omml_to_latex._is_mark``. The revisions are ``CT_Markup`` too, but hold
content, so they are not marks: the converter still refuses one, and the reader falls back, as docx4j's did at
``5f1bf4945``.

What is held:

* the rule, derived from the generated model: of the 45 element names an ``m:oMath`` or an argument holds, the 19
  marks are skipped and nothing else;
* each mark alone, at the top level and inside an argument (``m:num``), by the converter and by the text model in
  the three views, the LaTeX that of the equation without it; one in an ``m:oMathPara``;
* docx4j's ``MathMarkersTest`` (3) by name where it applies to LaTeX: ``latexSkipsThem`` as it stands, the model
  assertion and the views of ``mathMLSkipsThem`` (this package has no MathML converter), ``aMoveWithItsRangeMarks``
  through the text model's views, where docx4j's reads its MathML;
* a mark in a script base braces the base, as docx4j's ``base`` counts it;
* each revision wrapper, at the top level and in an argument, still refused, and the reader falling back where its
  view keeps the wrapper.
"""

from __future__ import annotations

import pytest
from mini_docx import NS, MiniDocx

from docx4j_py.fragments import wml
from docx4j_py.model.math import OmmlMathError, OmmlToLatex
from docx4j_py.model.math.omml_to_latex import _is_mark
from docx4j_py.model.revisions import trees as rtrees
from docx4j_py.model.text import extract, plain_text

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
D = ' w:author="C" w:date="2026-01-01T00:00:00Z"'
VIEWS = ("accepted", "original", "markup")


def r(t: str) -> str:
    return f"<m:r><m:t>{t}</m:t></m:r>"


#: Each mark's start and end, docx4j's ``MARKS`` first, then the other three custom XML ranges: the 19 names.
MARKS = [
    ("bookmark", '<w:bookmarkStart w:id="1" w:name="eq"/>', '<w:bookmarkEnd w:id="1"/>'),
    ("moveFromRange", f'<w:moveFromRangeStart w:id="2"{D} w:name="move1"/>', '<w:moveFromRangeEnd w:id="2"/>'),
    ("moveToRange", f'<w:moveToRangeStart w:id="3"{D} w:name="move1"/>', '<w:moveToRangeEnd w:id="3"/>'),
    ("commentRange", '<w:commentRangeStart w:id="4"/>', '<w:commentRangeEnd w:id="4"/>'),
    ("perm", '<w:permStart w:id="5" w:edGrp="everyone"/>', '<w:permEnd w:id="5"/>'),
    ("proofErr", '<w:proofErr w:type="spellStart"/>', '<w:proofErr w:type="spellEnd"/>'),
    ("customXmlInsRange", f'<w:customXmlInsRangeStart w:id="6"{D}/>', '<w:customXmlInsRangeEnd w:id="6"/>'),
    ("customXmlDelRange", f'<w:customXmlDelRangeStart w:id="7"{D}/>', '<w:customXmlDelRangeEnd w:id="7"/>'),
    (
        "customXmlMoveFromRange",
        f'<w:customXmlMoveFromRangeStart w:id="8"{D}/>',
        '<w:customXmlMoveFromRangeEnd w:id="8"/>',
    ),
    ("customXmlMoveToRange", f'<w:customXmlMoveToRangeStart w:id="9"{D}/>', '<w:customXmlMoveToRangeEnd w:id="9"/>'),
]

#: Each mark element alone, by its local name.
ELEMENTS = {}
for _name, _start, _end in MARKS:
    for _xml in (_start, _end):
        ELEMENTS.setdefault(_xml[3 : _xml.index(" ")], _xml)

#: The run-level revisions around math, which hold content.
WRAPPERS = ("ins", "del", "moveFrom", "moveTo")


def equation(omml: str):
    """The ``m:oMath`` holding this OMML, parsed as a paragraph's."""
    p = wml(f"<w:p {NS}><m:oMath>{omml}</m:oMath></w:p>")
    return next(item for item in p.content if rtrees.is_math(item))


def latex(omml: str, keep=None) -> str:
    return OmmlToLatex(keep).convert(equation(omml))


def views(omml: str, para: bool = False) -> dict[str, str]:
    """The text model's text of a document whose one paragraph is this equation, in each view."""
    math = f"<m:oMathPara><m:oMath>{omml}</m:oMath></m:oMathPara>" if para else f"<m:oMath>{omml}</m:oMath>"
    pkg = MiniDocx.body(f"<w:p>{math}</w:p>").load()
    return {view: plain_text(extract(pkg, view=view)) for view in VIEWS}


def marked(start: str, end: str) -> str:
    """docx4j's ``MathMarkersTest.equation``: the marks around ``p``, and around the fraction's numerator."""
    return (
        r("x=") + start + r("p") + end + r("+")
        + "<m:f><m:num>" + start + r("q") + end + "</m:num><m:den>" + r("2") + "</m:den></m:f>"
    )  # fmt: skip


# ---------------------------------------------------------------------------
# the rule, from the generated model
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("holder", ["CTOMath", "CTOMathArg"])
def test_the_marks_are_the_run_level_elements_less_the_revisions(holder):
    """Every element an equation or an argument holds, by name: the 19 marks are marks, nothing else is."""
    from docx4j_py import math, placement

    by_name = placement.entry(getattr(math, holder), "content").by_name
    assert len(by_name) == 45
    marks, others = set(), set()
    for qname, classes in by_name.items():
        assert len(classes) == 1, qname
        (cls,) = classes
        (marks if _is_mark(cls()) else others).add(qname)
    assert marks == {f"{{{W}}}{name}" for name in ELEMENTS}
    assert len(marks) == 19
    # in the w: namespace, only the revisions are not marks
    assert {q for q in others if q.startswith(f"{{{W}}}")} == {f"{{{W}}}{name}" for name in WRAPPERS}


def test_a_revision_inside_a_run_is_not_a_mark():
    """A ``w:ins`` or ``w:del`` in an ``m:r`` is ``CT_Markup`` too and holds content; the schema keeps it in the run."""
    from docx4j_py import wml as w

    assert not _is_mark(w.CTMathRunTrackChange())
    for name in ("RunIns", "RunDel", "RunTrackChange", "MoveFrom1", "MoveTo1"):
        assert not _is_mark(getattr(w, name)())


# ---------------------------------------------------------------------------
# docx4j's MathMarkersTest
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(("name", "start", "end"), MARKS, ids=[m[0] for m in MARKS])
def test_latex_skips_them(name, start, end):
    """docx4j's ``latexSkipsThem``, with ``mathMLSkipsThem``'s check that the marks are in the model."""
    o_math = equation(marked(start, end))
    assert len([u for u in o_math.content if not isinstance(u, str)]) == 6, "the marks are in the model"
    assert OmmlToLatex().convert(o_math) == "x=p+\\frac{q}{2}"


@pytest.mark.parametrize(("name", "start", "end"), MARKS, ids=[m[0] for m in MARKS])
def test_the_text_model_skips_them_in_each_view(name, start, end):
    """``mathMLSkipsThem``'s three views, over the text model's LaTeX: it was ``$x=p+q2$``, the runs' text."""
    assert views(marked(start, end)) == dict.fromkeys(VIEWS, "$x=p+\\frac{q}{2}$\n")


def test_a_move_with_its_range_marks():
    """docx4j's ``aMoveWithItsRangeMarks``: Word writes a move inside an equation with its range marks.

    docx4j reads its MathML, ``x=`` accepted and ``x=p+q`` original; here the text model's LaTeX, the same. The
    marks are passed, and the ``w:moveFrom`` itself is still refused (docx4j's at ``5f1bf4945`` too): so the accepted
    view, where the plan drops the move's source, converts, and the original view, which keeps it, is the runs'
    text. A fraction after the move shows which.
    """
    move = (
        r("x=") + f'<w:moveFromRangeStart w:id="7"{D} w:name="move2"/><w:moveFrom w:id="8"{D}>' + r("p+q")
        + '</w:moveFrom><w:moveFromRangeEnd w:id="7"/>'
    )  # fmt: skip
    assert views(move) == {"accepted": "$x=$\n", "original": "$x=p+q$\n", "markup": "$x=p+q$\n"}
    with pytest.raises(OmmlMathError, match="unsupported OMML element MoveFrom1"):
        latex(move)
    from docx4j_py import wml as w

    assert latex(move, lambda u: not isinstance(u, w.RunTrackChange)) == "x="

    frac = "<m:f><m:num>" + r("a") + "</m:num><m:den>" + r("2") + "</m:den></m:f>"
    assert views(move + r("+") + frac) == {
        "accepted": "$x=+\\frac{a}{2}$\n",
        "original": "$x=p+q+a2$\n",
        "markup": "$x=p+q+a2$\n",
    }


# ---------------------------------------------------------------------------
# each mark alone
# ---------------------------------------------------------------------------

#: The control, ``x=p+\frac{q}{2}``, and where a mark goes in it.
AT = {
    "top": lambda mark: r("x=") + mark + r("p") + r("+") + "<m:f><m:num>" + r("q") + "</m:num><m:den>" + r("2")
    + "</m:den></m:f>",
    "argument": lambda mark: r("x=") + r("p") + r("+") + "<m:f><m:num>" + mark + r("q") + "</m:num><m:den>" + r("2")
    + "</m:den></m:f>",
}  # fmt: skip


@pytest.mark.parametrize("where", list(AT))
@pytest.mark.parametrize("name", list(ELEMENTS))
def test_each_mark_alone(name, where):
    omml = AT[where](ELEMENTS[name])
    control = AT[where]("")
    assert latex(control) == "x=p+\\frac{q}{2}"
    assert latex(omml) == latex(control)
    assert views(omml) == dict.fromkeys(VIEWS, f"${latex(control)}$\n")


def test_a_mark_in_display_math():
    assert views(r("x=") + ELEMENTS["bookmarkStart"] + r("p"), para=True) == dict.fromkeys(VIEWS, "$$x=p$$\n")


def test_a_mark_in_a_script_base_braces_it():
    """docx4j's ``base`` counts the mark among the argument's elements: ``{y}^{2}``, the same math as ``y^{2}``."""
    assert latex(f"<m:sSup><m:e>{r('y')}</m:e><m:sup>{r('2')}</m:sup></m:sSup>") == "y^{2}"
    base = f"<m:sSup><m:e>{ELEMENTS['proofErr']}{r('y')}</m:e><m:sup>{r('2')}</m:sup></m:sSup>"
    assert latex(base) == "{y}^{2}"


# ---------------------------------------------------------------------------
# the revisions still fall back
# ---------------------------------------------------------------------------

FRAC = "<m:f><m:num>" + r("a") + "</m:num><m:den>" + r("2") + "</m:den></m:f>"
CLASS = {"ins": "RunIns", "del": "RunDel", "moveFrom": "MoveFrom1", "moveTo": "MoveTo1"}


@pytest.mark.parametrize("wrapper", WRAPPERS)
def test_a_revision_wrapper_is_still_refused(wrapper):
    """A ``w:ins``, ``w:del``, ``w:moveFrom`` or ``w:moveTo`` around math, at the top level or in an argument."""
    top = r("x=") + f'<w:{wrapper} w:id="9"{D}>' + r("p+q") + f"</w:{wrapper}>" + r("+") + FRAC
    argument = (
        r("x=") + "<m:f><m:num>" + f'<w:{wrapper} w:id="9"{D}>' + r("p") + f"</w:{wrapper}>"
        + "</m:num><m:den>" + r("2") + "</m:den></m:f>"
    )  # fmt: skip
    for omml in (top, argument):
        for keep in (None, lambda u: True):
            with pytest.raises(OmmlMathError, match=f"unsupported OMML element {CLASS[wrapper]}$"):
                latex(omml, keep)


@pytest.mark.parametrize("wrapper", WRAPPERS)
def test_a_revision_wrapper_falls_back_in_the_view_that_keeps_it(wrapper):
    """The view that drops the wrapper converts; the one that keeps it, and markup, write the runs' text."""
    omml = r("x=") + f'<w:{wrapper} w:id="9"{D}>' + r("p+q") + f"</w:{wrapper}>" + r("+") + FRAC
    converted, fallen_back = "$x=+\\frac{a}{2}$\n", "$x=p+q+a2$\n"
    inserted = wrapper in ("ins", "moveTo")
    assert views(omml) == {
        "accepted": fallen_back if inserted else converted,
        "original": converted if inserted else fallen_back,
        "markup": fallen_back,
    }
