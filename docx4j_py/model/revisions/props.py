"""Recorded properties back into live ones. docx4j ``Props``.

CR-043 section 3.4: the records are not the live types. A ``w:rPrChange/w:rPr``
is ``CtRprChangeRPr`` (every ``EG_RPrBase`` member a list), a mark's is
``CTParaRPrOriginal``, a ``w:pPrChange/w:pPr`` is ``PPrBase``. docx4j goes
through their XML; here the generated classes share their field names, so a
record is copied member by member into the live class
(:func:`~docx4j_py.wml.rpr_from_elements` for run properties, as Phase F did).
The table, row, cell and section records go through their XML, as docx4j's do
(:func:`convert`), since a ``w:sectPrChange/w:sectPr`` is a ``SectPrBase`` whose
members are classes of their own; and two properties compare through their
canonical XML (:func:`canonical`, docx4j ``Props.canonical``), which is how a
record that changes nothing is told apart (CR-043 phase 2, U20).

Check 25's list rules are here (:func:`restore_p_pr`): a restored ``w:ind``
equal to the list level's own is dropped, and a ``w:numPr`` naming a list with
no ``w:ilvl`` is given ``w:ilvl`` 0.
"""

from __future__ import annotations

import dataclasses
from typing import Any

from docx4j_py.model.revisions import trees

__all__ = [
    "canonical",
    "convert",
    "element_of",
    "inner",
    "prune_paragraph",
    "prune_run",
    "r_pr_of",
    "restore_mark_properties",
    "restore_p_pr",
    "restore_r_pr",
]


# ---------------------------------------------------------------------------
# properties through their XML
# ---------------------------------------------------------------------------


def element_of(value: Any, local: str) -> Any:
    """A properties object as an lxml element named ``w:<local>``; None for none."""
    if value is None:
        return None
    from lxml import etree

    from docx4j_py.fragments import to_xml

    return etree.fromstring(to_xml(value, name=f"{{{trees.W_NS}}}{local}").encode("utf-8"))


def inner(element: Any, skip: frozenset[str] | None, out: list[str]) -> None:
    """An element's attributes and children, canonical (docx4j ``Props.inner``).

    Attributes sorted, namespace declarations and rsids left out, blank text
    ignored; `skip` names children of `element` itself that are left out.
    """
    attributes: dict[str, str] = {}
    for key, value in element.attrib.items():
        uri, _, local = key[1:].partition("}") if key.startswith("{") else ("", "", key)
        if local.startswith("rsid"):
            continue
        attributes["{" + (uri or "null") + "}" + local] = value
    for key in sorted(attributes):
        out.append(f' {key}="{attributes[key]}"')
    if element.text and element.text.strip():
        out.append(element.text)
    for child in element:
        if not isinstance(child.tag, str):
            continue
        uri, _, local = child.tag[1:].partition("}")
        if skip is not None and local in skip:
            continue
        out.append(f"<{{{uri}}}{local}")
        inner(child, None, out)
        out.append(">")
        if child.tail and child.tail.strip():
            out.append(child.tail)


def canonical(value: Any, local: str, skip: frozenset[str] | None = None) -> str:
    """`value`'s XML as ``w:<local>``, canonical; ``""`` for none or an element with nothing in it.

    docx4j ``Props.canonical``: two properties compare equal when these are.
    `skip` leaves out children by local name: the record itself, a row's or a
    cell's own revision markers.
    """
    element = element_of(value, local)
    if element is None:
        return ""
    out: list[str] = []
    inner(element, skip, out)
    return "".join(out)


def convert(recorded: Any, local: str, live: type) -> Any:
    """A recorded properties object (``CTTblPrBase``, ``SectPrBase``, ...) as the live class, through its XML.

    docx4j ``Props.convert``: the record is written as ``w:<local>`` and read
    back as `live`, its parent pointers linked. None for none. Anything the
    live class would not keep raises, so nothing recorded is lost on the way.
    """
    if recorded is None:
        return None
    from docx4j_py.child import link_parents
    from docx4j_py.fragments import to_xml
    from docx4j_py.runtime import context, parser

    xml = to_xml(recorded, name=f"{{{trees.W_NS}}}{local}")
    xml_parser = parser(lenient=True, skipped_report=True)
    restored = xml_parser.from_bytes(xml.encode("utf-8"), live)
    lost = list(getattr(xml_parser.skipped, "items", ()) or ())
    if lost:
        raise ValueError(f"the recorded {local} would lose {len(lost)} item(s) as {live.__name__}: {lost[:3]}")
    link_parents(restored, context=context())
    return restored


def r_pr_of(recorded: Any) -> Any:
    """A recorded ``w:rPr`` (``CtRprChangeRPr``) as a live ``w:rPr``; None when it records none."""
    if recorded is None:
        return None
    from docx4j_py.wml import RPr, rpr_from_elements

    live = rpr_from_elements(recorded, cls=RPr)
    return None if trees.is_empty(live) else live


def restore_r_pr(run: Any, record: Any) -> None:
    """A run's direct formatting replaced by what its ``w:rPrChange`` recorded, wholesale (checks 24, 28)."""
    run.r_pr = r_pr_of(getattr(record, "r_pr", None))


#: A paragraph mark's own revisions, which its ``w:rPrChange`` does not record.
_MARK_REVISIONS = ("ins", "del_value", "move_from", "move_to")


def restored_mark(current: Any, record: Any) -> Any:
    """What :func:`restore_mark_properties` puts in place of `current`, a mark's ``w:rPr``, which it leaves as it is.

    docx4j ``Props.restoredMark`` (``0a0b8e703``). The mark's own revisions are
    `current`'s own objects, their parent still `current`.
    """
    from docx4j_py.child import link_parents
    from docx4j_py.wml import ParaRPr, rpr_from_elements

    recorded = getattr(record, "r_pr", None)
    restored = ParaRPr() if recorded is None else rpr_from_elements(recorded, cls=ParaRPr)
    restored.r_pr_change = None
    link_parents(restored)
    for name in _MARK_REVISIONS:
        setattr(restored, name, getattr(current, name))
    return restored


def restore_mark_properties(p: Any, record: Any) -> None:
    """A mark's formatting put back as its ``w:rPrChange`` recorded it, its own revisions kept (check 27)."""
    p_pr = p.p_pr
    if p_pr is None or p_pr.r_pr is None:
        return
    restored = restored_mark(p_pr.r_pr, record)
    for name in _MARK_REVISIONS:
        revision = getattr(restored, name)
        if revision is not None:
            revision.parent = restored
    p_pr.r_pr = restored
    restored.parent = p_pr
    prune_paragraph(p)


def restored_p_pr(current: Any, recorded: Any, package: Any) -> Any:
    """What :func:`restore_p_pr` puts in place of `current`, a ``w:pPr``, which it leaves as it is.

    docx4j ``Props.restoredPPr`` (``0a0b8e703``). The mark's run properties and
    the section are `current`'s own objects (the record is a ``CT_PPrBase``,
    which has neither), their parent still `current`; check 25's two list rules
    are applied.
    """
    from docx4j_py.child import deep_copy, link_parents
    from docx4j_py.wml import el

    fresh = el.pPr()
    if recorded is not None:
        for field in dataclasses.fields(recorded):
            value = getattr(recorded, field.name, None)
            if value is None or (isinstance(value, list) and not value):
                continue
            setattr(fresh, field.name, deep_copy(value))
    fresh.p_pr_change = None
    link_parents(fresh)
    _drop_level_indent(fresh, package)
    _write_recorded_level(fresh)
    fresh.r_pr = current.r_pr
    fresh.sect_pr = current.sect_pr
    return fresh


def restore_p_pr(p: Any, recorded: Any, package: Any) -> None:
    """A paragraph's properties replaced by what its ``w:pPrChange`` recorded (:func:`restored_p_pr`), the husk pruned."""
    current = p.p_pr
    if current is None:
        return
    fresh = restored_p_pr(current, recorded, package)
    for kept in (fresh.r_pr, fresh.sect_pr):
        if kept is not None:
            kept.parent = fresh
    p.p_pr = fresh
    fresh.parent = p
    prune_paragraph(p)


# ---------------------------------------------------------------------------
# what a view reads (CR-052 Phase A, WD REQ-408)
# ---------------------------------------------------------------------------


def rejected_r_pr(r_pr: Any) -> Any:
    """A run's ``w:rPr`` as Reject All leaves it: what its ``w:rPrChange`` recorded, None where it had none.

    `r_pr` itself where nothing is recorded; the document is never touched.
    """
    record = getattr(r_pr, "r_pr_change", None) if r_pr is not None else None
    return r_pr if record is None else r_pr_of(getattr(record, "r_pr", None))


def rejected_p_pr(p_pr: Any, package: Any) -> Any:
    """A paragraph's ``w:pPr`` as Reject All leaves it: what its ``w:pPrChange`` and its mark's ``w:rPrChange`` recorded.

    `p_pr` itself where neither recorded anything, else a new object, made as
    the resolver makes it; the document is never touched, its parent pointers
    included.
    """
    if p_pr is None:
        return None
    change = p_pr.p_pr_change
    mark_change = getattr(p_pr.r_pr, "r_pr_change", None) if p_pr.r_pr is not None else None
    if change is None and mark_change is None:
        return p_pr
    if change is not None:
        out = restored_p_pr(p_pr, change.p_pr, package)
    else:
        from docx4j_py.child import deep_copy

        out = deep_copy(p_pr)
        out.sect_pr = p_pr.sect_pr
    if mark_change is not None:
        out.r_pr = restored_mark(p_pr.r_pr, mark_change)
    return out


def prune_paragraph(p: Any) -> None:
    """Drops ``w:pPr/w:rPr`` and ``w:pPr`` once nothing is left in them, so that resolving leaves no husk."""
    p_pr = p.p_pr
    if p_pr is None:
        return
    if p_pr.r_pr is not None and trees.is_empty(p_pr.r_pr):
        p_pr.r_pr = None
    if trees.is_empty(p_pr):
        p.p_pr = None


def prune_run(run: Any) -> None:
    """Drops a run's ``w:rPr`` once nothing is left in it."""
    if run.r_pr is not None and trees.is_empty(run.r_pr):
        run.r_pr = None


# ---------------------------------------------------------------------------
# check 25's list rules
# ---------------------------------------------------------------------------


def _drop_level_indent(p_pr: Any, package: Any) -> None:
    """A restored ``w:ind`` whose every attribute is the list level's is dropped.

    Word records a list paragraph's indent in ``w:pPrChange`` even where the
    list level gives it, and on reject writes no indent back (check 18 section
    9, check 25).
    """
    if p_pr.num_pr is None or p_pr.ind is None:
        return
    main = getattr(package, "main_document_part", None) if package is not None else None
    numbering = getattr(main, "numbering_definitions_part", None) if main is not None else None
    if numbering is None:
        return
    try:
        emulator = numbering.get_emulator()
        level = emulator.get_ind(p_pr.num_pr) if emulator is not None else None
    except Exception:  # noqa: BLE001 - a numbering part we cannot read decides nothing
        return
    if level is None or not _indent_within(p_pr.ind, level):
        return
    p_pr.ind = None


def _indent_within(ind: Any, level: Any) -> bool:
    """True when every attribute `ind` sets, `level` sets to the same value."""
    found = False
    for field in dataclasses.fields(ind):
        mine = getattr(ind, field.name, None)
        if mine is None:
            continue
        found = True
        theirs = getattr(level, field.name, None)
        if theirs is None or str(mine) != str(theirs):
            return False
    return found


def _write_recorded_level(p_pr: Any) -> None:
    """A restored ``w:numPr`` that names a list but no level is at level 0, and Word writes the 0.

    Check 25's ``25e``, check 18 section 9.
    """
    num_pr = p_pr.num_pr
    if num_pr is None or num_pr.num_id is None or num_pr.ilvl is not None:
        return
    value = getattr(num_pr.num_id, "val", None)
    if value is None or str(value) == "0":
        return
    from docx4j_py.wml import el

    ilvl = el.ilvl(val=0)
    num_pr.ilvl = ilvl
    ilvl.parent = num_pr
