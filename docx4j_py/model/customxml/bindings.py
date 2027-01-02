"""``apply_bindings()`` and ``update_from_content_controls()``: the data, both ways.

CR-003 sections 3.7 and 4. docx4j's ``BindingHandler.applyBindings`` --- what
Word does when it opens a document whose controls are bound --- and its reverse,
``UpdateXmlFromDocumentSurface``, with the shapes docx4j uses and the four
departures CR-003 section 4 makes rules:

* **containers are never bound**, in either direction: a repeating section, a
  repeating-section item, a group, a building-block gallery, anything holding a
  nested control, and a block control holding a table. docx4j would collapse a
  ``w15:repeatingSection`` to one run;
* **pictures and explicitly rich-text controls are counted as skipped**, not
  failed: replacing an ``a:blip`` from base64 and unpacking a flat OPC package
  are separate work; but a block control bound by ``w:dataBinding`` is plain
  text to Word, ``w:richText`` or not, and is bound as text (CR-014 Q9);
* a **date** is formatted as Word formats it (CR-014 phase 1b, docx4j CR-058 phase
  1): ``w:dateFormat`` is a DATE field's picture language, in the names of
  ``w:lid``, else the document's default language, else English, and ``w:fullDate``
  is set; a stored value that is not a date is shown as stored. The time is the
  stored value's nominal time unless the package opts into Word's conversion
  (``pkg.bound_dates_converted_as_word``); a **checkbox** gets ``w14:checked`` *and* the glyph run
  from ``w14:checkedState`` / ``uncheckedState``, ticked for exactly ``true`` or ``1`` as Word has it
  (:func:`~docx4j_py.model.customxml.kinds.checked_by`); a **list** shows the
  ``w:displayText`` whose ``w:value`` matches. The reverse writes ``true`` /
  ``false``, the entry's ``w:value`` and the stored ``w:fullDate``, where docx4j
  writes the rendered glyph and skips dates altogether;
* the value goes into the control's **first paragraph** for a block or cell
  control, and ``w:placeholder`` is kept; that paragraph is all it then holds,
  whatever its kind (CR-014 section 3.4; a cell's, CR-049; a list's, a date's, a
  check box's and a ``w15:dataBinding``'s, its section 15);
* a bound control **round more than one value's place** --- a table row, several
  cells, a table with a paragraph beside it, a cell that holds a table, other
  content controls (:mod:`~docx4j_py.model.customxml.places`) --- is left alone
  both ways, with a reason and a warning, and the controls inside it are bound:
  Word repairs a file holding one, whatever is written into it, and its repair
  deletes the rest (CR-049 Q2 and sections 13 and 15).
  ``LoadOptions(repair="word")`` follows that repair, and ``"all"`` drops the
  binding (:mod:`~docx4j_py.model.customxml.repairs`), at the load and again
  here;
* a control whose node holds **a whole document**, Word's own rich-text binding,
  is left alone both ways;
* a control whose **XPath can't be evaluated** is skipped with the reason, and
  the rest is bound; so is OpenDoPE's ``od:RptPosCon``, whose binding is a
  condition on a repeated item's position and not a value.

**A store item ID that names no part** is resolved as Word repairs it (CR-014
phase 1c, :mod:`~docx4j_py.model.customxml.store_items`): both passes read the part
the XPath fits, and :func:`apply_bindings` writes that part's ID into the
``w:dataBinding`` and says so in the entry. Where no part fits the control is left,
its surface and its ID as they are.

Everything else is docx4j's: the value is trimmed, the run properties come from
``w:sdtPr/w:rPr``, an empty value becomes the placeholder run and
``w:showingPlcHdr``, ``xml:space="preserve"`` is written only for a leading or
trailing space, and a multiline ``w:text`` control turns newlines into ``w:br``.

**But an empty value in a control of a kind Word gives a default entry (the
text kinds, a date picker, the lists), or in any control naming an entry the
glossary holds, shows its placeholder in Word's form** (CR-019 section 4.8,
Q3; core-ts ``aefc41f`` and ``b12e0c5``):
:meth:`~docx4j_py.model.content.ContentControl.show_placeholder`, the entry
``w:placeholder`` names, else the kind's default entry, written into the
glossary on save. docx4j's binder writes the entries as it binds (its CR-063);
a control of a kind with no default naming no entry keeps docx4j's run,
:data:`PLACEHOLDER_TEXT`, Word 365's words since docx4j's CR-063 D5.
"""

from __future__ import annotations

import datetime
import json
import logging
import re
from collections.abc import Callable, Iterator
from dataclasses import dataclass, replace
from functools import cache, partial
from typing import TYPE_CHECKING, Any

from docx4j_py.child import ChildList
from docx4j_py.model.content.controls import (
    cells_of_control,
    is_bound_cell_control,
    is_bound_to_one_cell,
    node_holds_flat_opc,
    other_blocks_of,
)
from docx4j_py.model.content.errors import BindingError
from docx4j_py.model.customxml.kinds import _value_of, checked_by, format_date
from docx4j_py.model.customxml.places import (
    CELLS,
    CONTROLS,
    NESTED_TABLE,
    ROW,
    TABLE,
    is_document_link,
    shape_of,
    value_link,
)
from docx4j_py.model.customxml.store_items import resolved_store_item_id
from docx4j_py.model.dates import bound_date_zone, wall_clock
from docx4j_py.model.fields.formatting import FieldValueError, uses_date_names
from docx4j_py.model.fields.word_dates import word_date_names
from docx4j_py.model.java_text import UnsupportedFormat
from docx4j_py.model.text.bound_values import holds_rich_content
from docx4j_py.wml import R, el, t
from docx4j_py.wml.sdt import W_NS, is_position_condition, sdt_kind_of, sdt_property

if TYPE_CHECKING:  # pragma: no cover
    from docx4j_py.model.content.controls import ContentControl

__all__ = [
    "CONTAINER_KINDS",
    "DEFAULT_DATE_LANGUAGE",
    "MAX_VALUE_CHARS",
    "PLACEHOLDER_STYLE",
    "PLACEHOLDER_TEXT",
    "BindingEntry",
    "BindingNote",
    "BindingResult",
    "apply_bindings",
    "bound_bodies",
    "bound_value_of",
    "controls_of",
    "date_text",
    "document_language",
    "every_control_of",
    "list_text",
    "runs_for_value",
    "update_from_content_controls",
    "write_control_to_node",
]

#: docx4j's placeholder: the style and the words it writes for an empty value, kept for a control of a kind Word gives
#: no default entry, naming none (CR-019 section 4.8; core-ts b12e0c5); any other shows its kind's default entry. The
#: words are Word 365's since docx4j's CR-063 D5 (core-ts section 63.22), where they were Word 2010's "Click here to
#: enter text.".
PLACEHOLDER_STYLE = "PlaceholderText"
PLACEHOLDER_TEXT = "Click or tap here to enter text."

#: The kinds that hold other controls rather than a value of their own.
CONTAINER_KINDS: frozenset[str] = frozenset(
    {"RepeatingSection", "RepeatingSectionItem", "Group", "BuildingBlockGallery"}
)

#: The codes of a bound control left alone, both ways, since Word repairs a file holding it (CR-049 Q2 and section 15):
#: round a table row; several cells, or a table and a paragraph; a cell that holds a table; and other content controls.
BOUND_ROW = "bound_row"
BOUND_CELLS = "bound_cells"
BOUND_NESTED_TABLE = "bound_nested_table"
BOUND_CONTROLS = "bound_controls"
_LEFT_ALONE = frozenset({BOUND_ROW, BOUND_CELLS, BOUND_NESTED_TABLE, BOUND_CONTROLS})
#: The code of a binding ``LoadOptions(repair="all")`` dropped as the data was being bound.
BINDING_DROPPED = "binding_dropped"
#: The code of OpenDoPE's ``od:RptPosCon``, which is no value's place: it is what its author meant, and no warning.
POSITION_CONDITION = "position_condition"
#: The note of a bound table cut to one cell where a cell or a block that went held text; ``binding.cells_removed`` where none did.
CELL_TEXT_REMOVED = "binding.cell_text_removed"

logger = logging.getLogger(__name__)

#: A stored ``xs:dateTime`` or ``xs:date``, Java's ``ISO_DATE_TIME`` and ``ISO_DATE`` (docx4j ``parseStoredDate``): the
#: date, a time, and a ``Z`` or an offset.
_DATE = re.compile(r"(\d{4}-\d{2}-\d{2})(?:T(\d{2}:\d{2}(?::\d{2}(?:\.\d{1,9})?)?))?(Z|[+-]\d{2}:\d{2}(?::\d{2})?)?", re.IGNORECASE)

#: The language a bound date is written in where neither ``w:lid`` nor the document names one: docx4j's is the JVM's
#: (CR-058 D2 revised), which a Python process has no counterpart of (CR-014 section 12).
DEFAULT_DATE_LANGUAGE = "en-US"

#: How much of a value a :class:`BindingEntry` reports. A picture binding's node
#: holds the whole image as base64 --- 9 KB in ``samples/invoice2013.docx`` ---
#: and a result is a tool result, so a longer value is cut and marked with an
#: ellipsis, as ``describe()`` cuts its own (CR-003 section 17).
MAX_VALUE_CHARS = 200


# ---------------------------------------------------------------------------
# what a run reports
# ---------------------------------------------------------------------------


@dataclass(frozen=True, slots=True)
class BindingNote:
    """Something a binding that was applied did beyond its value: the entry saying so (CR-014 sections 3.4, Q10 and Q11)."""

    #: A stable code: ``"binding.blocks_removed"``, ``"binding.store_item_repaired"``, ….
    code: str
    #: What happened, in a sentence.
    message: str

    def to_dict(self) -> dict[str, str]:
        """The JSON-ready view."""
        return {"code": self.code, "message": self.message}


@dataclass(frozen=True, slots=True)
class BindingEntry:
    """One binding, and what became of it. CR-003 section 3.1's frozen result."""

    #: The bound XPath.
    xpath: str
    #: The ``w:storeItemID`` of the part it names.
    store_item_id: str
    #: The Office JS ``Word.ContentControlType``.
    kind: str
    #: ``w:tag``, the machine-readable name.
    tag: str
    #: ``w:alias``, which Word's dialog calls the title.
    title: str
    #: The control's ordinal address; None in a text box or a branch the content API doesn't list, a note saying which.
    address: str | None
    #: The value written, or read, or ``""``.
    value: str = ""
    #: Why it was skipped; ``""`` for one that was applied.
    reason: str = ""
    #: A stable code for the reason: ``"container"``, ``"picture"``, ….
    code: str = ""
    #: What the write did beyond the value; empty for nearly every binding.
    notes: tuple[BindingNote, ...] = ()

    def to_dict(self) -> dict[str, Any]:
        """The JSON-ready view."""
        out: dict[str, Any] = {
            "xpath": self.xpath,
            "store_item_id": self.store_item_id,
            "kind": self.kind,
            "tag": self.tag,
            "title": self.title,
            "address": self.address,
            "value": self.value,
        }
        if self.reason:
            out["reason"] = self.reason
            out["code"] = self.code
        if self.notes:
            out["notes"] = [note.to_dict() for note in self.notes]
        return out


@dataclass(frozen=True, slots=True)
class BindingResult:
    """What one pass over the bindings did. CR-003 section 3.1."""

    #: ``"apply_bindings"`` or ``"update_from_content_controls"``.
    operation: str
    #: The bindings that were written.
    applied: tuple[BindingEntry, ...] = ()
    #: The bindings that were not, each with its reason.
    skipped: tuple[BindingEntry, ...] = ()

    @property
    def bound(self) -> int:
        """How many controls carried a binding at all."""
        return len(self.applied) + len(self.skipped)

    @property
    def updated(self) -> int:
        """How many were written."""
        return len(self.applied)

    def to_dict(self) -> dict[str, Any]:
        """The JSON-ready view: what a tool result returns."""
        return {
            "operation": self.operation,
            "bound": self.bound,
            "updated": self.updated,
            "applied": [entry.to_dict() for entry in self.applied],
            "skipped": [entry.to_dict() for entry in self.skipped],
        }

    def to_json(self, **options: Any) -> str:
        """:meth:`to_dict` as JSON."""
        return json.dumps(self.to_dict(), **options)

    def __repr__(self) -> str:
        """``<BindingResult apply_bindings 17 of 20>``."""
        return f"<BindingResult {self.operation} {self.updated} of {self.bound}>"


# ---------------------------------------------------------------------------
# finding the controls
# ---------------------------------------------------------------------------


def story_parts_of(package: Any) -> list[Any]:
    """The parts binding looks in: the main document part, the headers, the footers.

    docx4j's ``BindingHandler.applyBindings`` walks exactly these three.
    """
    parts: list[Any] = []
    main = getattr(package, "main_document_part", None)
    if main is not None:
        parts.append(main)
    for name in ("header_parts", "footer_parts"):
        getter = getattr(package, name, None)
        if getter is not None:
            parts.extend(getter())
    return parts


def bound_bodies(package: Any, parts: list[Any] | None = None) -> list[Any]:
    """The bodies of :func:`story_parts_of`, or of these parts of them."""
    from docx4j_py.model.content.body import body_of
    from docx4j_py.model.content.errors import ContentError

    out: list[Any] = []
    for part in story_parts_of(package) if parts is None else parts:
        # ``body_of(part)`` and not ``part.body``: a trial's ``TrialPart`` has
        # no ``body`` of its own and would hand the attribute to the **real**
        # part, so a dry run's ``apply_bindings`` would edit the real document
        # (CR-003 section 17).
        try:
            out.append(body_of(part))
        except ContentError:  # pragma: no cover - a part with no block content
            continue
    return out


def controls_of(package: Any) -> list[ContentControl]:
    """Every content control in the bound bodies, in document order."""
    out: list[ContentControl] = []
    for body in bound_bodies(package):
        out.extend(body.content_controls)
    return out


def every_control_of(package: Any, bodies: list[Any] | None = None) -> list[tuple[ContentControl, BindingNote | None]]:
    """Every content control in the bound bodies, or in these of them, wherever it stands, in document order. Extension.

    CR-049 section 4.1, docx4j's ``BindingTraverser`` with ``McMode.ALL``: at
    every level, in each branch of a kept ``mc:AlternateContent``, and in every
    text box, DrawingML or VML. :func:`controls_of` is the content API's
    listing, which reads the branch Word reads and enters no text box; a
    control outside it has no address, and comes with the note saying where it
    is. Each view may be written, in a branch too
    (:class:`~docx4j_py.model.content.body.EveryBranchBody`).
    """
    from docx4j_py.model.content.body import EveryBranchBody
    from docx4j_py.model.content.controls import ContentControl, control_view_of
    from docx4j_py.traversal import walk
    from docx4j_py.wml import CTSdtCell, CTSdtRow, SdtBlock, SdtRun

    out: list[tuple[ContentControl, BindingNote | None]] = []
    for body in bound_bodies(package) if bodies is None else bodies:
        listed = {id(control.element) for control in body.content_controls}
        found: list[Any] = []

        def visit(node: Any, _parent: Any, _name: str | None, found: list[Any] = found) -> None:
            if isinstance(node, (SdtBlock, SdtRun, CTSdtRow, CTSdtCell)):
                found.append(node)

        walk(body.container, visit, mce="all")
        every = EveryBranchBody(body.part, body.container, body.prefix, body.package)
        for element in found:
            control = control_view_of(element, every) or ContentControl(element, [element], every)
            out.append((control, None if id(element) in listed else _place_of(element)))
    return out


def _place_of(element: Any) -> BindingNote:
    """Where a control the content API gives no address stands (CR-049 section 4.1)."""
    from docx4j_py.child import mce_branch
    from docx4j_py.mce import (
        AlternateContent,
        AlternateContentChoice,
        AlternateContentFallback,
    )
    from docx4j_py.wml import TxbxContent

    in_box = in_branch = False
    for node in _ancestors(element):
        if isinstance(node, (AlternateContentChoice, AlternateContentFallback)):
            in_branch = True
            kept = getattr(node, "parent", None)
            if isinstance(kept, AlternateContent) and mce_branch(kept) is not node:
                return BindingNote("binding.other_branch", "the control is in a branch of an mc:AlternateContent that Word doesn't read")
        elif isinstance(node, TxbxContent):
            in_box = True
    if in_box or not in_branch:
        return BindingNote("binding.in_text_box", "the control is in a text box")
    return BindingNote("binding.in_branch", "the control is in the branch Word reads of an mc:AlternateContent among a paragraph's runs")


def _ancestors(element: Any) -> Iterator[Any]:
    """An element's parents, nearest first."""
    node = getattr(element, "parent", None)
    while node is not None:
        yield node
        node = getattr(node, "parent", None)


def _top_of(element: Any) -> Any:
    """The last of an element's parents, itself where it has none: another one once something above it was removed."""
    top = element
    for top in _ancestors(element):  # the last is what is wanted
        pass
    return top


def is_container(control: ContentControl) -> bool:
    """Whether a control holds other controls rather than a value (CR-003 section 4).

    Reads the element and not :attr:`ContentControl.type`, whose reading of a
    bound block control asks this (CR-014 section 3.5a).
    """
    if sdt_kind_of(control.sdt_pr) in CONTAINER_KINDS:
        return True
    if control.content_controls:
        return True
    return bool(control.form == "block" and control.tables) and not is_bound_to_one_cell(control)


# ---------------------------------------------------------------------------
# the runs a value becomes (docx4j ValueInserterPlainTextImpl)
# ---------------------------------------------------------------------------


def runs_for_value(value: str, run_properties: Any, multiline: bool) -> list[Any]:
    """The runs docx4j writes for a bound value.

    An empty value is the placeholder run; a multiline one becomes a run per
    line with a ``w:br`` run between them; ``xml:space="preserve"`` is written
    only when a line starts or ends with a space.
    """
    from docx4j_py.child import deep_copy

    def properties() -> Any:
        return deep_copy(run_properties) if run_properties is not None else None

    if value == "":
        rpr = properties() or el.rPr()
        rpr.r_style = el.rStyle(val=PLACEHOLDER_STYLE)
        return [R(r_pr=rpr, content=ChildList([t(PLACEHOLDER_TEXT)]))]

    if multiline:
        lines = [line for line in re.split(r"[\n\r\f]+", value) if line != ""]
    else:
        lines = [re.sub(r"[\n\r\f]+", "", value)]

    runs: list[Any] = []
    for index, line in enumerate(lines):
        if index:
            runs.append(R(r_pr=properties(), content=ChildList([el.br()])))
        text = t(line)
        if line.startswith(" ") or line.endswith(" "):
            text.space = "preserve"
        runs.append(R(r_pr=properties(), content=ChildList([text])))
    return runs


# ---------------------------------------------------------------------------
# the data into the controls
# ---------------------------------------------------------------------------


def _entry(
    control: ContentControl,
    value: str = "",
    reason: str = "",
    code: str = "",
    notes: tuple[BindingNote, ...] = (),
    *,
    listed: bool = True,
) -> Any:
    mapping = control.xml_mapping
    if len(value) > MAX_VALUE_CHARS:
        value = value[:MAX_VALUE_CHARS] + "\u2026"
    return BindingEntry(
        xpath=mapping.xpath,
        store_item_id=mapping.store_item_id,
        kind=control.type,
        tag=control.tag,
        title=control.title,
        address=control.address if listed else None,
        value=value,
        reason=reason,
        code=code,
        notes=notes,
    )


def _skip_reason(control: ContentControl) -> tuple[str, str] | None:
    """Why this bound control is not written, or None."""
    if control.type == "Picture":
        return "a picture binding replaces the image, which this phase does not do", "picture"
    if sdt_kind_of(control.sdt_pr) in CONTAINER_KINDS:
        return "a container is never bound; its items are", "container"
    if holds_rich_content(getattr(sdt_property(control.sdt_pr, "tag", W_NS), "val", None)):
        return "its tag says its value is XHTML or a Word document, which this doesn't write", "rich_text"
    if is_document_link(control.sdt_pr) and node_holds_flat_opc(control):
        # its raw XML was written as the control's text until CR-049 section 15, and the text back over the document
        return "its node holds a whole document, which Word shows and this doesn't write", "rich_text"
    if value_link(control.sdt_pr) is not None:
        # Word repairs every one, whatever is written into it, and shows the value alone once it has: so it is left
        # alone, both ways, its text kept and never put in the data (CR-049 Q2, sections 13 and 15), and what is linked
        # inside it is bound; LoadOptions(repair="word") cuts it to one place as Word does
        left = _left_alone(control)
        if left is not None:
            return left
    if (
        sdt_property(control.sdt_pr, "richText", W_NS) is not None
        and control.type == "RichText"
        and not is_bound_cell_control(control)
    ):
        # a block or cell control bound by w:dataBinding is plain text to Word, w:richText or not, and is bound as text,
        # both ways (CR-014 Q9; core-ts's H4; CR-049 section 7.1): what stays is one at run level, or by w15:dataBinding
        return "an explicitly rich-text binding carries a package, not a value", "rich_text"
    if is_container(control):
        return "a container is never bound; its items are", "container"
    return None


def _left_alone(control: ContentControl) -> tuple[str, str] | None:
    """Why a control linked to one value is not filled, by what it is round (:func:`~.places.shape_of`); None where it is one place."""
    shape = shape_of(control.element, structure_counts=True)
    damaged = "Word finds a file with a bound control round"
    if shape == ROW:
        return f"{damaged} a table row damaged: bind a control in a cell instead", BOUND_ROW
    if shape in (CELLS, TABLE):
        if len(cells_of_control(control)) == 1:
            return f"{damaged} a table and a paragraph damaged: bind one in the cell instead", BOUND_CELLS
        return f"{damaged} several cells damaged: bind one in each cell instead", BOUND_CELLS
    if shape == NESTED_TABLE:
        return f"{damaged} a cell that holds a table damaged: bind one round a paragraph instead", BOUND_NESTED_TABLE
    if shape == CONTROLS:
        return f"{damaged} other content controls damaged: bind those, and not the one round them", BOUND_CONTROLS
    return None


def date_of(value: str, zone: datetime.tzinfo | None = None) -> datetime.datetime | None:
    """A bound value read as a date, naive, or None. docx4j ``parseStoredDate``.

    The stored value is an ``xs:dateTime`` or ``xs:date`` (``2012-08-19T00:00:00Z``,
    ``2012-08-19Z``, ``2012-08-19T10:00:00+10:00``, ``2012-08-19``): its nominal
    fields, any offset read past. With `zone`, Word's reading: a date and time
    carrying a ``Z`` or an offset is an instant, shown in `zone`, and the rest
    stay nominal (docx4j CR-058's ``bind-typed-twelve``: an offset honoured, no
    offset local; a date alone not shifted).
    """
    found = _DATE.fullmatch(value.strip())
    if found is None:
        return None
    day, time, offset = found.groups()
    try:
        nominal = datetime.datetime.fromisoformat(f"{day}T{time or '00:00'}")
        if zone is None or time is None or offset is None:
            return nominal
        instant = datetime.datetime.fromisoformat(f"{day}T{time}{'+00:00' if offset in 'Zz' else offset}")
    except ValueError:
        return None
    return wall_clock(instant, zone)


def iso_of(when: datetime.datetime) -> str:
    """Word's stored date form, ``2015-01-29T00:00:00``."""
    return when.replace(tzinfo=None, microsecond=0).isoformat()


def document_language(package: Any) -> str | None:
    """``w:docDefaults/w:rPrDefault/w:rPr/w:lang/@w:val``, or None. docx4j ``documentDefaultLanguage``.

    Read with lxml from the bytes the part would be saved as, so that binding a
    date leaves a styles part nobody read as it is, and None for one that will
    not read (CR-031), one with a document type declaration among them
    (``read_xml()``, CR-031 section 14).
    """
    part = getattr(package, "style_definitions_part", None) if package is not None else None
    if part is None:
        return None
    from lxml import etree

    try:
        root = etree.fromstring(part.read_xml(), etree.XMLParser(resolve_entities=False, huge_tree=True))
    except Exception:  # noqa: BLE001 - a styles part that will not read names no language
        return None
    lang = root.find(f"{{{W_NS}}}docDefaults/{{{W_NS}}}rPrDefault/{{{W_NS}}}rPr/{{{W_NS}}}lang")
    value = lang.get(f"{{{W_NS}}}val") if lang is not None else None
    return value.strip() or None if value else None


def date_text(
    date: Any,
    value: str,
    zone: datetime.tzinfo | None,
    language: Callable[[], str | None],
    notes: list[BindingNote] | None = None,
) -> str:
    """What a ``w:date`` control shows for a stored value, as Word shows it. Nothing is written.

    docx4j's ``BindingTraverserXSLT.dateText`` (CR-058 phase 1, ``d8d8bfb71``,
    its amendment, ``c3e9920e5``, and CR-072), which the text model reads a
    bound date by too (CR-014 phase 1d). A value that is no date is shown as
    stored (D3); so is a date under a picture this can't write, where docx4j's
    gives ``[missing!]``, with a note, and one under no picture. The language is
    ``w:lid``, else the document default's (`language`), else English (D2
    revised), in Word's own names for it (CR-053 section 3.8); one neither Word nor
    Windows has names for is shown in English, with a note, where the picture
    writes a name (Q10). A picture that writes nothing in the language, ``am/pm``
    alone in German, shows the value as stored, as Word does.

    Args:
        date: the ``w:date`` element.
        value: what the node holds.
        zone: :func:`~docx4j_py.model.dates.bound_date_zone`'s, or None.
        language: the document default's, asked for where it is needed.
        notes: the notes are added to this, where given.
    """
    parsed = date_of(value, zone)
    picture = str(_value_of(getattr(date, "date_format", None), "") or "")
    if parsed is None or not picture:
        return value
    lang = str(_value_of(getattr(date, "lid", None), "") or "").strip() or language() or DEFAULT_DATE_LANGUAGE
    try:
        display = format_date(picture, parsed, lang)
    except (UnsupportedFormat, FieldValueError) as error:
        if notes is not None:
            text = f"w:dateFormat {picture!r} can't be written ({error}): shown as stored"
            notes.append(BindingNote("binding.date_picture_unsupported", text))
        return value
    if notes is not None and word_date_names(lang) is None and uses_date_names(picture):
        notes.append(BindingNote("binding.date_language_missing", f"no month or weekday names for {lang!r}: shown in English"))
    return display or value


def list_text(items: Any, value: str) -> str:
    """What a drop-down list or a combo box shows for a stored value. docx4j ``ListControls.displayTextFor``.

    The display text of the item whose value it is, or that value where the
    item has none; the value itself where no item has it, or it is empty.

    Args:
        items: the ``w:listItem`` elements.
        value: what the node holds.
    """
    if value:
        for item in items or ():
            if getattr(item, "value", None) == value:
                text = getattr(item, "display_text", None)
                return value if text is None else str(text)
    return value


def _date_display(control: ContentControl, value: str, notes: list[BindingNote], language: Callable[[], str | None]) -> str:
    """What a date control shows for a stored value (:func:`date_text`); ``w:fullDate`` set where it is a date."""
    date_view = control.date_picker_content_control
    if date_view is None:
        return value
    zone = bound_date_zone(getattr(control.parent_body, "package", None))
    parsed = date_of(value, zone)
    if parsed is not None:
        date_view.full_date = parsed
    return date_text(date_view.element, value, zone, language, notes)


def apply_binding_to(
    control: ContentControl,
    notes: list[BindingNote] | None = None,
    language: Callable[[], str | None] | None = None,
) -> tuple[bool, str, str, str]:
    """Push one control's data into it.

    Args:
        control: the bound control.
        notes: what the write did beyond the value is added to this.
        language: the document's default language; read from the package where
            not given, a pass reading it once.

    Returns:
        ``(applied, value, reason, code)``.
    """
    if notes is None:
        notes = []
    if language is None:
        language = partial(document_language, getattr(control.parent_body, "package", None))
    mapping = control.xml_mapping
    node, missing = _node_of(control)
    if node is None:
        return missing

    skip = _skip_reason(control)
    if skip is not None:
        return False, node.text.strip(), skip[0], skip[1]

    value = node.text.strip()
    _repair_store_item(mapping, notes)

    if control.type == "CheckBox":
        checkbox = control.checkbox_content_control
        if checkbox is None:
            return False, value, "the control has no w14:checkbox to set", "no_checkbox"
        checked = checked_by(node.text)
        if checked is None:
            return False, node.text, "Word leaves a box alone where true has line feeds beside it", "checkbox_line_feeds"
        _note_other_blocks(control, notes)
        checkbox.is_checked = checked
        return True, node.text, "", ""

    display = value
    if control.type in ("DropDownList", "ComboBox"):
        listing = control.drop_down_list_content_control or control.combo_box_content_control
        if listing is not None:
            display = list_text([item.element for item in listing.list_items], value)
            listing.last_value = value
    elif control.type == "DatePicker":
        display = _date_display(control, value, notes, language)

    _note_other_blocks(control, notes)
    if display == "" and control.shows_words_form_placeholder:
        # an empty value shows the control's placeholder in Word's form: the entry its w:placeholder names, else the
        # kind's default entry, written into the glossary on save (CR-019 section 4.8, Q3; core-ts aefc41f and b12e0c5,
        # its D8 and sections 63.18 and 63.22; docx4j CR-063's D2, D3 and D8). A kind Word gives no default entry,
        # naming none or one the glossary lacks, keeps docx4j's run
        control.show_placeholder()
        return True, display, "", ""
    control.set_bound_content(
        runs_for_value(display, control.run_properties, control.is_multi_line),
        display == "",
    )
    return True, display, "", ""


def _note_other_blocks(control: ContentControl, notes: list[BindingNote]) -> None:
    """Says what the write is about to take away besides the control's first paragraph.

    A file made elsewhere, as Word itself would not open: one paragraph, as
    docx4j's bind.xslt writes it and as Word's repair left it (CR-014 section
    3.4, Q5; core-ts section 61.6; a cell's, CR-049 section 7.1; every kind's,
    its section 15).
    """
    others = len(other_blocks_of(control))
    if others:
        s = "" if others == 1 else "s"
        where = "cell" if control.form == "cell" else "block"
        text = f"the control held {others} other block{s} besides its first paragraph, removed: Word holds a bound {where} control to one paragraph"
        notes.append(BindingNote("binding.blocks_removed", text))


def _node_of(control: ContentControl) -> tuple[Any, tuple[bool, str, str, str]]:
    """The node a control's binding selects, or None and what to report: one that can't be read never stops the pass."""
    if is_position_condition(control.sdt_pr):
        reason = "an OpenDoPE od:RptPosCon's binding is a condition on its item's position, not a value"
        return None, (False, "", reason, POSITION_CONDITION)
    mapping = control.xml_mapping
    try:
        node = mapping.resolved_node
    except BindingError as error:
        return None, (False, "", error.message, "bad_xpath")
    return node, (_no_node(mapping) if node is None else (False, "", "", ""))


def _no_node(mapping: Any) -> tuple[bool, str, str, str]:
    """A binding with no node, reported: no part fits it (Word leaves the control and its ID), or its XPath selects nothing."""
    part = mapping.resolved_part
    if part is None:
        return False, "", f"no custom XML part with store item id {mapping.store_item_id}", "no_part"
    return False, "", f"{mapping.xpath!r} selects nothing in {part.part.part_name}", "no_match"


def _repair_store_item(mapping: Any, notes: list[BindingNote]) -> None:
    """A stale ``w:storeItemID`` rewritten to the part the XPath fits, as Word's save writes it (CR-014 Q11; docx4j's D5).

    In memory: whether the document is saved is the caller's, as with every
    other write of the pass. The binding in either namespace.
    """
    if mapping.custom_xml_part is not None:
        return
    part = mapping.resolved_part
    stale = mapping.store_item_id
    fresh = resolved_store_item_id(mapping._collection(), stale, mapping.xpath, mapping.prefix_mappings)
    if part is None or fresh is None or fresh == stale:
        return
    mapping.data_binding.store_item_id = fresh
    notes.append(
        BindingNote(
            "binding.store_item_repaired",
            f"w:storeItemID {stale} names no custom XML part: {part.part.part_name}, which the XPath fits, was read, "
            f"and its ID {fresh} written, as Word's save does",
        )
    )


def apply_bindings(package: Any) -> BindingResult:
    """Push the custom XML into every bound control. docx4j ``BindingHandler``.

    Every one in the body, the headers and the footers, each branch of a kept
    ``mc:AlternateContent`` and each text box included (:func:`every_control_of`;
    CR-049).

    One :class:`~docx4j_py.model.content.reports.ChangeReport` for the whole
    pass (CR-003 decided question 4, section 17.9): the addresses are the
    controls whose content changed, and the parts are the body parts written.
    """
    from docx4j_py.model.content.reports import recording_on
    from docx4j_py.model.customxml.repairs import repair_bound_controls

    language = cache(partial(document_language, package))
    with recording_on(package, "apply_bindings") as change:
        applied: list[BindingEntry] = []
        skipped: list[BindingEntry] = []
        # one whose value came after the load, or changed since (the policy's rule 5a; CR-049 section 15)
        repaired = {id(record.element): record for record in repair_bound_controls(package)}
        found = [(control, place, _top_of(control.element)) for control, place in every_control_of(package)]
        for control, place, top in found:
            if _top_of(control.element) is not top:
                continue  # it went with what a value replaced: one in a text box of a bound control's old content
            record = repaired.get(id(control.element))
            if not control.xml_mapping.is_mapped:
                if record is not None:
                    reason = "the binding was dropped, and what the control holds kept, as LoadOptions(repair='all') says"
                    entry = _entry(control, "", reason, BINDING_DROPPED, () if place is None else (place,), listed=place is None)
                    skipped.append(replace(entry, xpath=record.xpath))
                    change.touched(entry.address)
                    change.part(getattr(control.parent_body, "part", None))
                continue
            notes: list[BindingNote] = [] if record is None else record.notes()
            done, value, reason, code = apply_binding_to(control, notes, language)
            where = () if place is None else (place,)
            entry = _entry(control, value, reason, code, (*where, *notes), listed=place is None)
            (applied if done else skipped).append(entry)
            if done:
                change.touched(entry.address)
                change.part(getattr(control.parent_body, "part", None))
            for note in notes:  # where a control stands is no warning
                change.warn(f"{entry.xpath or entry.kind}: {note.message}")
        change.text(after=f"{len(applied)} of {len(applied) + len(skipped)} bindings applied")
        for entry in skipped:
            if entry.code == POSITION_CONDITION:
                continue
            change.warn(f"{entry.xpath or entry.kind}: {entry.reason}")
        left = [entry for entry in skipped if entry.code in _LEFT_ALONE]
        if left:
            logger.warning(
                "%d bound content control%s round more than one value's place, a table row, several cells or other controls, "
                "left as found: Word repairs such a file on opening it, and keeps the value alone (the first is at %s)",
                len(left),
                "" if len(left) == 1 else "s",
                left[0].address or "no address: in a text box or a branch",
            )
        return BindingResult("apply_bindings", tuple(applied), tuple(skipped))


# ---------------------------------------------------------------------------
# the controls back into the data
# ---------------------------------------------------------------------------


def bound_value_of(control: ContentControl) -> str:
    """A control's text as its custom XML node takes it (core-ts's ``boundValueOf``, ``6285dfa``).

    :attr:`ContentControl.docx4j_text`: docx4j's characters, a break and a
    block control's paragraphs a ``\\n`` each (CR-013 section 4.1; core-ts's D4
    and F1). A non-breaking hyphen is ``-``, as Word writes it (F2, CR-013
    section 11; core-ts check 55b case 5); an optional hyphen stays U+00AD, and a
    note reference gives nothing.
    """
    return control.docx4j_text.replace("\u2011", "-")


def _stored_date(control: ContentControl, stored: str | None, full: datetime.datetime) -> str:
    """What a date control's node holds after a write back: as it stands while it reads as the control's date, else Word's form.

    Rewriting an unchanged ``...T15:05:00Z`` as ``...T15:05:00`` would turn an
    instant into local time, which Word shows differently, and a date alone
    into a date and time (CR-014 section 13.3, O10). The reading is the one the
    binding gives the control (:func:`date_of`, with the package's opt-in).
    """
    read = date_of(stored or "", bound_date_zone(getattr(control.parent_body, "package", None)))
    same = read is not None and read.replace(microsecond=0) == full.replace(tzinfo=None, microsecond=0)
    return stored if same and stored is not None else iso_of(full)


def update_from_control(control: ContentControl) -> tuple[bool, str, str, str]:
    """Write one control's value back into its node.

    Returns:
        ``(written, value, reason, code)``.
    """
    node, missing = _node_of(control)
    if node is None:
        return missing

    skip = _skip_reason(control)
    if skip is not None:
        return False, "", skip[0], skip[1]
    if control.is_showing_placeholder:
        return False, "", "a control showing its placeholder holds no value", "placeholder"

    # docx4j's characters, as 0.1.0's text read it: a break \n, a block control's
    # paragraphs a \n apart, never Office JS's U+000B, which XML cannot hold
    # (CR-013 section 4.1; core-ts's D4, F1), and a non-breaking hyphen - (F2)
    value = bound_value_of(control)
    if control.type == "CheckBox":
        checkbox = control.checkbox_content_control
        if checkbox is None:
            return False, "", "the control has no w14:checkbox to read", "no_checkbox"
        value = "true" if checkbox.is_checked else "false"
    elif control.type in ("DropDownList", "ComboBox"):
        listing = control.drop_down_list_content_control or control.combo_box_content_control
        if listing is not None:
            match = next((item for item in listing.list_items if item.display_text == value), None)
            if match is not None:
                value = match.value
    elif control.type == "DatePicker":
        date_view = control.date_picker_content_control
        full = date_view.full_date if date_view is not None else None
        if full is not None:
            value = _stored_date(control, node.text, full)

    if node.text == value:
        return False, value, "the node already holds this value", "unchanged"
    node.text = value
    return True, value, "", ""


def update_from_content_controls(package: Any) -> BindingResult:
    """Write every bound control back into the custom XML. docx4j's reverse pass.

    One report for the whole pass: the addresses are the controls read, and the
    parts are the **data** parts written (the body parts are not touched ---
    this direction only reads them).
    """
    from docx4j_py.model.content.reports import recording_on

    with recording_on(package, "update_from_content_controls") as change:
        applied: list[BindingEntry] = []
        skipped: list[BindingEntry] = []
        for control in controls_of(package):
            mapping = control.xml_mapping
            if not mapping.is_mapped:
                continue
            done, value, reason, code = update_from_control(control)
            (applied if done else skipped).append(_entry(control, value, reason, code))
            if done:
                change.touched(control.address)
                part = mapping.resolved_part
                change.part(part.part if part is not None else None)
        change.text(after=f"{len(applied)} of {len(applied) + len(skipped)} nodes written")
        for entry in skipped:
            if entry.code not in ("unchanged", POSITION_CONDITION):
                change.warn(f"{entry.xpath or entry.kind}: {entry.reason}")
        return BindingResult("update_from_content_controls", tuple(applied), tuple(skipped))


def write_control_to_node(control: ContentControl) -> bool:
    """One control's write-through, for :meth:`ContentControl.insert_text`.

    Silent about everything it skips: a control that is not bound, whose part is
    gone or whose XPath no longer resolves is simply not written, because an
    ``insert_text`` is a text edit and not a binding operation.
    """
    mapping = control.xml_mapping
    if not mapping.is_mapped:
        return False
    try:
        done, _value, reason, code = update_from_control(control)
    except Exception:  # noqa: BLE001 - an unusable binding must not fail a text edit
        return False
    if code in _LEFT_ALONE:
        # the text is written, and Word will show the node's instead
        from docx4j_py.model.content.reports import current_recorder

        current_recorder(getattr(control.parent_body, "package", None)).warn(f"{mapping.xpath}: {reason}")
    if done:
        # the data part will re-marshal on save, so it belongs in the report of
        # the ``insert_text`` that caused it (CR-003 section 17.9)
        from docx4j_py.model.content.reports import current_recorder

        part = mapping.resolved_part
        if part is not None:
            current_recorder(getattr(control.parent_body, "package", None)).part(part.part)
    return done
