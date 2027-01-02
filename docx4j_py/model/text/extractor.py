"""The text model's walk: ``scope(view(resolve(package)))`` in one pass. CR-011 section 3.2.

docx4j's ``org.docx4j.model.text.Extractor`` (its CR-046 section 2.3), as
core-ts CR-012 ports it over typed objects, here over this package's model.
One pass over the unresolved tree makes the block model:

* **resolve** (item 1): each ``mc:AlternateContent`` is read from the branch
  a reader of text takes (:func:`docx4j_py.child.mce_branch`: by namespace
  URI over docx4j's published list, REQ-302 to 306), and
  ``mce.branches_differ`` is warned where the branches' texts differ
  (REQ-307). A kept branch is typed since CR-012 Phases B and C, VML and its
  text boxes included; what is still a wildcard tree in one (a branch's
  ``w:moveFrom`` or ``w:moveTo``) is read through a typed copy, and a
  wildcard ``w:txbxContent`` as a typed island (CR-010 section 3.5), shared
  with the views' plan;
* **view** (item 2): ``accepted`` and ``original`` ask a
  :class:`~docx4j_py.model.text.view.ResolvedView` what Accept All or Reject
  All would remove or join; ``markup`` reads every run with its revision;
* **scope** (item 3): the main story, each text box once after its anchoring
  paragraph (after the table for one in a cell), the notes in reference order
  (REQ-503), headers and footers by section under ``include`` (REQ-502),
  comments where included (REQ-504), field codes under ``field_codes``
  (REQ-505), hidden text through the styles (REQ-507), placeholders
  (REQ-508), list labels with the level's owner (REQ-510), the table of
  contents under ``toc`` (REQ-520).

Nothing in the package is changed (REQ-204): every tree here was read with
``read_contents``.

Phase C (CR-011 section 13) adds what a run anchors besides text boxes:
legacy WordArt as a one-paragraph text box (REQ-511), pictures as ``IMAGE``
runs with their descriptions (REQ-514), objects as ``OBJECT`` runs, each with its
:class:`TextObject` (REQ-512, CR-027), under ``embedded: true`` read where an
``embedded_filter`` admits them (REQ-522);
each ``w:lastRenderedPageBreak`` of the main story a ``PAGE_MARKER`` run, its
page numbered from 2 (REQ-708); and the document properties in the metadata
(REQ-515).

Equations are LaTeX (REQ-604), by docx4j's ``OmmlToLatex``, in the view.

A control bound to a custom XML part or the document properties is what Word
shows for its bound value (REQ-509, docx4j's ``BoundValues``; CR-014 phase 1d):
a date in its format, a list's item by its display text, a check box's
character, a rich-text or untyped control's value, and a rich-text one bound by
``w15:dataBinding`` as the document its node holds. A repeating section has an
item for each node (:meth:`Extractor._repeated_items`).

A chart follows its anchoring paragraph as a ``CHART`` block, its description
and table docx4j's ``ChartDescription`` and ``ChartTable`` (REQ-511, CR-047);
SmartArt as its data part's lines in reading order (REQ-511); content that
cannot be read raises ``content.not_read`` (REQ-801).

A story part that cannot be read (its XML not well formed) is named (CR-027
section 4.6, docx4j ``4fdd80063``): the main part raises ``Docx4JException``
saying which part and why, and one level down raises ``content.not_read`` at
the nested reading's root; the notes, the comments, a header or footer and
the glossary each contribute nothing and raise ``content.not_read``, the body
still read. A styles, numbering or settings part that cannot be read is read as
if the package lacked it, and raises ``part.not_read`` once, where the reading
first needs it (WD 0.66 REQ-801, CR-031 section 4.6, docx4j CR-046 section 10's
``consult``): the styles where a paragraph or run is first resolved, the
numbering for the first paragraph with a ``w:numId`` (its own or its style's),
the settings for ``fields_update_on_open`` (so at every reading but one level
down), forms protection and, where a section has an even header or footer,
``w:evenAndOddHeaders``. A core, application or custom properties part that
cannot be read is read as absent, and raises ``part.not_read`` once, where a
field under ``fields: update`` read it or ``metadata`` is on (REQ-801,
CR-034 Phase A).

A plain-text, WordprocessingML or Flat OPC ``altChunk`` is expanded where it
is (REQ-513), and under ``embedded: true`` an embedded WordprocessingML package
is read after its anchor (REQ-512), each one level down
(:meth:`Extractor.read_nested`); the glossary comes last under ``include:
glossary`` (REQ-516).

Under ``fields: update`` the fields that need neither layout nor fetching are
computed in the walk (REQ-506; docx4j's ``FieldValues`` and its first reading
for REF's bookmarks), and a FORMTEXT is as Word's update leaves it.
"""

from __future__ import annotations

import dataclasses
import logging
import re
import unicodedata
from collections.abc import Callable, Iterator
from functools import partial
from typing import Any

from docx4j_py.child import (
    MC_CHOICE,
    is_alternate_content,
    is_any_element,
    iter_children,
    mce_branch,
    mce_branch_content,
    mce_choices,
    mce_fallback,
    requires_namespaces,
    requires_of,
    wildcard_child_name,
)
from docx4j_py.model.listnumbering.default_definition import (
    NUMBERING_PART_NAME,
    DefaultNumberingResolver,
)
from docx4j_py.model.revisions import dates as revision_dates
from docx4j_py.model.revisions import trees as rtrees
from docx4j_py.model.revisions.props import rejected_p_pr, rejected_r_pr
from docx4j_py.model.text.embedded import ole10_names
from docx4j_py.model.text.images import TextImage
from docx4j_py.model.text.options import TextOptions
from docx4j_py.model.text.result import (
    TextBlock,
    TextCell,
    TextComment,
    TextField,
    TextNumbering,
    TextObject,
    TextResult,
    TextRevision,
    TextRow,
    TextRun,
    TextRunSource,
    TextWarning,
)
from docx4j_py.model.text.trees import (
    Context,
    PackageTrees,
    not_readable,
    resolve_paragraph,
)
from docx4j_py.model.values import effective, integer, is_on, on_off, xsd_boolean
from docx4j_py.openpackaging.content_types import ContentTypes
from docx4j_py.traversal import emoji_text, symex_text

__all__ = ["Extractor", "normalize"]

logger = logging.getLogger(__name__)

#: How many objects a reading reads again for items of repeating sections the document doesn't store (docx4j's number).
REPEAT_BUDGET = 5_000_000
#: How many characters it takes from those items, and from the documents bound to rich-text controls.
CHARACTER_BUDGET = 50_000_000

W_NS = rtrees.W_NS
_W = f"{{{W_NS}}}"
_MATH_NS = rtrees.MATH_NS
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_TXBX = f"{_W}txbxContent"
_W_OBJECT = f"{_W}object"
_W_CONTROL = f"{_W}control"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_R_ID = f"{{{_R_NS}}}id"
_R_EMBED = f"{{{_R_NS}}}embed"
_R_DM = f"{{{_R_NS}}}dm"
_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_WP_INLINE = f"{{{_WP_NS}}}inline"
_WP_ANCHOR = f"{{{_WP_NS}}}anchor"
_WP_DOC_PR = f"{{{_WP_NS}}}docPr"
_A_GRAPHIC = f"{{{_A_NS}}}graphic"
_A_GRAPHIC_DATA = f"{{{_A_NS}}}graphicData"
_A_BLIP = f"{{{_A_NS}}}blip"
_A_EXT_LST = f"{{{_A_NS}}}extLst"
_A_EXT = f"{{{_A_NS}}}ext"
_PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
_PIC = f"{{{_PIC_NS}}}pic"
_PIC_NV = f"{{{_PIC_NS}}}nvPicPr"
_PIC_CNV = f"{{{_PIC_NS}}}cNvPr"
_PIC_BLIP_FILL = f"{{{_PIC_NS}}}blipFill"
_C_CHART = "{http://schemas.openxmlformats.org/drawingml/2006/chart}chart"
_CX_CHART = "{http://schemas.microsoft.com/office/drawing/2014/chartex}chart"
_DGM_REL_IDS = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}relIds"
_DGM_DATA_MODEL = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}dataModel"
_V_NS = "urn:schemas-microsoft-com:vml"
_V_SHAPE = f"{{{_V_NS}}}shape"
_V_TEXTPATH = f"{{{_V_NS}}}textpath"
_V_IMAGEDATA = f"{{{_V_NS}}}imagedata"
_O_OLE_OBJECT = "{urn:schemas-microsoft-com:office:office}OLEObject"
_ACTIVEX_TYPES = (ContentTypes.OFFICEDOCUMENT_ACTIVEX_XML_OBJECT, ContentTypes.OFFICEDOCUMENT_ACTIVEX_OBJECT)
#: ``adec:decorative``'s extension of ``wp:docPr`` (docx4j ``DECORATIVE_EXT``).
DECORATIVE_EXT = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}"
#: The extension Office 2016 writes an SVG picture's SVG in, beside the PNG copy ``a:blip/@r:embed`` names.
SVG_BLIP_EXTENSION = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"

#: Fonts whose glyphs are all one width (WD 1.3.2's list, docx4j's).
MONOSPACE = frozenset(
    {
        "courier new", "courier", "consolas", "lucida console", "lucida sans typewriter", "menlo", "monaco",
        "cascadia mono", "cascadia code", "source code pro", "dejavu sans mono", "liberation mono",
        "andale mono", "fira code", "fira mono", "inconsolata", "roboto mono", "ubuntu mono", "jetbrains mono",
        "noto sans mono", "ocr a extended", "letter gothic", "pt mono", "sf mono", "ibm plex mono",
    }
)  # fmt: skip

_CONSTANT = {"tab": "\t", "ptab": "\t", "br": "\n", "cr": "\n", "noBreakHyphen": "‑", "softHyphen": "­"}

#: REQ-1201's normalisation: CriticMarkup's brackets, then whitespace, \p{Z}, *, _, \, {, } and $.
_MARKS = re.compile(r"\{\+\+|\+\+\}|\{--|--\}|\{>>|<<\}")


def normalize(value: str | None) -> str:
    """WD REQ-1201's normalisation, under which texts are compared."""

    if not value:
        return ""
    removed = set(" \t\n\x0b\f\r*_\\{}$")
    return "".join(
        c for c in _MARKS.sub("", value) if c not in removed and unicodedata.category(c) not in ("Zs", "Zl", "Zp")
    )


def _v(value: Any) -> Any:
    """An enum's value, else the value."""
    return getattr(value, "value", value)


def _on(flag: Any) -> bool:
    """An on/off property as Word reads it (CR-018): present, and not exactly ``false``, ``off`` or ``0``."""
    return is_on(flag)


def _local(item: Any) -> str:
    """A list member's WordprocessingML (or Office Math, markup-compatibility) local name; '' for another namespace's wildcard."""
    if is_any_element(item):
        qname = item.qname
        if not isinstance(qname, str):
            return ""
        uri, _, local = qname.rpartition("}")
        return local if uri[1:] in (W_NS, _MATH_NS, "http://schemas.openxmlformats.org/markup-compatibility/2006") else ""
    return rtrees.name(item)


def _attr(item: Any, local: str) -> Any:
    """A ``w:`` attribute of a typed or wildcard node."""
    return rtrees.attribute(item, local)


_W16DU_DATE_UTC = "{http://schemas.microsoft.com/office/word/2023/wordml/word16du}dateUtc"


def _date_utc(holder: Any) -> Any:
    """A revision's ``w16du:dateUtc``, of a typed or a wildcard node; None where it has none."""
    if rtrees.is_any_element(holder):
        return (holder.attributes or {}).get(_W16DU_DATE_UTC)
    return getattr(holder, "date_utc", None)


def _revision(holder: Any, kind: str) -> TextRevision:
    """A revision with its author and its stamp as REQ-702 writes it: the author's local time, the offset where known.

    docx4j ``Extractor.revision`` since ``fc71f12e6``: ``RevisionDates.text``
    over ``w:date`` and ``w16du:dateUtc`` (CR-027 Phase B).
    """
    date = revision_dates.text(_attr(holder, "date"), _date_utc(holder))
    return TextRevision(kind, _attr(holder, "author"), date)  # type: ignore[arg-type]


def _is_monospace(font: str | None) -> bool:
    return font is not None and font.strip().lower() in MONOSPACE


# ---------------------------------------------------------------------------
# Office JS's paragraph text, for each run's office_offset (CR-011 Q4; Word's branch since Phase F)
# ---------------------------------------------------------------------------


def _office_spans(p: Any, view: str, resolver: Any = None, cell: Any = None) -> dict[int, tuple[int, int]]:
    """Each run item's place in the content API's ``Paragraph.get_text(view=)``: ``id`` -> (offset, length).

    In Office JS's characters, hidden runs left out by the same rule and the
    same resolver as ``Paragraph.text`` (CR-013 Phase A). A run keeps the
    offset where the item's length agrees (``_add_text``), so the model's
    segmentation is docx4j's, and its text agrees with ``Paragraph.text`` under
    Q11's character map (:func:`~docx4j_py.model.content.text_model.office_as_model`).
    """
    from docx4j_py.model.content.text_model import hidden_runs_of, segments_of

    try:
        segments = segments_of(
            p,
            view="original" if view == "original" else "accepted",
            hidden=hidden_runs_of(resolver, p, view=view, cell_context=cell),
        )
    except Exception:  # noqa: BLE001 - no offsets, not no text
        return {}
    return {id(s.item): (s.start, s.end - s.start) for s in segments}


# ---------------------------------------------------------------------------
# the walk's state
# ---------------------------------------------------------------------------


class _Field:
    """An open complex field."""

    __slots__ = (
        "code_block",
        "code_start",
        "computed",
        "ff_data",
        "floor_paragraph",
        "instr",
        "language",
        "link",
        "locked",
        "previous_floor",
        "result",
        "separated",
        "simple",
        "toc",
    )

    def __init__(self, *, simple: bool = False) -> None:
        #: A ``w:fldSimple``'s result being read: no field character is its own.
        self.simple = simple
        self.instr = ""
        self.result = ""
        self.separated = False
        #: ``w:fldLock`` on its beginning: never recomputed (REQ-506).
        self.locked = False
        #: Its result computed under ``fields: update`` (REQ-506): the cached result's text is not read.
        self.computed: str | None = None
        #: Gives the language of the run it begins in, which its ``\\*`` switches go by (CR-053).
        self.language: Callable[[], str | None] | None = None
        #: A form field's data, on its beginning: a FORMTEXT's default text (REQ-506).
        self.ff_data: Any = None
        #: A HYPERLINK field's target, once its code is read.
        self.link: str | None = None
        #: A table of contents under ``toc: false`` (docx4j D12): nothing of it is read.
        self.toc = False
        self.code_block: TextBlock | None = None
        self.code_start = 0
        self.floor_paragraph: _Paragraph | None = None
        self.previous_floor = 0


class _Bookmark:
    """A bookmark open in the walk: its name, and its text so far (REQ-506's REF)."""

    __slots__ = ("name", "paragraph_ended", "text")

    def __init__(self, name: str) -> None:
        self.name = name
        self.text: list[str] = []
        self.paragraph_ended = False


class _RunState:
    """The revision and the control a run-level walk is in."""

    __slots__ = ("kept", "placeholder", "revision")

    def __init__(self, revision: TextRevision | None, kept: bool, placeholder: bool) -> None:
        #: markup: the innermost revision; else None.
        self.revision = revision
        #: accepted, original: inside a revision holder the view keeps.
        self.kept = kept
        self.placeholder = placeholder

    def with_revision(self, revision: TextRevision | None, kept: bool) -> _RunState:
        return _RunState(revision, kept, self.placeholder)

    def with_placeholder(self) -> _RunState:
        return _RunState(self.revision, self.kept, True)


_PLAIN = _RunState(None, False, False)


class _CellFrame:
    """Where a story's walk is in a table, so that a run is read in its cell, as Word reads it. docx4j ``Extractor.CellFrame``.

    CR-008 section 4.1: the table, the row and the cell, and the table's context,
    built when a paragraph first asks. A text box, a note or a comment in a cell
    is a story of its own, which starts with no frame.
    """

    __slots__ = ("_context", "_resolver", "_tbl", "tc", "tr")

    def __init__(self, tbl: Any, resolver: Any) -> None:
        self._tbl = tbl
        self._resolver = resolver
        self._context: Any = None
        self.tr: Any = None
        self.tc: Any = None

    def of(self, p_pr: Any) -> Any:
        """The context of a paragraph with these properties, or None: no styles, or a table that changes nothing."""
        if self._resolver is None or self.tr is None or self.tc is None:
            return None
        try:
            if self._context is None:
                self._context = self._resolver.table_context(self._tbl)
            found = self._context.for_paragraph(self.tr, self.tc, p_pr)
            return found if self._resolver.composes(found) else None
        except Exception:  # noqa: BLE001 - not resolved: read as outside the table
            return None


class _Story:
    """The walk of one story."""

    __slots__ = (
        "cell",
        "field_ends",
        "fields",
        "going",
        "kind",
        "note_id",
        "note_number",
        "note_type",
        "part",
        "pending",
        "prefix",
        "sections",
        "state",
        "table_depth",
        "whole",
    )

    def __init__(self, kind: str, prefix: str, part: Any, state: Any) -> None:
        self.kind = kind
        self.prefix = prefix
        self.part = part
        #: Open complex fields; [0] is the innermost.
        self.fields: list[_Field] = []
        #: Which of its fields have no end (:mod:`~docx4j_py.model.text.field_ends`), from the first items it is read from.
        self.field_ends: Any = None
        #: In ``markup``, what of a field deleted in part is not deleted itself, by ``id``, with the ``w:del`` it goes
        #: with (WD REQ-409): None until the story's first field begins, then nearly always empty.
        self.going: dict[int, tuple[Any, Any]] | None = None
        #: For content read on its own, the items of the story it is in, where a field's end is looked for; else None.
        self.whole: list | None = None
        #: What was anchored since the last flush (text boxes, WordArt, charts,
        #: SmartArt, embedded packages), to follow its anchor (or its table).
        self.pending: list[_Anchored] = []
        self.table_depth = 0
        #: Where the walk is in the table it is in (:class:`_CellFrame`), or None.
        self.cell: _CellFrame | None = None
        #: The sections ended so far (the main story only).
        self.sections: list[Any] | None = None
        self.note_type: str | None = None
        self.note_number = 0
        self.note_id: str | None = None
        #: The numbering state the story counts its lists in.
        self.state = state


class _Paragraph:
    """A paragraph being read: the block its runs go to, its address, what it anchored so far."""

    __slots__ = (
        "_office",
        "address",
        "block",
        "boxes",
        "cell",
        "charts",
        "display_math",
        "format",
        "link",
        "math",
        "merge_floor",
        "monospace",
        "objects",
        "p",
        "p_style",
        "smart_arts",
        "story",
        "text_chars",
        "toc",
        "view",
    )

    def __init__(self, block: TextBlock, p: Any, address: str, story: _Story, view: str, cell: Any = None) -> None:
        #: Its place in a table, for the resolver (CR-008), or None.
        self.cell = cell
        self.block = block
        self.p = p
        self.address = address
        self.story = story
        self.view = view
        #: The text boxes (WordArt among them), charts, SmartArt and objects anchored in it so far, each counted apart.
        self.boxes = 0
        self.charts = 0
        self.smart_arts = 0
        self.objects = 0
        #: The style its runs are read in: the block's, since text joined to the next paragraph takes the style of
        #: the paragraph it joins, as the resolved document has it (WD REQ-408).
        self.p_style = block.style
        #: How many characters of text its runs have added.
        self.text_chars = 0
        #: Whether every run with text so far is monospaced; None before the first.
        self.monospace: bool | None = None
        #: The formatting of the run being read.
        self.format: TextRun | None = None
        #: The target of the ``w:hyperlink`` being read.
        self.link: str | None = None
        self.math = False
        self.display_math = False
        #: A table of contents left out is in the paragraph.
        self.toc = False
        #: The first of the block's runs a run may be merged into.
        self.merge_floor = 0
        self._office: dict[int, tuple[int, int]] | None = None

    def office_span(self, item: Any, resolver: Any = None) -> tuple[int, int] | None:
        if self._office is None:
            self._office = _office_spans(self.p, self.view, resolver, self.cell)
        return self._office.get(id(item))


# ---------------------------------------------------------------------------
# what follows its anchoring paragraph (REQ-511, REQ-512, REQ-518)
# ---------------------------------------------------------------------------


class _Anchored:
    """What follows its anchoring paragraph, or the table its anchor is in, in anchor order. docx4j ``Anchored``."""

    __slots__ = ("prefix",)

    def __init__(self, prefix: str) -> None:
        self.prefix = prefix

    def anchor(self) -> str:
        """The address of the block that anchors it."""
        return self.prefix.rsplit("/", 1)[0]

    def emit(self, x: Extractor, anchoring: _Story, sink: list[TextBlock]) -> None:
        """Its blocks, in the story that anchors it."""
        raise NotImplementedError


class _Box(_Anchored):
    """A text box: its content, read as a story of its own."""

    __slots__ = ("content",)

    def __init__(self, content: Any, prefix: str) -> None:
        super().__init__(prefix)
        self.content = content

    def emit(self, x: Extractor, anchoring: _Story, sink: list[TextBlock]) -> None:
        inner = _Story("TEXT_BOX", self.prefix, anchoring.part, anchoring.state)
        inner.note_type = anchoring.note_type
        inner.note_number = anchoring.note_number
        inner.note_id = anchoring.note_id
        x.blocks(self.content.content, self.prefix, inner, sink)


class _WordArt(_Anchored):
    """Legacy VML WordArt: a one-paragraph text box holding its ``v:textpath/@string`` (REQ-511)."""

    __slots__ = ("shape", "text")

    def __init__(self, text: str, shape: Any, prefix: str) -> None:
        super().__init__(prefix)
        self.text = text
        self.shape = shape

    def emit(self, x: Extractor, anchoring: _Story, sink: list[TextBlock]) -> None:
        sink.append(paragraph_block("TEXT_BOX", f"{self.prefix}/0", self.text))


class _Chart(_Anchored):
    """A chart: its description, title and table (REQ-511; docx4j CR-047)."""

    __slots__ = ("chartex", "part")

    def __init__(self, part: Any, chartex: bool, prefix: str) -> None:
        super().__init__(prefix)
        self.part = part
        self.chartex = chartex

    def emit(self, x: Extractor, anchoring: _Story, sink: list[TextBlock]) -> None:
        from docx4j_py.model.chart import ChartDescription, ChartExModel, ChartModel

        try:
            if self.chartex:
                description = ChartDescription.of_chartex(ChartExModel.read(self.part))
            else:
                description = ChartDescription.of(ChartModel.read(self.part))
        except Exception:  # noqa: BLE001 - a chart that cannot be read is content.not_read
            x.not_read(self.anchor(), self.part)
            return
        table = description.table
        block = TextBlock("CHART", anchoring.kind, self.prefix)  # type: ignore[arg-type]
        block.chart = description
        block.chart_title = table.title
        block.chart_header = list(table.header)
        block.chart_rows = [list(row) for row in table.rows]
        block.source = self.part
        sink.append(block)


class _SmartArt(_Anchored):
    """SmartArt: its data part's text in reading order, a line a paragraph (REQ-511)."""

    __slots__ = ("part",)

    def __init__(self, part: Any, prefix: str) -> None:
        super().__init__(prefix)
        self.part = part

    def emit(self, x: Extractor, anchoring: _Story, sink: list[TextBlock]) -> None:
        from docx4j_py.model.chart.model import root_tag
        from docx4j_py.model.text.drawings import smart_art

        try:
            if root_tag(self.part) != _DGM_DATA_MODEL:
                raise ValueError("no data model")
            lines = smart_art(self.part.read_contents())
        except Exception:  # noqa: BLE001 - a data part that cannot be read is content.not_read
            x.not_read(self.anchor(), self.part)
            return
        for i, line in enumerate(lines):
            sink.append(paragraph_block("SMARTART", f"{self.prefix}/{i}", line))


class _EmbeddedObject(_Anchored):
    """An embedded package or OLE 1.0 package, read under ``embedded: true`` (REQ-512)."""

    __slots__ = ("part",)

    def __init__(self, part: Any, prefix: str) -> None:
        super().__init__(prefix)
        self.part = part

    def emit(self, x: Extractor, anchoring: _Story, sink: list[TextBlock]) -> None:
        from docx4j_py.model.text.embedded import package_blocks

        try:
            blocks = package_blocks(x, self.part, self.prefix)
        except Exception:  # noqa: BLE001 - an object that cannot be read (or is deferred) is content.not_read
            x.not_read(self.anchor(), self.part)
            return
        sink.extend(blocks)


def _is_binary(part: Any) -> bool:
    from docx4j_py.openpackaging.parts.binary_part import BinaryPart

    return isinstance(part, BinaryPart)


def _is_activex(part: Any) -> bool:
    """An ActiveX control's part: ``activeX1.xml``, or its binary."""
    return getattr(part, "content_type", None) in _ACTIVEX_TYPES


def _restory(blocks: list[TextBlock], story: str) -> None:
    """A nested reading's main-story blocks, in the story they are read into, a table's cells' too."""
    for b in blocks:
        if b.story == "MAIN":
            b.story = story  # type: ignore[assignment]
        for row in b.rows:
            for cell in row.cells:
                _restory(cell.blocks, story)


def _even_reference(sections: list[Any]) -> bool:
    """Whether a section has an even header or footer, so that the settings' ``w:evenAndOddHeaders`` matters."""
    for sect_pr in sections:
        if sect_pr is None:
            continue
        for ref in sect_pr.header_reference_or_footer_reference or ():
            if _v(getattr(ref, "type_value", None)) == "even":
                return True
    return False


def _is_chart_part(part: Any) -> bool:
    """A chart part or a chartex one (docx4j ``ChartRef``: anything else places no chart)."""
    return part is not None and type(part).__name__ in ("ChartPart", "ChartExSpacePart")


def paragraph_block(story: str, address: str, text: str | None) -> TextBlock:
    """A paragraph of one text run, for content read outside the walk (docx4j ``Embedded.paragraph``)."""
    block = TextBlock("PARAGRAPH", story, address)  # type: ignore[arg-type]
    if text:
        block.runs.append(TextRun("TEXT", text))
    return block


# ---------------------------------------------------------------------------
# the extractor
# ---------------------------------------------------------------------------


class Extractor:
    """One reading of a package in one view: the block model. docx4j ``Extractor``."""

    def __init__(self, package_trees: PackageTrees, options: TextOptions, *, resolved: bool = False) -> None:
        """A walk over the trees.

        Args:
            package_trees: what the reading walks.
            options: the options, checked.
            resolved: the package was resolved already by Accept All or Reject
                All (the copy route of REQ-406): no view logic at all.
        """
        self.trees = package_trees
        self.options = options
        self.view = options.view
        self.resolved = resolved
        self.context = Context(package_trees)
        self.plan = None
        #: Content with no package to plan over: run-level revisions only, no joins or moves (core-ts's planless mode).
        self.planless = package_trees.document is None and not resolved
        if not resolved and self.view != "markup" and package_trees.document is not None:
            self.plan = self.context.plan(self.view == "accepted")
        self.warnings: list[TextWarning] = []
        self._warned: set[tuple[Any, ...]] = set()
        self._style_rpr: dict[tuple[Any, Any], Any] = {}
        #: Paragraphs whose content the plan joins into a table's first cell, by ``id`` of the cell's paragraph that
        #: takes them: the table, the chain and its addresses (docx4j's ``pendingTableJoin``, CR-010 section 13.3a).
        self._table_joins: dict[int, tuple[Any, list[Any], list[str]]] = {}
        self._typed: dict[int, Any] = {}
        #: CR-012 Phase A: by part, the elements a ``word``-mode load took out, by the
        #: ``id`` of the content list they stood in and their index there.
        self._resolved: dict[int, dict[int, dict[int, list]]] = {}
        #: What every address this reading makes starts with: empty, or an
        #: embedded package's or a chunk's address and a slash.
        self.root = ""
        #: A reading one level down (an embedded package's, an ``altChunk``'s):
        #: none of its own are expanded, and it has no metadata (REQ-512, REQ-513).
        self.nested = False
        #: The ``w:lastRenderedPageBreak``\ s of the main story so far (REQ-708).
        self.page_markers = 0
        self._bound_values: Any = None
        #: The controls the load repaired (CR-049 section 13), by the id of the element, which the record holds.
        self._repaired_controls: dict[int, Any] = {}
        #: What the one cell of a bound control being read shows in place of its content (REQ-509): a value, or a document's blocks.
        self._bound_cell: str | list[TextBlock] | None = None
        #: The items of repeating sections being read that the document doesn't store, the outermost first (REQ-509).
        self._repeated: list[Any] = []
        #: List members passed over for now, by ``id``: a repeating section's, a bound table's.
        self._passed_over: set[int] = set()
        #: What is left of the two, so that a small file with a large store can't make a text of any size.
        self._repeat_budget = REPEAT_BUDGET
        self._character_budget = CHARACTER_BUDGET
        self._field_values: Any = None
        #: The first reading under ``fields: update`` keeps its bookmarks' text for REF.
        self.collect_bookmarks = False
        self.bookmark_texts: dict[str, str] = {}
        self._open_bookmarks: dict[str, _Bookmark] = {}
        self._forms_protected: bool | None = None
        #: Word's default definition, once a paragraph naming a list has asked for it where the numbering part is
        #: absent or unreadable (:meth:`_numbering_emulator`); what such a paragraph is counted with.
        self._default_numbering: Any = None

    # -- the package ----------------------------------------------------------

    def extract(self) -> TextResult:
        """The package's text: REQ-501's order."""
        out: list[TextBlock] = []
        comments: dict[str, TextComment] = {}
        # one level down the settings' updateFields is not the result's, nor are the settings needed for it
        metadata: dict[str, Any] = {TextResult.FIELDS_UPDATE_ON_OPEN: not self.nested and self._fields_update_on_open()}
        if not self.nested:
            metadata[TextResult.REPAIRED] = self._load_warnings()
            self._undeclared_prefixes()
            from docx4j_py.model.text import metadata as properties

            # the maps whatever the options; part.not_read only where the text holds them (REQ-801, CR-034 section 4.6)
            for part in properties.read(self.trees.package, metadata):
                if self.options.metadata:
                    self.warn(TextWarning(TextWarning.PART_NOT_READ, None, part_name=_part_name(part)))
        main = self.trees.main
        error = self.trees.unreadable_error(main)
        if error is not None:
            # a main part that cannot be read (CR-027 section 4.6, docx4j 4fdd80063): no text at all, so the
            # caller is told which part and why; one level down it contributes nothing and raises
            # content.not_read at the nested reading's root (REQ-512), which read_nested names for the outer part
            if not self.nested:
                raise not_readable(main, error) from error
            self.not_read(self.root.removesuffix("/"), main)
            return TextResult(out, comments, self.warnings, metadata, self.options)
        if not self.nested:
            self._unexpected_root()
        body = self.trees.body
        if body is None:
            return TextResult(out, comments, self.warnings, metadata, self.options)
        if self.options.fields == "update" and not self.resolved:
            self._first_reading()
        story = _Story("MAIN", self.root + "body", self.trees.main, self.context.numbering_states.main)
        story.sections = []
        main_blocks: list[TextBlock] = []
        self.blocks(body.content, self.root + "body", story, main_blocks)
        story.sections.append(body.sect_pr)
        headers = "headers" in self.options.includes
        footers = "footers" in self.options.includes
        if headers or footers:
            self._sections_with_headers(story.sections, main_blocks, headers, footers, out)
        else:
            out.extend(main_blocks)
        if self.options.notes:
            self._notes("footnote", out)
            self._notes("endnote", out)
        # the glossary, last (REQ-501, REQ-516)
        if "glossary" in self.options.includes:
            self._glossary(out)
        if self.comments_included():
            self._comments(comments)
        return TextResult(out, comments, self.warnings, metadata, self.options)

    def _load_warnings(self) -> str:
        """``package.duplicate_entry`` and ``package.relationships_namespace``, once each, ``package.external_main_part`` and
        ``package.multiple_main_parts``, once, and ``part.not_read`` once for each relationships part read as far as its
        error (CR-033 Phase D), its ``detail`` the relationships kept.

        CR-032 D8 (REQ-206): the load's ``repair`` decided what was read, and its records (``package.warnings``)
        are carried here, first, the selector the entry's or the part's name and
        ``detail`` the number of entries or relationships, or the URL. A package
        loaded under the default holding any was refused, so a reading never
        decides again. One level down there are none: a nested load is refused by
        its own default.

        Returns:
            The result's ``repaired`` (REQ-207): ``"own"`` where a repair of this
            package's own was followed, else ``"word"`` where one of Word's was,
            else ``"none"``.
        """
        from docx4j_py.openpackaging.load import (
            DuplicateEntry,
            ExternalMainPart,
            MultipleMainParts,
        )
        from docx4j_py.openpackaging.parts.relationships_part import (
            RelationshipsCut,
            RelationshipsNamespace,
        )

        repaired = "none"
        for record in getattr(self.trees.package, "warnings", None) or ():
            if getattr(record, "code", None) == "binding.repaired":  # CR-049 section 13; no import where there is none
                self._repaired_controls[id(record.element)] = record
                if record.repair == "own":
                    repaired = "own"
                    continue
            elif isinstance(record, DuplicateEntry):
                kind = TextWarning.PACKAGE_DUPLICATE_ENTRY
                self.warn(TextWarning(kind, None, part_name=record.entry, detail=record.count))
            elif isinstance(record, ExternalMainPart):
                kind = TextWarning.PACKAGE_EXTERNAL_MAIN_PART
                self.warn(TextWarning(kind, None, part_name=record.part_name, detail=record.detail))
                repaired = "own"
                continue
            elif isinstance(record, MultipleMainParts):
                kind = TextWarning.PACKAGE_MULTIPLE_MAIN_PARTS
                self.warn(TextWarning(kind, None, part_name=record.part_name, detail=record.count))
            elif isinstance(record, RelationshipsNamespace):
                kind = TextWarning.PACKAGE_RELATIONSHIPS_NAMESPACE
                self.warn(TextWarning(kind, None, part_name=record.part_name, detail=record.count))
            elif isinstance(record, RelationshipsCut):
                self.warn(TextWarning(TextWarning.PART_NOT_READ, None, part_name=record.part_name, detail=record.kept))
            else:
                continue
            if repaired == "none":
                repaired = "word"
        return repaired

    def _undeclared_prefixes(self) -> None:
        """``mce.undeclared_prefix`` once for each part the reading reads whose root lists one (REQ-323).

        The parts :class:`~docx4j_py.model.text.trees.PackageTrees` reads: the main part, the styles, numbering and
        settings, the notes and comments, and each header and footer. Each is asked from its bytes, so the numbering
        part, which the emulator reads with lxml, is asked too.
        """
        trees = self.trees
        parts = [trees.main, trees.styles_part, trees.numbering_part, trees.settings_part]
        parts += [held[0] for held in (trees.footnotes, trees.endnotes, trees.comments) if held is not None]
        parts += [part for part, _tree in trees.headers_footers.values()]
        seen: set[int] = set()
        for part in parts:
            real = getattr(part, "_wrapped", part)
            if real is None or id(real) in seen:
                continue
            seen.add(id(real))
            prefixes = getattr(real, "undeclared_ignorable", ())
            if prefixes:
                kind = TextWarning.MCE_UNDECLARED_PREFIX
                self.warn(TextWarning(kind, None, part_name=str(real.part_name), detail=" ".join(prefixes)))

    def _unexpected_root(self) -> None:
        """What the main part's root left to say: ``part.unexpected_root`` (REQ-320) and ``mce.nothing_selected`` (REQ-305)."""
        from docx4j_py.openpackaging.repeated import ReadAsWord, UnexpectedRoot

        for record in getattr(self.trees.package, "warnings", None) or ():
            if isinstance(record, UnexpectedRoot):
                self.warn(TextWarning(TextWarning.PART_UNEXPECTED_ROOT, None, part_name=record.part_name, detail=record.root))
            elif isinstance(record, ReadAsWord) and record.nothing_selected is not None:
                kind = TextWarning.MCE_NOTHING_SELECTED
                self.warn(TextWarning(kind, None, part_name=record.part_name, detail=record.nothing_selected))

    # -- fields: update (REQ-506) --------------------------------------------------------

    def _first_reading(self) -> None:
        """The bookmarks' text for REF, from a reading of the document with its cached results (a REF may come first)."""
        options = self.options.copy()
        options.fields = "cached"
        options.embedded = False
        options.altchunks = False
        first = Extractor(self.trees, options)
        first.nested = True
        first.collect_bookmarks = True
        first.extract()
        self.field_values().bookmarks.update(first.bookmark_texts)

    def field_values(self) -> Any:
        if self._field_values is None:
            from docx4j_py.model.text.field_values import FieldValues

            self._field_values = FieldValues(
                self.trees.package, document=self.trees.document, user=self.options.field_user
            )
        return self._field_values

    def _update(self, f: _Field, story: _Story) -> str | None:
        """A field's result under ``fields: update``, or None to keep its cached one (REQ-506)."""
        if self.options.fields != "update" or f.locked or self.trees.document is None:
            return None
        instr = f.instr.strip()
        if f.ff_data is not None and instr[:8].upper() == "FORMTEXT":
            return self._form_text(f.ff_data)
        return self._computed(instr, story, f.language)

    def _computed(self, instr: str, story: _Story, language: Callable[[], str | None] | None) -> str | None:
        """A field's computed result, or None; ``part.not_read`` once for each properties part it could not read.

        REQ-801 (CR-034 section 4.6): the core, application or custom part a
        property field read, its content not well formed, read as absent. One
        level down the name is the outer part's, by :meth:`read_nested`'s rule.
        """
        values = self.field_values()
        value = values.compute(instr, _section_of(story), language)
        for part in values.unreadable_parts:
            self.warn(TextWarning(TextWarning.PART_NOT_READ, None, part_name=_part_name(part)))
        return value

    def _form_text(self, ff_data: Any) -> str | None:
        """A FORMTEXT's result under ``fields: update``, as Word's update gives it (measured in Word, docx4j CR-046).

        Its default text, or five en spaces where it has none, replacing what
        was typed; but in a document protected for filling in forms Word keeps
        what was typed, and so does this (None). None too for a text input that
        isn't regular text or has a format, which Word's update hasn't been
        seen to treat.
        """
        if self._is_forms_protected():
            return None
        text_input = next(
            (c for c in getattr(ff_data, "content", None) or () if type(c).__name__ == "CTFFTextInput"), None
        )
        if text_input is None:
            return None
        kind = _v(getattr(text_input.type_value, "val", None)) if text_input.type_value is not None else None
        if kind is not None and kind != "regular":
            return None
        fmt = getattr(text_input.format, "val", None) if text_input.format is not None else None
        if fmt:
            return None
        default = getattr(text_input.default, "val", None) if text_input.default is not None else None
        return default if default else EMPTY_FORM_FIELD

    def _is_forms_protected(self) -> bool:
        """``w:documentProtection w:edit="forms"``, enforced (the attribute as written)."""
        if self._forms_protected is None:
            settings = self._settings()
            protect = getattr(settings, "document_protection", None) if settings is not None else None
            self._forms_protected = (
                protect is not None and _v(protect.edit) == "forms" and on_off(effective(protect, "enforcement"))
            )
        return self._forms_protected

    def _bookmark(self, item: Any) -> None:
        """A bookmark's start or end, for REF under ``fields: update`` (REQ-506)."""
        if self.options.fields != "update" and not self.collect_bookmarks:
            return
        name = _local(item)
        bookmark_id = _attr(item, "id")
        if bookmark_id is None:
            return
        if name == "bookmarkStart":
            bookmark_name = _attr(item, "name")
            if bookmark_name is not None:
                self._open_bookmarks[str(bookmark_id)] = _Bookmark(str(bookmark_name))
            return
        found = self._open_bookmarks.pop(str(bookmark_id), None)
        if found is None:
            return
        key = found.name.lower()
        text = "".join(found.text)
        if self.collect_bookmarks:
            self.bookmark_texts[key] = text
        # for a later REF, on every route (a part's or content's has no first reading)
        if self.options.fields == "update" and self.trees.document is not None:
            self.field_values().bookmarks[key] = text

    # -- the glossary (REQ-516) ------------------------------------------------------

    def _glossary(self, out: list[TextBlock]) -> None:
        """Each ``w:docPart``'s body, ``glossary:i/j``, after the notes."""
        main = self.trees.main
        part = getattr(main, "glossary_document_part", None) if main is not None else None
        if part is None:
            return
        try:
            tree = part.read_contents()
        except Exception:  # noqa: BLE001 - a glossary that will not read contributes nothing, and says so
            self.not_read(None, part)
            return
        doc_parts = getattr(tree, "doc_parts", None)
        state = self.context.numbering_states.for_part(part)
        for i, doc_part in enumerate(getattr(doc_parts, "doc_part", None) or ()):
            body = doc_part.doc_part_body
            if body is None:
                continue
            prefix = f"{self.root}glossary:{i}"
            self.blocks(body.content, prefix, _Story("GLOSSARY", prefix, part, state), out)

    # -- one level down (REQ-512, REQ-513) --------------------------------------------

    def read_nested(self, package: Any, prefix: str, story: str | None, outer: Any = None) -> list[TextBlock]:
        """A package read one level down, an embedded document's or a chunk's. docx4j ``Extractor.nested``.

        The same options, but none of its own embedded packages or chunks
        expanded (its chunks raising ``altchunk.not_expanded``), and no
        metadata. Its addresses start ``prefix/``, its warnings join this
        reading's, and its main story's blocks take `story`. A warning naming
        a part names `outer`, the embedded package's or the chunk's part,
        whatever its kind: that is the part a host can find, where the inner
        name could find another (Word names every HTML chunk ``afchunk.htm``;
        REQ-801's rule for ``content.not_read``, applied by docx4j CR-070 to a
        nested chunk's ``altchunk.not_expanded`` and a nested
        ``image.not_described`` too).
        """
        options = self.options.copy()
        options.embedded = False
        options.altchunks = False
        options.metadata = False
        reading = Extractor(PackageTrees(package), options)
        reading.root = f"{prefix}/"
        reading.nested = True
        result = reading.extract()
        outer_name = _part_name(outer)
        for warning in result.warnings:
            if warning.part_name is not None and outer_name is not None:
                warning = dataclasses.replace(warning, part_name=outer_name)
            self.warn(warning)
        blocks = list(result.blocks)
        if story is not None:
            _restory(blocks, story)
        return blocks

    def _alt_chunk(self, chunk: Any, address: str, story: _Story, sink: list[TextBlock]) -> None:
        """An ``altChunk`` expanded at its position, as Word expands it on open (REQ-513)."""
        rel_id = (chunk.attributes or {}).get(_R_ID) if is_any_element(chunk) else getattr(chunk, "id", None)
        part = self.trees.related(story.part, rel_id)
        if type(part).__name__ != "AlternativeFormatInputPart":
            return
        from docx4j_py.model.text.embedded import chunk_blocks, content_type

        blocks = chunk_blocks(self, part, story.kind, f"{address}/altchunk:0") if self.options.altchunks else None
        if blocks is None:
            # the chunk's part name, the selector, so that a host can read it itself; its content type beside it
            kind, name = TextWarning.ALTCHUNK_NOT_EXPANDED, _part_name(part)
            self.warn(TextWarning(kind, address, content_type=content_type(part), part_name=name))
            return
        section = len(story.sections) if story.sections is not None else 0
        for b in blocks:
            b.section = section
        sink.extend(blocks)

    def extract_content(self, content: Any, part: Any, prefix: str = "content", kind: str = "MAIN") -> TextResult:
        """Content in the package (a paragraph, a table, a body, a story part's root) as one story.

        Addressed ``content`` by default; a story part's own prefix (``body``,
        ``header:rId4``) for a part's reading, docx4j's ``Texts.of(Part)``.
        There is no first reading under ``fields: update``: a REF is computed
        only when its bookmark comes before it. A field that ends further on in
        its story has its end.
        """
        from docx4j_py.model.text.field_ends import story_items_of

        out: list[TextBlock] = []
        comments: dict[str, TextComment] = {}
        state = self.context.numbering_states.for_part(part) if part is not None else self.context.numbering_states.main
        story = _Story(kind, prefix, part, state)
        story.whole = story_items_of(content)
        items = rtrees.block_items(content)
        if items is None and getattr(content, "body", None) is not None:
            items = content.body.content  # a w:document
        # a paragraph or a table is read as one block (docx4j's blockItems gives a table none)
        if items is not None and not isinstance(content, (rtrees.cls("P"), rtrees.cls("Tbl"))):
            self.blocks(items, prefix, story, out)
        else:
            self.blocks([content], prefix, story, out)
        if self.comments_included():
            self._comments(comments)
        metadata = {TextResult.FIELDS_UPDATE_ON_OPEN: self._fields_update_on_open()}
        return TextResult(out, comments, self.warnings, metadata, self.options)

    def _fields_update_on_open(self) -> bool:
        settings = self._settings()
        return _on(getattr(settings, "update_fields", None)) if settings is not None else False

    # -- parts consulted, not emitted (REQ-801's part.not_read, WD 0.66; CR-031 section 4.6) ----------

    @property
    def resolver(self) -> Any:
        """The property resolver; None without styles, and where the styles part could not be read.

        In that case ``part.not_read`` the first time a paragraph or run asks:
        the reading goes on as for a package without styles.
        """
        trees = self.trees
        if trees.resolver is None and trees.styles_part is not None:
            self.consult(trees.styles_part)
        return trees.resolver

    def _numbering_emulator(self) -> Any:
        """The numbering emulator, asked for a paragraph with a ``w:numId``, the one that needs the part.

        Where the main part has no numbering part, or it could not be read,
        Word's default definition (WD 0.76 REQ-510, CR-034 section 4.2:
        :attr:`PackageTrees.default_numbering`), and the reading says so, once:
        ``part.absent`` naming the part the package would have held
        (``/word/numbering.xml``), or ``part.not_read`` naming the part
        (:meth:`consult`). Asked before the level's owner is tested, since a
        paragraph whose style names a level it doesn't own needs the definitions
        to learn so. None for content with no main part.
        """
        trees = self.trees
        part = trees.numbering_part
        if part is None:
            if trees.main is None:
                return None
            self.warn(TextWarning(TextWarning.PART_ABSENT, None, part_name=NUMBERING_PART_NAME))
        elif self.consult(part):
            return trees.emulator
        self._default_numbering = trees.default_numbering
        return self._default_numbering

    def _counting_emulator(self) -> Any:
        """The emulator a paragraph is counted with; where the numbering part is absent or unreadable, the default.

        Word's default definition once :meth:`_numbering_emulator` has made it,
        at the first paragraph naming a list, which says so; before, no
        paragraph needs counting, and none is counted (docx4j's ``count``).
        """
        trees = self.trees
        if trees.numbering_part is None or trees.known_not_read(trees.numbering_part):
            return self._default_numbering
        return trees.emulator

    def _settings(self) -> Any:
        """The settings' ``w:settings``; None where there are none, and where they could not be read, with ``part.not_read``."""
        part = self.trees.settings_part
        if part is not None and not self.consult(part):
            return None
        return self.trees.settings

    def consult(self, part: Any) -> bool:
        """Whether a part the reading consults but does not emit can be read. docx4j ``Extractor.consult``.

        The styles, the numbering and the settings; not the font table, which
        the text model does not read. Where it can't (CR-031), the reading goes
        on as for a package that lacks it, and the result is marked with
        ``part.not_read``, its selector the part's name, once a part. Asked only
        where this document needs the part, so that a part it does not need
        raises nothing (REQ-801). No log line: the warning is the record.
        """
        if self.trees.part_not_read(part) is None:
            return True
        self.warn(TextWarning(TextWarning.PART_NOT_READ, None, part_name=_part_name(part)))
        return False

    def comments_included(self) -> bool:
        return self.view == "markup" or self.options.comments

    # -- block level ------------------------------------------------------------

    def blocks(
        self, items: list | None, prefix: str, story: _Story, sink: list[TextBlock], state: _RunState = _PLAIN
    ) -> None:
        """Block-level content into `sink`: paragraphs (joined in a view), tables, and what is transparent."""
        self._taken_out_past_the_end(story, items, prefix)
        if not items:
            return
        if story.field_ends is None:
            from docx4j_py.model.text.field_ends import FieldEnds

            story.field_ends = FieldEnds(self, story, items, story.whole)
        p_class, tbl_class = rtrees.cls("P"), rtrees.cls("Tbl")
        resolved = self._resolved_in(story, items)
        outer = state
        i = 0
        n = len(items)
        while i < n:
            item = items[i]
            if resolved and i in resolved:
                # a word-mode load took an element out here: its branches compared from the
                # record, at the address the element has in preserve mode (CR-012 Phase A)
                self._compare_taken_out(resolved[i], prefix, i, story)
            if isinstance(item, str) or self.removes(item):
                i += 1
                continue
            if is_any_element(item):
                typed = self._typed_block(item)
                if typed is None:
                    i += 1
                    continue
                item = typed
            address = f"{prefix}/{i}"
            if story.going:
                state = self._with_field(item, story, outer)
            if isinstance(item, p_class):
                chain = [item]
                addresses = [address]
                j = i
                while self._joins_next(chain[-1]):
                    k = self._next_paragraph(items, j)
                    if k < 0:
                        break  # no paragraph next: only the mark goes, or what the plan says (CR-010 section 13)
                    chain.append(items[k])
                    addresses.append(f"{prefix}/{k}")
                    j = k
                joined = self._table_joins.pop(id(item), None)
                if joined is not None:
                    # the paragraphs before the table whose content joins this one, its first cell's first
                    chain[:0] = joined[1]
                    addresses[:0] = joined[2]
                into = self.plan.joins_into_table(chain[-1]) if self.plan is not None else None
                if into is not None:
                    # a mark gone with text left and a table next: into the table's first cell (CR-010 section 13.3a)
                    self._table_joins[id(into[1])] = (into[0], chain, addresses)
                    i = j + 1
                    continue
                self._paragraph(chain, addresses, story, sink, state)
                i = j + 1
                continue
            if isinstance(item, tbl_class):
                self._table(item, address, story, sink, state)
                for key, (tbl, chain, addresses) in list(self._table_joins.items()):
                    if tbl is item:
                        # the table had no paragraph to take it after all: on its own
                        del self._table_joins[key]
                        self._paragraph(chain, addresses, story, sink, state)
            elif is_alternate_content(item):
                self._compare_branches(item, address, story)
                self.blocks(mce_branch_content(mce_branch(item)), address, story, sink, state)
            elif rtrees.revision_of(item) is not None:
                self.blocks(rtrees.run_items(item), address, story, sink, self._holder_state(item, state))
            elif rtrees.is_holder(item) and self.unwraps(item):
                # an inserted control rejected: its content in its place
                self.blocks(rtrees.children(item), address, story, sink, state)
            elif _local(item) == "altChunk":
                self._alt_chunk(item, address, story, sink)
            elif _local(item) in ("bookmarkStart", "bookmarkEnd"):
                self._bookmark(item)
            elif _local(item) == "sdt":
                if self._bound_block(item, address, story, sink, state) or self._repeated_items(
                    item, address, partial(self.blocks, prefix=address, story=story, sink=sink, state=state)
                ):
                    i += 1
                    continue
                placeholder = self._showing_placeholder(item)
                if not (placeholder and not self.options.placeholders):
                    inner = state.with_placeholder() if placeholder else state
                    self.blocks(rtrees.block_items(item), address, story, sink, inner)
            else:
                inner_items = rtrees.block_items(item)
                if inner_items is not None:
                    self.blocks(inner_items, address, story, sink, state)
            i += 1

    def _next_paragraph(self, items: list, start: int) -> int:
        """The index of the paragraph a paragraph joins: the next past markers and what the view removes, or -1."""
        for k in range(start + 1, len(items)):
            item = items[k]
            if _is_marker(item) or self.removes(item):
                continue
            return k if isinstance(item, rtrees.cls("P")) else -1
        return -1

    def _paragraph(
        self,
        chain: list[Any],
        addresses: list[str],
        story: _Story,
        sink: list[TextBlock],
        state: _RunState,
        bound: str | None = None,
    ) -> None:
        """One paragraph, or several joined, as a block; `bound`, where given, the value it shows in place of its content."""
        first, last = chain[0], chain[-1]
        block = TextBlock("PARAGRAPH", story.kind, addresses[0])  # type: ignore[arg-type]
        block.para_id = getattr(first, "para_id", None)
        block.source = first
        # a joined paragraph keeps the last one's properties (CR-043's join); in a view, a paragraph whose
        # mark is gone with no paragraph next takes what Word gives it (CR-010 section 13)
        p_pr = self._p_pr_of(last)
        block.style = _v(getattr(getattr(p_pr, "p_style", None), "val", None))
        block.note_type = story.note_type
        block.note_number = story.note_number
        block.note_id = story.note_id
        monospace: bool | None = None
        toc = False
        for p, address in zip(chain, addresses, strict=True):
            block.revisions += _mark_revisions(p)
            para = _Paragraph(block, p, address, story, self.view, self._cell_of(p, story))
            starts_in_toc = _in_toc(story)
            if bound is None:
                self.runs(p.content, para, state)
            else:
                self._text(para, bound, False, state)
            if starts_in_toc or para.toc or _in_toc(story):
                toc = True
            if para.monospace is not None:
                monospace = para.monospace if monospace is None else (monospace and para.monospace)
        for open_bookmark in self._open_bookmarks.values():
            open_bookmark.paragraph_ended = True
        block.monospace = monospace is True
        self._properties(block, last)
        mark_hidden = self._is_hidden_mark(p_pr, self._cell_of(last, story))
        any_visible = any(not r.hidden for r in block.runs)
        hidden_paragraph = mark_hidden and not any_visible
        if hidden_paragraph and not self.options.hidden:
            # runs and mark hidden: no line at all (REQ-507)
            block.runs.clear()
            self._flush_outside_table(story, sink)
            self._end_section(last, story)
            return
        block.hidden = hidden_paragraph
        if not self.options.hidden:
            block.runs[:] = [r for r in block.runs if not r.hidden]
        if toc and not block.runs:
            # a table of contents' paragraph, under toc: false (D12): no line at all
            self._flush_outside_table(story, sink)
            self._end_section(last, story)
            return
        # one count per paragraph: the label (list_labels) and the numbering's value come from it
        if self._counting_emulator() is not None and (self.options.list_labels or block.numbering is not None):
            counted = self._count(last, story)
            if self.options.list_labels:
                block.list_label = _list_label(counted)
            if block.numbering is not None and counted is not None:
                block.numbering.value = counted.count
        block.section = len(story.sections) if story.sections is not None else 0
        sink.append(block)
        self._flush_outside_table(story, sink)
        self._end_section(last, story)

    def _end_section(self, last: Any, story: _Story) -> None:
        p_pr = self._p_pr_of(last)
        if story.sections is not None and story.table_depth == 0 and p_pr is not None and p_pr.sect_pr is not None:
            story.sections.append(p_pr.sect_pr)

    def _flush_outside_table(self, story: _Story, sink: list[TextBlock]) -> None:
        """What a paragraph anchored, after it; in a table, after the table (REQ-518)."""
        if story.table_depth > 0 or not story.pending:
            return
        pending = list(story.pending)
        story.pending.clear()
        section = len(story.sections) if story.sections is not None else 0
        for item in pending:
            blocks: list[TextBlock] = []
            item.emit(self, story, blocks)
            for b in blocks:
                b.section = section
            sink.extend(blocks)

    def _properties(self, block: TextBlock, p: Any) -> None:
        own = self._p_pr_of(p)
        block.bottom_border = own is not None and own.p_bdr is not None and own.p_bdr.bottom is not None
        effective = own
        resolver = self.resolver
        if resolver is not None:
            trees = self.trees
            try:
                effective = resolver.get_effective_ppr(own)
                again = effective is not None and effective.num_pr is not None and trees.numbering_part is None
            except Exception:  # noqa: BLE001 - the numbering part's refusal, or not resolved
                again = True
            if again and not isinstance(resolver, DefaultNumberingResolver):
                # the numbering part unreadable, or absent where the merge met a w:numPr: resolved again over Word's
                # default definition's resolver, the reading's from here on (CR-034 section 4.4)
                absent = trees.main is not None and trees.numbering_part is None
                try:
                    effective, trees.resolver = resolve_paragraph(
                        resolver, own, absent, lambda: trees.default_numbering
                    )
                except Exception:  # noqa: BLE001 - not resolved: the paragraph's own properties
                    effective = own
        if effective is None:
            return
        ind = effective.ind
        if ind is not None:
            block.indent_left = _twips(ind.left if ind.left is not None else ind.start)
            block.indent_hanging = _twips(ind.hanging)
            block.indent_first_line = _twips(ind.first_line)
        if effective.jc is not None and effective.jc.val is not None:
            block.alignment = str(_v(effective.jc.val))
        level = _v(getattr(effective.outline_lvl, "val", None)) if effective.outline_lvl is not None else None
        if level is not None:
            number = integer(level)  # as Word reads it (CR-021); a refused form is unset
            if number is not None and 0 <= number <= 8:
                block.outline_level = number  # 9 is body text
        if effective.contextual_spacing is not None:
            block.contextual_spacing = _on(effective.contextual_spacing)
        direct = own is not None and own.num_pr is not None and own.num_pr.num_id is not None
        block.numbering = self._numbering(effective.num_pr, direct, block.style)

    def _numbering(self, num_pr: Any, direct: bool, p_style: str | None) -> TextNumbering | None:
        """A paragraph's numbering; None for none, for ``w:numId`` 0, and where Word numbers it not (REQ-510)."""
        if num_pr is None or num_pr.num_id is None:
            return None
        num_id_value = _v(num_pr.num_id.val)
        if num_id_value is None:
            return None
        num_id = str(num_id_value)
        if num_id == "0":
            return None
        ilvl_value = _v(num_pr.ilvl.val) if num_pr.ilvl is not None else None
        ilvl = integer(ilvl_value) or 0  # as Word reads it (CR-021); absent or refused, level 0
        emulator = self._numbering_emulator()
        fmt: str | None = None
        text: str | None = None
        abstract: str | None = None
        start = 1
        if emulator is not None:
            try:
                if not direct and emulator.style_linked_elsewhere(num_id, str(ilvl), p_style):
                    return None
                definition = emulator.instance_list_definitions.get(num_id)
                if definition is not None:
                    if definition.abstract_definition is not None:
                        abstract = definition.abstract_definition.id
                    # the instance's level, its w:lvlOverride applied; else the abstract definition's
                    level = definition.level(str(ilvl))
                    if level is None and definition.abstract_definition is not None:
                        level = definition.abstract_definition.levels.get(str(ilvl))
                    if level is not None:
                        fmt = level.num_fmt if level.num_fmt is not None else ("bullet" if level.is_bullet else None)
                        text = level.level_text
                        # ListLevel's start value is w:start less one, a counter's
                        start = level.start_value + 1
            except Exception:  # noqa: BLE001 - the definitions could not be read
                pass
        return TextNumbering(num_id, ilvl, None if fmt is None else str(fmt), text, start, None, abstract)

    def _count(self, p: Any, story: _Story) -> Any:
        try:
            emulator = self._counting_emulator()
            if self.view == "markup" and not self.resolved:
                # a deleted paragraph has its number in the original, any other the accepted one (REQ-510, WD 0.113)
                return emulator.shown_number(self._p_pr_of(p), story.state)
            return emulator.number(self._p_pr_of(p), story.state)
        except Exception:  # noqa: BLE001 - not counted
            return None

    # -- tables ---------------------------------------------------------------

    def _table(self, tbl: Any, address: str, story: _Story, sink: list[TextBlock], state: _RunState) -> None:
        block = TextBlock("TABLE", story.kind, address)  # type: ignore[arg-type]
        block.section = len(story.sections) if story.sections is not None else 0
        block.source = tbl
        story.table_depth += 1
        outer, story.cell = story.cell, _CellFrame(tbl, self.resolver)
        try:
            self._rows(tbl.content, address, story, block, state)
        finally:
            story.table_depth -= 1
            story.cell = outer
        if block.rows:
            sink.append(block)  # a table left with no rows goes (CR-043)
        self._flush_outside_table(story, sink)

    def _rows(self, items: list | None, prefix: str, story: _Story, table: TextBlock, state: _RunState) -> None:
        self._taken_out_past_the_end(story, items, prefix)
        if not items:
            return
        tr_class = rtrees.cls("Tr")
        resolved = self._resolved_in(story, items)
        for i, item in enumerate(items):
            if resolved and i in resolved:
                # a word-mode load took a row-level element out here: compared from the record,
                # at the address the element has in preserve mode (CR-012 Phase A2)
                self._compare_taken_out(resolved[i], prefix, i, story)
            if isinstance(item, str) or self.removes(item):
                continue
            address = f"{prefix}/{i}"
            if isinstance(item, tr_class):
                row = TextRow(address)
                tr_pr = item.tr_pr
                row_state = state
                if tr_pr is not None:
                    for entry in tr_pr.content or ():
                        if rtrees.name(entry) == "tblHeader":
                            row.header = _on(entry)
                    if self.view == "markup" and not self.resolved:
                        if tr_pr.ins is not None:
                            row_state = state.with_revision(_revision(tr_pr.ins, "INSERTION"), False)
                        if tr_pr.del_value is not None:
                            row_state = state.with_revision(_revision(tr_pr.del_value, "DELETION"), False)
                if story.cell is not None:
                    story.cell.tr = item
                self._cells(item.content, address, story, row, row_state)
                table.rows.append(row)
            elif is_alternate_content(item):
                # a row-level element kept whole (CR-012 Phase A2, docx4j CR-051 phase 2): the
                # branch Word reads, compared with the others; its rows are addressed under it
                self._compare_branches(item, address, story)
                self._rows(mce_branch_content(mce_branch(item)), address, story, table, state)
            elif (
                _local(item) == "sdt"
                and not self.unwraps(item)
                and self._repeated_items(
                    item, address, partial(self._rows, prefix=address, story=story, table=table, state=state)
                )
            ):
                continue
            else:
                if _local(item) == "sdt" and not self.unwraps(item):
                    # round a row, where Word repairs the file: the row as stored, with the warning (CR-049 section 7.1)
                    self._bound(item, address)
                inner = rtrees.block_items(item)
                if inner is not None and not isinstance(item, rtrees.cls("Tc")):
                    self._rows(inner, address, story, table, state)

    def _cells(self, items: list | None, prefix: str, story: _Story, row: TextRow, state: _RunState) -> None:
        self._taken_out_past_the_end(story, items, prefix)
        if not items:
            return
        tc_class = rtrees.cls("Tc")
        resolved = self._resolved_in(story, items)
        for i, item in enumerate(items):
            if resolved and i in resolved:
                # a cell-level one taken out by a word-mode load, as in _rows
                self._compare_taken_out(resolved[i], prefix, i, story)
            if isinstance(item, str) or self.removes(item):
                continue
            address = f"{prefix}/{i}"
            if isinstance(item, tc_class):
                cell = TextCell(address)
                tc_pr = item.tc_pr
                cell_state = state
                if tc_pr is not None:
                    if tc_pr.grid_span is not None and tc_pr.grid_span.val is not None:
                        cell.grid_span = _twips(_v(tc_pr.grid_span.val)) or 1
                    if tc_pr.v_merge is not None:
                        if _v(tc_pr.v_merge.val) == "restart":
                            cell.merge_restart = True
                        else:
                            cell.merge_continue = True
                    marker = tc_pr.cell_ins_or_cell_del_or_cell_merge
                    if self.view == "markup" and not self.resolved and marker is not None:
                        local = rtrees.name(marker)
                        if local == "cellIns":
                            cell_state = state.with_revision(_revision(marker, "INSERTION"), False)
                        elif local == "cellDel":
                            cell_state = state.with_revision(_revision(marker, "DELETION"), False)
                if story.cell is not None:
                    story.cell.tc = item
                bound, self._bound_cell = self._bound_cell, None  # its own, not a nested table's cells'
                if bound is None:
                    self.blocks(item.content, address, story, cell.blocks, cell_state)
                elif isinstance(bound, str):
                    self._bound_paragraph(item.content, bound, address, True, story, cell.blocks, cell_state)
                else:
                    cell.blocks.extend(bound)
                row.cells.append(cell)
            elif is_alternate_content(item):
                # a cell-level element kept whole: the branch Word reads, as in _rows
                self._compare_branches(item, address, story)
                self._cells(mce_branch_content(mce_branch(item)), address, story, row, state)
            elif _local(item) == "sdt" and self._bound_cell is None and not self.unwraps(item):
                inner = rtrees.block_items(item) or []
                # its one cell's content; round several, where Word repairs the file, the cells as stored (CR-049 Q2)
                one = not _holds_several(inner, tc_class)
                self._bound_cell = self._bound(item, address)
                if self._bound_cell is None and one:
                    self._bound_cell = self._bound_document(item, address, story)
                try:
                    self._cells(inner, address, story, row, state)
                finally:
                    self._bound_cell = None
            else:
                inner = rtrees.block_items(item)
                if inner is not None:
                    self._cells(inner, address, story, row, state)

    # -- run level --------------------------------------------------------------

    def runs(self, items: list | None, para: _Paragraph, state: _RunState) -> None:
        """Run-level content: runs, revision holders, controls, fields, links, equations, branches."""
        if not items:
            return
        r_class = rtrees.cls("R")
        story, outer = para.story, state
        for item in items:
            if isinstance(item, str) or self.removes(item):
                continue
            if story.going:
                state = self._with_field(item, story, outer)
            if is_any_element(item):
                typed = self._typed_run_level(item)
                if typed is None:
                    if is_alternate_content(item):
                        self._compare_branches(item, para.block.address, para.story)
                        self.runs(mce_branch_content(mce_branch(item)), para, state)
                    continue
                item = typed
            if rtrees.revision_of(item) is not None:
                para.block.revisions += 1
                self.runs(rtrees.run_items(item), para, self._holder_state(item, state))
            elif isinstance(item, r_class):
                self._run(item, para, state)
            elif is_alternate_content(item):
                self._compare_branches(item, para.block.address, para.story)
                self.runs(mce_branch_content(mce_branch(item)), para, state)
            elif rtrees.is_holder(item) and self.unwraps(item):
                self.runs(rtrees.children(item), para, state)
            elif _local(item) == "sdt":
                bound = self._bound(item, para.block.address)
                if bound is not None:
                    self._text(para, bound, False, state)
                    continue
                if self._bound_runs(item, para, state):
                    continue
                placeholder = self._showing_placeholder(item)
                if placeholder and not self.options.placeholders:
                    continue
                self.runs(rtrees.run_items(item), para, state.with_placeholder() if placeholder else state)
            elif _local(item) in ("bookmarkStart", "bookmarkEnd"):
                self._bookmark(item)
            elif _local(item) == "fldSimple":
                self._simple_field(item, para, state)
            elif rtrees.is_math(item):
                self._math(item, para, state)
            elif _local(item) == "hyperlink":
                saved = para.link
                target = self._hyperlink_target(item, para.story)
                if target is not None:
                    para.link = target
                try:
                    self.runs(item.content, para, state)
                finally:
                    para.link = saved
            else:
                inner = rtrees.run_items(item)
                if inner is not None and not isinstance(item, rtrees.cls("P")):
                    self.runs(inner, para, state)

    def _holder_state(self, item: Any, state: _RunState) -> _RunState:
        if self.view == "markup" and not self.resolved:
            revision = rtrees.revision_of(item)
            kind = "INSERTION" if revision in (rtrees.Revision.INS, rtrees.Revision.MOVE_TO) else "DELETION"
            return state.with_revision(_revision(item, kind), False)
        return state.with_revision(None, True)

    def _with_field(self, item: Any, story: _Story, state: _RunState) -> _RunState:
        """In ``markup``, the state of what goes with a field deleted in part (WD REQ-409): deleted, as its mark is."""
        if state.revision is not None:
            return state
        found = story.going.get(id(item)) if story.going else None
        return state if found is None else state.with_revision(_revision(found[1], "DELETION"), False)

    def _run_content(self, r: Any) -> list:
        """A run's items, less those a field deleted in part takes with it where it takes only some."""
        if self.plan is None or not self.plan.cuts_runs:
            return r.content  # type: ignore[no-any-return]
        return [item for item in r.content if not self.plan.removes(item)]

    def _run(self, r: Any, para: _Paragraph, state: _RunState) -> None:
        r_pr = self._r_pr_of(r)
        r_style = _r_style(r_pr)
        paragraph = self._style_rpr_of(None, para.p_style, para.cell)
        styles = paragraph if r_style is None else self._style_rpr_of(r_style, para.p_style, para.cell)
        # hidden text (REQ-507): the run's own w:vanish, else its styles'
        own = r_pr.vanish if r_pr is not None else None
        hidden = _on(own) if own is not None else (styles is not None and _on(styles.vanish))
        font = _ascii_font(r_pr) or _ascii_font(styles)
        # its formatting beyond its paragraph style's (docx4j CR-046 phase 3)
        f = TextRun("TEXT")
        f.bold = _on_of(r_pr, styles, "b") and not (paragraph is not None and _on(paragraph.b))
        f.italic = _on_of(r_pr, styles, "i") and not (paragraph is not None and _on(paragraph.i))
        # struck once or twice (WD REQ-712), and by the run beyond its paragraph's style
        f.struck = _on_of(r_pr, styles, "strike") or _on_of(r_pr, styles, "dstrike")
        f.strike = f.struck and not (paragraph is not None and (_on(paragraph.strike) or _on(paragraph.dstrike)))
        mono = _is_monospace(font)
        f.monospace = mono and not _is_monospace(_ascii_font(paragraph))
        before = para.text_chars
        saved = para.format
        para.format = f
        try:
            for item in self._run_content(r):
                if not isinstance(item, str):
                    going = para.story.going
                    self._run_item(item, r, hidden, para, self._with_field(item, para.story, state) if going else state)
        finally:
            para.format = saved
        if para.text_chars > before:
            para.monospace = mono if para.monospace is None else (para.monospace and mono)

    def _run_item(self, item: Any, r: Any, hidden: bool, para: _Paragraph, state: _RunState) -> None:
        name = _local(item)
        story = para.story
        if name == "fldChar":
            fields = story.fields
            kind = _v(_attr(item, "fldCharType")) if is_any_element(item) else _v(getattr(item, "fld_char_type", None))
            if kind == "begin":
                if story.going is None and self.view == "markup" and not self.resolved:
                    story.going = story.field_ends.going()
                if story.field_ends.has_none(item):
                    # no field, as Word reads it; nor has any open round it an end, so that its separate finds none open
                    self.warn(TextWarning(TextWarning.FIELD_NO_END, para.block.address))
                    return
                f = _Field()
                f.locked = _written(item, "fld_lock", "fldLock")
                f.ff_data = _ff_data(item)
                f.language = lambda: self._language_of(r, para)
                f.code_block = para.block
                f.code_start = len(para.block.runs)
                if not self.options.toc and self.options.field_codes:
                    f.floor_paragraph = para
                    f.previous_floor = para.merge_floor
                    para.merge_floor = len(para.block.runs)
                fields.insert(0, f)
            elif kind == "separate":
                if fields and not fields[0].simple:
                    f = fields[0]
                    f.separated = True
                    f.link = field_hyperlink_target(f.instr)
                    if not self.options.toc and not _suppressed(story) and is_toc_field(f.instr):
                        f.toc = True
                        para.toc = True
                        _remove_field_code(f, para)
                        return
                    value = None if _suppressed(story) else self._update(f, story)
                    if value is not None:
                        self._text(para, value, hidden, state)
                        f.computed = value  # the cached result that follows is not read
            elif kind == "end" and fields and not fields[0].simple:
                f = fields.pop(0)
                # a field inside a computed field's cached result is not read, nor recorded
                if _suppressed(story):
                    return
                if f.toc or (not self.options.toc and is_toc_field(f.instr)):
                    if not f.toc:
                        _remove_field_code(f, para)
                    para.toc = True
                    return
                if not f.separated:
                    value = self._update(f, story)
                    if value is not None:
                        self._text(para, value, hidden, state)
                        f.computed = value
                if f.computed is not None:
                    para.block.fields.append(TextField(f.instr, f.computed, True))
                else:
                    self._end_field(f.instr, f.result if f.separated else None, para)
            return
        if name in ("instrText", "delInstrText"):
            if name == "delInstrText" and not state.kept and state.revision is None and self.view == "accepted":
                return
            value = item.text if is_any_element(item) else getattr(item, "value", None)
            if not value:
                return
            if not _in_code(story) and story.field_ends.is_text(item):
                # Word shows it: the code of a field with no end, or one in a field's result
                self._text(para, value, hidden, state, (r, item))
                return
            if story.fields:
                # after the separate, the stored result (Word writes a nested field's result as w:instrText)
                f = story.fields[0]
                if f.separated:
                    f.result += value
                else:
                    f.instr += value
            if self.options.field_codes and not _suppressed(story):
                self._add_text(para, value, "FIELD_CODE", hidden, state)
            return
        if name == "t":
            value = item.text if is_any_element(item) else getattr(item, "value", None)
            self._text(para, value, hidden, state, (r, item))
            return
        if name == "delText":
            # the holder decides; outside one, the element: no text after Accept All (REQ-404)
            if not state.kept and state.revision is None:
                if self.view == "accepted":
                    return
                if self.view == "markup" and not self.resolved:
                    state = state.with_revision(TextRevision("DELETION"), False)
            value = item.text if is_any_element(item) else getattr(item, "value", None)
            self._text(para, value, hidden, state, (r, item))
            return
        constant = _CONSTANT.get(name)
        if constant is not None:
            self._text(para, constant, hidden, state, (r, item))
            return
        if name == "sym":
            self._text(para, _symbol(item), hidden, state, (r, item))
            return
        if name == "symEx" or (not name and is_any_element(item)):
            # Word's emoji (REQ-601 since WD 0.104): the character its w16se:char names, the font not
            # consulted (symbols: asis; symbols: unicode is refused, as docx4j refuses it). docx4j symExText
            character = symex_text(item)
            if character is not None:
                self._text(para, character, hidden, state, (r, item))
                return
        if name in ("footnoteReference", "endnoteReference"):
            # in a field's code: neither written nor numbered
            if _in_code(story) or _suppressed(story):
                return
            foot = name == "footnoteReference"
            note_id = _attr(item, "id")
            run = TextRun("NOTE_REFERENCE", "", state.revision, hidden=hidden)
            run.note_type = "footnote" if foot else "endnote"
            run.note_id = "" if note_id is None else str(note_id)
            run.source = TextRunSource(r, para.p)
            if not (hidden and not self.options.hidden):
                if is_any_element(item):
                    custom = on_off(_attr(item, "customMarkFollows"), default=False)
                else:
                    custom = on_off(effective(item, "custom_mark_follows"))  # absent: off (CR-059)
                run.note_number = self.context.note_number(run.note_type, run.note_id, custom)
            para.block.runs.append(run)
            return
        if name in ("footnoteRef", "endnoteRef"):
            if story.note_type is None:
                return
            run = TextRun("NOTE_MARK", "", state.revision)
            run.note_type = story.note_type
            run.note_number = story.note_number
            run.note_id = story.note_id
            para.block.runs.append(run)
            return
        if name == "commentReference":
            if not self.comments_included() or _in_code(story) or _suppressed(story):
                return
            comment_id = _attr(item, "id")
            if self.plan is not None and self.plan.removes_comment(comment_id):
                return  # gone with the revision it was on
            run = TextRun("COMMENT_REFERENCE", "", state.revision, hidden=hidden)
            run.comment_id = "" if comment_id is None else str(comment_id)
            run.source = TextRunSource(r, para.p)
            para.block.runs.append(run)
            return
        if name in ("drawing", "pict", "object"):
            if not _in_code(story) and not _suppressed(story) and not (hidden and not self.options.hidden):
                self._anchored(item, para, state)
            return
        if name == "lastRenderedPageBreak":
            # where the page began when Word last laid the document out (REQ-708)
            if story.kind != "MAIN" or _in_code(story) or (hidden and not self.options.hidden) or _suppressed(story):
                return
            run = TextRun("PAGE_MARKER", "", state.revision)
            self.page_markers += 1
            run.page_number = self.page_markers + 1
            para.block.runs.append(run)
            return
        if name == "AlternateContent":
            self._compare_branches(item, para.block.address, para.story)
            emoji = emoji_text(item)
            if emoji is not None:
                # Word's form for an emoji, the Choice's w16se:symEx (REQ-601): one item of its run, as the
                # content API reads it, so that the run's office_offset is the element's
                self._text(para, emoji, hidden, state, (r, item))
                return
            for entry in mce_branch_content(mce_branch(item)):
                if not isinstance(entry, str):
                    self._run_item(entry, r, hidden, para, state)
            return
        if name == "ruby":
            base = getattr(item, "ruby_base", None)
            if base is not None:
                self.runs(getattr(base, "content", None), para, state)
            return
        if isinstance(item, rtrees.cls("R")):
            # a run within a run (w:r in m:r)
            self._run(item, para, state)

    def _text(
        self, para: _Paragraph, value: str | None, hidden: bool, state: _RunState, source: tuple[Any, Any] | None = None
    ) -> None:
        """Document text: a field's code where a field is in its code (shown only under ``field_codes``), else text."""
        if not value:
            return
        story = para.story
        if _in_code(story):
            if self.options.field_codes:
                self._add_text(para, value, "FIELD_CODE", hidden, state)
            return
        if _suppressed(story):
            return
        if not (hidden and not self.options.hidden):
            for f in story.fields:
                f.result += value
            for open_bookmark in self._open_bookmarks.values():
                if open_bookmark.paragraph_ended and open_bookmark.text:
                    open_bookmark.text.append("\n")
                open_bookmark.paragraph_ended = False
                open_bookmark.text.append(value)
        self._add_text(para, value, "TEXT", hidden, state, source)

    def _add_text(
        self,
        para: _Paragraph,
        value: str,
        kind: str,
        hidden: bool,
        state: _RunState,
        source: tuple[Any, Any] | None = None,
    ) -> None:
        run = TextRun(kind, value, state.revision, hidden=hidden, placeholder=state.placeholder)  # type: ignore[arg-type]
        if kind == "TEXT":
            para.text_chars += len(value)
            if para.format is not None:
                run.copy_format(para.format)
            run.link = _link_of(para)
            run.math = para.math
            run.display_math = para.display_math
            if source is not None:
                run.source = TextRunSource(source[0], para.p)
                # an item read again for another node is in no Paragraph.text (core-ts CR-012 section 27.2)
                span = para.office_span(source[1], self.resolver) if not self._repeated else None
                if span is not None and span[1] == len(value):
                    run.office_offset = span[0]
        runs = para.block.runs
        if len(runs) > para.merge_floor and not run.math:
            last = runs[-1]
            # one run as long as its text and Paragraph.text's agree character for character (core-ts CR-012 4.4)
            if last.office_offset is None:
                contiguous = run.office_offset is None
            else:
                contiguous = (
                    run.office_offset == last.office_offset + len(last.text)
                    and last.source is not None
                    and run.source is not None
                    and last.source.paragraph is run.source.paragraph
                )
            if (
                last.kind == kind
                and last.hidden == hidden
                and last.placeholder == state.placeholder
                and last.revision == state.revision
                and last.same_format(run)
                and contiguous
            ):
                last.text += value
                return
        runs.append(run)

    def _end_field(self, instr: str, result: str | None, para: _Paragraph) -> None:
        para.block.fields.append(TextField(instr, result))
        if result is None:
            self.warn(TextWarning(TextWarning.FIELD_NO_RESULT, para.block.address))

    def _simple_field(self, field_: Any, para: _Paragraph, state: _RunState) -> None:
        story = para.story
        content = getattr(field_, "content", None)
        if _suppressed(story):
            self._pass_by(content, para, state, None)
            return
        instr = getattr(field_, "instr", None) or ""
        if not self.options.toc and is_toc_field(instr):
            para.toc = True  # a table of contents left out (D12)
            self._pass_by(content, para, state, "")
            return
        if self.options.field_codes and not _in_code(story):
            self._add_text(para, instr, "FIELD_CODE", False, state)
        if (
            self.options.fields == "update"
            and not _written(field_, "fld_lock", "fldLock")
            and self.trees.document is not None
            and not _in_code(story)
            and not _suppressed(story)
        ):
            value = self._computed(instr, story, lambda: self._language_of(_first_run(content), para))
            if value is not None:
                self._text(para, value, False, state)
                para.block.fields.append(TextField(instr, value, True))
                self._pass_by(content, para, state, value)
                return
        before = len(para.block.runs)
        capture = _Field(simple=True)
        capture.separated = True
        capture.link = field_hyperlink_target(instr)
        self._read_into(capture, content, para, state)
        has_result = capture.result != "" or len(para.block.runs) > before
        para.block.fields.append(TextField(instr, capture.result if has_result else None))
        if not has_result:
            self.warn(TextWarning(TextWarning.FIELD_NO_RESULT, para.block.address))

    def _read_into(self, capture: _Field, content: list | None, para: _Paragraph, state: _RunState) -> None:
        """A simple field's content, read as its result."""
        fields = para.story.fields
        fields.append(capture)
        try:
            self.runs(content, para, state)
        finally:
            for k in range(len(fields) - 1, -1, -1):
                if fields[k] is capture:
                    del fields[k]
                    break

    def _pass_by(self, content: list | None, para: _Paragraph, state: _RunState, computed: str | None) -> None:
        """A simple field's content that is not read: a table of contents left out, a stored result where one was computed.

        A complex field that begins or ends in it, its other end outside, is
        still begun or ended there. Left open, it would hide the rest of the
        story (CR-011 section 20.3). `computed` is what the simple field shows
        in place of its content; None where it is a complex field round it that
        hides it, and what follows that field's end is read.
        """
        if content and para.story.field_ends.crossed(content, para, state):
            capture = _Field(simple=True)
            capture.separated = True
            capture.computed = computed
            self._read_into(capture, content, para, state)

    def _hyperlink_target(self, link: Any, story: _Story) -> str | None:
        """A ``w:hyperlink``'s target: its relationship's target, then ``#`` and its anchor."""
        target: str | None = None
        rel_id = getattr(link, "id", None)
        if rel_id and story.part is not None:
            rels = getattr(story.part, "relationships_part", None)
            try:
                rel = rels.get_relationship_by_id(rel_id) if rels is not None else None
            except Exception:  # noqa: BLE001 - a broken relationship names nothing
                rel = None
            found = getattr(rel, "target", None) if rel is not None else None
            if found:
                target = found
        anchor = getattr(link, "anchor", None) or None
        if anchor is not None:
            return f"#{anchor}" if target is None else f"{target}#{anchor}"
        return target

    # -- math (REQ-604) --------------------------------------------------------

    def _math(self, value: Any, para: _Paragraph, state: _RunState) -> None:
        """An equation as LaTeX, ``$...$`` (``$$...$$`` for an ``m:oMathPara``), in the view (REQ-604).

        docx4j ``Extractor.math``: by :class:`~docx4j_py.model.math.OmmlToLatex`.
        In ``markup``, an equation with tracked changes is its Reject All form
        deleted and its Accept All form inserted, each as CR-010's plan for that
        view leaves it (a structure inserted whole goes with its runs). An
        equation outside the converter's subset is its runs' text, delimited the
        same way.
        """
        display = type(value).__name__ in ("CTOMathPara", "OMathPara")
        saved = (para.math, para.display_math)
        para.math, para.display_math = True, display
        try:
            if self.view == "markup" and not self.resolved:
                deletion, insertion = _math_revisions(value)
                if deletion is not None or insertion is not None:
                    original = self.context.plan(False)
                    accepted = self.context.plan(True)
                    before = _latex(value, lambda o: original is None or not original.removes(o))
                    after = _latex(value, lambda o: accepted is None or not accepted.removes(o))
                    if before != after:
                        if before:
                            self._text(para, _delimit(before, display), False, state.with_revision(deletion or TextRevision("DELETION"), False))
                        if after:
                            self._text(para, _delimit(after, display), False, state.with_revision(insertion or TextRevision("INSERTION"), False))
                        return
                    if after:
                        self._text(para, _delimit(after, display), False, state)
                    return
            text = _latex(value, self._keep_math_in_view)
            if text:
                self._text(para, _delimit(text, display), False, state)
        finally:
            para.math, para.display_math = saved

    def _keep_math_in_view(self, item: Any) -> bool:
        """The view's rule for an equation's list members: what the plan removes goes; with no plan, a revision by its type."""
        if self.removes(item):
            return False
        if not self.planless or self.view == "markup":
            return True
        inserted = _math_revision_type(item)
        return inserted is None or inserted == (self.view == "accepted")

    # -- what a run anchors: text boxes (REQ-518), WordArt (REQ-511), pictures (REQ-514), objects (REQ-512)

    def _anchored(self, value: Any, para: _Paragraph, state: _RunState) -> None:
        """What a run's drawing, picture or object holds, in document order, branches selected for text.

        docx4j ``Extractor.anchored``: text boxes and WordArt to follow the
        paragraph; pictures and objects as runs where they are. Since CR-012
        Phase B a kept branch's ``w:drawing`` and ``w:pict`` are typed, and a
        DrawingML text box with them (``wps:txbx`` declares its
        ``w:txbxContent``), so they are found by class as anywhere. Since
        CR-012 Phase C the VML below a ``Pict`` or a ``w:object`` is typed too,
        ``v:textbox``'s ``w:txbxContent`` with it, and read in place: a
        ``v:shape`` by :meth:`_vml_shape`, a text box by class. A tree that
        still holds a wildcard (one built in code, or a ``w:object`` in a
        branch, which is no root element) is read by element name.
        """
        txbx_class = rtrees.cls("CTTxbxContent")
        inline_class, anchor_class, pic_class, object_class, control_class = _drawing_classes()
        vml_shape_class = _vml_classes()[0]

        def visit(node: Any, holder: list | None) -> None:
            if isinstance(node, str) or node is None:
                return
            if is_alternate_content(node):
                self._compare_branches(node, para.block.address, para.story)
                branch = mce_branch(node)
                if branch is None:
                    return
                kids = branch.children if is_any_element(branch) else branch.any_element
                for child in list(kids or ()):
                    visit(child, kids if is_any_element(child) else None)
                return
            if isinstance(node, txbx_class):
                if self.options.text_boxes:
                    self._box(node, para)
                return
            if is_any_element(node):
                qname = node.qname
                if qname == _TXBX:
                    if self.options.text_boxes:
                        typed = self._island(node, holder, para)
                        if typed is not None:
                            self._box(typed, para)
                    return
                if qname in (_WP_INLINE, _WP_ANCHOR):
                    if not self._graphic(node, para, state):
                        return
                elif qname == _PIC:
                    self._image(_wild_child(_wild_child(node, _PIC_NV), _PIC_CNV), self._blip_part(node, para), False, node, para, state)
                    return
                elif qname == _V_SHAPE:
                    if not self._vml_shape(node, para, state):
                        return
                elif qname == _W_OBJECT:
                    self._object(node, para, state)
                    return
                elif qname == _W_CONTROL:
                    self._control(node, node, para, state)
                    return
                kids = node.children or []
                for child in list(kids):
                    visit(child, kids)
                return
            if isinstance(node, object_class):
                self._object(node, para, state)
                return
            if isinstance(node, control_class):
                self._control(node, node, para, state)
                return
            if isinstance(node, (inline_class, anchor_class)):
                if not self._graphic(node, para, state):
                    return
            elif isinstance(node, vml_shape_class):
                if not self._vml_shape(node, para, state):
                    return
            elif isinstance(node, pic_class):
                nv = node.nv_pic_pr.c_nv_pr if node.nv_pic_pr is not None else None
                self._image(nv, self._blip_part(node, para), False, node, para, state)
                return
            for _qname, child in iter_children(node, mce="all", wildcards=True):
                visit(child, _holder_of(node, child) if is_any_element(child) else None)

        visit(value, None)

    def _box(self, content: Any, para: _Paragraph) -> None:
        para.story.pending.append(_Box(content, f"{para.address}/textbox:{para.boxes}"))
        para.boxes += 1

    def _graphic(self, anchor: Any, para: _Paragraph, state: _RunState) -> bool:
        """A ``wp:inline`` or ``wp:anchor``: a chart, SmartArt, a picture, or a shape to walk into (True)."""
        doc_pr = _drawing_doc_pr(anchor)
        data = _graphic_data(anchor)
        if data is None:
            return False
        for item in data:
            if isinstance(item, str):
                continue
            kind = _graphic_kind(item)
            if kind in ("chart", "chartex"):
                rel_id = (item.attributes or {}).get(_R_ID) if is_any_element(item) else getattr(item, "id", None)
                part = self.trees.related(para.story.part, rel_id)
                if _is_chart_part(part):
                    if self.options.charts:
                        para.story.pending.append(_Chart(part, kind == "chartex", f"{para.address}/chart:{para.charts}"))
                        para.charts += 1
                    return False
                continue  # no chart part: docx4j's ChartRef is null, and the graphic is walked
            if kind == "smartart":
                if self.options.smartart:
                    dm = (item.attributes or {}).get(_R_DM) if is_any_element(item) else getattr(item, "dm", None)
                    part = self.trees.related(para.story.part, dm)
                    if type(part).__name__ == "DiagramDataPart":
                        para.story.pending.append(_SmartArt(part, f"{para.address}/smartart:{para.smart_arts}"))
                        para.smart_arts += 1
                    elif part is not None:
                        self.not_read(para.address, part)
                return False
            if kind == "picture":
                self._image(doc_pr, self._blip_part(item, para), False, anchor, para, state)
                return False
        return True  # a shape, group or canvas: its text boxes and pictures

    def _vml_shape(self, shape: Any, para: _Paragraph, state: _RunState) -> bool:
        """A VML ``v:shape``: legacy WordArt, a picture, or a shape to walk into for its text box (True).

        Typed (``CTShape``, CR-012 Phase C) or a wildcard tree: its
        ``v:textpath``'s ``string``, its ``v:imagedata``'s ``r:id`` and its own
        ``alt`` are read the same way from either.
        """
        _shape_class, textpath_class, imagedata_class, _ole_class = _vml_classes()
        wild = is_any_element(shape)
        image_rel: str | None = None
        found_image = False
        for child in (shape.children if wild else shape.content) or ():
            if isinstance(child, str):
                continue
            if is_any_element(child):
                is_textpath, is_imagedata = child.qname == _V_TEXTPATH, child.qname == _V_IMAGEDATA
                string = (child.attributes or {}).get("string")
                rel = (child.attributes or {}).get(_R_ID)
            else:
                is_textpath, is_imagedata = isinstance(child, textpath_class), isinstance(child, imagedata_class)
                string = getattr(child, "string", None) if is_textpath else None
                rel = child.schemas_openxmlformats_org_office_document_2006_relationships_id if is_imagedata else None
            if is_textpath:
                if string:
                    if self.options.text_boxes:
                        para.story.pending.append(_WordArt(string, shape, f"{para.address}/textbox:{para.boxes}"))
                        para.boxes += 1
                    return False
            elif is_imagedata:
                found_image, image_rel = True, rel
        if found_image:
            part = self.trees.related(para.story.part, image_rel)
            alt = (shape.attributes or {}).get("alt") if wild else shape.alt
            self._image_of(alt, None, None, False, True, part, shape, para, state)
        return True

    def _object(self, obj: Any, para: _Paragraph, state: _RunState) -> None:
        """A ``w:object``: an object run with its :class:`TextObject`, and its package to follow (REQ-512, REQ-522)."""
        if is_any_element(obj):
            items = [c for c in obj.children or () if not isinstance(c, str)]
            control = next((c for c in items if is_any_element(c) and c.qname == _W_CONTROL), None)
        else:
            # CT_PictureBase's one wildcard list, in document order (CR-012 section 12.15)
            items = list(getattr(obj, "any_and_any", None) or ())
            control = getattr(obj, "control", None)
        if control is not None:
            self._control(control, obj, para, state)
            return
        ole_class = _vml_classes()[3]
        for item in items:
            if isinstance(item, ole_class):
                # o:OLEObject, typed since CR-012 Phase C
                self._ole_object(obj, item.prog_id, item.id, item.type_value, para, state)
                return
            if is_any_element(item) and item.qname == _O_OLE_OBJECT:
                attributes = item.attributes or {}
                self._ole_object(
                    obj, attributes.get("ProgID"), attributes.get(_R_ID), attributes.get("Type"), para, state
                )
                return
            if is_any_element(item) and item.qname == _W_CONTROL:
                self._control(item, obj, para, state)
                return

    def _ole_object(
        self, obj: Any, prog_id: str | None, rel_id: str | None, ole_type: Any, para: _Paragraph, state: _RunState
    ) -> None:
        """An ``o:OLEObject``: described, then under ``embedded: true`` queued where the filter admits it."""
        link = getattr(ole_type, "value", ole_type) == "Link"
        part = None if link else self.trees.related(para.story.part, rel_id)
        kind = "control" if _is_activex(part) else "link" if link else "embed"
        package = type(part).__name__ == "EmbeddedPackagePart"
        ole1 = prog_id is not None and prog_id.lower().startswith("package") and _is_binary(part) and not package
        label, file_name, command = (ole10_names(part) if ole1 else None) or (None, None, None)
        described = TextObject(kind, rel_id, prog_id, part, label, file_name, command, obj)
        self._object_run(para, described, state)
        if not self.options.embedded or self.nested or not (package or ole1):
            return
        prefix = f"{para.address}/object:{para.objects}"
        para.objects += 1  # counts every object that would be read, declined or not: a decline moves no address
        if self._admitted(described, prefix):
            para.story.pending.append(_EmbeddedObject(part, prefix))

    def _control(self, control: Any, source: Any, para: _Paragraph, state: _RunState) -> None:
        """An ActiveX control: an object run with the control's part, which is never read (REQ-512)."""
        rel_id = (control.attributes or {}).get(_R_ID) if is_any_element(control) else control.id
        part = self.trees.related(para.story.part, rel_id)
        self._object_run(para, TextObject("control", rel_id, None, part, source=source), state)

    def _admitted(self, described: TextObject, prefix: str) -> bool:
        """Whether the host's filter lets an object be read (REQ-522); one that fails declines, ``content.not_read``."""
        admits = self.options.embedded_filter
        if admits is None:
            return True
        try:
            return bool(admits(described, prefix))
        except Exception:  # noqa: BLE001 - the host's code; the reading goes on, as for an image describer (REQ-514)
            self.not_read(prefix.rpartition("/")[0], described.part)
            return False

    def _object_run(self, para: _Paragraph, described: TextObject, state: _RunState) -> None:
        run = TextRun("OBJECT", "", state.revision)
        run.prog_id = described.prog_id
        run.object = described
        para.block.runs.append(run)

    def _image(
        self, nv: Any, part: Any, vml: bool, source: Any, para: _Paragraph, state: _RunState
    ) -> None:
        """A DrawingML picture, by its ``wp:docPr`` (or a nested picture's ``pic:cNvPr``)."""
        self._image_of(_nv_attr(nv, "descr"), _nv_attr(nv, "name"), _nv_attr(nv, "title"), _decorative(nv), vml, part, source, para, state)

    def _image_of(
        self,
        descr: str | None,
        name: str | None,
        title: str | None,
        decorative: bool,
        vml: bool,
        part: Any,
        source: Any,
        para: _Paragraph,
        state: _RunState,
    ) -> None:
        image = TextImage(descr, name, title, decorative, vml, part, source)
        run = TextRun("IMAGE", "", state.revision)
        run.image = image
        try:
            run.description = self.options.image_describer(image)
        except Exception:  # noqa: BLE001 - a describer's failure is a warning, not the reading's
            self.warn(TextWarning(TextWarning.IMAGE_NOT_DESCRIBED, para.block.address, part_name=_part_name(part)))
        run.placeholder = state.placeholder
        para.block.runs.append(run)

    def _blip_part(self, pic: Any, para: _Paragraph) -> Any:
        """A picture's image part: ``a:blip/@r:embed``'s, else its ``asvg:svgBlip``'s (an SVG with no PNG copy)."""
        embed, svg = _blip_ids(pic)
        part = self.trees.related(para.story.part, embed)
        return part if part is not None else self.trees.related(para.story.part, svg)

    def _island(self, node: Any, holder: list | None, para: _Paragraph) -> Any:
        """A wildcard ``w:txbxContent`` as a typed island, shared with the plan's listing (CR-010 section 3.5).

        Since CR-012 Phase C VML is typed, ``v:textbox``'s ``w:txbxContent``
        with it, so no parse of a corpus document reaches here: a text box is a
        wildcard only below a wildcard node (an element no class binds, a tree
        built in code). A branch's ``w:moveFrom`` or ``w:moveTo`` is read
        through :meth:`_typed_run_level`'s typed copy, which types the box too.
        """
        islands = self.context.islands
        island = islands.get(id(node))
        if island is None:
            from docx4j_py.model.revisions.islands import Island

            try:
                island = Island(node, holder if holder is not None else [])
            except ValueError:
                self.warn(TextWarning(TextWarning.CONTENT_NOT_READ, para.block.address, part_name=_part_name(para.story.part)))
                return None
            islands[id(node)] = island
        return island.typed

    # -- typing a wildcard ---------------------------------------------------------

    def _typed_block(self, node: Any) -> Any:
        """A wildcard paragraph, table or control in a block-level branch, parsed typed (no revision is planned in it).

        Since CR-012 Phase B no parse this package makes reaches here: in a
        branch, ``w:p`` is global, ``w:tbl`` one of docx4j's roots and ``w:sdt``
        bound by its container, so all three are typed
        (:func:`docx4j_py.runtime.branch_child_class`). It stays for a tree
        built in code, or parsed with a configuration that has no branch hook.
        """
        return self._typed_node(node, ("p", "tbl", "sdt"))

    def _typed_run_level(self, node: Any) -> Any:
        """A wildcard run, revision or control at paragraph level, parsed typed.

        Since CR-012 Phase B a branch's ``w:r``, ``w:ins`` and ``w:del`` (global)
        and ``w:hyperlink``, ``w:fldSimple``, ``w:smartTag`` and ``w:sdt`` (roots,
        or bound by the container) are typed by the parse. This is still
        reached by a branch's ``w:moveFrom`` and ``w:moveTo``, which are
        neither, and by a tree built in code or parsed without the branch hook.
        """
        return self._typed_node(node, ("r", "ins", "del", "moveFrom", "moveTo", "hyperlink", "sdt", "fldSimple", "smartTag"))

    def _typed_node(self, node: Any, locals_: tuple[str, ...]) -> Any:
        qname = node.qname
        if not isinstance(qname, str) or not qname.startswith(_W):
            return None
        local = qname[len(_W) :]
        if local not in locals_:
            return None
        found = self._typed.get(id(node))
        if found is not None:
            return found
        from lxml import etree

        from docx4j_py.model.revisions.islands import _to_lxml
        from docx4j_py.runtime import parser
        from docx4j_py.wml import el

        factory = getattr(el, local, None)
        if factory is None:
            return None
        try:
            cls = type(factory())
            data = etree.tostring(_to_lxml(node))
            typed = parser(lenient=True, skipped_report=True).from_bytes(data, cls)
        except Exception:  # noqa: BLE001 - read nothing rather than fail the reading
            return None
        self._typed[id(node)] = typed
        return typed

    # -- markup compatibility: REQ-307 ----------------------------------------------

    def _resolved_in(self, story: _Story, items: list) -> dict[int, Any] | None:
        """The elements a ``word``-mode load took out of this list, by index; None where it took none.

        docx4j ``Extractor.blocks`` over ``getResolvedAlternateContent()`` (its
        CR-051 section 11.2): each record's address is resolved once, in the
        part's tree, to the content list the element stood in, so that
        ``mce.branches_differ`` is raised in ``word`` mode where ``preserve``
        mode raises it. A record whose address no longer resolves (the tree was
        edited since) is passed by.
        """
        part = getattr(story, "part", None)
        records = getattr(part, "resolved_alternate_content", None)
        if not records:
            return None
        found = self._resolved.get(id(part))
        if found is None:
            found = self._resolved[id(part)] = _resolved_lists(part, records)
        return found.get(id(items))


    def _compare_taken_out(self, elements: list, prefix: str, index: int, story: _Story) -> None:
        """Each element a word-mode load took out at `index`, compared as it would be in preserve mode, at the address it has there."""
        for offset, element in enumerate(elements):
            self._compare_branches(element, f"{prefix}/{index + offset}", story)

    def _taken_out_past_the_end(self, story: _Story, items: list | None, prefix: str) -> None:
        """What a word-mode load took out at the end of `items`, or all it held: no item stands after it (CR-040)."""
        if items is None:
            return
        resolved = self._resolved_in(story, items)
        for index in sorted(resolved or ()):
            if index >= len(items):
                self._compare_taken_out(resolved[index], prefix, index, story)

    def _nothing_selected(self, ac: Any, address: str, story: _Story) -> None:
        """``mce.nothing_selected`` (REQ-305): Choices, none understood, and no Fallback. An element with no branch says nothing."""
        choices = mce_choices(ac)
        if choices:
            uris = dict.fromkeys(uri for choice in choices for uri in requires_namespaces(choice) if uri is not None)
            kind = TextWarning.MCE_NOTHING_SELECTED
            self.warn(TextWarning(kind, address, part_name=_part_name(story.part), detail=" ".join(uris)))

    def _compare_branches(self, ac: Any, address: str, story: _Story) -> None:
        """``mce.branches_differ`` (REQ-307): the selected branch and another both hold text, and they differ.

        A branch's text is every ``w:t``, ``m:t`` and ``a:t`` in it, in document
        order, in every view, hidden or not (WD 0.29, the user's ruling for
        core-ts CR-012), normalised as REQ-1201 normalises.
        """
        if not self.options.warnings:
            return
        selected = mce_branch(ac)
        if selected is None:
            self._nothing_selected(ac, address, story)
            return
        mine = _branch_text(mce_branch_content(selected))
        if not mine:
            return
        branches = [*mce_choices(ac)]
        fallback = mce_fallback(ac)
        if fallback is not None:
            branches.append(fallback)
        for other in branches:
            if other is selected:
                continue
            theirs = _branch_text(mce_branch_content(other))
            if theirs and theirs != mine:
                if is_any_element(selected):
                    is_choice = selected.qname == MC_CHOICE
                else:
                    is_choice = type(selected).__name__ == "AlternateContentChoice"
                label = f'mc:Choice Requires="{requires_of(selected)}"' if is_choice else "mc:Fallback"
                self.warn(TextWarning(TextWarning.MCE_BRANCHES_DIFFER, address, branch=label))
                return

    def not_read(self, anchor: str | None, part: Any) -> None:
        """Content that cannot be read contributes nothing and raises ``content.not_read`` (REQ-801)."""
        self.warn(TextWarning(TextWarning.CONTENT_NOT_READ, anchor, part_name=_part_name(part)))

    def _story_not_read(self, part: Any, anchor: str | None) -> None:
        """A story part that could not be read: ``content.not_read`` with its name (docx4j's ``storyContent``).

        The notes, the comments and the glossary at no address, a header or a
        footer at its prefix; the body is read. Before CR-027 each was passed
        over silently.
        """
        if self.trees.unreadable_error(part) is not None:
            self.not_read(anchor, part)

    def warn(self, warning: TextWarning) -> None:
        """A warning, kept once (REQ-801)."""
        key = (warning.kind, warning.address, warning.branch, warning.content_type, warning.part_name)
        if key in self._warned:
            return
        self._warned.add(key)
        self.warnings.append(warning)

    # -- headers and footers by section (REQ-502) ----------------------------------

    def _sections_with_headers(
        self, sections: list[Any], main_blocks: list[TextBlock], headers: bool, footers: bool, out: list[TextBlock]
    ) -> None:
        # the settings' w:evenAndOddHeaders, asked where a section has an even header or footer, which needs it
        settings = self._settings() if _even_reference(sections) else None
        even_and_odd = _on(getattr(settings, "even_and_odd_headers", None)) if settings is not None else False
        emitted: set[str] = set()
        last_header: dict[str, str] = {}
        last_footer: dict[str, str] = {}
        b = 0
        for s, sect_pr in enumerate(sections):
            title_pg = False
            if sect_pr is not None:
                for ref in sect_pr.header_reference_or_footer_reference or ():
                    kind = _v(getattr(ref, "type_value", None))
                    rel_id = getattr(ref, "id", None)
                    if kind is None or rel_id is None:
                        continue
                    (last_header if rtrees.name(ref) == "headerReference" else last_footer)[str(kind)] = rel_id
                title_pg = _on(sect_pr.title_pg)
            shown = (["first"] if title_pg else []) + ["default"] + (["even"] if even_and_odd else [])
            if headers:
                for kind in shown:
                    self._header_or_footer(last_header.get(kind), "HEADER", emitted, out)
            while b < len(main_blocks) and main_blocks[b].section <= s:
                out.append(main_blocks[b])
                b += 1
            if s == len(sections) - 1:
                out.extend(main_blocks[b:])
                b = len(main_blocks)
            if footers:
                for kind in shown:
                    self._header_or_footer(last_footer.get(kind), "FOOTER", emitted, out)

    def _header_or_footer(self, rel_id: str | None, kind: str, emitted: set[str], out: list[TextBlock]) -> None:
        if rel_id is None or rel_id in emitted:
            return
        emitted.add(rel_id)
        prefix = f"{self.root}{'header' if kind == 'HEADER' else 'footer'}:{rel_id}"
        found = self.trees.header_or_footer(rel_id)
        if found is None:
            self._story_not_read(self.trees.related(self.trees.main, rel_id), prefix)
            return
        part = found[0]
        story = _Story(kind, prefix, part, self.context.numbering_states.for_part(part))
        self.blocks(rtrees.block_items(found[1]), prefix, story, out)

    # -- notes (REQ-503) ---------------------------------------------------------------

    def _notes(self, note_type: str, out: list[TextBlock]) -> None:
        holder = self.trees.footnotes if note_type == "footnote" else self.trees.endnotes
        numbers = self.context.footnotes if note_type == "footnote" else self.context.endnotes
        if holder is None:
            self._story_not_read(getattr(self.trees.main, f"{note_type}s_part", None), None)
            return
        if not numbers:
            return
        part, tree = holder
        by_id = {str(note.id): note for note in getattr(tree, note_type, None) or () if note.id is not None}
        state = self.context.numbering_states.for_part(part)
        for note_id, number in numbers.items():
            note = by_id.get(note_id)
            if note is None:
                continue
            kind = _v(getattr(note, "type_value", None))
            if kind is not None and kind != "normal":
                continue
            prefix = f"{self.root}{note_type}:{note_id}"
            story = _Story("FOOTNOTE" if note_type == "footnote" else "ENDNOTE", prefix, part, state)
            story.note_type = note_type
            story.note_number = number
            story.note_id = note_id
            blocks: list[TextBlock] = []
            self.blocks(note.content, prefix, story, blocks)
            if not blocks:
                continue
            # the note is prefixed [n]: its own mark, or one added at its start
            if not any(r.kind == "NOTE_MARK" for b in blocks for r in b.runs):
                first = next((b for b in blocks if b.kind == "PARAGRAPH"), None)
                if first is not None:
                    mark = TextRun("NOTE_MARK")
                    mark.note_type = note_type
                    mark.note_number = number
                    mark.note_id = note_id
                    first.runs.insert(0, mark)
            for b in blocks:
                if b.note_type is None:
                    b.note_type = note_type
                    b.note_number = number
                    b.note_id = note_id
            out.extend(blocks)

    # -- comments (REQ-504) ---------------------------------------------------------------

    def _comments(self, out: dict[str, TextComment]) -> None:
        holder = self.trees.comments
        if holder is None:
            self._story_not_read(getattr(self.trees.main, "comments_part", None), None)
            return
        part, tree = holder
        extended: dict[str, Any] = {}
        ex_tree = self.trees.comments_extended
        for ex in getattr(ex_tree, "comment_ex", None) or ():
            if ex.para_id:
                extended[str(ex.para_id).upper()] = ex
        dates_utc = _comment_dates_utc(self.trees.main, part, tree)
        by_para_id: dict[str, str] = {}
        anchored = self.trees.anchored_comments()
        state = self.context.numbering_states.for_part(part)
        for c in getattr(tree, "comment", None) or ():
            if self.plan is not None and self.plan.removes_comment(c.id):
                continue
            comment_id = "" if c.id is None else str(c.id)
            # a comment with no anchor in the document is none of its text: Word drops it on save (REQ-504)
            if comment_id not in anchored:
                continue
            comment = TextComment(comment_id, author=c.author, initials=c.initials)
            prefix = f"{self.root}comment:{comment_id}"
            self.blocks(c.content, prefix, _Story("COMMENT", prefix, part, state), comment.blocks)
            para_id = _last_para_id(c.content)
            # REQ-702: w:date as the author's clock, the offset where the last paragraph's dateUtc gives it
            date_utc = dates_utc.get(para_id.upper()) if para_id is not None else None
            comment.date = revision_dates.text(c.date, date_utc)
            if para_id is not None:
                by_para_id[para_id.upper()] = comment_id
                ex = extended.get(para_id.upper())
                if ex is not None:
                    comment.resolved = on_off(ex.done, default=False)
                    comment.parent_id = ex.para_id_parent
            out[comment_id] = comment
        for comment in out.values():
            if comment.parent_id is None:
                continue
            parent = by_para_id.get(str(comment.parent_id).upper())
            comment.parent_id = parent
            if parent is not None and parent in out:
                out[parent].replies.append(comment)

    # -- the view ---------------------------------------------------------------

    def removes(self, item: Any) -> bool:
        """Whether the view removes a list member (never in markup, nor on a resolved copy).

        With no package, a run-level revision of the other view's kind. And
        what is passed over for now (:attr:`_passed_over`), in every view.
        """
        if self._passed_over and id(item) in self._passed_over:
            return True
        if self.plan is not None:
            return self.plan.removes(item)
        if self.planless and self.view != "markup":
            revision = rtrees.revision_of(item)
            if revision is not None:
                inserted = revision in (rtrees.Revision.INS, rtrees.Revision.MOVE_TO)
                return inserted != (self.view == "accepted")
        return False

    def unwraps(self, item: Any) -> bool:
        """Whether the view takes a content control away and leaves its content (an inserted one, rejected)."""
        return self.plan is not None and self.plan.unwraps(item)

    def _joins_next(self, p: Any) -> bool:
        return self.plan is not None and self.plan.removes_mark(p)

    def _p_pr_of(self, p: Any) -> Any:
        """A paragraph's properties in the view: its own, or what the plan gives one whose mark is gone with no paragraph next.

        docx4j ``Extractor.viewPPr`` (``29dbf5964``; CR-010 section 13), read
        here wherever the walk reads the last paragraph's properties: its
        style and paragraph properties, as docx4j's, and its mark's hidden
        flag, its list count and its section break, so that each is the
        resolved copy's. In the ``original`` view a paragraph's own are what a
        tracked change of them recorded (WD REQ-408), with no plan too.
        """
        if self.plan is not None:
            return self.plan.paragraph_properties_of(p)
        p_pr = getattr(p, "p_pr", None)
        return rejected_p_pr(p_pr, None) if self.planless and self.view == "original" else p_pr

    def _r_pr_of(self, r: Any) -> Any:
        """A run's formatting in the view: its own, or in the ``original`` view what a tracked change of it recorded.

        docx4j ``Extractor.viewRPr`` (``0a0b8e703``; WD REQ-408).
        """
        if self.plan is not None:
            return self.plan.run_properties_of(r)
        return rejected_r_pr(r.r_pr) if self.planless and self.view == "original" else r.r_pr

    def _language_of(self, r: Any, para: _Paragraph) -> str | None:
        """The language in effect on a run, its own, its styles' or the document's defaults', or None. core-ts ``runLanguage``."""
        from docx4j_py.model.fonts.run_font_selector import run_locale

        r_pr = None if r is None else self._r_pr_of(r)
        return run_locale(r_pr) or run_locale(self._style_rpr_of(_r_style(r_pr), para.p_style, para.cell))

    # -- hidden text (REQ-507) and formatting ----------------------------------------

    def _cell_of(self, p: Any, story: _Story) -> Any:
        """A paragraph's place in its story's table, for the resolver (CR-008), or None where that changes nothing."""
        return None if story.cell is None else story.cell.of(self._p_pr_of(p))

    def _style_rpr_of(self, r_style: str | None, p_style: str | None, cell: Any = None) -> Any:
        """The effective run properties of a paragraph style and a character style, in a cell or not, cached.

        None without styles. `cell` is the paragraph's place in a table
        (:meth:`_cell_of`), whose style is a level beneath the paragraph's
        (docx4j ``Extractor.styleRPr`` since 17.3.8, ``99112e16c``).
        """
        if self.resolver is None:
            return None
        key = (p_style, r_style, None if cell is None else cell.key)
        if key in self._style_rpr:
            return self._style_rpr[key]
        effective = None
        try:
            from docx4j_py import wml

            r_pr = wml.RPr(r_style=wml.RStyle(val=r_style)) if r_style is not None else None
            pp = wml.PPr(p_style=wml.CtPprBasePStyle(val=p_style)) if p_style is not None else None
            effective = self.resolver.get_effective_rpr(r_pr, pp, cell)
        except Exception:  # noqa: BLE001 - not resolved
            effective = None
        self._style_rpr[key] = effective
        return effective

    def _is_hidden_mark(self, p_pr: Any, cell: Any = None) -> bool:
        """Whether the paragraph mark is hidden: its own ``w:vanish``, else its styles', its table's too in a cell. Cached."""
        mark = getattr(p_pr, "r_pr", None) if p_pr is not None else None
        own = getattr(mark, "vanish", None) if mark is not None else None
        if own is not None:
            return _on(own)
        if self.resolver is None:
            return False
        p_style = _v(getattr(getattr(p_pr, "p_style", None), "val", None)) if p_pr is not None else None
        r_style = _v(getattr(getattr(mark, "r_style", None), "val", None)) if mark is not None else None
        key = ("mark", p_style, r_style, None if cell is None else cell.key)
        found = self._style_rpr.get(key)
        if found is None:
            try:
                from docx4j_py import wml

                pp = wml.PPr(
                    p_style=wml.CtPprBasePStyle(val=p_style) if p_style is not None else None,
                    r_pr=wml.ParaRPr(r_style=wml.RStyle(val=r_style)) if r_style is not None else None,
                )
                found = _on(getattr(self.resolver.get_effective_paragraph_mark_rpr(pp, cell), "vanish", None))
            except Exception:  # noqa: BLE001 - not resolved
                found = False
            self._style_rpr[key] = found
        return found

    # -- bound values (REQ-509) -----------------------------------------------------------

    def _values(self) -> Any:
        if self._bound_values is None:
            from docx4j_py.model.text.bound_values import BoundValues

            self._bound_values = BoundValues(self.trees.package)
        return self._bound_values

    def _bound(self, sdt: Any, address: str) -> str | None:
        """What Word shows for a control's bound value, where its binding resolves and it shows one as text.

        docx4j ``Extractor.bound``: not where the value is empty and the control
        shows its placeholder, nor under ``bindings: surface``. None to read
        the surface. Raises ``sdt.binding_differs`` where the two differ, and
        does no more than that where the control is round more than one value's
        place, a row, several cells, a nested table or other controls: Word
        repairs the file and keeps the value alone, which
        ``LoadOptions(repair="word")`` reads (CR-049 sections 13 and 15). The
        controls in it are read by their own values.

        A ``w15:dataBinding``'s value, in a control of no type, is a document
        (:meth:`_bound_document`) or plain text, which Word shows
        (``cr014-nc``, ``w15-alone``).
        """
        from docx4j_py.model.customxml.places import shape_of
        from docx4j_py.model.text.bound_values import (
            FLAT_OPC_NS,
            document_binding,
            text_binding,
        )

        pr = getattr(sdt, "sdt_pr", None)
        if self.trees.document is None or pr is None:
            return None
        repaired = self._repaired_controls.get(id(sdt))
        if repaired is not None and repaired.differs:
            self.warn(TextWarning(TextWarning.SDT_BINDING_DIFFERS, address))
        binding = text_binding(pr) or document_binding(pr)
        if binding is None:
            return None
        value = self._values().value(binding, self._repeated)
        if value is None or FLAT_OPC_NS in value and text_binding(pr) is None:
            return None
        value = self._values().shown(pr, value)
        if value is None:
            return None
        if self._repeated:
            self._character_budget -= len(value)
        placeholder = self._showing_placeholder(sdt)
        if not value and placeholder:
            return None
        surface = None if placeholder else self._surface_text(sdt)
        if value != surface and (repaired is None or not repaired.differs):
            self.warn(TextWarning(TextWarning.SDT_BINDING_DIFFERS, address))
        return value if self.options.bindings != "surface" and shape_of(sdt) is None else None

    def _bound_block(self, sdt: Any, address: str, story: _Story, sink: list[TextBlock], state: _RunState) -> bool:
        """What a bound block-level control shows, read in place of its content; False where that is its surface.

        A value is one paragraph, the control's first, whose style and
        numbering it keeps. Round a table of one cell it is that cell, which is
        what Word shows (CR-049 section 7.3; docx4j reads a paragraph). A
        document is its blocks.
        """
        items = rtrees.block_items(sdt) or []
        value = self._bound(sdt, address)
        if value is None:
            blocks = self._bound_document(sdt, address, story)
            if blocks is None:
                return False
            section = len(story.sections) if story.sections is not None else 0
            for block in blocks:
                block.section = section
            sink.extend(blocks)
            self._flush_outside_table(story, sink)
            return True
        stood = [(i, item) for i, item in enumerate(items) if not isinstance(item, str) and not self.removes(item)]
        table = next((found for found in stood if isinstance(found[1], rtrees.cls("Tbl"))), None)
        if table is not None and not any(isinstance(item, rtrees.cls("P")) for _i, item in stood):
            index, tbl = table
            if any(self._members(row.content, rtrees.cls("Tc")) for row in self._members(tbl.content, rtrees.cls("Tr"))):
                self._bound_cell = value
                try:
                    self._table(tbl, f"{address}/{index}", story, sink, state)
                finally:
                    self._bound_cell = None
                return True
        self._bound_paragraph(items, value, address, False, story, sink, state)
        return True

    def _bound_paragraph(
        self, items: list, value: str, address: str, in_cell: bool, story: _Story, sink: list[TextBlock], state: _RunState
    ) -> None:
        """A block or cell control's bound value as one paragraph, with the properties of the content's first. docx4j ``boundParagraph``.

        `address` is the control's, for a block-level one, and the paragraph's
        too; a cell's, whose paragraph has its own under it.
        """
        for i, item in enumerate(items):
            if isinstance(item, rtrees.cls("P")) and not self.removes(item):
                self._paragraph([item], [f"{address}/{i}" if in_cell else address], story, sink, state, value)
                return
        block = paragraph_block(story.kind, address, value)
        block.section = len(story.sections) if story.sections is not None else 0
        sink.append(block)
        self._flush_outside_table(story, sink)

    def _bound_document(self, sdt: Any, address: str, story: _Story) -> list[TextBlock] | None:
        """The blocks of the document a rich-text control bound by ``w15:dataBinding`` shows, or None to read its surface.

        Its node holds a flat OPC package, whose content Word shows in place of
        the control's (docx4j's round ``delcount-w2``, sm2). Read one level
        down, as an ``altChunk`` is, at ``.../binding:0/...``; none in a
        document that is itself one level down.
        """
        from docx4j_py.model.text.bound_values import FLAT_OPC_NS, document_binding

        pr = getattr(sdt, "sdt_pr", None)
        if self.trees.document is None or pr is None or self.nested:
            return None
        binding = document_binding(pr)
        value = self._values().value(binding, self._repeated) if binding is not None else None
        if not value or FLAT_OPC_NS not in value:
            return None
        if len(value) > self._character_budget:
            logger.warning("Too much bound rich text to read: the control at %s is read as stored", address)
            return None
        self._character_budget -= len(value)
        from docx4j_py.model.text.embedded import bound_blocks

        blocks = bound_blocks(self, value, story.kind, f"{address}/binding:0", self._values().part_of(binding))
        if blocks is None:
            return None
        surface = None if self._showing_placeholder(sdt) else self._surface_text(sdt)
        if _text_of(blocks) != surface:
            self.warn(TextWarning(TextWarning.SDT_BINDING_DIFFERS, address))
        return None if self.options.bindings == "surface" else blocks

    def _bound_runs(self, sdt: Any, para: _Paragraph, state: _RunState) -> bool:
        """A run-level control's document read into its paragraph: Word stores it as one paragraph; False to read its surface."""
        blocks = self._bound_document(sdt, para.block.address, para.story)
        if blocks is None or len(blocks) != 1 or blocks[0].kind != "PARAGRAPH":
            return False
        saved = para.format, para.link
        try:
            for run in blocks[0].runs:
                if run.kind == "TEXT":
                    para.format = run
                    para.link = run.link or saved[1]
                    self._text(para, run.text, run.hidden, state.with_placeholder() if run.placeholder else state)
        finally:
            para.format, para.link = saved
        return True

    def _members(self, items: list | None, kind: type) -> list[Any]:
        """The rows of a table, or the cells of a row, in order, those in a control or a branch too; not a nested table's."""
        out: list[Any] = []
        for item in items or ():
            if isinstance(item, str) or self.removes(item):
                continue
            if isinstance(item, kind):
                out.append(item)
            elif not isinstance(item, (rtrees.cls("Tr"), rtrees.cls("Tc"), rtrees.cls("P"), rtrees.cls("Tbl"))):
                out.extend(self._members(rtrees.block_items(item), kind))
        return out

    def _repeated_items(self, sdt: Any, address: str, read: Callable[[list], None]) -> bool:
        """A repeating section's items as Word shows them, one for each node its binding selects (REQ-509).

        docx4j ``Extractor.repeated``. An item the document stores is read as
        it is, its bindings being for its node already; for a node it stores
        none for, the first is read again, its bindings within that node, at
        the first's address; an item past the last node isn't read (Word leaves
        it out: docx4j's round ``delcount-w2``, sm1). False, and nothing read,
        for any other control, a binding that doesn't resolve, one that selects
        no node (Word leaves the items it has), as many items as nodes, and
        ``bindings: surface``.
        """
        from docx4j_py.model.text.bound_values import RepeatedItem, repeat_base
        from docx4j_py.wml.sdt import sdt_property

        pr = getattr(sdt, "sdt_pr", None)
        if self.trees.document is None or pr is None or sdt_property(pr, "repeatingSection") is None:
            return False
        binding = sdt_property(pr, "dataBinding")
        content = rtrees.block_items(sdt)
        if binding is None or not content or not getattr(binding, "xpath", None):
            return False
        base = repeat_base(binding.xpath)
        nodes = self._values().nodes(binding, self._repeated, base)
        if not nodes or isinstance(nodes[0], (str, bool, float)):
            return False
        items = [
            item
            for item in content
            if _local(item) == "sdt"
            and not self.removes(item)
            and sdt_property(getattr(item, "sdt_pr", None), "repeatingSectionItem") is not None
        ]
        if not items or len(items) == len(nodes):
            return False
        self.warn(TextWarning(TextWarning.SDT_BINDING_DIFFERS, address))
        if self.options.bindings == "surface":
            return False
        self._read_without(items[len(nodes) :], content, read)
        if len(items) >= len(nodes):
            return True
        first = items[0]
        others = [item for item in content if item is not first]
        size = _size_of(first) + len(content)
        characters = len(self._surface_text(first))
        root = self._values().root(binding)
        for n in range(len(items), len(nodes)):
            self._repeat_budget -= size
            self._character_budget -= characters
            if self._repeat_budget < 0 or self._character_budget < 0:
                logger.warning("Too many repeated items to read: those after node %d of %s are left out", n, base)
                break
            self._repeated.append(RepeatedItem(base, root, nodes[n]))
            try:
                self._read_without(others, content, read)
            finally:
                self._repeated.pop()
        return True

    def _read_without(self, members: list, content: list, read: Callable[[list], None]) -> None:
        """Reads a list with these members passed over, each other one at the address it has there."""
        added = {id(member) for member in members} - self._passed_over
        self._passed_over |= added
        try:
            read(content)
        finally:
            self._passed_over -= added

    def _surface_text(self, sdt: Any) -> str:
        """A control's surface in the view: its ``w:t``, tabs and breaks, what the view removes left out."""
        out: list[str] = []
        content = getattr(sdt, "sdt_content", None)

        def visit(node: Any) -> None:
            for _qname, child in iter_children(node, mce="resolve", wildcards=True):
                if isinstance(child, str) or self.removes(child):
                    continue
                name = _local(child)
                if name == "t":
                    value = child.text if is_any_element(child) else getattr(child, "value", None)
                    if value:
                        out.append(value)
                elif name == "tab":
                    out.append("\t")
                elif name in ("br", "cr"):
                    out.append("\n")
                elif name == "sym":
                    out.append(_symbol(child))  # a check box's, in a symbol font
                elif name == "symEx":
                    out.append(symex_text(child) or "")
                if name != "instrText":
                    visit(child)

        if content is not None:
            visit(content)
        return "".join(out)

    def _showing_placeholder(self, sdt: Any) -> bool:
        from docx4j_py.wml.sdt import sdt_property

        try:
            flag = sdt_property(getattr(sdt, "sdt_pr", None), "showingPlcHdr", W_NS)
        except Exception:  # noqa: BLE001 - a control read as not showing its placeholder
            return False
        return flag is not None and _on(flag)


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------


def _holds_several(items: list, cell: type) -> bool:
    """Whether these rows, cells or tables hold more than one cell of their own, in a control or a branch or not.

    Whatever the view leaves out: Word repairs the file for what is there. A
    table inside a cell isn't looked into.
    """

    def cells(items: list | None, *, top: bool) -> Iterator[Any]:
        for item in items or ():
            if isinstance(item, cell):
                yield item
            elif isinstance(item, rtrees.cls("Tr")) or (top and isinstance(item, rtrees.cls("Tbl"))):
                yield from cells(item.content, top=False)
            elif not isinstance(item, (str, rtrees.cls("P"), rtrees.cls("Tbl"))):
                yield from cells(rtrees.block_items(item), top=False)

    found = cells(items, top=True)
    return next(found, None) is not None and next(found, None) is not None


def _symbol(item: Any) -> str:
    """A ``w:sym``'s character, or nothing where it names none."""
    code = _attr(item, "char")
    if isinstance(code, str) and re.fullmatch(r"[0-9A-Fa-f]{1,6}", code):
        point = int(code, 16)
        if point <= 0x10FFFF and not 0xD800 <= point <= 0xDFFF:
            return chr(point)
    return ""


def _text_of(blocks: list[TextBlock]) -> str:
    """The text of these blocks, a table's cells' too, with nothing between: what :meth:`Extractor._surface_text` compares with."""
    out: list[str] = []
    for block in blocks:
        out.extend(run.text for run in block.runs if run.kind == "TEXT")
        out.extend(_text_of(cell.blocks) for row in block.rows for cell in row.cells)
    return "".join(out)


def _size_of(node: Any) -> int:
    """How many objects a reading of `node` meets."""
    return 1 + sum(1 if isinstance(child, str) else _size_of(child) for _qname, child in iter_children(node, mce="resolve", wildcards=True))


def _part_name(part: Any) -> str | None:
    name = getattr(part, "part_name", None)
    return None if name is None else str(name)


def _holder_of(typed: Any, child: Any) -> list | None:
    """The list of a typed node that holds a wildcard child (its ``any_element`` field, usually)."""
    import dataclasses

    for f in dataclasses.fields(typed):
        found = getattr(typed, f.name, None)
        if isinstance(found, list) and any(item is child for item in found):
            return found
    return None


_DRAWING_CLASSES: tuple[type, type, type, type, type] | None = None


def _drawing_classes() -> tuple[type, type, type, type, type]:
    """``wp:inline``, ``wp:anchor``, ``pic:pic``, ``w:object`` and ``w:control``'s classes, imported on first use."""
    global _DRAWING_CLASSES
    if _DRAWING_CLASSES is None:
        from docx4j_py.dml.picture import Pic
        from docx4j_py.dml.wordprocessing_drawing import Anchor, Inline
        from docx4j_py.wml import CTControl, CTObject

        _DRAWING_CLASSES = (Inline, Anchor, Pic, CTObject, CTControl)
    return _DRAWING_CLASSES


_VML_CLASSES: tuple[type, type, type, type] | None = None


def _vml_classes() -> tuple[type, type, type, type]:
    """``v:shape``, ``v:textpath``, ``v:imagedata`` and ``o:OLEObject``'s classes (CR-012 Phase C), imported on first use."""
    global _VML_CLASSES
    if _VML_CLASSES is None:
        from docx4j_py.vml.main import CTImageData, CTShape, CTTextPath
        from docx4j_py.vml.officedrawing import CTOLEObject

        _VML_CLASSES = (CTShape, CTTextPath, CTImageData, CTOLEObject)
    return _VML_CLASSES


def _wild_child(node: Any, qname: str) -> Any:
    """A wildcard's first child of a name, or None."""
    if node is None or not is_any_element(node):
        return None
    for child in node.children or ():
        if not isinstance(child, str) and is_any_element(child) and child.qname == qname:
            return child
    return None


def _drawing_doc_pr(anchor: Any) -> Any:
    """A ``wp:inline``'s or ``wp:anchor``'s ``wp:docPr``, typed or a wildcard."""
    if is_any_element(anchor):
        return _wild_child(anchor, _WP_DOC_PR)
    return getattr(anchor, "doc_pr", None)


def _graphic_data(anchor: Any) -> list | None:
    """The content of a ``wp:inline``'s or ``wp:anchor``'s ``a:graphicData``, or None."""
    if is_any_element(anchor):
        data = _wild_child(_wild_child(anchor, _A_GRAPHIC), _A_GRAPHIC_DATA)
        return None if data is None else list(data.children or ())
    graphic = getattr(anchor, "graphic", None)
    data = getattr(graphic, "graphic_data", None) if graphic is not None else None
    return None if data is None else list(data.any_element or ())


def _graphic_kind(item: Any) -> str | None:
    """What an item of ``a:graphicData`` is: ``chart``, ``chartex``, ``smartart``, ``picture``; None for a shape.

    By the element's name, a wildcard's or a typed one's: ``a:graphicData``'s
    content is a lax wildcard, so a typed item is named as the serialiser
    names it (:func:`docx4j_py.child.wildcard_child_name`). Before CR-012
    Phase B a ``cx:chart`` was met only as a wildcard, inside a kept
    ``mc:Choice``'s wildcard ``w:drawing``; now that drawing is typed, and so
    is the chart in it.
    """
    qname = item.qname if is_any_element(item) else wildcard_child_name(item)
    if qname == _C_CHART:
        return "chart"
    if qname == _CX_CHART:
        return "chartex"
    if qname == _DGM_REL_IDS:
        return "smartart"
    if qname == _PIC:
        return "picture"
    if is_any_element(item):
        return None
    name = type(item).__name__
    module = type(item).__module__
    if name == "RelIds" and module.endswith("diagram"):
        return "smartart"
    if name == "Pic":
        return "picture"
    if name == "Chart" and module.endswith(".chart"):
        return "chart"
    return None


def _nv_attr(nv: Any, name: str) -> str | None:
    """An attribute of ``wp:docPr`` or ``pic:cNvPr``, typed or a wildcard."""
    if nv is None:
        return None
    if is_any_element(nv):
        return (nv.attributes or {}).get(name)
    return getattr(nv, name, None)


def _extensions(ext_lst: Any) -> list[tuple[str, list]]:
    """An ``a:extLst``'s extensions as (uri, content), typed or a wildcard."""
    if ext_lst is None:
        return []
    out = []
    if is_any_element(ext_lst):
        for ext in ext_lst.children or ():
            if not isinstance(ext, str) and is_any_element(ext) and ext.qname == _A_EXT:
                out.append(((ext.attributes or {}).get("uri") or "", [c for c in ext.children or () if not isinstance(c, str)]))
        return out
    for ext in getattr(ext_lst, "ext", None) or ():
        content = getattr(ext, "any_element", None)
        items = content if isinstance(content, list) else ([] if content is None else [content])
        out.append((getattr(ext, "uri", None) or "", items))
    return out


def _decorative(nv: Any) -> bool:
    """``adec:decorative val="1"`` among ``wp:docPr``'s extensions."""
    if nv is None:
        return False
    ext_lst = _wild_child(nv, _A_EXT_LST) if is_any_element(nv) else getattr(nv, "ext_lst", None)
    for uri, items in _extensions(ext_lst):
        if uri.upper() != DECORATIVE_EXT:
            continue
        for item in items:
            val = (item.attributes or {}).get("val") if is_any_element(item) else getattr(item, "val", None)
            if xsd_boolean(val, default=False):
                return True
    return False


def _blip_ids(pic: Any) -> tuple[str | None, str | None]:
    """A picture's ``a:blip/@r:embed`` and its ``asvg:svgBlip/@r:embed``."""
    if is_any_element(pic):
        blip = _wild_child(_wild_child(pic, _PIC_BLIP_FILL), _A_BLIP)
        if blip is None:
            return None, None
        embed = (blip.attributes or {}).get(_R_EMBED)
        ext_lst = _wild_child(blip, _A_EXT_LST)
    else:
        fill = getattr(pic, "blip_fill", None)
        blip = getattr(fill, "blip", None) if fill is not None else None
        if blip is None:
            return None, None
        embed = getattr(blip, "embed", None)
        ext_lst = getattr(blip, "ext_lst", None)
    svg = None
    for uri, items in _extensions(ext_lst):
        if uri.upper() != SVG_BLIP_EXTENSION:
            continue
        for item in items:
            found = (item.attributes or {}).get(_R_EMBED) if is_any_element(item) else getattr(item, "embed", None)
            if found:
                svg = found
                break
    return embed, svg


def _is_marker(item: Any) -> bool:
    """A range marker, bookmark, permission or proofing mark: a join passes over it."""
    local = rtrees.name(item) if not isinstance(item, str) else ""
    return local.endswith(("RangeStart", "RangeEnd")) or local in (
        "bookmarkStart",
        "bookmarkEnd",
        "permStart",
        "permEnd",
        "proofErr",
    )


def _r_style(r_pr: Any) -> str | None:
    if r_pr is None or r_pr.r_style is None:
        return None
    return _v(r_pr.r_style.val)


def _on_of(own: Any, styles: Any, name: str) -> bool:
    """An on/off property: the run's own where it has one, else its styles'."""
    flag = getattr(own, name, None) if own is not None else None
    if flag is not None:
        return _on(flag)
    return _on(getattr(styles, name, None)) if styles is not None else False


def _ascii_font(r_pr: Any) -> str | None:
    fonts = getattr(r_pr, "r_fonts", None) if r_pr is not None else None
    return getattr(fonts, "ascii", None) if fonts is not None else None


def _twips(value: Any) -> int | None:
    """A twips attribute as Word reads it (CR-021): ``"720.5"`` is 720; absent or refused, None."""
    return integer(value)


def _mark_revisions(p: Any) -> int:
    p_pr = getattr(p, "p_pr", None)
    r_pr = getattr(p_pr, "r_pr", None) if p_pr is not None else None
    if r_pr is None:
        return 0
    return sum(1 for name in ("ins", "del_value", "move_from", "move_to") if getattr(r_pr, name, None) is not None)


#: How a bullet that is one only in its font, or a picture, is written (REQ-510).
_BULLET = "\u2022"

#: The fonts whose characters are pictures, whatever their code points.
_BULLET_FONTS = frozenset({"symbol", "webdings", "wingdings", "wingdings 2", "wingdings 3"})


def _list_label(result: Any) -> str | None:
    """A paragraph's list label and what follows it (REQ-510). docx4j ``Extractor.listLabel``.

    None for none, and for a level with no text and no picture. The level is
    the ``w:num``'s own where it overrides one, which replaces the abstract
    definition's.
    """
    if result is None:
        return None
    level = result.level
    lvl = result.lvl if level is None or level.override_lvl is None else level.override_lvl
    label = _BULLET if _is_font_bullet(result, lvl) else result.num_string
    if not label:
        return None
    suff = _v(getattr(getattr(lvl, "suff", None), "val", None))
    return label + (" " if suff == "space" else "" if suff == "nothing" else "\t")


def _is_font_bullet(result: Any, lvl: Any) -> bool:
    """Whether a level's bullet is one only in its font, or a picture. docx4j ``Extractor.isFontBullet``.

    A private-use character, a character of a symbol font, the ``o`` in Courier
    New of Word's second level, a ``w:lvlPicBulletId``. One that is ordinary
    text (a dash, a box) is written as it stands.
    """
    if getattr(lvl, "lvl_pic_bullet_id", None) is not None:
        return True
    label = result.num_string
    if not result.is_bullet or not label:
        return False
    if any(unicodedata.category(c) == "Co" for c in label):
        return True
    fonts = getattr(getattr(lvl, "r_pr", None), "r_fonts", None)
    font = None if fonts is None else fonts.ascii if fonts.ascii is not None else fonts.h_ansi
    if font is None:
        return False
    font = font.strip().lower()
    return font in _BULLET_FONTS or (label == "o" and font == "courier new")


def _first_run(items: list | None) -> Any:
    """The first ``w:r`` among run-level items, in a holder too: the run whose formatting a ``w:fldSimple``'s result has; or None."""
    for item in items or ():
        if isinstance(item, rtrees.cls("R")):
            return item
        if (found := _first_run(rtrees.run_items(item))) is not None:
            return found
    return None


def _in_code(story: _Story) -> bool:
    return any(not f.separated for f in story.fields)


def _section_of(story: _Story) -> int | None:
    """The section (from 1) the main story's walk is in, or None in another story (``SECTION`` keeps its cached result).

    docx4j ``Extractor.sectionOf``: the sections the walk has ended, plus one.
    """
    return None if story.sections is None else len(story.sections) + 1


def _suppressed(story: _Story) -> bool:
    """Inside the cached result of a field whose result was computed (REQ-506), or a table of contents left out.

    Nothing there is read: text, note and comment references, pictures, page
    markers, field codes and nested fields alike.
    """
    return any(f.toc or f.computed is not None for f in story.fields)


#: What Word's update writes in a FORMTEXT with no default text: five en spaces (measured).
EMPTY_FORM_FIELD = "\u2002" * 5


def _written(item: Any, field_name: str, attribute: str) -> bool:
    """An on/off attribute as Word reads it (CR-018), its schema default when absent (``w:fldLock``: off, docx4j #697).

    A typed element reads through :func:`~docx4j_py.model.values.effective`; a
    wildcard one, which has no schema behind it here, reads absence as off.
    """
    if is_any_element(item):
        return on_off((item.attributes or {}).get(f"{_W}{attribute}"), default=False)
    return on_off(effective(item, field_name))


def _ff_data(fld_char: Any) -> Any:
    """A ``w:fldChar``'s ``w:ffData``, or None."""
    if is_any_element(fld_char):
        return None
    found = getattr(fld_char, "fld_data_or_ff_data_or_numbering_change", None)
    for item in found if isinstance(found, list) else (found,):
        if type(item).__name__ == "CTFFData":
            return item
    return None


def _in_toc(story: _Story) -> bool:
    return any(f.toc for f in story.fields)


def is_toc_field(instr: str) -> bool:
    """A TOC field's instruction: a table of contents, of figures (``\\c``), of anything it collects."""
    tokens = field_tokens(instr)
    return bool(tokens) and tokens[0].upper() == "TOC"


def _remove_field_code(f: _Field, para: _Paragraph) -> None:
    """A table of contents' code, shown under ``field_codes`` until it was known to be one, taken out again."""
    if f.floor_paragraph is not None:
        f.floor_paragraph.merge_floor = f.previous_floor
    if f.code_block is not None:
        runs = f.code_block.runs
        start = min(f.code_start, len(runs))
        runs[start:] = [r for r in runs[start:] if r.kind != "FIELD_CODE"]
    if para.block is not f.code_block:
        para.block.runs[:] = [r for r in para.block.runs if r.kind != "FIELD_CODE"]


def _link_of(para: _Paragraph) -> str | None:
    if para.link is not None:
        return para.link
    for f in para.story.fields:
        if f.separated and f.link is not None:
            return f.link
    return None


_JAVA_WHITESPACE = re.compile(r"[\t\n\x0b\f\r\x1c-\x1f   -  -    　]")


def field_tokens(instr: str | None) -> list[str]:
    """A field instruction's words: a quoted argument is one, its quotes removed and ``\\\\`` and ``\\"`` unescaped."""
    tokens: list[str] = []
    if not instr:
        return tokens
    i, n = 0, len(instr)
    while i < n:
        c = instr[i]
        if _JAVA_WHITESPACE.match(c):
            i += 1
        elif c == '"':
            out = []
            i += 1
            while i < n and instr[i] != '"':
                d = instr[i]
                if d == "\\" and i + 1 < n and instr[i + 1] in ('\\', '"'):
                    i += 1
                    d = instr[i]
                out.append(d)
                i += 1
            i += 1
            tokens.append("".join(out))
        else:
            j = i
            while j < n and not _JAVA_WHITESPACE.match(instr[j]) and instr[j] != '"':
                j += 1
            tokens.append(instr[i:j])
            i = j
    return tokens


def field_hyperlink_target(instr: str) -> str | None:
    """A HYPERLINK field's target (REQ-703): its address, and ``#`` and its ``\\l`` bookmark; None for any other."""
    tokens = field_tokens(instr)
    if not tokens or tokens[0].upper() != "HYPERLINK":
        return None
    address: str | None = None
    bookmark: str | None = None
    i = 1
    while i < len(tokens):
        t = tokens[i]
        if len(t) == 2 and t[0] == "\\":
            switch = t[1].lower()
            if switch in ("l", "o", "t") and i + 1 < len(tokens):
                i += 1
                if switch == "l":
                    bookmark = tokens[i]
        elif address is None:
            address = t
        i += 1
    address = address or None
    bookmark = bookmark or None
    if bookmark is not None:
        return f"#{bookmark}" if address is None else f"{address}#{bookmark}"
    return address


def _branch_text(branch: list) -> str:
    """A branch's text (``w:t``, ``m:t``, ``a:t``, and a ``w16se:symEx``'s character since WD 0.104), normalised as
    REQ-1201 normalises. docx4j ``normalized``."""
    out: list[str] = []
    wanted = {f"{_W}t", f"{{{_MATH_NS}}}t", f"{{{_A_NS}}}t"}

    def enter(node: Any) -> bool:
        character = symex_text(node)
        if character is not None:
            out.append(character)
            return True
        if is_any_element(node):
            if node.qname in wanted and node.text:
                out.append(node.text)
            return True
        local = rtrees.name(node)
        cls = type(node).__name__
        if local == "t" or cls == "CTText":
            value = getattr(node, "value", None)
            if isinstance(value, str):
                out.append(value)
        elif cls == "CTRegularTextRun":
            value = getattr(node, "t", None)
            if isinstance(value, str):
                out.append(value)
        return True

    for item in branch:
        if not isinstance(item, str):
            rtrees.walk(item, enter)
    return normalize("".join(out))


def _comment_dates_utc(main: Any, part: Any, tree: Any) -> dict[str, Any]:
    """Each comment's ``w16cex:dateUtc``, by its last paragraph's ``w14:paraId`` (upper case).

    docx4j ``Extractor.commentDatesUtc`` (``fc71f12e6``): the comments ids part
    gives the paragraph's durable id, the comments extensible part the durable
    id's date. Here :func:`~docx4j_py.openpackaging.parts.wml.comments.dates_utc`,
    the content API's own reader, over a holder of the tree this reading read
    privately, so that no part is unmarshalled (REQ-204); empty where either
    part is absent or cannot be read, as docx4j's is. ``dates_utc`` keeps
    microseconds, and ``RevisionDates`` reads ``dateUtc`` to the second, which
    :func:`docx4j_py.model.revisions.dates.text` does with what it is given.
    """
    from docx4j_py.openpackaging.parts.wml.comments import CommentParts, dates_utc

    if main is None:
        return {}
    holder = CommentParts(main, part, tree)
    try:
        holder.ids_part = getattr(main, "comments_ids_part", None)
        holder.extensible_part = getattr(main, "comments_extensible_part", None)
        return dates_utc(holder)
    except Exception:  # noqa: BLE001 - a part that cannot be read gives no date, as docx4j's null part does
        return {}


def _last_para_id(content: list | None) -> str | None:
    """The last paragraph's ``w14:paraId`` in a comment's content."""
    found: str | None = None
    for item in content or ():
        if isinstance(item, rtrees.cls("P")) and getattr(item, "para_id", None):
            found = item.para_id
        elif is_alternate_content(item):
            inner = _last_para_id(mce_branch_content(mce_branch(item)))
            if inner is not None:
                found = inner
    return found


def _delimit(text: str, display: bool) -> str:
    return f"$${text}$$" if display else f"${text}$"


def _latex(value: Any, keep: Any) -> str:
    """An equation's LaTeX in a view; its runs' text where it is outside the converter's subset."""
    from docx4j_py.model.math import OmmlMathError, OmmlToLatex

    try:
        return OmmlToLatex(keep).convert(value)
    except (OmmlMathError, Exception):  # noqa: BLE001 - docx4j's OmmlMathException | RuntimeException
        return _math_text(value, keep)


def _math_revision_type(item: Any) -> bool | None:
    """For a ``w:ins`` or ``w:del`` in an equation's run, whether it is an insertion; else None."""
    if isinstance(item, rtrees.cls("CTMathRunTrackChange")):
        return rtrees.name(item) == "ins"
    return None


def _structure_revision_type(item: Any) -> bool | None:
    """For an equation structure's own ``w:ins`` or ``w:del``, in its ``m:ctrlPr``, whether it is an insertion; else None.

    Or for the ``w:del`` inside that ``w:ins``. Before CR-050 a structure
    inserted or deleted alone went unmarked in the markup view (docx4j ``c8c09a13d``).
    """
    if isinstance(item, rtrees.cls("CTRPrChange")):
        local = rtrees.name(item)
        return local == "ins" if local in ("ins", "del") else None
    return None


def _math_revisions(value: Any) -> tuple[TextRevision | None, TextRevision | None]:
    """The first deletion's and the first insertion's revision in an equation."""
    found: list[TextRevision | None] = [None, None]

    def enter(node: Any) -> bool:
        ins = _math_revision_type(node)
        if ins is None:
            ins = _structure_revision_type(node)
        if ins is not None:
            index = 1 if ins else 0
            if found[index] is None:
                found[index] = _revision(node, "INSERTION" if ins else "DELETION")
        return True

    rtrees.walk(value, enter, wildcards=False)
    return found[0], found[1]


def _math_text(value: Any, keep: Any) -> str:
    """An equation's runs' text (``m:t``, ``w:t``), what `keep` refuses left out: REQ-604's text for one not converted."""
    out: list[str] = []
    ctr = rtrees.cls("CTR")
    ctrl_pr = rtrees.cls("CTCtrlPr")

    def items(content: list) -> None:
        for entry in content:
            if isinstance(entry, str) or not keep(entry):
                continue
            if _math_revision_type(entry) is not None:
                items(entry.content)  # the view's rule applied to what is nested in it too (m:r/w:ins/w:del)
            else:
                item(entry)

    def item(entry: Any) -> None:
        if type(entry).__name__ == "CTText" or rtrees.name(entry) == "t":
            v = getattr(entry, "value", None)
            if isinstance(v, str):
                out.append(v)

    def visit(node: Any, depth: int) -> None:
        if node is None or depth > 64 or isinstance(node, str):
            return
        if isinstance(node, ctr):
            items(node.content)
            return
        if isinstance(node, ctrl_pr):
            return
        for _qname, child in iter_children(node, mce="resolve"):
            if not keep(child):
                continue
            visit(child, depth + 1)

    visit(value, 0)
    return "".join(out)



# ---------------------------------------------------------------------------
# a word-mode load's records (CR-012 Phase A)
# ---------------------------------------------------------------------------

#: The property elements a record's address leaves out of a content index.
_PROPERTY_NAMES = frozenset(
    f"{{{rtrees.W_NS}}}{local}"
    for local in (
        "pPr",
        "rPr",
        "tblPr",
        "tblGrid",
        "tblPrEx",
        "trPr",
        "tcPr",
        "sdtPr",
        "sdtEndPr",
        "customXmlPr",
        "smartTagPr",
        "sectPr",
    )
)


def _resolved_lists(part: Any, records: list) -> dict[int, dict[int, list]]:
    """``id`` of the content list each record's element stood in -> its index there -> the elements, two removals sharing one."""
    from docx4j_py.model.text.trees import _read
    from docx4j_py.namespaces import NAMESPACE_TO_PREFIX

    out: dict[int, dict[int, Any]] = {}
    root = _read(part)  # the tree the reading walks, read as every story's is
    if root is None:
        return out
    for record in records:
        if record.level not in ("block", "row", "cell"):
            continue  # an element in run properties (CR-042): resolved where it stood, no content list
        node = _at_address(root, record.address, NAMESPACE_TO_PREFIX)
        items = getattr(node, "content", None) if node is not None else None
        if isinstance(items, list):
            out.setdefault(id(items), {}).setdefault(record.index, []).append(record.element)
    return out


def _at_address(root: Any, address: str, prefixes: dict[str, str]) -> Any:
    """The node a record's address names, from the part's root; None where the tree no longer has it."""
    steps = address.split("/")
    node = root
    for step in steps[1:]:
        name, _, rest = step.partition("[")
        if not rest:
            return None
        index = int(rest.rstrip("]"))
        children = [
            (qname, child)
            for qname, child in iter_children(node, mce="all", wildcards=True)
            if qname not in _PROPERTY_NAMES
        ]
        if index >= len(children):
            return None
        qname, node = children[index]
        if not (isinstance(qname, str) and qname.startswith("{")):
            # a typed child of a wildcard field is reported under the field's name
            from docx4j_py.traversal import element_name

            qname = getattr(node, "qname", None) if is_any_element(node) else element_name(node)
        if not isinstance(qname, str) or _prefixed(qname, prefixes) != name:
            return None
    return node


def _prefixed(qname: str, prefixes: dict[str, str]) -> str:
    uri, _, local = qname[1:].partition("}") if qname.startswith("{") else ("", "", qname)
    prefix = prefixes.get(uri) if uri else None
    return f"{prefix}:{local}" if prefix else local
