"""The block model (WD sections 7.4 and 8, REQ-706). CR-011 section 3.1.

docx4j's ``org.docx4j.model.text`` result classes --- ``TextResult``,
``TextBlock``, ``TextRun``, ``TextRow``, ``TextCell``, ``TextField``,
``TextNumbering``, ``TextRevision``, ``TextWarning``, ``TextComment`` --- as
core-ts CR-012 ports them. docx4j's enum values are kept verbatim as strings
(``"PARAGRAPH"``, ``"TEXT_BOX"``, ``"NOTE_REFERENCE"``), so that a block model
passed as JSON reads the same from every implementation.

A block's and a run's ``source`` (the tree objects it was read from) and a
run's ``office_offset`` are this package's (REQ-202's emulated-API exemption,
CR-011 Q4): they are not in :meth:`TextBlock.to_dict`, which holds no tree
object (REQ-706).
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Literal

from docx4j_py.model.text.images import ImageDescription, TextImage
from docx4j_py.model.text.options import TextOptions

__all__ = [
    "TextBlock",
    "TextCell",
    "TextComment",
    "TextField",
    "TextNumbering",
    "TextObject",
    "TextResult",
    "TextRevision",
    "TextRow",
    "TextRun",
    "TextRunSource",
    "TextWarning",
]

#: What a block is (docx4j ``TextBlock.Kind``).
BlockKind = Literal["PARAGRAPH", "TABLE", "CHART"]
#: The story a block is in (WD section 5.1; docx4j ``TextBlock.Story``).
Story = Literal["MAIN", "TEXT_BOX", "FOOTNOTE", "ENDNOTE", "HEADER", "FOOTER", "COMMENT", "GLOSSARY", "SMARTART", "EMBEDDED"]
#: What a run is (docx4j ``TextRun.Kind``).
RunKind = Literal[
    "TEXT", "FIELD_CODE", "NOTE_REFERENCE", "NOTE_MARK", "COMMENT_REFERENCE", "LIST_LABEL", "IMAGE", "OBJECT", "PAGE_MARKER"
]


@dataclass(frozen=True, slots=True)
class TextRevision:
    """A run's revision in the ``markup`` view (REQ-706). docx4j ``TextRevision``.

    ``w:ins`` and ``w:moveTo`` are insertions, ``w:del`` and ``w:moveFrom``
    deletions, each with its author and its date.
    """

    type: Literal["INSERTION", "DELETION"]
    author: str | None = None
    #: The date as WD REQ-702 writes it: the author's local time from
    #: ``w:date``, its ``Z`` not written (``2026-10-31T11:00:00``), with the
    #: author's UTC offset where ``w16du:dateUtc`` gives it
    #: (``2026-10-31T11:00:00+11:00``); ``dateUtc`` with ``Z`` where there is
    #: no ``w:date``; None for neither. Until CR-027 Phase B, ``w:date`` as
    #: stored, its ``Z`` included. :mod:`docx4j_py.model.revisions.dates` has
    #: the rule.
    date: str | None = None

    def __str__(self) -> str:
        """``INSERTION by Author A 2026-10-01T00:00:00``."""
        return self.type + (f" by {self.author}" if self.author else "") + (f" {self.date}" if self.date else "")


#: What an object is (REQ-512's ``kind``; docx4j ``TextObject.Kind``), as the WD writes it.
ObjectKind = Literal["embed", "link", "control"]


@dataclass(frozen=True, slots=True, eq=False)
class TextObject:
    """An object run's object as the document gives it (REQ-512). docx4j ``TextObject``, CR-027 section 4.3.

    What it is, its relationship, its part and the part's content type, its
    ProgID and, for an OLE 1.0 package, the names its native data holds: so that
    a host that reads embedded content itself can find the object and name it,
    and an ``embedded_filter`` can decide whether this package reads it
    (REQ-522). Every object run has one, whatever ``embedded`` says. Each member
    is None where the WD's is absent.
    """

    #: ``embed`` or ``link`` from ``o:OLEObject/@Type`` (``embed`` where it is absent); ``control`` for a
    #: ``w:control``, and for an ``o:OLEObject`` whose part's content type is an ActiveX control's.
    kind: ObjectKind
    #: The ``r:id`` of the ``o:OLEObject`` or ``w:control``.
    relationship_id: str | None = None
    #: ``o:OLEObject/@ProgID``, as :attr:`TextRun.prog_id`; None for a ``w:control``, whose class is in its part.
    prog_id: str | None = None
    #: The embedded part, or the control's: an ``EmbeddedPackagePart`` for an OOXML package, a binary part
    #: for an OLE binary. None for a linked object, even one whose relationship is internal, and for a
    #: relationship that does not resolve. Not in the JSON.
    part: Any = field(default=None, repr=False)
    #: For an OLE 1.0 package (ProgID ``Package``, an ``Ole10Native`` stream), the label its native data gives,
    #: usually the file's name (``notes.txt``); else None. Tika 3.3.3 gives a package it hands on this as its
    #: resource name.
    label: str | None = None
    #: For an OLE 1.0 package, the file name its native data gives, often with the path it was embedded from.
    file_name: str | None = None
    #: For an OLE 1.0 package, the command its native data gives, usually the file's path.
    command: str | None = None
    #: What the object was read from: a ``w:object``, or a ``w:control`` standing alone. Not in the JSON.
    source: Any = field(default=None, repr=False)

    @property
    def part_name(self) -> str | None:
        """The part's name (``/word/embeddings/oleObject1.bin``), the WD's ``part``; None where there is no part."""
        name = getattr(self.part, "part_name", None)
        return None if name is None else str(name)

    @property
    def content_type(self) -> str | None:
        """The part's content type as the package declares it; None where there is no part."""
        return getattr(self.part, "content_type", None)

    def to_dict(self) -> dict[str, str]:
        """REQ-512's members in this JSON's spelling, each left out where None. The ProgID is the run's."""
        members = {
            "kind": self.kind,
            "relationship_id": self.relationship_id,
            "part": self.part_name,
            "content_type": self.content_type,
            "label": self.label,
            "file_name": self.file_name,
            "command": self.command,
        }
        return {name: value for name, value in members.items() if value is not None}

    def __str__(self) -> str:
        """``embed Package /word/embeddings/oleObject1.bin (notes.txt)``, docx4j's ``toString``."""
        prog_id = "" if self.prog_id is None else f" {self.prog_id}"
        part = "" if self.part is None else f" {self.part_name}"
        return f"{self.kind}{prog_id}{part}" + ("" if self.label is None else f" ({self.label})")


@dataclass(frozen=True, slots=True)
class TextRunSource:
    """Where a run's text was read from: its ``w:r`` and its ``w:p``."""

    run: Any
    paragraph: Any


@dataclass(slots=True, eq=False)
class TextRun:
    """A piece of a block's content (REQ-706): document text, or a typed item the serialiser writes. docx4j ``TextRun``.

    A note reference is written ``[n]`` in plain text (REQ-707); here it is a
    field of the run, never text.
    """

    kind: RunKind
    #: The document's text for ``TEXT``, ``FIELD_CODE`` and ``LIST_LABEL``; empty for the others.
    text: str = ""
    #: The run's revision in the ``markup`` view; None in the other views and for an unrevised run.
    revision: TextRevision | None = None
    #: Hidden text included under ``hidden: true`` (REQ-507).
    hidden: bool = False
    #: A content control's placeholder text (REQ-508).
    placeholder: bool = False
    #: For a note reference or mark: ``"footnote"`` or ``"endnote"``.
    note_type: str | None = None
    #: For a note reference or mark: its number in reference order, from 1; 0 for a custom mark.
    note_number: int = 0
    #: For a note reference or mark: the note's ``w:id``.
    note_id: str | None = None
    #: For a comment reference: the comment's ``w:id``.
    comment_id: str | None = None
    #: For an object: its ProgID (``o:OLEObject/@ProgID``), or None (an ActiveX control's is in its part).
    prog_id: str | None = None
    #: For an object: what it is, its relationship, its part and, for an OLE 1.0 package, its names (REQ-512).
    object: TextObject | None = field(default=None, repr=False)
    #: For an image: what the document says of it (REQ-514).
    image: TextImage | None = field(default=None, repr=False)
    #: For an image: the describer's description, with its provenance; None for none (a decorative picture's).
    description: ImageDescription | None = None
    #: For a page marker: the number of the page that begins there, from 2 (REQ-708).
    page_number: int = 0
    #: Bold, italic, struck through (once or twice), monospaced where its paragraph's style is not (docx4j CR-046 phase 3).
    bold: bool = False
    italic: bool = False
    strike: bool = False
    #: Text struck through, once or twice, whatever sets it, its paragraph's style included (WD REQ-712): what plain
    #: text and Markdown put between ``~~`` marks. :attr:`text` holds no mark. docx4j ``TextRun.isStruck``.
    struck: bool = False
    monospace: bool = False
    #: For text in a link: its target (a ``w:hyperlink``'s, or a HYPERLINK field's).
    link: str | None = None
    #: An equation (REQ-604), and a display one (``m:oMathPara``).
    math: bool = False
    display_math: bool = False
    #: Where the text was read from (not in the JSON).
    source: TextRunSource | None = field(default=None, repr=False)
    #: Where the run's text starts in its paragraph's Office JS ``Paragraph.text``
    #: (``Paragraph.text`` and ``get_text()`` of the content API, CR-011 Q4), where
    #: it contributes there; within the run the two texts agree character for
    #: character **under CR-013 Q11's character map** (Office JS's U+000B for a
    #: break read as the model's ``\n``, and the rest of
    #: :func:`~docx4j_py.model.content.text_model.office_as_model`'s table), a
    #: run read from a kept ``mc:AlternateContent``'s branch included (CR-011
    #: Phase F). None for a run only the model writes: a note reference or
    #: mark, a list label, a field code, a bound value, an equation's runs, text
    #: ``Paragraph.text`` does not hold (hidden text, since CR-013 Phase A).
    #: Text that ``Paragraph.text`` holds and the model writes no run of (a
    #: note reference's U+0002, an equation's drawn text) is the gap between
    #: two runs' offsets.
    office_offset: int | None = None

    def same_format(self, other: TextRun) -> bool:
        """Whether two runs' text can be one run: the same formatting, link and equation."""
        return (
            self.bold == other.bold
            and self.italic == other.italic
            and self.strike == other.strike
            and self.struck == other.struck
            and self.monospace == other.monospace
            and self.link == other.link
            and self.math == other.math
            and self.display_math == other.display_math
        )

    def copy_format(self, other: TextRun) -> None:
        """Take another run's formatting, link and equation flags."""
        self.bold = other.bold
        self.italic = other.italic
        self.strike = other.strike
        self.struck = other.struck
        self.monospace = other.monospace
        self.link = other.link
        self.math = other.math
        self.display_math = other.display_math

    def to_dict(self) -> dict[str, Any]:
        """The run as JSON: its kind, text, revision and flags; no tree object."""
        out: dict[str, Any] = {"kind": self.kind, "text": self.text}
        if self.revision is not None:
            out["revision"] = {"type": self.revision.type, "author": self.revision.author, "date": self.revision.date}
        flags = ("hidden", "placeholder", "bold", "italic", "strike", "struck", "monospace", "math", "display_math")
        for name in flags:
            if getattr(self, name):
                out[name] = True
        for name in ("note_type", "note_id", "comment_id", "prog_id", "link"):
            value = getattr(self, name)
            if value is not None:
                out[name] = value
        if self.object is not None:
            out["object"] = self.object.to_dict()
        if self.note_type is not None:
            out["note_number"] = self.note_number
        if self.kind == "IMAGE":
            if self.description is not None:
                out["description"] = {"text": self.description.text, "provenance": self.description.provenance}
            if self.image is not None and self.image.decorative:
                out["decorative"] = True
        if self.kind == "PAGE_MARKER":
            out["page_number"] = self.page_number
        return out

    def __repr__(self) -> str:
        return f"TextRun({self.kind}{' ' + repr(self.text) if self.text else ''}{' [' + str(self.revision) + ']' if self.revision else ''})"


@dataclass(frozen=True, slots=True)
class TextField:
    """A field in a block (REQ-505): its instruction, and its cached result, None where it has none. docx4j ``TextField``."""

    instr: str
    result: str | None
    #: True when the result was computed under ``fields: update`` (REQ-506) rather than cached.
    updated: bool = False


@dataclass(slots=True)
class TextNumbering:
    """A paragraph's numbering, as its effective ``w:numPr`` and the definitions give it (REQ-510, REQ-706).

    docx4j ``TextNumbering``. The label itself is the block's ``list_label``,
    under ``list_labels: true``.
    """

    num_id: str
    #: ``w:ilvl``, 0 to 8.
    level: int
    #: The level's ``w:numFmt``, or None.
    format: str | None
    #: The level's ``w:lvlText``, or None.
    level_text: str | None
    #: The level's ``w:start``: 1 where it has none.
    start: int
    #: The count the level shows, as the list labels count it (the 3 of "1.3."), or None.
    value: int | None = None
    #: The list the paragraph belongs to: its ``w:abstractNum``'s id, or None.
    abstract_num_id: str | None = None

    @property
    def bullet(self) -> bool:
        """A bullet level."""
        return self.format == "bullet"

    @property
    def label(self) -> bool:
        """A level that is a label rather than a number (``NOTE``, ``EXAMPLE``). docx4j ``TextNumbering.isLabel``.

        Not a bullet, and its format ``none`` or its text with no ``%n``; a
        level the definitions do not give is a list's.
        """
        if self.bullet or (self.format is None and self.level_text is None):
            return False
        return self.format == "none" or self.level_text is None or "%" not in self.level_text

    def to_dict(self) -> dict[str, Any]:
        """REQ-706's names."""
        return {
            "numId": self.num_id,
            "level": self.level,
            "format": self.format,
            "levelText": self.level_text,
            "start": self.start,
            "value": self.value,
            "abstractNumId": self.abstract_num_id,
        }


@dataclass(slots=True)
class TextCell:
    """A table cell of the block model: its blocks, its grid span, and its place in a vertical merge. docx4j ``TextCell``."""

    address: str
    blocks: list[TextBlock] = field(default_factory=list)
    grid_span: int = 1
    merge_continue: bool = False
    merge_restart: bool = False

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {"address": self.address, "blocks": [b.to_dict() for b in self.blocks]}
        if self.grid_span != 1:
            out["grid_span"] = self.grid_span
        if self.merge_continue:
            out["merge_continue"] = True
        if self.merge_restart:
            out["merge_restart"] = True
        return out


@dataclass(slots=True)
class TextRow:
    """A table row of the block model: its cells, and whether it is a header row (``w:tblHeader``). docx4j ``TextRow``."""

    address: str
    cells: list[TextCell] = field(default_factory=list)
    header: bool = False

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {"address": self.address, "cells": [c.to_dict() for c in self.cells]}
        if self.header:
            out["header"] = True
        return out


@dataclass(slots=True, eq=False)
class TextBlock:
    """A block of the block model (REQ-706): a paragraph, or a table whose cells hold blocks. docx4j ``TextBlock``.

    A paragraph's text is its runs' in the view; what the plain text adds
    (note numbers, a comment's CriticMarkup) is carried as runs and fields,
    not text (REQ-707).

    Addresses are the ordinal form of the unresolved document (REQ-405,
    REQ-519; core-ts CR-002 section 3.3's grammar): ``body/3``,
    ``body/4/1/0/2`` (a table's row 1, cell 0, block 2), ``header:rId3/0``,
    ``footnote:2/0``, ``comment:5/0``; a text box is addressed from its
    anchoring paragraph, ``body/3/textbox:0/1`` (core-ts CR-012's D4, WD
    0.27). A paragraph joined to the next in a view (a deleted mark accepted)
    takes the first paragraph's address and ``w14:paraId``.
    """

    kind: BlockKind
    story: Story
    address: str
    para_id: str | None = None
    #: The style id (``w:pStyle``); a joined paragraph's is the last one's.
    style: str | None = None
    runs: list[TextRun] = field(default_factory=list)
    fields: list[TextField] = field(default_factory=list)
    rows: list[TextRow] = field(default_factory=list)
    #: A hidden paragraph included under ``hidden: true``: its runs and mark are hidden (REQ-507).
    hidden: bool = False
    #: How many revisions (run-level revisions and paragraph marks) the block's paragraphs hold, in any view.
    revisions: int = 0
    indent_left: int | None = None
    indent_hanging: int | None = None
    indent_first_line: int | None = None
    #: The effective alignment (``w:jc``'s value).
    alignment: str | None = None
    #: Every text run is in a monospaced font, and at least one is.
    monospace: bool = False
    #: The list label from the numbering model, under ``list_labels: true`` (REQ-510).
    list_label: str | None = None
    #: The effective outline level, 0 to 8; None for body text.
    outline_level: int | None = None
    numbering: TextNumbering | None = None
    #: The effective ``w:contextualSpacing``; None where neither the paragraph nor its styles set it.
    contextual_spacing: bool | None = None
    #: The paragraph has a bottom border of its own.
    bottom_border: bool = False
    #: For a note's block: whose (``"footnote"``, ``"endnote"``), its number in reference order and its ``w:id``.
    note_type: str | None = None
    note_number: int = 0
    note_id: str | None = None
    #: The section the block ends or is in (the main story only).
    section: int = 0
    #: For a table: always written in REQ-605's simple form, whatever its shape
    #: (an embedded workbook's sheet, docx4j's; none is read here, CR-011 Q7).
    simple_form: bool = False
    #: For a chart: its description (docx4j CR-047), whose kind, axes and
    #: secondary series are the chart block's fields of REQ-706; its note,
    #: which plain text writes before the title, is not in the block's text (REQ-707).
    chart: Any = field(default=None, repr=False)
    #: For a chart: its title as Office shows it, or None for none.
    chart_title: str | None = None
    #: For a chart: its table's column headings, the categories' columns then the series shown.
    chart_header: list[str] = field(default_factory=list)
    #: For a chart: its table's rows, each number in its format code.
    chart_rows: list[list[str]] = field(default_factory=list)
    #: What the block was read from (not in the JSON): a paragraph's ``w:p``
    #: (a joined block's first), a table's ``w:tbl``.
    source: Any = field(default=None, repr=False)

    @property
    def placeholder(self) -> bool:
        """The block holds placeholder text (REQ-508)."""
        return any(r.placeholder for r in self.runs)

    @property
    def textbox(self) -> bool:
        """A block in a text box (REQ-518)."""
        return self.story == "TEXT_BOX"

    @property
    def decorative(self) -> bool:
        """A paragraph whose only content is one or more pictures marked decorative (REQ-514, REQ-706)."""
        found = False
        for r in self.runs:
            if r.kind == "IMAGE":
                if r.image is None or not r.image.decorative:
                    return False
                found = True
            elif r.kind == "TEXT" and r.text:
                return False
        return found

    @property
    def text(self) -> str:
        """The block's text in the view: its text runs and field codes; a table's rows a line apart, cells a tab apart.

        No list label, note number or comment. A chart's is its title, then its
        table's rows a line apart, their cells a tab apart.
        """
        if self.kind == "CHART":
            lines = [self.chart_title] if self.chart_title else []
            if self.chart_header:
                lines.append("\t".join(self.chart_header))
            text = "\n".join(lines)
            for row in self.chart_rows:
                text += "\n" + "\t".join(row)
            return text
        if self.kind == "TABLE":
            return "\n".join(
                "\t".join(" ".join(b.text for b in cell.blocks) for cell in row.cells) for row in self.rows
            )
        return "".join(r.text for r in self.runs if r.kind in ("TEXT", "FIELD_CODE"))

    def to_dict(self) -> dict[str, Any]:
        """The block model's JSON (REQ-706): its fields, its text and its flags; never a tree object."""
        out: dict[str, Any] = {"kind": self.kind, "story": self.story, "address": self.address}
        if self.para_id is not None:
            out["paraId"] = self.para_id
        out["style"] = self.style
        out["text"] = self.text
        out["placeholder"] = self.placeholder
        out["textbox"] = self.textbox
        out["decorative"] = self.decorative
        out["hidden"] = self.hidden
        out["revisions"] = self.revisions
        if self.indent_left is not None or self.indent_hanging is not None or self.indent_first_line is not None:
            out["indent"] = {"left": self.indent_left, "hanging": self.indent_hanging, "firstLine": self.indent_first_line}
        if self.alignment is not None:
            out["alignment"] = self.alignment
        out["monospace"] = self.monospace
        if self.outline_level is not None:
            out["outline_level"] = self.outline_level
        if self.numbering is not None:
            out["numbering"] = self.numbering.to_dict()
        if self.list_label is not None:
            out["list_label"] = self.list_label
        if self.note_type is not None:
            out["note"] = {"type": self.note_type, "number": self.note_number, "id": self.note_id}
        if self.kind == "PARAGRAPH":
            out["runs"] = [r.to_dict() for r in self.runs]
            if self.fields:
                out["fields"] = [{"instr": f.instr, "result": f.result, "updated": f.updated} for f in self.fields]
        elif self.kind == "CHART":
            # REQ-706's chart fields, apart from the block's own kind; the note is plain text's alone (REQ-707)
            if self.chart is not None:
                out["chart"] = {
                    "kind": self.chart.kind,
                    "axes": [{"role": a.role, "title": a.title} for a in self.chart.axes],
                    "secondary_series": list(self.chart.secondary_series),
                }
            out["title"] = self.chart_title
            out["header"] = list(self.chart_header)
            out["rows"] = [list(r) for r in self.chart_rows]
        else:
            out["rows"] = [r.to_dict() for r in self.rows]
        return out

    def __repr__(self) -> str:
        return f"TextBlock({self.address} {self.story} {self.text!r})"


@dataclass(slots=True, eq=False)
class TextComment:
    """A comment (REQ-504): its author, date and blocks, the comment it replies to, whether it is resolved. docx4j ``TextComment``."""

    id: str
    author: str | None = None
    initials: str | None = None
    #: The date as WD REQ-702 writes it (:attr:`TextRevision.date`): ``w:date``
    #: as the author's local time, with the offset where the comments
    #: extensible part's ``w16cex:dateUtc`` gives it, through the comment's
    #: last paragraph carrying a ``w14:paraId``; None for none. Until CR-027
    #: Phase B, ``w:date`` as stored.
    date: str | None = None
    #: The ``w:id`` of the comment this one replies to (``w15:paraIdParent``).
    parent_id: str | None = None
    #: Resolved (``w15:done``).
    resolved: bool = False
    blocks: list[TextBlock] = field(default_factory=list)
    #: The replies, in the comments part's order.
    replies: list[TextComment] = field(default_factory=list)

    @property
    def text(self) -> str:
        """The comment's text: its blocks a line apart."""
        return "\n".join(b.text for b in self.blocks)

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "author": self.author,
            "initials": self.initials,
            "date": self.date,
            "parent_id": self.parent_id,
            "resolved": self.resolved,
            "blocks": [b.to_dict() for b in self.blocks],
            "replies": [r.id for r in self.replies],
        }


@dataclass(frozen=True, slots=True)
class TextWarning:
    """Where a result is not the whole document (WD section 8, REQ-801). docx4j ``TextWarning``.

    A kind, the address of the block it is in where there is one, and its
    selector: for ``mce.branches_differ`` the branch selected; for
    ``altchunk.not_expanded``, ``content.not_read``, ``part.not_read`` and
    ``image.not_described`` the part's name (an ``altchunk.not_expanded``'s is the chunk's since
    CR-027, WD 0.47 and docx4j CR-070; it was the chunk's content type, which
    the warning still carries); for ``part.absent`` the name the package
    would have held the part under (``/word/numbering.xml``, CR-034); for
    ``package.duplicate_entry`` the entry's name, with its count in
    :attr:`detail` (CR-032 D8). Never the document's text (REQ-802).

    A warning raised one level down, in an embedded package or a chunk, that
    names a part names the outer package's or chunk's part: the one the host
    package has, which a host can find (REQ-801's rule, docx4j's
    ``Extractor.nested``).
    """

    #: Both branches of an ``mc:AlternateContent`` hold text, and the texts differ (REQ-307).
    MCE_BRANCHES_DIFFER = "mce.branches_differ"
    #: A field with no cached result (REQ-505).
    FIELD_NO_RESULT = "field.no_result"
    #: A paragraph a field begins in that its story never ends, as the view reads it: no field, its code and what follows
    #: read as text. Word opens such a file with no prompt and shows it so (CR-011 section 20). Once a paragraph.
    FIELD_NO_END = "field.no_end"
    #: A data-bound control whose surface differs from its bound value (REQ-509).
    SDT_BINDING_DIFFERS = "sdt.binding_differs"
    #: An ``altChunk`` not expanded (REQ-513).
    ALTCHUNK_NOT_EXPANDED = "altchunk.not_expanded"
    #: A part that cannot be read: a text box that would lose content as typed, a
    #: chart, a SmartArt data part, an embedded package or a part inside it, a
    #: story part (the notes, the comments, a header or footer, the glossary, an
    #: embedded document's main part); it contributes nothing (REQ-511, REQ-512, REQ-801).
    CONTENT_NOT_READ = "content.not_read"
    #: A part the reading consulted and needed for this document but does not emit (the styles, the numbering, the
    #: settings) that cannot be read, its XML not well formed: the text is read as for a package that lacks it
    #: (REQ-801, WD 0.66; CR-031 section 4.6, docx4j CR-046 section 10). Once a part, with no address; its selector
    #: is the part's name. Also a relationships part the load's ``repair: word`` read as far as its error (WD 0.76 (3);
    #: CR-033 Phase D), the parts only a lost relationship named read as absent: its :attr:`detail` the relationships
    #: kept. Also a core, application or custom properties part not well formed, read as absent, where a field under
    #: ``fields: update`` read it or ``metadata`` is on (REQ-801; CR-034 Phase A). A numbering part not well formed is
    #: read as Word's default definition, as :attr:`PART_ABSENT`'s absent part is (REQ-510; CR-034 Phase B).
    PART_NOT_READ = "part.not_read"
    #: A part the reading needed that the package doesn't hold, where the reading supplies what the part would have:
    #: today the numbering part for a numbered paragraph, counted by Word's default definition (REQ-510, REQ-801, WD
    #: 0.76; CR-034 Phase B). Once a part, at the first paragraph naming a list, with no address; its selector is the
    #: name the package would have held it under, ``/word/numbering.xml``. A part the document didn't need raises nothing.
    PART_ABSENT = "part.absent"
    #: An image the describer failed to describe: it has no description (REQ-514, REQ-801).
    IMAGE_NOT_DESCRIBED = "image.not_described"
    #: A name the package's container holds more than one entry of, the first read, as the load's
    #: ``repair: word`` reads it (REQ-206; CR-032 D8). Once a name, with no address; its selector is the
    #: entry's name as the first entry spells it, its :attr:`detail` the number of entries.
    PACKAGE_DUPLICATE_ENTRY = "package.duplicate_entry"
    #: A package with more than one ``officeDocument`` relationship, the last's target read, as the load's
    #: ``repair: word`` reads it (REQ-206). Once a package, with no address; its selector is that part's
    #: name, its :attr:`detail` the number of relationships.
    PACKAGE_MULTIPLE_MAIN_PARTS = "package.multiple_main_parts"
    #: A relationships part in a wrong namespace, its relationships read by local name, as the load's ``repair: word``
    #: reads it (REQ-207, the WD's section 8 NOTE; CR-033 Phase C). Once a part, with no address; its selector is the
    #: relationships part's name, its :attr:`detail` the number of relationships read.
    PACKAGE_RELATIONSHIPS_NAMESPACE = "package.relationships_namespace"
    #: An ``External`` ``officeDocument`` relationship beside an internal one, dropped and the internal target read, as
    #: the load's ``repair: all`` reads it, a repair of this package's own (REQ-206's NOTE, REQ-207). Once a package,
    #: with no address; its selector is the part read, its :attr:`detail` the URL as written.
    PACKAGE_EXTERNAL_MAIN_PART = "package.external_main_part"
    #: An ``mc:AlternateContent`` with Choices, none understood, and no Fallback: nothing selected, as Word reads it
    #: (REQ-305; CR-040). Its selector is the part's name, and :attr:`detail` the namespaces the Choices require, as URIs
    #: separated by spaces. It has an address, but for one at a main part's root.
    MCE_NOTHING_SELECTED = "mce.nothing_selected"
    #: A part the reading read whose root's ``mc:Ignorable`` names a prefix with no declaration on that root, read as
    #: though the list didn't hold it (REQ-323). Once a part, with no address; its selector is the part's name, and
    #: :attr:`detail` the prefixes, separated by spaces.
    MCE_UNDECLARED_PREFIX = "mce.undeclared_prefix"
    #: A main part whose root isn't one it can read, so it yields no text (REQ-320; CR-039). Once a part, with
    #: no address; its selector is the part's name, and :attr:`detail` the root's qualified name.
    PART_UNEXPECTED_ROOT = "part.unexpected_root"

    kind: str
    address: str | None = None
    #: For ``mce.branches_differ``: ``mc:Choice Requires="wps"`` or ``mc:Fallback``.
    branch: str | None = None
    #: For ``altchunk.not_expanded``: the chunk's content type as the package declares it.
    content_type: str | None = None
    #: For ``content.not_read``, ``part.not_read`` and ``part.absent``: the part's name; for ``image.not_described``,
    #: the image part's; for ``altchunk.not_expanded``, the chunk's
    #: (``/word/afchunk.rtf``), so that a host can read it itself (CR-027). One
    #: level down, the embedded package part's or the chunk's. For ``package.duplicate_entry``, the
    #: entry's name as its first entry spells it (``word/document.xml``, ``[Content_Types].xml``).
    part_name: str | None = None
    #: A count, where the kind has one (CR-032 Q7): for ``package.duplicate_entry``, the number of
    #: entries of the name, for ``package.multiple_main_parts`` of relationships, and for a relationships part's
    #: ``part.not_read`` of the relationships kept. REQ-801's later counts go here too. For ``part.unexpected_root``, the root, ``w:hdr``, and
    #: for ``mce.nothing_selected`` the namespaces required.
    detail: int | str | None = None

    @property
    def selector(self) -> str | None:
        """REQ-801's selector: the branch, else the part's name, else the content type; None for none."""
        return self.branch or self.part_name or self.content_type

    def to_dict(self) -> dict[str, Any]:
        """``kind``, ``address`` and ``selector``, and ``detail`` where it is set."""
        out: dict[str, Any] = {"kind": self.kind, "address": self.address, "selector": self.selector}
        if self.detail is not None:
            out["detail"] = self.detail
        return out

    def __str__(self) -> str:
        """docx4j's ``toString``: the kind, its address, then branch, content type, part name and detail, each bracketed."""
        return (
            self.kind
            + (f" at {self.address}" if self.address is not None else "")
            + "".join(
                f" ({value})"
                for value in (self.branch, self.content_type, self.part_name, self.detail)
                if value is not None
            )
        )


@dataclass(slots=True, eq=False)
class TextResult:
    """A text in the block model (WD sections 7.4 and 8): blocks, comments, warnings and metadata. docx4j ``TextResult``.

    :func:`~docx4j_py.model.text.plain_text` writes plain text from it
    (REQ-202): no reader of the model reads the tree again.
    """

    #: The metadata's key for the settings' ``w:updateFields`` (REQ-506, REQ-801).
    FIELDS_UPDATE_ON_OPEN = "fields_update_on_open"
    #: The metadata's key for what the load repaired (REQ-207, REQ-801): ``"none"``, ``"word"`` where a repair of
    #: Word's was followed (a duplicated entry, more than one main part), ``"own"`` where one of this package's own was.
    REPAIRED = "repaired"
    #: The metadata's key for the core properties (REQ-515): each property's element name to its value.
    CORE = "core"
    #: The metadata's key for the application properties (REQ-515), the statistics left out.
    APP = "app"
    #: The metadata's key for the custom properties (REQ-515): each property's name to its typed value.
    CUSTOM = "custom"

    #: The blocks in reading order (REQ-501, REQ-502, REQ-518, REQ-606). Comments are not among them.
    blocks: list[TextBlock]
    #: The comments the view includes, by ``w:id``, in the comments part's order (REQ-504).
    comments: dict[str, TextComment]
    #: The warnings raised (REQ-801), each once.
    warnings: list[TextWarning]
    #: Whatever the options (REQ-801, REQ-515): ``fields_update_on_open``, ``repaired``, and
    #: the document properties under :attr:`CORE`, :attr:`APP` and :attr:`CUSTOM`,
    #: each a map, where the package has that part. Property values are document
    #: text, in the text stream only under ``metadata: true``.
    metadata: dict[str, Any]
    #: The options the result was made with.
    options: TextOptions

    def to_dict(self) -> dict[str, Any]:
        """The block model's JSON."""
        return {
            "blocks": [b.to_dict() for b in self.blocks],
            "comments": {k: c.to_dict() for k, c in self.comments.items()},
            "warnings": [w.to_dict() for w in self.warnings],
            "metadata": _json(self.metadata),
            "options": self.options.to_dict(),
        }


def _json(value: Any) -> Any:
    """A metadata value as JSON holds it: a map's values in turn, a decimal as its text."""
    if isinstance(value, dict):
        return {k: _json(v) for k, v in value.items()}
    if isinstance(value, (str, int, float, bool)) or value is None:
        return value
    return str(value)
