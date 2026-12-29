"""Style ids, display names and Office JS's ``Word.Style`` values.

CR-003 section 4, the rule the TypeScript engine had to correct itself into
(its CR-002 section 11):

``style``
    the style's **display name** --- ``"Heading 1"``, ``"Table Grid"``, and in
    Word localised. Read from the style's ``w:name`` (**nothing is
    unmarshalled for a read**), with Word's stored lower-case built-in names
    (``heading 1``, ``toc 1``, ``annotation text``) mapped to their display
    names through :data:`BUILT_IN_STYLES`, which is docx4j's
    ``KnownStyles.xml``; where nothing defines the id, derived from it by
    inserting spaces, which is exact for the built-ins because Word derives the
    id from the English display name by removing them.
``style_built_in``
    the ``Word.Style`` value --- ``"Heading1"``, ``"Toc1"`` for Word's id
    ``TOC1`` --- or ``"Other"`` for a style that is not built in, which cannot
    be set, as in Office JS.
``style_id``
    the docx4j-named extension: what is really in ``w:pStyle`` / ``w:tblStyle``.

Setting accepts any of the three. A name that the document's styles part does
not define raises :class:`~docx4j_py.model.content.errors.StyleError` listing
the five closest names, **unless** it resolves to a built-in style, in which
case the setter **adds the definition** --- docx4j's ``KnownStyles.xml``, which
is what :func:`ensure_style` does --- before writing the id, and the call's
``ChangeReport`` lists ``/word/styles.xml`` in ``parts_touched``.

Phase B wrote such an id as it stands, on the premise that "Word creates the
definition when it opens the document". That premise is false, as Word showed
on 2026-09-17: a ``w:pStyle`` naming a style ``styles.xml`` does not define
falls back to Normal, and a ``w:tblStyle`` to Table Normal, silently and with
no repair prompt. CR-003 section 14.9 records the correction. One case still
writes the id as it stands, because there is nothing to add: the seven modern
table styles (``PlainTable1`` ... ``ListTable1Light``) that Office JS's
``Word.Style`` has and docx4j's ``KnownStyles.xml``, which predates them, does
not.

**A built-in style is the document's own, whatever its id** (CR-051 Phase A2).
Word names its built-ins in English in every language and gives them ids in its
own: a German document's Normal is ``Standard``, its heading 2 ``berschrift2``.
So a built-in is found by its name and type (:func:`own_style_id`), a definition
is added only where the document has none, and what is added is based on the
document's own styles (:func:`fit_definition`).

A document with **no styles part at all** is given one, holding only the styles
that are added: no ``w:docDefaults``, no ``w:latentStyles`` and no language, so
every paragraph the edit does not touch keeps the defaults Word gives such a
document (CR-047 Phase C, Q8). docx4j adds its whole default styles part there.

``style_id`` is the escape hatch and stays raw: setting it writes the id
exactly as given, defined or not. Validating means unmarshalling the styles
part and defining means re-marshalling it; **a read does neither**, and only a
setter that has to add a definition unmarshals anything.
"""

from __future__ import annotations

import dataclasses
import difflib
import re
from typing import Any

from docx4j_py.child import ChildList, deep_copy, link_parents

__all__ = [
    "BUILT_IN_STYLES",
    "CUSTOM_STYLE_XML",
    "WORD_STYLE_VALUES",
    "BuiltInStyle",
    "built_in_name_of",
    "built_in_of",
    "define_built_in",
    "display_name_of",
    "ensure_style",
    "find_own_style_id",
    "id_of_built_in",
    "own_style_id",
    "style_id_of",
    "style_ids_of",
    "style_name_of",
    "styles_of",
]


@dataclasses.dataclass(frozen=True, slots=True)
class BuiltInStyle:
    """One of Word's built-in styles, as docx4j's ``KnownStyles.xml`` has it."""

    style_id: str
    """``w:styleId``: ``"Heading1"``, ``"TOC1"``, ``"TableNormal"``."""
    name: str
    """The display name Word shows: ``"Heading 1"``, ``"TOC 1"``, ``"Normal Table"``."""
    built_in: str | None
    """The Office JS ``Word.Style`` value, or None when Office JS has no name for it."""
    type: str
    """``paragraph``, ``character``, ``table`` or ``numbering``."""
    stored_name: str | None = None
    """``w:name`` as Word writes it, when it differs from the display name."""

    def to_dict(self) -> dict[str, Any]:
        """The JSON-ready view."""
        return dataclasses.asdict(self)


#: Word's built-in styles: docx4j's ``KnownStyles.xml`` (a copy of which is
#: ``docx4j_py/resources/KnownStyles.xml``), plus the seven modern table styles
#: ``Word.Style`` names that it predates. One committed list, as section 4 asks.
BUILT_IN_STYLES: tuple[BuiltInStyle, ...] = (
    BuiltInStyle("Normal", "Normal", "Normal", "paragraph", None),
    BuiltInStyle("Heading1", "Heading 1", "Heading1", "paragraph", "heading 1"),
    BuiltInStyle("Heading2", "Heading 2", "Heading2", "paragraph", "heading 2"),
    BuiltInStyle("Heading3", "Heading 3", "Heading3", "paragraph", "heading 3"),
    BuiltInStyle("Heading4", "Heading 4", "Heading4", "paragraph", "heading 4"),
    BuiltInStyle("Heading5", "Heading 5", "Heading5", "paragraph", "heading 5"),
    BuiltInStyle("Heading6", "Heading 6", "Heading6", "paragraph", "heading 6"),
    BuiltInStyle("Heading7", "Heading 7", "Heading7", "paragraph", "heading 7"),
    BuiltInStyle("Heading8", "Heading 8", "Heading8", "paragraph", "heading 8"),
    BuiltInStyle("Heading9", "Heading 9", "Heading9", "paragraph", "heading 9"),
    BuiltInStyle("DefaultParagraphFont", "Default Paragraph Font", None, "character", None),
    BuiltInStyle("TableNormal", "Normal Table", None, "table", None),
    BuiltInStyle("NoList", "No List", None, "numbering", None),
    BuiltInStyle("111111", "Outline List 2", None, "numbering", None),
    BuiltInStyle("1ai", "Outline List 1", None, "numbering", None),
    BuiltInStyle("Heading1Char", "Heading 1 Char", None, "character", None),
    BuiltInStyle("Heading2Char", "Heading 2 Char", None, "character", None),
    BuiltInStyle("Heading3Char", "Heading 3 Char", None, "character", None),
    BuiltInStyle("Heading4Char", "Heading 4 Char", None, "character", None),
    BuiltInStyle("Heading5Char", "Heading 5 Char", None, "character", None),
    BuiltInStyle("Heading6Char", "Heading 6 Char", None, "character", None),
    BuiltInStyle("Heading7Char", "Heading 7 Char", None, "character", None),
    BuiltInStyle("Heading8Char", "Heading 8 Char", None, "character", None),
    BuiltInStyle("Heading9Char", "Heading 9 Char", None, "character", None),
    BuiltInStyle("ArticleSection", "Outline List 3", None, "numbering", None),
    BuiltInStyle("BalloonText", "Balloon Text", None, "paragraph", None),
    BuiltInStyle("BalloonTextChar", "Balloon Text Char", None, "character", None),
    BuiltInStyle("Bibliography", "Bibliography", "Bibliography", "paragraph", None),
    BuiltInStyle("BlockText", "Block Text", None, "paragraph", None),
    BuiltInStyle("BodyText", "Body Text", None, "paragraph", None),
    BuiltInStyle("BodyTextChar", "Body Text Char", None, "character", None),
    BuiltInStyle("BodyText2", "Body Text 2", None, "paragraph", None),
    BuiltInStyle("BodyText2Char", "Body Text 2 Char", None, "character", None),
    BuiltInStyle("BodyText3", "Body Text 3", None, "paragraph", None),
    BuiltInStyle("BodyText3Char", "Body Text 3 Char", None, "character", None),
    BuiltInStyle("BodyTextFirstIndent", "Body Text First Indent", None, "paragraph", None),
    BuiltInStyle("BodyTextFirstIndentChar", "Body Text First Indent Char", None, "character", None),
    BuiltInStyle("BodyTextIndent", "Body Text Indent", None, "paragraph", None),
    BuiltInStyle("BodyTextIndentChar", "Body Text Indent Char", None, "character", None),
    BuiltInStyle("BodyTextFirstIndent2", "Body Text First Indent 2", None, "paragraph", None),
    BuiltInStyle("BodyTextFirstIndent2Char", "Body Text First Indent 2 Char", None, "character", None),
    BuiltInStyle("BodyTextIndent2", "Body Text Indent 2", None, "paragraph", None),
    BuiltInStyle("BodyTextIndent2Char", "Body Text Indent 2 Char", None, "character", None),
    BuiltInStyle("BodyTextIndent3", "Body Text Indent 3", None, "paragraph", None),
    BuiltInStyle("BodyTextIndent3Char", "Body Text Indent 3 Char", None, "character", None),
    BuiltInStyle("BookTitle", "Book Title", "BookTitle", "character", None),
    BuiltInStyle("Caption", "Caption", "Caption", "paragraph", "caption"),
    BuiltInStyle("Closing", "Closing", None, "paragraph", None),
    BuiltInStyle("ClosingChar", "Closing Char", None, "character", None),
    BuiltInStyle("ColorfulGrid", "Colorful Grid", None, "table", None),
    BuiltInStyle("CommentText", "Comment Text", None, "paragraph", "annotation text"),
    BuiltInStyle("CommentTextChar", "Comment Text Char", None, "character", None),
    BuiltInStyle("CommentSubject", "Comment Subject", None, "paragraph", "annotation subject"),
    BuiltInStyle("CommentSubjectChar", "Comment Subject Char", None, "character", None),
    BuiltInStyle("Date", "Date", None, "paragraph", None),
    BuiltInStyle("DateChar", "Date Char", None, "character", None),
    BuiltInStyle("DocumentMap", "Document Map", None, "paragraph", None),
    BuiltInStyle("DocumentMapChar", "Document Map Char", None, "character", None),
    BuiltInStyle("E-mailSignature", "E-mail Signature", None, "paragraph", None),
    BuiltInStyle("E-mailSignatureChar", "E-mail Signature Char", None, "character", None),
    BuiltInStyle("EndnoteText", "Endnote Text", "EndnoteText", "paragraph", "endnote text"),
    BuiltInStyle("EndnoteTextChar", "Endnote Text Char", None, "character", None),
    BuiltInStyle("EnvelopeAddress", "Envelope Address", None, "paragraph", "envelope address"),
    BuiltInStyle("EnvelopeReturn", "Envelope Return", None, "paragraph", "envelope return"),
    BuiltInStyle("Footer", "Footer", "Footer", "paragraph", "footer"),
    BuiltInStyle("FooterChar", "Footer Char", None, "character", None),
    BuiltInStyle("FootnoteText", "Footnote Text", "FootnoteText", "paragraph", "footnote text"),
    BuiltInStyle("FootnoteTextChar", "Footnote Text Char", None, "character", None),
    BuiltInStyle("Header", "Header", "Header", "paragraph", "header"),
    BuiltInStyle("HeaderChar", "Header Char", None, "character", None),
    BuiltInStyle("HTMLAddress", "HTML Address", None, "paragraph", None),
    BuiltInStyle("HTMLAddressChar", "HTML Address Char", None, "character", None),
    BuiltInStyle("HTMLPreformatted", "HTML Preformatted", None, "paragraph", None),
    BuiltInStyle("HTMLPreformattedChar", "HTML Preformatted Char", None, "character", None),
    BuiltInStyle("Index1", "Index 1", None, "paragraph", "index 1"),
    BuiltInStyle("Index2", "Index 2", None, "paragraph", "index 2"),
    BuiltInStyle("Index3", "Index 3", None, "paragraph", "index 3"),
    BuiltInStyle("Index4", "Index 4", None, "paragraph", "index 4"),
    BuiltInStyle("Index5", "Index 5", None, "paragraph", "index 5"),
    BuiltInStyle("Index6", "Index 6", None, "paragraph", "index 6"),
    BuiltInStyle("Index7", "Index 7", None, "paragraph", "index 7"),
    BuiltInStyle("Index8", "Index 8", None, "paragraph", "index 8"),
    BuiltInStyle("Index9", "Index 9", None, "paragraph", "index 9"),
    BuiltInStyle("IndexHeading", "Index Heading", None, "paragraph", "index heading"),
    BuiltInStyle("IntenseQuote", "Intense Quote", "IntenseQuote", "paragraph", None),
    BuiltInStyle("IntenseQuoteChar", "Intense Quote Char", None, "character", None),
    BuiltInStyle("List", "List", None, "paragraph", None),
    BuiltInStyle("List2", "List 2", None, "paragraph", None),
    BuiltInStyle("List3", "List 3", None, "paragraph", None),
    BuiltInStyle("List4", "List 4", None, "paragraph", None),
    BuiltInStyle("List5", "List 5", None, "paragraph", None),
    BuiltInStyle("ListBullet", "List Bullet", None, "paragraph", None),
    BuiltInStyle("ListBullet2", "List Bullet 2", None, "paragraph", None),
    BuiltInStyle("ListBullet3", "List Bullet 3", None, "paragraph", None),
    BuiltInStyle("ListBullet4", "List Bullet 4", None, "paragraph", None),
    BuiltInStyle("ListBullet5", "List Bullet 5", None, "paragraph", None),
    BuiltInStyle("ListContinue", "List Continue", None, "paragraph", None),
    BuiltInStyle("ListContinue2", "List Continue 2", None, "paragraph", None),
    BuiltInStyle("ListContinue3", "List Continue 3", None, "paragraph", None),
    BuiltInStyle("ListContinue4", "List Continue 4", None, "paragraph", None),
    BuiltInStyle("ListContinue5", "List Continue 5", None, "paragraph", None),
    BuiltInStyle("ListNumber", "List Number", None, "paragraph", None),
    BuiltInStyle("ListNumber2", "List Number 2", None, "paragraph", None),
    BuiltInStyle("ListNumber3", "List Number 3", None, "paragraph", None),
    BuiltInStyle("ListNumber4", "List Number 4", None, "paragraph", None),
    BuiltInStyle("ListNumber5", "List Number 5", None, "paragraph", None),
    BuiltInStyle("ListParagraph", "List Paragraph", "ListParagraph", "paragraph", None),
    BuiltInStyle("MacroText", "Macro Text", None, "paragraph", "macro"),
    BuiltInStyle("MacroTextChar", "Macro Text Char", None, "character", None),
    BuiltInStyle("MessageHeader", "Message Header", None, "paragraph", None),
    BuiltInStyle("MessageHeaderChar", "Message Header Char", None, "character", None),
    BuiltInStyle("NoSpacing", "No Spacing", "NoSpacing", "paragraph", None),
    BuiltInStyle("NormalWeb", "Normal (Web)", None, "paragraph", None),
    BuiltInStyle("NormalIndent", "Normal Indent", None, "paragraph", None),
    BuiltInStyle("NoteHeading", "Note Heading", None, "paragraph", None),
    BuiltInStyle("NoteHeadingChar", "Note Heading Char", None, "character", None),
    BuiltInStyle("PlainText", "Plain Text", None, "paragraph", None),
    BuiltInStyle("PlainTextChar", "Plain Text Char", None, "character", None),
    BuiltInStyle("Quote", "Quote", "Quote", "paragraph", None),
    BuiltInStyle("QuoteChar", "Quote Char", None, "character", None),
    BuiltInStyle("Salutation", "Salutation", None, "paragraph", None),
    BuiltInStyle("SalutationChar", "Salutation Char", None, "character", None),
    BuiltInStyle("Signature", "Signature", None, "paragraph", None),
    BuiltInStyle("SignatureChar", "Signature Char", None, "character", None),
    BuiltInStyle("Subtitle", "Subtitle", "Subtitle", "paragraph", None),
    BuiltInStyle("SubtitleChar", "Subtitle Char", None, "character", None),
    BuiltInStyle("TableofAuthorities", "Table of Authorities", None, "paragraph", "table of authorities"),
    BuiltInStyle("TableofFigures", "Table of Figures", None, "paragraph", "table of figures"),
    BuiltInStyle("Title", "Title", "Title", "paragraph", None),
    BuiltInStyle("TitleChar", "Title Char", None, "character", None),
    BuiltInStyle("TOAHeading", "TOA Heading", None, "paragraph", "toa heading"),
    BuiltInStyle("TOC1", "TOC 1", "Toc1", "paragraph", "toc 1"),
    BuiltInStyle("TOC2", "TOC 2", "Toc2", "paragraph", "toc 2"),
    BuiltInStyle("TOC3", "TOC 3", "Toc3", "paragraph", "toc 3"),
    BuiltInStyle("TOC4", "TOC 4", "Toc4", "paragraph", "toc 4"),
    BuiltInStyle("TOC5", "TOC 5", "Toc5", "paragraph", "toc 5"),
    BuiltInStyle("TOC6", "TOC 6", "Toc6", "paragraph", "toc 6"),
    BuiltInStyle("TOC7", "TOC 7", "Toc7", "paragraph", "toc 7"),
    BuiltInStyle("TOC8", "TOC 8", "Toc8", "paragraph", "toc 8"),
    BuiltInStyle("TOC9", "TOC 9", "Toc9", "paragraph", "toc 9"),
    BuiltInStyle("TOCHeading", "TOC Heading", "TocHeading", "paragraph", None),
    BuiltInStyle("CommentReference", "Comment Reference", None, "character", "annotation reference"),
    BuiltInStyle("Emphasis", "Emphasis", "Emphasis", "character", None),
    BuiltInStyle("EndnoteReference", "Endnote Reference", "EndnoteReference", "character", "endnote reference"),
    BuiltInStyle("FollowedHyperlink", "FollowedHyperlink", None, "character", None),
    BuiltInStyle("FootnoteReference", "Footnote Reference", "FootnoteReference", "character", "footnote reference"),
    BuiltInStyle("HTMLAcronym", "HTML Acronym", None, "character", None),
    BuiltInStyle("HTMLCite", "HTML Cite", None, "character", None),
    BuiltInStyle("HTMLCode", "HTML Code", None, "character", None),
    BuiltInStyle("HTMLDefinition", "HTML Definition", None, "character", None),
    BuiltInStyle("HTMLKeyboard", "HTML Keyboard", None, "character", None),
    BuiltInStyle("HTMLSample", "HTML Sample", None, "character", None),
    BuiltInStyle("HTMLTypewriter", "HTML Typewriter", None, "character", None),
    BuiltInStyle("HTMLVariable", "HTML Variable", None, "character", None),
    BuiltInStyle("Hyperlink", "Hyperlink", "Hyperlink", "character", None),
    BuiltInStyle("IntenseEmphasis", "Intense Emphasis", "IntenseEmphasis", "character", None),
    BuiltInStyle("IntenseReference", "Intense Reference", "IntenseReference", "character", None),
    BuiltInStyle("LineNumber", "Line Number", None, "character", "line number"),
    BuiltInStyle("PageNumber", "Page Number", None, "character", "page number"),
    BuiltInStyle("PlaceholderText", "Placeholder Text", None, "character", None),
    BuiltInStyle("Strong", "Strong", "Strong", "character", None),
    BuiltInStyle("SubtleEmphasis", "Subtle Emphasis", "SubtleEmphasis", "character", None),
    BuiltInStyle("SubtleReference", "Subtle Reference", "SubtleReference", "character", None),
    BuiltInStyle("TableGrid", "Table Grid", "TableGrid", "table", None),
    BuiltInStyle("PlainTable1", "Plain Table 1", "PlainTable1", "table", None),
    BuiltInStyle("PlainTable2", "Plain Table 2", "PlainTable2", "table", None),
    BuiltInStyle("PlainTable3", "Plain Table 3", "PlainTable3", "table", None),
    BuiltInStyle("PlainTable4", "Plain Table 4", "PlainTable4", "table", None),
    BuiltInStyle("PlainTable5", "Plain Table 5", "PlainTable5", "table", None),
    BuiltInStyle("GridTable1Light", "Grid Table 1 Light", "GridTable1Light", "table", None),
    BuiltInStyle("ListTable1Light", "List Table 1 Light", "ListTable1Light", "table", None),
)

#: The Office JS ``Word.Style`` values, in Office JS's order, ``"Other"``
#: excluded (it is read, never set).
WORD_STYLE_VALUES: tuple[str, ...] = tuple(
    dict.fromkeys(s.built_in for s in BUILT_IN_STYLES if s.built_in is not None)
)

_BY_ID: dict[str, BuiltInStyle] = {s.style_id.lower(): s for s in BUILT_IN_STYLES}
_BY_BUILT_IN: dict[str, BuiltInStyle] = {
    s.built_in.lower(): s for s in BUILT_IN_STYLES if s.built_in is not None
}
_BY_NAME: dict[str, BuiltInStyle] = {s.name.lower(): s for s in BUILT_IN_STYLES}
_BY_STORED: dict[str, BuiltInStyle] = {
    (s.stored_name or s.name).lower(): s for s in BUILT_IN_STYLES
}

#: Where a lower-case id and a lower-case display name are the same thing.
_COMPACT: dict[str, BuiltInStyle] = {s.name.replace(" ", "").lower(): s for s in BUILT_IN_STYLES}

_SPACED = re.compile(r"(?<=[a-z0-9])(?=[A-Z])|(?<=[A-Za-z])(?=[0-9])")


def built_in_of(style_id: str) -> str:
    """Office JS's ``style_built_in`` for a style id: a ``Word.Style`` value or ``"Other"``.

    ``built_in_of("TOC1")`` is ``"Toc1"``, ``built_in_of("MyStyle")`` is
    ``"Other"``. Spaces are ignored, so a display name works too.
    """
    entry = _BY_ID.get(style_id.replace(" ", "").lower()) or _BY_BUILT_IN.get(
        style_id.replace(" ", "").lower()
    )
    if entry is not None and entry.built_in is not None:
        return entry.built_in
    return "Other"


def id_of_built_in(value: str) -> str:
    """The style id for a ``Word.Style`` value, in Word's spelling (``"TOC1"``).

    Leniently accepts the display name (``"Heading 1"``) as well, as the
    TypeScript engine does. ``"Other"`` cannot be set, as in Office JS.

    Raises:
        StyleError: `value` is ``"Other"``.
    """
    from docx4j_py.model.content.errors import StyleError

    if value == "Other":
        raise StyleError(
            "style_built_in cannot be set to 'Other'",
            code="style.other",
            hint="set style to the display name of a custom style, or style_id to its id",
        )
    compact = value.replace(" ", "")
    lower = compact.lower()
    entry = _BY_BUILT_IN.get(lower) or _BY_ID.get(lower) or _COMPACT.get(lower)
    return entry.style_id if entry is not None else compact


def display_name_of(style_id: str, stored_name: str | None = None) -> str:
    """The display name of a style id, given the ``w:name`` the document stores.

    A built-in style is known by its stored name, whatever its id
    (``berschrift2``, ``heading 2``: ``"Heading 2"``; CR-051 section 3.1), and
    any other style answers with that name. With no stored name to go by, a
    built-in id answers from :data:`BUILT_IN_STYLES`, and any other gets its
    spaces back (``"MyOwnStyle"`` to ``"My Own Style"``).
    """
    if stored_name:
        entry = _BY_STORED.get(_first_name(stored_name))
        return entry.name if entry is not None else stored_name
    entry = _BY_ID.get(style_id.lower())
    if entry is not None:
        return entry.name
    return _SPACED.sub(" ", style_id)


# ---------------------------------------------------------------------------
# the document's own version of a built-in style (CR-051 Phase A2)
# ---------------------------------------------------------------------------


@dataclasses.dataclass(frozen=True, slots=True)
class _Fact:
    """What finding a style takes: a ``w:style``'s id, type, name, two flags and link."""

    style_id: str
    kind: str
    name: str
    custom: bool
    default: bool
    link: str


def _first_name(stored: str) -> str:
    """A stored name to compare: lower case, and up to its first comma.

    Word reads a built-in's name in any case (round ``styleids-w1``, p1 and p2).
    It does **not** read ``heading 2,h2`` as its heading 2 (p3); taking the name
    before the comma is this package's choice, and docx4j's, so that no second
    "heading 2" is added beside one.
    """
    return stored.partition(",")[0].strip().lower()


def _facts_of(part: Any) -> list[_Fact]:
    """The styles a styles part defines, in its order, **without unmarshalling it**.

    From the tree where the part is unmarshalled, else from its bytes with lxml,
    as :func:`style_ids_of` reads them. A part that will not parse defines none.
    """
    from docx4j_py.model.values import effective, on_off

    if part is None:
        return []
    out: list[_Fact] = []
    if part.is_unmarshalled:
        for style in getattr(part.contents, "style", None) or ():
            if getattr(style, "style_id", None):
                out.append(
                    _Fact(
                        str(style.style_id),
                        _kind_of(style),
                        _stored_name(style) or "",
                        on_off(effective(style, "custom_style")),
                        on_off(effective(style, "default")),
                        getattr(getattr(style, "link", None), "val", None) or "",
                    )
                )
        return out
    from lxml import etree

    w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    try:
        root = etree.fromstring(part.read_xml())
    except Exception:  # noqa: BLE001 - a styles part that will not parse defines none
        return []

    def value_of(style: Any, name: str) -> str:
        found = style.find(f"{w}{name}")
        return "" if found is None else found.get(f"{w}val") or ""

    for style in root.findall(f"{w}style"):
        if style.get(f"{w}styleId"):
            out.append(
                _Fact(
                    style.get(f"{w}styleId"),
                    style.get(f"{w}type") or "paragraph",
                    value_of(style, "name"),
                    on_off(style.get(f"{w}customStyle"), default=False),
                    on_off(style.get(f"{w}default"), default=False),
                    value_of(style, "link"),
                )
            )
    return out


def _kind_of(style: Any) -> str:
    value = getattr(style, "type_value", None)
    return "paragraph" if value is None else str(getattr(value, "value", value))


def _is_linked_char(entry: BuiltInStyle) -> bool:
    """One of the built-ins' linked character styles, which Word itself writes ``w:customStyle="1"``."""
    return entry.type == "character" and entry.name.endswith(" Char")


def _is_entry(entry: BuiltInStyle, kind: str, name: str, custom: bool) -> bool:
    """Whether a style with these facts is the document's version of this built-in."""
    return (
        kind == entry.type
        and _first_name(name) == (entry.stored_name or entry.name).lower()
        and (not custom or _is_linked_char(entry))
    )


def _own_id(facts: list[_Fact], style_id: str) -> str | None:
    """The document's id for the built-in style whose English id is `style_id`, or None where it has none.

    One rule, shared with docx4j (CR-051 section 3.1): the style with the
    built-in's stored name and type, a custom one only where the built-in is
    custom itself. **The id is never evidence**, as it isn't for Word: a German
    document's Normal is ``Standard``, and a style of id ``Normal`` with another
    name is not Normal. Of two with one name the last, which is the definition
    Word keeps; one whose name goes on after a comma only where there is no
    other, since Word doesn't read that one as the built-in. A linked character style is found through its paragraph
    style's ``w:link``, its name being in the document's language
    (``Überschrift 2 Zchn``). A style with no ``w:name`` has only its id to go by.
    """
    entry = _BY_ID.get(style_id.lower())
    if entry is None:
        return None
    named = [f for f in reversed(facts) if _is_entry(entry, f.kind, f.name, f.custom)]
    if named:
        return next((f.style_id for f in named if "," not in f.name), named[0].style_id)
    if _is_linked_char(entry):
        partner = _own_id(facts, entry.style_id[: -len("Char")])
        link = next((fact.link for fact in facts if fact.style_id == partner), "")
        if link and any(fact.style_id == link for fact in facts):
            return link
    if any(fact.style_id == entry.style_id and not fact.name for fact in facts):
        return entry.style_id
    return None


def find_own_style_id(package: Any, style_id: str) -> str | None:
    """The id this document gives a built-in style, or None where it defines no such style.

    ``find_own_style_id(package, "Heading2")`` is ``"berschrift2"`` in a
    document from German Word. Extension; a read, which unmarshals nothing.
    """
    part = getattr(package, "style_definitions_part", None) if package is not None else None
    return _own_id(_facts_of(part), style_id)


def own_style_id(package: Any, style_id: str) -> str:
    """:func:`find_own_style_id`, or `style_id` itself where the document defines no such style."""
    return find_own_style_id(package, style_id) or style_id


def _style_read(package: Any, style_id: str) -> Any:
    """The document's typed ``w:style`` for an id, for a getter: from the resolver's reading, which is kept.

    None where there is none, or where the styles part will not parse.
    """
    part = getattr(package, "style_definitions_part", None) if package is not None else None
    if part is None:
        return None
    if part.is_unmarshalled:
        return next(
            (s for s in styles_of(package) if getattr(s, "style_id", None) == style_id), None
        )
    from docx4j_py.model.property_resolver import resolver_of

    try:
        resolver = resolver_of(package)
        return None if resolver is None else resolver.get_style(style_id)
    except Exception:  # noqa: BLE001 - a getter answers from the id where the styles cannot be read
        return None


def built_in_name_of(package: Any, style_id: str) -> str:
    """Office JS's ``style_built_in`` for a style id **in this document**: a ``Word.Style`` value or ``"Other"``.

    By the name the document stores, as the setter finds the style, so
    ``berschrift2`` is ``"Heading2"``. An id the document doesn't define answers
    as :func:`built_in_of` does.
    """
    style = _style_read(package, style_id)
    stored = _stored_name(style) if style is not None else None
    if not stored:
        return built_in_of(style_id)
    from docx4j_py.model.values import effective, on_off

    entry = _BY_STORED.get(_first_name(stored))
    if entry is None or entry.built_in is None:
        return "Other"
    custom = on_off(effective(style, "custom_style"))
    return entry.built_in if _is_entry(entry, _kind_of(style), stored, custom) else "Other"


def styles_of(package: Any, *, unmarshal: bool = False) -> list[Any]:
    """The ``w:style`` list of the package's styles part.

    Empty unless the part is already unmarshalled: a *read* of ``style`` must
    not mark ``styles.xml`` for re-marshalling, which is what section 4 means by
    "nothing is unmarshalled for it". `unmarshal` is the opt-in a *write* takes,
    because a write has to validate the name against what the document defines.
    """
    part = getattr(package, "style_definitions_part", None)
    if part is None:
        return []
    if not unmarshal and not part.is_unmarshalled:
        return []
    try:
        styles = part.contents
    except Exception:  # noqa: BLE001 - a styles part that will not parse is no styles
        return []
    return list(getattr(styles, "style", None) or ())


def _stored_name(style: Any) -> str | None:
    return getattr(getattr(style, "name", None), "val", None)


def style_name_of(package: Any, style_id: str) -> str:
    """Office JS's ``style``: the display name of a style id, in this package."""
    style = _style_read(package, style_id)
    return display_name_of(style_id, _stored_name(style) if style is not None else None)


def style_id_of(package: Any, name: str, *, validate: bool = False, define: bool = False) -> str:
    """The style id for what ``style`` accepts: a display name, a stored name or an id.

    Resolved against the styles part, by name and then by id, and otherwise
    against :data:`BUILT_IN_STYLES` and by removing spaces. The part is read
    without unmarshalling it, unless `validate` is on, which unmarshals it.

    Args:
        package: the package whose styles part to resolve against; None for
            a body with no package.
        name: a display name (``"Heading 1"``), a stored name (``"heading 1"``)
            or an id (``"Heading1"``).
        validate: refuse a name the document does not define and that is not a
            built-in style.
        define: a built-in style the document does not define is **defined**
            (:func:`define_built_in`) rather than left dangling. Every setter
            passes it; ``style_id`` does not (section 14.9).

    Raises:
        StyleError: `validate` is on and nothing matches; the message lists the
            five closest names the document does define.
    """
    lower = name.lower()
    compact = name.replace(" ", "")
    styles = styles_of(package, unmarshal=validate)
    part = getattr(package, "style_definitions_part", None) if package is not None else None
    facts = _facts_of(part)
    named = [
        fact
        for fact in facts
        if fact.name
        and lower
        in (fact.name.lower(), _first_name(fact.name), display_name_of(fact.style_id, fact.name).lower())
    ]
    if named:  # the built-in before a custom style of the same name
        return next((fact.style_id for fact in named if not fact.custom), named[0].style_id)
    for fact in facts:
        by_id = {fact.style_id.lower(), "" if fact.name else display_name_of(fact.style_id).lower()}
        if lower in by_id:
            return fact.style_id

    entry = (
        _BY_NAME.get(lower)
        or _BY_STORED.get(lower)
        or _BY_ID.get(compact.lower())
        or _BY_BUILT_IN.get(compact.lower())
    )
    if entry is not None:
        if define:
            return define_built_in(package, entry.style_id)
        return _own_id(facts, entry.style_id) or entry.style_id
    if not validate:
        return compact

    from docx4j_py.model.content.errors import StyleError

    known: list[str] = []
    for style in styles:
        style_id = getattr(style, "style_id", None)
        if style_id:
            known.append(display_name_of(style_id, _stored_name(style)))
    closest = difflib.get_close_matches(name, sorted(set(known)), n=5, cutoff=0.0)
    listed = ", ".join(repr(c) for c in closest) if closest else "none"
    raise StyleError(
        f"no style named {name!r} in this document; the closest are {listed}",
        hint=(
            "pass one of those names, a built-in style such as 'Heading 1', "
            "or set style_id to write the id as it stands"
        ),
    )


# ---------------------------------------------------------------------------
# defining a style the document lacks (CR-003 section 14.9; Phase K's machinery,
# moved here from docx4j_py.model.markdown.importer, where the rule does not live)
# ---------------------------------------------------------------------------

_W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

#: The two styles Word has no built-in equivalent of --- the ones markdown's
#: code spans and code blocks need --- exactly as Java ``ImportStyles`` writes
#: them. Everything else comes from ``KnownStyles.xml``.
CUSTOM_STYLE_XML: dict[str, str] = {
    "CodeChar": (
        f'<w:style {_W} w:type="character" w:styleId="CodeChar">'
        '<w:name w:val="Code Char"/>'
        "<w:rPr>"
        '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/>'
        '<w:sz w:val="20"/><w:szCs w:val="20"/>'
        '<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/>'
        "</w:rPr>"
        "</w:style>"
    ),
    "SourceCode": (
        f'<w:style {_W} w:type="paragraph" w:styleId="SourceCode">'
        '<w:name w:val="Source Code"/>'
        '<w:basedOn w:val="Normal"/>'
        "<w:pPr>"
        "<w:keepLines/>"
        '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>'
        '<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/>'
        "</w:pPr>"
        "<w:rPr>"
        '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/>'
        "<w:noProof/>"
        '<w:sz w:val="20"/><w:szCs w:val="20"/>'
        "</w:rPr>"
        "</w:style>"
    ),
}

_known_styles_cache: dict[str, Any] | None = None


def _known_styles() -> dict[str, Any]:
    """docx4j's ``KnownStyles.xml``, by style id, parsed once per process."""
    global _known_styles_cache  # one cache for the process
    if _known_styles_cache is None:
        from importlib import resources

        from docx4j_py.openpackaging.parts.wml import StyleDefinitionsPart

        part = StyleDefinitionsPart()
        part.set_bytes((resources.files("docx4j_py.resources") / "KnownStyles.xml").read_bytes())
        found: dict[str, Any] = {}
        for style in getattr(part.contents, "style", None) or ():
            style_id = getattr(style, "style_id", None)
            if style_id:
                found[str(style_id)] = style
        _known_styles_cache = found
    return _known_styles_cache


def style_ids_of(part: Any) -> set[str]:
    """The style ids a styles part defines, **without unmarshalling it**.

    Read from the part's bytes with lxml when the part is untouched, the way
    :mod:`docx4j_py.model.content.describe` reads, so that a style the document
    already has costs no re-marshalling.
    """
    ids: set[str] = set()
    if part.is_unmarshalled:
        for style in getattr(part.contents, "style", None) or ():
            style_id = getattr(style, "style_id", None)
            if style_id:
                ids.add(str(style_id))
    else:
        from lxml import etree

        w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        try:
            root = etree.fromstring(part.read_xml())
        except Exception:  # noqa: BLE001 - a styles part that will not parse defines none
            root = None
        if root is not None:
            for style in root.findall(f"{w}style"):
                style_id = style.get(f"{w}styleId")
                if style_id:
                    ids.add(style_id)
    return ids


def _add_styles_part(package: Any) -> Any:
    """An empty ``/word/styles.xml``, with its relationship, for a package that has none.

    Empty on purpose (CR-047 Q8 (b)): an absent ``w:docDefaults`` reads as
    Word's own, so the part changes nothing the added styles do not name, and a
    part added to an existing document states no language (the ports' language
    policy, rule 4). Made as
    :func:`~docx4j_py.model.content.lists.numbering_part_of` makes its part, so
    a trial takes it back.
    """
    from docx4j_py.model.content.picture import note_added_part
    from docx4j_py.openpackaging.parts.wml import StyleDefinitionsPart
    from docx4j_py.wml import Styles

    new = StyleDefinitionsPart()
    new.set_contents(Styles())
    main = package.get_main_document_part()
    had_override = package.content_type_manager.get_override_content_type(new.part_name)
    relationship = main.add_target_part(new)
    note_added_part(package, new, relationship, main, added_content_type=had_override is None)
    wrap = getattr(package, "trial_part", None)
    return wrap(new) if wrap is not None else new


def ensure_style(
    package: Any,
    style_id: str,
    *,
    touched: set[str] | None = None,
    defined: set[str] | None = None,
) -> str:
    """Make sure the document defines `style_id`, adding the definition if not.

    docx4j ``ImportStyles.ensureKnown`` / ``ensureCustom``: a style the
    template already defines is **never** replaced; one docx4j knows
    (``KnownStyles.xml``, 164 of them) is activated on demand; the two code
    styles Word has no equivalent of come from :data:`CUSTOM_STYLE_XML`.

    **A built-in style the document has under another id is used, never added
    again** (CR-051 Phase A2; :func:`_own_id`). Word merges two styles of one
    built-in name and keeps the last definition, so a second one redraws the
    document's own text. What is added is based on the document's own styles,
    and takes a new id where another style has the English one.

    **A linked style brings its partner** (CR-051 Q4): Heading 1 is added with
    *Heading 1 Char*, as Word's files have them. Word drops a ``w:link`` that
    names nothing. A partner the document has is linked to, not added.

    **This unmarshals ``/word/styles.xml``** when it has to add anything, which
    marks that part for re-marshalling on the next save. It reads without
    unmarshalling, so a style that is already there costs nothing. A package
    with no styles part is given one holding only what is added
    (:func:`_add_styles_part`); an id nothing defines adds no part.

    Args:
        package: the ``WordprocessingMLPackage``.
        style_id: ``"Heading1"``, ``"ListParagraph"``, ``"CodeChar"``, ...
        touched: a set the part name is added to when the part was changed.
        defined: a set of the part's ids the caller is keeping, which the ids of
            the styles added here are added to. It isn't read: whether the document
            has the style is read from the part, by name.

    Returns:
        The id to write: the document's own for a built-in style it defines,
        else the added definition's, which is `style_id` unless it was taken.

    Raises:
        StyleError: the id is neither defined, nor known to docx4j, nor one of
            the two custom ones.
    """
    from docx4j_py.model.content.errors import StyleError

    if package is None:
        return style_id  # a body with no package: nowhere to put a definition
    part = getattr(package, "style_definitions_part", None)
    facts = _facts_of(part)
    own = _own_id(facts, style_id)
    if own is not None:
        return own
    ids = {fact.style_id for fact in facts}
    if style_id in ids and style_id.lower() not in _BY_ID:
        return style_id  # one of the document's own, by its own id

    definition = _known_styles().get(style_id)
    if definition is not None:
        new = deep_copy(definition)
        _reconcile_style_numbering(package, style_id, new, touched)
    elif style_id in CUSTOM_STYLE_XML:
        from docx4j_py.wml import wml

        new = wml(CUSTOM_STYLE_XML[style_id], wrapper="styles")
    else:
        raise StyleError(
            f"this document does not define the style {style_id!r} and docx4j does not know it",
            code="style.not_creatable",
            hint="add the style to the document, or pass a style docx4j's KnownStyles.xml has",
        )
    added = [new]
    link, partner = new.link, _known_styles().get(getattr(new.link, "val", None))
    fit_definition(new, facts)
    if partner is not None and _own_id(facts, partner.style_id) is None:
        partner = deep_copy(partner)
        _reconcile_style_numbering(package, partner.style_id, partner, touched)
        back = partner.link
        fit_definition(partner, facts)
        link.val, back.val = partner.style_id, new.style_id
        new.link, partner.link = link, back
        added.append(partner)
    if part is None:
        part = _add_styles_part(package)
    styles = part.contents
    if styles.style is None:
        styles.style = ChildList([], owner=styles, field="style")
    for style in added:
        styles.style.append(style)
        link_parents(style)
        style.parent = styles
        if defined is not None:
            defined.add(style.style_id)
    if touched is not None:
        touched.add(str(part.part_name))
    # a style may carry a w:numPr, so the numbering emulator's map of what each
    # paragraph style contributes is now stale (CR-003 Phase H)
    from docx4j_py.model.listnumbering import invalidate_styles

    invalidate_styles(package)
    return new.style_id


def fit_definition(style: Any, facts: list[_Fact]) -> None:
    """Point a definition being added at the document's own styles, in place. CR-051 section 3.1.

    ``w:basedOn``, ``w:link`` and ``w:next`` name styles by their English ids:
    each becomes the document's id for that style. One the document doesn't
    define is left as it is, unless another style has that id, which the added
    style would then follow: it is dropped. The definition takes a new id where
    its own is another style's, as Word's save does (``TableNormal1``), and
    isn't a second ``w:default`` of its type.
    """
    ids = {fact.style_id for fact in facts}
    for field in ("based_on", "link", "next"):
        reference = getattr(style, field, None)
        named = getattr(reference, "val", None)
        if not named:
            continue
        own = _own_id(facts, named)
        if own is not None:
            reference.val = own
        elif named in ids:
            setattr(style, field, None)
    taken = {style_id.lower() for style_id in ids}
    base, number = style.style_id, 0
    while style.style_id.lower() in taken or (number and style.style_id.lower() in _BY_ID):
        number += 1
        style.style_id = f"{base}{number}"
    kind = _kind_of(style)
    if any(fact.default and fact.kind == kind for fact in facts):
        style.default = None


#: The known styles whose numbering is made real when their definition is added:
#: the family prefix, and the kind of definition it gets.
_NUMBERED_STYLE_FAMILIES: tuple[tuple[str, str], ...] = (
    ("ListBullet", "Bullet"),
    ("ListNumber", "Number"),
)


def _reconcile_style_numbering(package: Any, style_id: str, style: Any, touched: set[str] | None) -> None:
    """Give a definition being added a list of its own, or none: never one of the document's.

    docx4j 17.3.9's ``KnownStyles.xml`` carries the style-level numbering of the
    Word save it was cut from, without the lists: ``ListBullet`` to
    ``ListBullet5`` name ``w:numId`` 4 to 8, ``ListNumber`` to ``ListNumber5`` 9
    to 13, every ``Heading`` 3, and the three list styles 1 to 3. So a numId
    there says nothing about this document. Where the document doesn't define
    it, Word's response is arbitrary (CR-003 section 20.9). Where it does, it is
    some list of the document's, and the paragraph would join it, a heading
    reading as its next item (CR-051 section 1.1).

    The bullet and number families therefore always get a definition of their
    kind from docx4j's defaults, one ``w:num`` per style, as Word's template
    has. Any other style-level ``w:numPr`` naming a list is dropped, which is
    what Word's own Heading styles carry. One naming none is kept: ``Subtitle``'s
    level, and ``TOCHeading``'s numId 0, which turns numbering off.
    """
    p_pr = getattr(style, "p_pr", None)
    num_pr = getattr(p_pr, "num_pr", None) if p_pr is not None else None
    num_id = getattr(getattr(num_pr, "num_id", None), "val", None) if num_pr is not None else None
    if num_id is None or str(num_id) == "0":
        return
    kind = next((k for prefix, k in _NUMBERED_STYLE_FAMILIES if style_id.startswith(prefix)), None)
    if kind is None:
        p_pr.num_pr = None
        return
    from docx4j_py.model.content.lists import add_abstract_definition

    num = add_abstract_definition(package, kind, touched=touched)  # type: ignore[arg-type]
    num_pr.num_id.val = num.num_id


def define_built_in(package: Any, style_id: str) -> str:
    """Define `style_id` when it is a built-in style this document does not define.

    The Phase B correction of CR-003 section 14.9: Word does **not** materialise
    a definition for a dangling ``w:pStyle`` / ``w:tblStyle`` id, it falls back
    to Normal, so a setter writing a built-in id has to put the definition in
    first. What a setter calls; ``style_id`` deliberately does not.

    Leaves everything else alone --- a custom id (the ``style_id`` escape
    hatch) and the seven modern table styles ``KnownStyles.xml`` predates ---
    and never unmarshals the styles part, or adds one, unless it adds a style.
    When it does add, ``/word/styles.xml`` goes into the
    :class:`~docx4j_py.model.content.reports.ChangeReport` being collected.

    Returns:
        The id to write, as :func:`ensure_style` returns it: the document's own
        for a style it defines under another id.
    """
    from docx4j_py.model.content.errors import StyleError

    if package is None or not style_id or style_id.lower() not in _BY_ID:
        return style_id
    touched: set[str] = set()
    try:
        written = ensure_style(package, style_id, touched=touched)
    except StyleError as error:
        if error.code != "style.not_creatable":
            raise
        # a Word.Style value docx4j's KnownStyles.xml has no definition for:
        # the seven modern table styles. Nothing to add, so write the id.
        return style_id
    if touched:
        from docx4j_py.model.content.reports import current_recorder

        parts = getattr(current_recorder(package), "parts", None)
        if parts is not None:
            for name in sorted(touched):
                if name not in parts:
                    parts.append(name)
    return written
