"""Which of a story's complex fields have no ``end``, and which field code Word shows as text. CR-011 section 20.

A complex field whose story holds no ``w:fldChar`` ``end`` for it is no field,
as Word 365 reads it (round ``core-ts-field-no-end``, 16 files; docx4j
``9b5305623``, its CR-046 section 13; core-ts CR-012 section 36.9): it is not
computed, is no link and hides nothing, and its code and all that follows its
``begin`` are the document's text. Read as a field, it took the rest of its
story for its code or its stored result, which was then left out.

* **The pairing.** Each ``end`` closes the last ``begin`` still open, in one
  story, over the runs the view reads: an ``end`` tracked as deleted ends
  nothing in the accepted view, and its field in the original. What is open
  where the story ends has no end (:meth:`FieldEnds.has_none`).
* **The code.** A ``w:instrText`` in no field's code is text
  (:meth:`FieldEnds.is_text`): the code of a field with no end, one in the
  stored result of a field that has its end, one near no field at all. Except
  code that is some field's in the document **as stored**, whatever is
  tracked. A field deleted in part leaves none in the accepted view, going
  whole (WD REQ-409, :mod:`docx4j_py.model.revisions.fields`), but for one
  whose begin and end are in different lists, which nobody has asked Word
  about: its code is not shown, as before.
"""

from __future__ import annotations

from typing import Any

from docx4j_py.child import (
    is_alternate_content,
    is_any_element,
    iter_children,
    mce_branch,
    mce_branch_content,
)
from docx4j_py.model.revisions import trees as rtrees
from docx4j_py.model.revisions.fields import partly_deleted_fields
from docx4j_py.model.text.extractor import (
    _TXBX,
    Extractor,
    _attr,
    _local,
    _Paragraph,
    _Story,
    _v,
)
from docx4j_py.model.text.result import TextBlock

__all__ = ["FieldEnds", "story_items_of"]

_CODE = frozenset({"instrText", "delInstrText"})
#: What anchors stories of its own, and holds nothing else of the story it is in.
_ANCHORS = frozenset({"drawing", "pict", "object"})


def fld_char_type(item: Any) -> Any:
    """A ``w:fldChar``'s ``begin``, ``separate`` or ``end``, typed or a wildcard."""
    return _v(_attr(item, "fldCharType")) if is_any_element(item) else _v(getattr(item, "fld_char_type", None))


def story_items_of(content: Any) -> list | None:
    """The items of the story an object is in, or is, found through its parents; None for one in none.

    docx4j ``Extractor.storyItemsOf``: a body (a glossary entry's too), a
    header, a footer, a note, a comment or a text box.
    """
    from docx4j_py import wml

    stories = (wml.Body1, wml.Hdr, wml.Ftr, wml.CTFtnEdn, rtrees.cls("CTTxbxContent"))
    node = content
    while node is not None:
        if isinstance(node, stories):
            return rtrees.block_items(node)
        if isinstance(node, wml.Document):
            return None if node.body is None else node.body.content
        node = getattr(node, "parent", None)
    return None


class FieldEnds:
    """One story's field characters as a reading's view leaves them, paired when its first field is met.

    Kept by the story (``_Story.field_ends``), so a story with no field costs
    nothing. Content read on its own is looked up in the whole story it is in,
    but only for a field it doesn't end itself: an ``end`` within the content
    is the same field's in the story.
    """

    __slots__ = ("_extractor", "_items", "_open", "_open_in_whole", "_repeated", "_story", "_text", "_whole")

    def __init__(self, extractor: Extractor, story: _Story, items: list, whole: list | None) -> None:
        """The pairing of a story's `items`; `whole`, for content read on its own, the items of the story it is in."""
        self._extractor = extractor
        self._story = story
        self._items = items
        self._whole = None if whole is items else whole
        #: The repeated items the story is read in (REQ-509), which its bound controls' values depend on.
        self._repeated = list(extractor._repeated)
        # each by ``id``, holding the element, so that the id stays its own
        self._open: dict[int, Any] | None = None
        self._open_in_whole: dict[int, Any] | None = None
        self._text: dict[int, Any] | None = None

    def has_none(self, begin: Any) -> bool:
        """Whether the field this ``w:fldChar`` begins has no end in its story, as the view leaves it."""
        if self._open is None:
            self._open = self._pair(self._items)
        if id(begin) not in self._open or self._whole is None:
            return id(begin) in self._open
        if self._open_in_whole is None:
            self._open_in_whole = self._pair(self._whole)
        return id(begin) in self._open_in_whole

    def is_text(self, instruction: Any) -> bool:
        """Whether a ``w:instrText`` met outside every field's code is text: in no field's code as stored either."""
        if self._text is None:
            self._text = _code_in_no_field(self._extractor, self._items if self._whole is None else self._whole)
        return id(instruction) in self._text

    def going(self) -> dict[int, tuple[Any, Any]]:
        """What goes with a field of the story that is deleted in part, for ``markup`` (WD REQ-409)."""
        fields = partly_deleted_fields(self._items if self._whole is None else self._whole)
        return {} if fields is None else fields.marked()

    def crossed(self, content: list, para: _Paragraph, state: Any) -> bool:
        """Whether a complex field begins or ends in these run-level items with its other end outside them."""
        pairing = _Pairing(self._extractor, list(self._extractor._repeated))
        pairing.runs(content, para, state)
        return bool(pairing.open) or pairing.strays

    def _pair(self, items: list) -> dict[int, Any]:
        pairing = _Pairing(self._extractor, self._repeated)
        story = _Story(self._story.kind, self._story.prefix, self._story.part, self._story.state)
        pairing.blocks(items, story.prefix, story, [])
        return {id(begin): begin for begin in pairing.open}


class _Pairing(Extractor):
    """A reading of what another reads, in its view, for its field characters alone. docx4j's ``pairing`` mode.

    The walk is :class:`Extractor`'s, so the two meet the same runs: what the
    view removes and joins, the branch Word takes, a bound control's value in
    place of its content, a placeholder left out. It reads no text, resolves
    no style, counts no list, sets no bookmark and warns of nothing.
    """

    def __init__(self, reading: Extractor, repeated: list[Any]) -> None:
        # the reading's own trees, plan, options and caches: a wildcard's typed copy (`_typed`) must be the same
        # object in both, field characters being told apart by identity
        self.__dict__.update(reading.__dict__)
        self._reading = reading
        #: The ``w:fldChar``\\ s that began the fields still open, the innermost last.
        self.open: list[Any] = []
        #: An ``end`` was met with no field open.
        self.strays = False
        # and its own of what a walk changes as it goes
        self._table_joins = {}
        self._passed_over = set()
        self._bound_cell = None
        self._repeated = repeated

    def _paragraph(
        self, chain: list[Any], addresses: list[str], story: _Story, sink: list[TextBlock], state: Any, bound: str | None = None
    ) -> None:
        if bound is not None:
            return  # the value is shown in place of the content
        block = TextBlock("PARAGRAPH", story.kind, addresses[0])  # type: ignore[arg-type]
        for p, address in zip(chain, addresses, strict=True):
            self.runs(p.content, _Paragraph(block, p, address, story, self.view), state)

    def _run(self, r: Any, para: _Paragraph, state: Any) -> None:
        for item in self._run_content(r):
            if not isinstance(item, str):
                self._run_item(item, r, False, para, state)

    def _run_item(self, item: Any, r: Any, hidden: bool, para: _Paragraph, state: Any) -> None:
        name = _local(item)
        if name == "fldChar":
            kind = fld_char_type(item)
            if kind == "begin":
                self.open.append(item)
            elif kind == "end":
                if self.open:
                    self.open.pop()
                else:
                    self.strays = True
        elif name == "AlternateContent":
            for entry in mce_branch_content(mce_branch(item)):
                if not isinstance(entry, str):
                    self._run_item(entry, r, hidden, para, state)
        elif name == "ruby":
            self.runs(getattr(getattr(item, "ruby_base", None), "content", None), para, state)
        elif isinstance(item, rtrees.cls("R")):
            self._run(item, para, state)

    def _simple_field(self, field_: Any, para: _Paragraph, state: Any) -> None:
        self.runs(getattr(field_, "content", None), para, state)

    def _values(self) -> Any:
        return self._reading._values()

    def _holder_state(self, item: Any, state: Any) -> Any:
        return state

    def _hyperlink_target(self, link: Any, story: _Story) -> str | None:
        return None

    def _nothing(self, *_args: Any) -> None:
        """What the pairing passes by: an equation, a chunk (stories of its own), a bookmark, a value, a warning."""

    _alt_chunk = _bookmark = _compare_branches = _math = _taken_out_past_the_end = _text = warn = _nothing


def _code_in_no_field(extractor: Extractor, items: list) -> dict[int, Any]:
    """A story's field instructions in no field's code as the document stores them, tracked or not. docx4j ``codeInNoField``.

    Each end closes the last field still open, and one open where the story
    ends has no code. A wildcard the reading reads through a typed copy is
    walked in that copy, whose elements the reading asks about.
    """
    met: list[tuple[Any, str | None]] = []  # each instruction, with None, and each field character, with its type
    box = rtrees.cls("CTTxbxContent")

    def visit(node: Any) -> None:
        if isinstance(node, str):
            return
        if is_alternate_content(node):
            for child in mce_branch_content(mce_branch(node)):
                visit(child)
            return
        if is_any_element(node):
            node = extractor._typed_block(node) or extractor._typed_run_level(node) or node
        name = _local(node)
        if name in _CODE:
            met.append((node, None))
        elif name == "fldChar":
            met.append((node, fld_char_type(node) or ""))
        elif name not in _ANCHORS and not isinstance(node, box) and not (is_any_element(node) and node.qname == _TXBX):
            for _qname, child in iter_children(node, mce="resolve", wildcards=True):
                visit(child)

    for item in items:
        visit(item)

    open_: list[int] = []
    for item, kind in met:
        if kind == "begin":
            open_.append(id(item))
        elif kind == "end" and open_:
            open_.pop()
    unended = set(open_)
    text: dict[int, Any] = {}
    in_code: list[bool] = []  # the fields that have an end, the innermost last: whether each is in its code
    for item, kind in met:
        if kind is None:
            if not any(in_code):
                text[id(item)] = item
        elif kind == "begin":
            if id(item) not in unended:
                in_code.append(True)
        elif in_code:
            in_code[-1] = False
            if kind == "end":
                in_code.pop()
    return text
