"""A complex field deleted in part, which Word deletes whole. CR-010 section 15; WD REQ-409.

A complex field with its ``begin`` or its ``end`` in a ``w:del``, and something
in it that is not deleted: some of its code, its result, a paragraph mark. Word
365 reads the deletion as the whole field's. Its list has one change over the
field, its Accept All leaves nothing of it, code or result, whole paragraphs in
it included, and joins the text either side into one paragraph, and its Reject
All leaves the field (rounds ``wd116``, a field in one paragraph, and
``cr043-mp1``, one over two or three; Word 16.0.20326.20440, 31 December 2026).

:func:`partly_deleted_fields` finds them in a story. What of such a field no
``w:del`` holds is listed as pieces of that deletion
(:class:`~docx4j_py.model.revisions.change.FieldRestT`,
:class:`~docx4j_py.model.revisions.change.FieldMarkT`), by the author and date
of the ``w:del`` that holds its mark, so that the pieces group with the
``w:del``\\ s as Word's one change; and accepting any of them, or that ``w:del``,
takes the field whole (:meth:`PartlyDeletedField.take`).

docx4j's ``PartlyDeletedField`` (``d02458a42``), where two things differ. Of a
field over several paragraphs docx4j takes only the code, and only where both
marks are deleted, which ``cr043-mp1`` shows is not Word's rule. And docx4j's
listing is as it was, the ``w:del``\\ s alone.

Left as they were, nobody having asked Word: a field whose begin and end are in
different lists (a cell and the next, a content control and what follows it), a
mark that is moved away, and one inserted and not deleted.
"""

from __future__ import annotations

from collections.abc import Iterator
from typing import Any

from docx4j_py.child import is_alternate_content, is_any_element
from docx4j_py.model.revisions import trees
from docx4j_py.model.revisions.trees import Revision

__all__ = [
    "PartlyDeletedField",
    "PartlyDeletedFields",
    "field_crosses",
    "holds_field_end",
    "partly_deleted_fields",
]


def _field_char(item: Any) -> str | None:
    """``"begin"``, ``"separate"`` or ``"end"`` for a ``w:fldChar``, else None."""
    if trees.name(item) != "fldChar":
        return None
    kind = trees.attribute(item, "fldCharType") if is_any_element(item) else getattr(item, "fld_char_type", None)
    return getattr(kind, "value", kind)


def _is_marker(item: Any) -> bool:
    """A marker with no content of its own: a bookmark's, a comment's range's, a move's, a permission's, a proofing mark.

    And a run that holds a comment's reference alone. A ``w:del`` never holds
    one, so it is no sign of a field deleted in part, and it goes with its
    comment, which a resolution judges by the text left in its range.
    """
    if isinstance(item, trees.cls("R")):
        return bool(item.content) and all(trees.name(entry) == "commentReference" for entry in item.content)
    local = trees.name(item)
    return local.endswith(("RangeStart", "RangeEnd")) or local in (
        "bookmarkStart",
        "bookmarkEnd",
        "permStart",
        "permEnd",
        "proofErr",
    )


def holds_field_end(item: Any) -> bool:
    """Whether a run-level holder has a field's ``begin`` or ``end`` in it: what a ``w:del`` is asked."""
    r_class = trees.cls("R")
    for child in trees.run_items(item) or ():
        if isinstance(child, r_class):
            if any(_field_char(entry) in ("begin", "end") for entry in child.content):
                return True
        elif holds_field_end(child):
            return True
    return False


def field_crosses(p: Any) -> bool:
    """Whether a complex field begins or ends in this paragraph with its other end in another."""
    open_ = 0
    for item, _del in _field_marks(p.content, None):
        if _field_char(item) == "begin":
            open_ += 1
        elif open_:
            open_ -= 1
        else:
            return True
    return open_ > 0


class _Mark:
    """A field's ``begin`` or ``end``: the ``w:fldChar``, the innermost ``w:del`` it is in, its paragraph and where that stands."""

    __slots__ = ("container", "del_", "item", "p")

    def __init__(self, item: Any, del_: Any, p: Any, container: list) -> None:
        self.item = item
        self.del_ = del_
        self.p = p
        self.container = container


class PartlyDeletedField:
    """One such field: what it holds, in document order, and what goes with it."""

    __slots__ = ("_blocks", "_holders", "_items", "_marks", "_members", "_paras", "container", "marker", "taken")

    def __init__(self, marker: Any, container: list) -> None:
        #: The ``w:del`` the field goes with, whose author and date its deletion has: its begin's, else its end's.
        self.marker = marker
        #: The list its paragraphs stand in.
        self.container = container
        #: Taken away already: every piece of it asks.
        self.taken = False
        # what is in it, with the list each stands in; `deleted` where a w:del takes it by itself
        #: Runs, and members that are no run (an equation), whole: (member, owner, deleted).
        self._members: list[tuple[Any, list, bool]] = []
        #: Items of a run that is in it in part: (item, run, deleted).
        self._items: list[tuple[Any, Any, bool]] = []
        #: Run holders (a link, a control, a revision) whose every run is in it, outermost first: (holder, owner, whole).
        self._holders: list[tuple[Any, list, bool]] = []
        #: The paragraphs whose mark is in it, and whether each mark is deleted by itself.
        self._paras: list[Any] = []
        self._marks: list[tuple[Any, bool]] = []
        #: Blocks between its paragraphs that are none: a table, a control.
        self._blocks: list[Any] = []

    # -- what goes with it, not being deleted itself ----------------------------

    def undeleted(self) -> list[Any]:
        """The runs, items of a run, and other members in it that no ``w:del`` holds."""
        return [m for m, _owner, deleted in self._members if not deleted] + [
            i for i, _run, deleted in self._items if not deleted
        ]

    def undeleted_marks(self) -> list[Any]:
        """The paragraphs whose mark is in it, not deleted by itself."""
        return [p for p, deleted in self._marks if not deleted]

    @property
    def blocks(self) -> list[Any]:
        """The tables and controls between its paragraphs."""
        return self._blocks

    @property
    def is_part(self) -> bool:
        """Whether anything in it is not deleted."""
        r_class = trees.cls("R")
        return bool(
            any(not isinstance(item, r_class) or item.content for item in self.undeleted())
            or self.undeleted_marks()
            or self._blocks
        )

    # -- what a plan records ----------------------------------------------------

    def members(self) -> list[tuple[Any, list]]:
        """Every run and other member that is in it whole, and the list each stands in."""
        return [(m, owner) for m, owner, _deleted in self._members]

    def items(self) -> list[Any]:
        """Every item that is in it of a run that is in it in part."""
        return [item for item, _run, _deleted in self._items]

    def holders(self) -> list[tuple[Any, list]]:
        """The run holders that go with it, and the list each stands in: those wholly in it, and a revision emptied by it."""
        return [(h, owner) for h, owner, whole in self._holders if whole or trees.revision_of(h) is not None]

    def paragraphs(self) -> list[Any]:
        """The paragraphs whose mark goes, in document order."""
        return [p for p, _deleted in self._marks]

    # -- accepting --------------------------------------------------------------

    def take(self, op: Any) -> None:
        """Take the field away whole, as Word's Accept All leaves it: once, whichever of its pieces is accepted first.

        Its runs go as a ``w:del`` accepted does, with the notes, comments and
        bookmarks touching them; what they emptied goes; then the blocks
        between its paragraphs; then its paragraph marks, last first, each
        paragraph joining the next as any deleted mark has it join
        (:func:`~docx4j_py.model.revisions.resolver.join_with_next`): the last
        paragraph's properties are the joined one's. That is not measured: the
        round's paragraphs have none.
        """
        from docx4j_py.model.revisions.change import Para

        if self.taken:
            return
        self.taken = True
        for item, run, _deleted in reversed(self._items):
            index = trees.index_of(run.content, item)
            if index >= 0:
                op.removals.discard(op.story, item)
                del run.content[index]
        for member, owner, _deleted in reversed(self._members):
            if is_alternate_content(member):
                op.remove(owner, member)
            else:
                op.remove_revision(member, owner)  # which judges the comments round it
        for holder, owner in reversed(self.holders()):
            op.remove_revision(holder, owner)
        for block in reversed(self._blocks):
            op.remove(self.container, block)
        for p, _deleted in reversed(self._marks):
            op.join_with_next(Para(p, self.container))


class PartlyDeletedFields:
    """A story's fields deleted in part, looked up as the listing meets what is in them."""

    __slots__ = ("_by_del", "_by_item", "_by_mark", "_cut_runs", "_whole_holders", "fields")

    def __init__(self, fields: list[PartlyDeletedField]) -> None:
        self.fields = fields
        # each by `id`, the field holding the object, so that the id stays its own while this does
        self._by_item: dict[int, PartlyDeletedField] = {}
        self._by_mark: dict[int, PartlyDeletedField] = {}
        self._by_del: dict[int, list[PartlyDeletedField]] = {}
        self._whole_holders: set[int] = set()
        self._cut_runs: dict[int, tuple[PartlyDeletedField, list[Any]]] = {}
        # an outer field is before one inside it, and what is in both goes with the outer
        for field in fields:
            for item in (*field.undeleted(), *field.blocks):
                self._by_item.setdefault(id(item), field)
            for p in field.undeleted_marks():
                self._by_mark.setdefault(id(p), field)
            for holder, _owner, whole in field._holders:
                if whole:
                    self._whole_holders.add(id(holder))
            for item, run, deleted in field._items:
                if not deleted and self._by_item[id(item)] is field:
                    self._cut_runs.setdefault(id(run), (field, []))[1].append(item)

    def of(self, item: Any) -> PartlyDeletedField | None:
        """The field a run, another member of a paragraph or a block goes with, not being deleted itself."""
        return self._by_item.get(id(item))

    def of_mark(self, p: Any) -> PartlyDeletedField | None:
        """The field a paragraph's mark goes with, not being deleted itself."""
        return self._by_mark.get(id(p))

    def of_deletion(self, del_: Any) -> list[PartlyDeletedField]:
        """The fields with their begin or their end in this ``w:del``, which go whole when it is accepted."""
        return self._by_del.get(id(del_), [])

    def cut(self, run: Any) -> tuple[PartlyDeletedField, list[Any]] | None:
        """For a run a field takes in part: the field, and the items of the run it takes."""
        return self._cut_runs.get(id(run))

    def goes_whole(self, holder: Any) -> bool:
        """Whether a link or a control is wholly in one, and so keeps nothing apart."""
        return id(holder) in self._whole_holders

    def marked(self) -> dict[int, tuple[Any, Any]]:
        """What goes with a field and is not deleted itself, by ``id``: each, and the ``w:del`` it goes with.

        For a view that shows the changes, where it is deleted text.
        """
        out: dict[int, tuple[Any, Any]] = {}
        for field in self.fields:
            for item in (*field.undeleted(), *field.blocks):
                out.setdefault(id(item), (item, field.marker))
        return out


# ---------------------------------------------------------------------------
# finding them
# ---------------------------------------------------------------------------


def partly_deleted_fields(root: list) -> PartlyDeletedFields | None:
    """The fields of a story's block-level content that are deleted in part, or None for none, the usual answer.

    With those deleted whole by more than one ``w:del``, which have no piece of
    their own but go whole too when one of the ``w:del``\\ s is accepted alone.
    """
    found: list[tuple[PartlyDeletedField, _Mark, _Mark]] = []
    _in_story(root, found)
    if not found:
        return None
    # an outer field's end is after an inner one's: found last, wanted first
    found.reverse()
    fields = PartlyDeletedFields([field for field, _begin, _end in found])
    for field, begin, end in found:
        for mark in (begin, end):
            if mark.del_ is None:
                continue
            of_del = fields._by_del.setdefault(id(mark.del_), [])
            if field not in of_del:
                of_del.append(field)
    return fields


def _in_story(root: list, found: list) -> None:
    """The fields of one list of blocks and the lists under it, each branch of a kept element by itself."""
    open_: list[_Mark] = []
    branches: list[list] = []
    for p, container in _paragraphs(root, branches):
        for item, del_ in _field_marks(p.content, None):
            if _field_char(item) == "begin":
                open_.append(_Mark(item, del_, p, container))
                continue
            if not open_:
                continue
            begin = open_.pop()
            if begin.del_ is None and del_ is None:
                continue
            end = _Mark(item, del_, p, container)
            field = _field(begin, end)
            # one deleted whole by several w:dels is taken whole too by whichever is accepted: half of it is no field
            if field is not None and (begin.del_ is not end.del_ or field.is_part):
                found.append((field, begin, end))
    for branch in branches:
        _in_story(branch, found)


def _paragraphs(items: list, branches: list[list]) -> Iterator[tuple[Any, list]]:
    """A story's paragraphs in document order, each with the list it stands in; a kept element's branches put by."""
    from docx4j_py.model.revisions.lister import _branch_objects, list_of_branch

    p_class = trees.cls("P")
    for item in items:
        if isinstance(item, p_class):
            yield item, items
        elif is_alternate_content(item):
            branches.extend(found for branch in _branch_objects(item) if (found := list_of_branch(branch)))
        else:
            nested = trees.block_items(item)
            if nested is not None:
                yield from _paragraphs(nested, branches)


def _field_marks(items: list, del_: Any) -> Iterator[tuple[Any, Any]]:
    """The begins and ends in a run-level list, each with the innermost ``w:del`` it is in."""
    r_class = trees.cls("R")
    for item in items:
        if isinstance(item, r_class):
            for entry in item.content:
                if _field_char(entry) in ("begin", "end"):
                    yield entry, del_
        elif not isinstance(item, str) and not is_alternate_content(item):
            nested = trees.run_items(item)
            if nested:
                yield from _field_marks(nested, item if trees.revision_of(item) is Revision.DEL else del_)


def _field(begin: _Mark, end: _Mark) -> PartlyDeletedField | None:
    """What is in the field between two marks; None where they stand in different lists."""
    if begin.container is not end.container:
        return None
    container = begin.container
    first, last = trees.index_of(container, begin.p), trees.index_of(container, end.p)
    field = PartlyDeletedField(begin.del_ if begin.del_ is not None else end.del_, container)
    collector = _Collector(field, begin.item, end.item)
    p_class = trees.cls("P")
    for index in range(first, last + 1):
        item = container[index]
        if isinstance(item, p_class):
            collector.members(item.content, False)
            if index != last:
                r_pr = item.p_pr.r_pr if item.p_pr is not None else None
                field._marks.append((item, r_pr is not None and r_pr.del_value is not None))
        elif not isinstance(item, str) and not _is_marker(item):
            field._blocks.append(item)
    return field


class _Collector:
    """A walk of a field's paragraphs, from its begin to its end."""

    __slots__ = ("begin", "end", "field", "inside")

    def __init__(self, field: PartlyDeletedField, begin: Any, end: Any) -> None:
        self.field = field
        self.begin = begin
        self.end = end
        self.inside = False

    def members(self, items: list, deleted: bool) -> bool:
        """What of a run-level list is in the field; True where every member of it is, range markers aside."""
        r_class = trees.cls("R")
        field = self.field
        every = True
        for item in items:
            if isinstance(item, str) or _is_marker(item):
                continue
            if isinstance(item, r_class):
                every = self.run(item, items, deleted) and every
                continue
            nested = None if is_alternate_content(item) else trees.run_items(item)
            if nested is None:
                if self.inside:
                    field._members.append((item, items, deleted))
                else:
                    every = False
                continue
            was_inside = self.inside
            position = len(field._holders)
            held = len(field._members) + len(field._items)
            all_of_it = self.members(nested, deleted or trees.revision_of(item) is Revision.DEL)
            whole = was_inside and self.inside
            if all_of_it and (whole or len(field._members) + len(field._items) > held):
                field._holders.insert(position, (item, items, whole))
            every = every and all_of_it
        return every

    def run(self, run: Any, owner: list, deleted: bool) -> bool:
        """A run, whole where all of it is in the field."""
        taken: list[Any] = []
        starts_inside = self.inside
        for item in run.content:
            if item is self.begin:
                self.inside = True
            if self.inside:
                taken.append(item)
            if item is self.end:
                self.inside = False
        if len(taken) == len(run.content) and (taken or starts_inside):
            self.field._members.append((run, owner, deleted))
            return True
        self.field._items.extend((item, run, deleted) for item in taken)
        return False
