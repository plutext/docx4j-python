"""``insert_ooxml``: Word's flat OPC paste, and a bare fragment.

CR-003 section 3.2 and section 4, Phase C. Word's ``insertOoxml`` is given a
flat OPC ``pkg:package`` string --- what its own clipboard produces --- and so
is this one. The incoming package's body content is taken, every part that
content references through a relationship (an image, an embedded object, a
chart) is copied into the target package under a **free** name with a **fresh**
relationship id, the references in the content are rewritten, and the content is
inserted. A bare ``w:p`` / ``w:tbl`` fragment is accepted too, which is what
``insert_xml`` takes, and the two share this module.

The rules of CR-003 section 4, each of which cost the TypeScript engine a
correction:

* a copied part's **own** relationships are copied recursively and **keep their
  ids**, so nothing inside a copied part has to be rewritten;
* a reference is rewritten **by attribute name** and only when the incoming
  package really has a relationship of that id, so a numeric id
  (``w:bookmarkStart/@w:id``, ``wp:docPr/@id``) is never touched;
* the walk enters wildcard content (:func:`~docx4j_py.traversal.walk_all`),
  because a reference may sit in a DOM tree an ``xs:any`` holds (a VML
  fallback was one until CR-012 Phase C typed VML, whose ``r:id`` fields are
  found by their namespace now, :func:`_rel_fields`);
* **styles and numbering are not merged.** That is docx4j's ``MergeDocx``, and
  a paste that silently redefined ``Heading 1`` would be worse than one that
  looks like the target document.

Reading the ``pkg:package`` is :class:`~docx4j_py.openpackaging.stores.FlatOpcStore`,
a read-only :class:`~docx4j_py.openpackaging.stores.PartStore` of eighty lines
that :func:`~docx4j_py.openpackaging.api.load` takes like any other; it is half
of CR-002 Phase C's flat OPC item, and writing one is still that phase's.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from docx4j_py.model.content.enums import Location
from docx4j_py.model.content.errors import ContentError, SpanError
from docx4j_py.model.content.picture import note_added_part
from docx4j_py.model.content.reports import current_recorder, recording
from docx4j_py.openpackaging.part_name import PartName
from docx4j_py.openpackaging.parts.binary_part import BinaryPart, ImagePart
from docx4j_py.openpackaging.parts.relationships_part import (
    AddPartBehaviour,
    is_external,
)
from docx4j_py.openpackaging.stores import FlatOpcStore
from docx4j_py.traversal import walk_all
from docx4j_py.wml import wml

if TYPE_CHECKING:  # pragma: no cover
    from docx4j_py.model.content.body import Body
    from docx4j_py.model.content.paragraph import Paragraph
    from docx4j_py.model.content.range import Range

__all__ = [
    "REL_ATTRIBUTES",
    "content_of",
    "insert_ooxml_into_body",
    "insert_ooxml_into_paragraph",
    "insert_ooxml_into_range",
    "is_flat_opc",
    "rewrite_relationship_ids",
]

#: The field names that carry a relationship id. A value is rewritten only when
#: the incoming package really has a relationship of that id, so numeric ids are
#: never touched (CR-003 section 4).
REL_ATTRIBUTES: tuple[str, ...] = (
    "embed",
    "link",
    "id",
    "href",
    "pict",
    "dm",
    "lo",
    "qs",
    "cs",
    "top_left",
    "top_right",
    "bottom_left",
    "bottom_right",
)

#: The relationships namespace, for the same attributes on the lxml nodes a
#: wildcard field holds.
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

#: The file extension a copied image part is given, by content type.
_EXTENSION_BY_CONTENT_TYPE: dict[str, str] = {
    "image/png": "png",
    "image/x-png": "png",
    "image/jpeg": "jpeg",
    "image/gif": "gif",
    "image/bmp": "bmp",
    "image/tiff": "tiff",
    "image/svg+xml": "svg",
    "image/x-emf": "emf",
    "image/emf": "emf",
    "image/x-wmf": "wmf",
}


def is_flat_opc(ooxml: str) -> bool:
    """Whether a string is a flat OPC package rather than a bare fragment."""
    return FlatOpcStore.NAMESPACE in ooxml


# ---------------------------------------------------------------------------
# the content
# ---------------------------------------------------------------------------


def content_of(ooxml: str, *, target: Any = None, package: Any = None, check: Any = None) -> list[Any]:
    """The block-level content of `ooxml`, ready to insert.

    A flat OPC package's body content with its parts copied and its references
    rewritten, or a fragment's elements.

    Args:
        ooxml: a ``pkg:package`` document, or a WordprocessingML fragment.
        target: the part new relationships are added to --- the main document
            part, or the header or footer the body belongs to. Required for a
            ``pkg:package``.
        package: the *caller's* package, which may be a
            :class:`~docx4j_py.model.content.trial.TrialPackage`; a part copied
            in is reported to it so that a dry run can un-add it.
        check: called with the elements once they are read, before any part is
            copied: a refusal there leaves the package as it was (CR-014
            section 3.2).

    Raises:
        ContentError: a ``pkg:package`` with no target part, or with no main
            document part of its own.
    """
    if not is_flat_opc(ooxml):
        # read as Word reads OOXML (CR-030 Q4): a w:br outside a w:r put in a run, and reported
        found: list[Any] = []
        elements = list(wml.all(ooxml, wrapper="body", _breaks=found))
        for record in found:
            current_recorder(package).warn(record.message)
        if check is not None and elements:
            check(elements)
        return elements
    if target is None:
        raise ContentError(
            "a pkg:package can only be inserted into a body that has a part",
            code="ooxml.no_part",
            hint="insert it into a body reached from a package, or pass a bare w:p fragment",
        )
    from docx4j_py.openpackaging.api import load
    from docx4j_py.openpackaging.exceptions import Docx4JException

    hint = (
        "Word's insertOoxml takes a pkg:package whose main part is a "
        "WordprocessingML document; a bare w:p / w:tbl fragment is accepted too"
    )
    try:
        source = load(FlatOpcStore.parse(ooxml))
        main = getattr(source, "main_document_part", None)
    except Docx4JException as error:
        raise ContentError(
            f"this pkg:package has no main document part: {error}",
            code="ooxml.no_main_part",
            hint=hint,
        ) from error
    if main is None:
        raise ContentError(
            "this pkg:package has no main document part, so there is nothing to insert",
            code="ooxml.no_main_part",
            hint=hint,
        )
    document = main.contents
    for record in main.warnings:
        # the load read it as Word reads it (CR-030); the source package goes, so the call says so
        current_recorder(package).warn(f"the pkg:package's {record.message}")
    body = getattr(document, "body", None)
    content = list(getattr(body, "content", None) or ())
    if not content:
        return []
    if check is not None:
        check(content)
    rewrites = _copy_referenced_parts(content, main, target, package)
    if rewrites:
        rewrite_relationship_ids(content, rewrites)
    return content


def _copy_referenced_parts(
    content: list, source_part: Any, target: Any, package: Any = None
) -> dict[str, str]:
    """Copy every part the content references; returns old id -> new id."""
    rels = getattr(source_part, "relationships_part", None)
    out: dict[str, str] = {}
    if rels is None:
        return out
    referenced: list[str] = []
    _visit_references(content, lambda rel_id: _note(rels, rel_id, referenced))
    copied: dict[str, Any] = {}
    for rel_id in referenced:
        rel = rels.get_relationship_by_id(rel_id)
        if rel is None:
            continue
        owner_rels = target.get_relationships_part(True)
        if is_external(rel):
            new = owner_rels.add_external_relationship(rel.type_value, rel.target)
            out[rel_id] = new.id
            continue
        part = rels.get_part(rel)
        if part is None:
            continue
        new_id = _copy_part(part, target, copied, package)
        if new_id is not None:
            out[rel_id] = new_id
    return out


def _note(rels: Any, rel_id: str, out: list[str]) -> None:
    """Collect a reference the incoming package really has, once, in order."""
    if rels.get_relationship_by_id(rel_id) is not None and rel_id not in out:
        out.append(rel_id)


def _copy_part(
    source: Any, owner: Any, copied: dict[str, Any], notify: Any = None
) -> str | None:
    """Copy a part, and everything its own relationships target, under `owner`."""
    package = owner.package
    if package is None:  # pragma: no cover - the caller's part is in a package
        raise ContentError(
            "the target part is not in a package",
            code="ooxml.no_package",
            hint="load or create a package first",
        )
    rels = owner.get_relationships_part(True)
    already = copied.get(source.part_name.key)
    if already is not None:
        found = rels.get_rel(already.part_name)
        return found.id if found is not None else owner.add_target_part(already, "reuse").id
    copy = _copy_of(source, package)
    copied[source.part_name.key] = copy
    had_override = package.content_type_manager.get_override_content_type(copy.part_name)
    rel = owner.add_target_part(copy)
    note_added_part(
        notify if notify is not None else package,
        copy,
        rel,
        owner,
        added_content_type=had_override is None,
    )
    _record_part(notify if notify is not None else package, copy)
    _copy_child_relationships(source, copy, copied)
    return rel.id


def _record_part(package: Any, part: Any) -> None:
    """Name a copied part in the open report's ``parts_touched``."""
    parts = getattr(current_recorder(package), "parts", None)
    if parts is None:
        return
    name = str(part.part_name)
    if name not in parts:
        parts.append(name)


def _copy_child_relationships(source: Any, copy: Any, copied: dict[str, Any]) -> None:
    """Copy a part's own relationships, **keeping their ids** (CR-003 section 4)."""
    child_rels = getattr(source, "relationships_part", None)
    if child_rels is None or not len(child_rels):
        return
    copy_rels = copy.get_relationships_part(True)
    for child in list(child_rels):
        if is_external(child):
            copy_rels.add_external_relationship(child.type_value, child.target, child.id)
            continue
        child_part = child_rels.get_part(child)
        if child_part is None:
            continue
        already = copied.get(child_part.part_name.key)
        if already is not None:
            copy_rels.add_part(already, AddPartBehaviour.REUSE_EXISTING, child.id)
            continue
        nested = _copy_of(child_part, copy.package)
        copied[child_part.part_name.key] = nested
        copy_rels.add_part(nested, AddPartBehaviour.OVERWRITE_IF_NAME_EXISTS, child.id)
        _record_part(copy.package, nested)
        _copy_child_relationships(child_part, nested, copied)


def _copy_of(source: Any, package: Any) -> Any:
    """A binary copy of a part under a name free in the package."""
    name = _free_name(package, source)
    content_type = source.content_type or ""
    if content_type.startswith("image/"):
        copy: Any = ImagePart(name, content_type)
    else:
        copy = BinaryPart(name, content_type, source.relationship_type)
    copy.set_bytes(_bytes_of(source))
    return copy


def _bytes_of(part: Any) -> bytes:
    """A part's bytes, whatever kind of part it is."""
    data = getattr(part, "data", None)
    if isinstance(data, bytes):
        return data
    return bytes(part.bytes_for_save)


def _free_name(package: Any, source: Any) -> PartName:
    """``/word/media/imageN.<ext>`` for an image, else the source name with a suffix."""
    content_type = source.content_type or ""
    if content_type.startswith("image/"):
        extension = source.part_name.extension or _EXTENSION_BY_CONTENT_TYPE.get(
            content_type, "bin"
        )
        index = 1
        while True:
            candidate = PartName.of(f"/word/media/image{index}.{extension}")
            if package.get_part(candidate) is None:
                return candidate
            index += 1
    if package.get_part(source.part_name) is None:
        return source.part_name
    name = source.part_name.name
    dot = name.rfind(".")
    stem, suffix = (name[:dot], name[dot:]) if dot > name.rfind("/") else (name, "")
    index = 2
    while True:
        candidate = PartName.of(f"{stem}{index}{suffix}")
        if package.get_part(candidate) is None:
            return candidate
        index += 1


# ---------------------------------------------------------------------------
# the references
# ---------------------------------------------------------------------------


def rewrite_relationship_ids(value: Any, mapping: dict[str, str]) -> None:
    """Rewrite the relationship ids a tree refers to, in place."""
    _visit_references(value, lambda rel_id: mapping.get(rel_id))


_rel_fields_cache: dict[type, tuple[str, ...]] = {}


def _rel_fields(klass: type) -> tuple[str, ...]:
    """The fields of a typed class that may carry a relationship id.

    :data:`REL_ATTRIBUTES` by name, and every attribute field in the
    relationships namespace by the class's metadata, whatever the generator
    named it: VML's ``v:imagedata/@r:id`` is
    ``schemas_openxmlformats_org_office_document_2006_relationships_id``,
    since ``v:imagedata`` has an ``id`` of its own (CR-012 Phase C; before it,
    VML was a wildcard tree and its ``r:id`` was rewritten as a wildcard
    attribute).
    """
    try:
        return _rel_fields_cache[klass]
    except KeyError:
        pass
    import dataclasses

    found = list(REL_ATTRIBUTES)
    try:
        for field in dataclasses.fields(klass):
            metadata = field.metadata
            if metadata.get("type") == "Attribute" and metadata.get("namespace") == _R_NS and field.name not in found:
                found.append(field.name)
    except TypeError:
        pass
    result = tuple(found)
    _rel_fields_cache[klass] = result
    return result


def _visit_references(value: Any, rewrite: Any) -> None:
    """Offer every value that could be a relationship id to `rewrite`.

    Both halves of the tree are walked: the typed objects, which carry an id in
    one of :data:`REL_ATTRIBUTES` or a relationships-namespace attribute
    (:func:`_rel_fields`), and the lxml nodes a wildcard field holds,
    which carry one in an attribute of the relationships namespace.
    :func:`~docx4j_py.traversal.walk_all` is the walk that enters the second
    (CR-003 section 10.3 item 8: it defaults to ``mce="all"``, so a reference in
    the branch a consumer ignores is rewritten too --- it is written back on
    save).
    """

    def typed(node: Any, _parent: Any = None, _name: str | None = None) -> None:
        for field in _rel_fields(node.__class__):
            current = getattr(node, field, None)
            if not isinstance(current, str):
                continue
            replacement = rewrite(current)
            if replacement is not None:
                setattr(node, field, replacement)

    def wildcard(node: Any, _parent: Any = None, _name: str | None = None) -> None:
        attributes = getattr(node, "attributes", None)
        if not attributes:
            return
        for name, current in list(attributes.items()):
            if not isinstance(name, str) or not name.startswith(f"{{{_R_NS}}}"):
                continue
            if not isinstance(current, str):
                continue
            replacement = rewrite(current)
            if replacement is not None:
                attributes[name] = replacement

    for item in value if isinstance(value, list) else [value]:
        walk_all(item, typed, wildcard)


# ---------------------------------------------------------------------------
# the verbs
# ---------------------------------------------------------------------------


def insert_ooxml_into_body(
    body: Body,
    ooxml: str,
    *,
    location: Location = "End",
    target: Any = None,
) -> list[Any]:
    """What :meth:`Body.insert_ooxml` is. See its docstring."""

    def check(elements: list[Any]) -> None:
        # into a bound block control, Word's GeneralException (CR-014 section 3.2, Q6; check 56)
        body.refuse_blocks(elements, location=location, target=target, word_error="GeneralException")

    with recording(body, "insert_ooxml") as change:
        part = getattr(body, "part", None)
        elements = content_of(
            ooxml, target=getattr(part, "_wrapped", part), package=body.package, check=check
        )
        if not elements:
            return []
        if location == "Replace":
            from docx4j_py.model.content.paragraph import Paragraph
            from docx4j_py.model.content.table_rules import (
                ends_with_paragraph,
                paragraph_end_of,
                wrapping_cell_of,
            )

            change.text(before=body.text)
            # in a cell, what ends with a table goes in before the cell's last paragraph, which stays,
            # emptied, as Word keeps it (check 52 case 94; CR-016 Phase A); what ends with a paragraph
            # replaces it, as before
            cell = None if ends_with_paragraph(elements) else wrapping_cell_of(body.container)
            body._clear_content(keep_cell_end=cell is not None)
            end = paragraph_end_of(cell) if cell is not None else None
            if end is not None and end.container is body.content:
                body.insert_element(elements, location="Before", target=Paragraph(end.element, end.container, body))
            else:
                body.insert_element(elements, location="End")
        else:
            body.insert_element(elements, location=location, target=target)
        views = [body.view_for(element) for element in elements]
        change.text(after="\n".join(view.text for view in views))
        return views


def insert_ooxml_into_paragraph(
    paragraph: Paragraph,
    ooxml: str,
    *,
    location: str = "After",
) -> list[Any]:
    """What :meth:`Paragraph.insert_ooxml` is. See its docstring."""
    from docx4j_py.wml import P

    body = paragraph.parent_body
    with recording(body, "insert_ooxml") as change:
        if location == "Replace" and paragraph.change_tracker is not None:
            # a tracked deletion of text read from a kept branch, refused before any part is
            # added (CR-011 Phase F)
            paragraph.refuse_whole_text("insert_ooxml")
        part = getattr(body, "part", None)

        def check(items: list[Any]) -> None:
            paragraph.refuse_beside(items, location, "GeneralException")
            if location in ("Start", "End") and len(items) == 1 and isinstance(items[0], P):
                at = 0 if location == "Start" else len(paragraph.text)
                paragraph.refuse_controls_at(items[0].content, at, "insert_ooxml")

        elements = content_of(
            ooxml,
            target=getattr(part, "_wrapped", part),
            package=body.package,
            check=check,
        )
        if not elements:
            return []
        only = elements[0] if len(elements) == 1 and isinstance(elements[0], P) else None
        if only is not None and location in ("Start", "End"):
            before = paragraph.text
            paragraph.insert_items_at(
                0 if location == "Start" else len(paragraph.text), list(only.content)
            )
            paragraph.write_bound_nodes()
            change.touched(paragraph)
            change.text(before=before, after=paragraph.text)
            return [paragraph]
        if location == "Replace":
            body.insert_element(elements, location="Before", target=paragraph, replacing=paragraph.replaced_block)
            views = [body.view_for(element) for element in elements]
            paragraph.delete()
            return views
        where = "Before" if location == "Start" else "After" if location == "End" else location
        body.insert_element(elements, location=where, target=paragraph)
        return [body.view_for(element) for element in elements]


def insert_ooxml_into_range(
    span: Range,
    ooxml: str,
    *,
    location: str = "Replace",
) -> list[Any]:
    """What :meth:`Range.insert_ooxml` is. See its docstring.

    Across paragraphs (CR-013 Phase C; docx4j-core-ts check 54 case 35, its
    ``Range.insertOoxml`` at ``87bbb38``): one paragraph's runs in place of the
    range where the paragraphs join, as a replacement puts its text; at the
    range's start in its first paragraph or at its end in its last; several
    blocks before the first paragraph or after the last, and in place of the
    range refused (unmeasured).
    """
    from docx4j_py.model.content.span_edits import (
        assert_trackable,
        refuse_tracked_content,
    )
    from docx4j_py.wml import P

    paragraph = span.paragraph
    body = paragraph.parent_body
    if location not in ("Replace", "Before", "After"):
        raise ContentError(
            f"insert_ooxml on a range takes Replace, Before or After, not {location!r}",
            code="location.invalid",
            hint="Replace is the default; Before and After put the content around the span",
        )
    # every refusal before any part is added: through text read from a kept branch (CR-011
    # Phase F), and a replacement's extent (Word's refusals inside a table, CR-013 Phase C)
    keeps_mark = location == "Replace" and (span.spans_paragraphs or span.holds_end_mark)
    if span.spans_paragraphs:
        span._refuse_read_only("insert_ooxml", ends_only=True)
    extent = None
    if location == "Replace":
        if keeps_mark:
            extent = span._replaceable_extent("insert_ooxml")
            span._refuse_edge_pieces("insert_ooxml")
            if paragraph.change_tracker is not None:
                assert_trackable(extent, "insert_ooxml")
                refuse_tracked_content(extent, "insert_ooxml", body)
        else:
            span.refuse_branch_text("insert_ooxml")
            # nothing goes in between Word's emoji's units (core-ts CR-040 section 6.2)
            span._refuse_emoji_point("insert_ooxml")
    else:
        target = paragraph if location == "Before" else span.end_paragraph
        at = span.start if location == "Before" else span.end
        target.refuse_branch_text(at, at, "insert_ooxml")
        target.refuse_emoji_point(at, "insert_ooxml")
    def check(items: list[Any]) -> None:
        # several blocks beside the range; one paragraph's runs go into it (CR-014 section 3.2, Q6)
        if not (len(items) == 1 and isinstance(items[0], P)):
            (span.end_paragraph if location == "After" else paragraph).refuse_beside(
                items, "After" if location == "After" else "Before", "GeneralException"
            )
        else:
            into, at = (span.end_paragraph, span.end) if location == "After" else (paragraph, span.start)
            into.refuse_controls_at(items[0].content, at, "insert_ooxml")

    with recording(body, "insert_ooxml") as change:
        part = getattr(body, "part", None)
        elements = content_of(
            ooxml, target=getattr(part, "_wrapped", part), package=body.package, check=check
        )
        if not elements:
            return []
        only = elements[0] if len(elements) == 1 and isinstance(elements[0], P) else None
        if only is not None:
            before = span.text
            if location == "Replace":
                into, offset = _remove_keeping_mark(span, extent)
            elif location == "Before":
                into, offset = paragraph, span.start
            else:
                into, offset = span.end_paragraph, span.end
            into.insert_items_at(offset, list(only.content))
            into.write_bound_nodes()
            change.touched(into)
            change.text(before=before, after=into.text)
            return [into]
        if location == "Replace" and span.spans_paragraphs:
            raise SpanError(
                "insert_ooxml refused: several blocks in place of a range across paragraphs, which Word "
                "wasn't measured doing (CR-013 Phase C; core-ts check 54)",
                code="range.spans_paragraphs",
                hint="delete the range, then insert the blocks before or after the paragraph it leaves",
            )
        where = "Before" if location in ("Before", "Replace") else "After"
        target = paragraph if where == "Before" else span.end_paragraph
        if location == "Replace":
            _remove_keeping_mark(span, extent)
            target = span.paragraph
        body.insert_element(elements, location=where, target=target)
        return [body.view_for(element) for element in elements]


def _remove_keeping_mark(span: Range, extent: Any) -> tuple[Any, int]:
    """The range's content removed as a replacement removes it, keeping a last mark it holds (core-ts's ``removeKeepingMark``)."""
    from docx4j_py.model.content.span_edits import delete_span

    if extent is None:
        span.paragraph.splice(span.start, span.end, "", whole=span.mark or span.whole)
        span.end = span.start
        return span.paragraph, span.start
    landing = delete_span(span, extent, True)
    assert landing is not None  # a replaceable extent has a head and a tail
    span._land_at(landing.paragraph, landing.offset)
    return landing.paragraph, landing.offset
