"""What a save would drop of what its load skipped, measured against Word's own save (CR-033 Phase B; D3, D4).

A part whose contents were read is written anew, and an item its load skipped (``part.skipped``) isn't in the tree
to write. Before anything is put in the sink, :func:`gate` asks each such part what writing it would drop:

* **A part read and not changed is copied** (Q8): its marshal equals a fresh parse's of the bytes it was read from,
  so the save writes those bytes and drops nothing. Only a part holding a lost item is compared; the fresh parse
  goes through the part's own ``_read_root`` and ``_parse``, the passes included, as the first read did (core-ts's
  trap: a re-read without them counts every part they repaired as changed).
* **Dropped:** what Word's own save drops too, with no message (core-ts's check 76; the repeated-child passes'
  Word files). Written without, listed on ``last_save.dropped``, never refused.
* **Lost:** what Word's save keeps, what has no Word reading, and what no Word file measures. Refused with
  :class:`SaveLossError`, unless ``pkg.check_loss_on_save`` is False, when it is written without and listed on
  ``last_save.lost``.

``repair`` never opens the gate (Q10): it decides what a load reads, and this decides what a save may lose.

Each item is classed by the Word file that measured its shape (core-ts's refinement (a)), and a shape nobody has
measured is lost (refinement (b)), as CR-033 section 4.3's table has it:

* a pass's item taken as Word reads the shape (:class:`~docx4j_py.openpackaging.breaks.TakenAsWord`): dropped;
* an element or attribute in a namespace Word doesn't understand, the namespace in the root's ``mc:Ignorable``
  (``76a`` to ``76d``, ``76f`` to ``76h``, ``76k``, ``ui-06``): dropped;
* an attribute in such a namespace, not ignorable (``76i``): dropped;
* an attribute in ``w:`` whose name neither the model nor ISO/IEC 29500 has (``76j``, a made-up name): dropped;
* an element in ``w:`` the model doesn't hold, which no pass read through, in a host check 76 measured, or in a
  ``w:pPr`` (``76f``, ``76g``): dropped, since Word's save leaves out every such element in those hosts;
* anything else: an element or attribute in a namespace Word understands that the model doesn't hold (1b;
  in ``w:``, :data:`ISO_W_ATTRIBUTES`), an
  element in a namespace Word doesn't understand that isn't ignorable (``76e``, ``76o``: Word won't open the file),
  a known name out of place, a second copy of a child REQ-322 doesn't read, what a pass took out with no Word file
  behind it: lost.
"""

from __future__ import annotations

import dataclasses
import functools
import re
from typing import TYPE_CHECKING, Any, ClassVar

from docx4j_py.openpackaging.breaks import TakenAsWord
from docx4j_py.openpackaging.exceptions import Docx4JException

if TYPE_CHECKING:  # pragma: no cover
    from docx4j_py.openpackaging.packages.opc_package import OpcPackage

__all__ = ["DROPPED", "LOST", "ContentLost", "Gate", "SaveLossError", "gate", "item_class"]

#: What Word's own save drops too.
DROPPED = "dropped"
#: What Word's save keeps, or what has no Word reading.
LOST = "lost"

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


@dataclasses.dataclass(frozen=True, slots=True)
class ContentLost:
    """What one part's save drops of what its load skipped: ``last_save.dropped`` and ``last_save.lost``, one each.

    Attributes:
        part_name: the part, ``/word/document.xml``.
        kind: ``skipped``, an item of ``part.skipped``.
        count: how many items.
        items: each item's name, prefixed as the prefix table has it (``w:tcPr``, ``@w:madeUp``), else its Clark
            name, in the part's order, each once.
    """

    part_name: str
    kind: str
    count: int
    items: tuple[str, ...]

    def to_dict(self) -> dict[str, Any]:
        """The JSON-ready view."""
        return {"part_name": self.part_name, "kind": self.kind, "count": self.count, "items": list(self.items)}

    def __str__(self) -> str:
        """``/word/document.xml: 2 items (w:tblGrid, {urn:zz}x)``."""
        return f"{self.part_name}: {self.count} {'item' if self.count == 1 else 'items'} ({', '.join(self.items)})"


class SaveLossError(Docx4JException):
    """A save that would lose content Word keeps, refused before anything was written (CR-033 D3, Q4).

    Attributes:
        code: ``save.content_lost``, core-ts's code, offered to the WD as R2's vocabulary.
        losses: one :class:`ContentLost` per part.
    """

    code: ClassVar[str] = "save.content_lost"

    def __init__(self, losses: list[ContentLost]) -> None:
        """The refusal, naming each part and its items, and the switch."""
        self.losses: tuple[ContentLost, ...] = tuple(losses)
        total = sum(loss.count for loss in self.losses)
        what = "the part" if len(self.losses) == 1 else "the parts"
        super().__init__(
            f"Saving would lose content the load skipped (part.skipped) that Word's own save isn't known to leave out: "
            f"{'; '.join(str(loss) for loss in self.losses)}. "
            f"pkg.check_loss_on_save = False writes {what} without {'it' if total == 1 else 'them'}"
        )


@dataclasses.dataclass(frozen=True, slots=True)
class Gate:
    """What :func:`gate` found: the parts to write from the bytes they were read from, and what the rest drop."""

    copied: dict[str, bytes]
    dropped: list[ContentLost]
    lost: list[ContentLost]


#: The ``w:`` attributes ISO/IEC 29500's transitional ``wml.xsd`` declares that the model holds on no element: docx4j's
#: schema is mostly the 1st edition's. Word knows these names, so ``76j``, which measured a made-up one, says nothing
#: of them: they are 1b's, lost and never dropped as Word's own save would (CR-033 section 15). A name the model gains
#: leaves this list (``test_save_gate.py`` holds that).
ISO_W_ATTRIBUTES = frozenset(
    {
        # w:cnfStyle's conditions; its firstRow, lastRow, firstColumn and lastColumn are w:tblLook's too
        "evenHBand",
        "evenVBand",
        "firstRowFirstColumn",
        "firstRowLastColumn",
        "lastRowFirstColumn",
        "lastRowLastColumn",
        "oddHBand",
        "oddVBand",
        # w:numFmt's custom format
        "format",
        # w:objectEmbed's and w:objectLink's
        "drawAspect",
        "fieldCodes",
        "lockedField",
        "progId",
        "shapeId",
        "updateMode",
        # w:charset's, w:document's and w:optimizeForBrowser's
        "characterSet",
        "conformance",
        "target",
    }
)


@functools.cache
def _model_w_attributes() -> frozenset[str]:
    """Every ``w:`` attribute name the model holds on some element."""
    import docx4j_py.wml as wml

    names: set[str] = set()
    for value in vars(wml).values():
        if isinstance(value, type) and dataclasses.is_dataclass(value):
            for field in dataclasses.fields(value):
                metadata = field.metadata
                if metadata.get("type") == "Attribute" and metadata.get("namespace") == _W:
                    names.add(metadata.get("name") or field.name)
    return frozenset(names)


def _namespace(qname: str) -> str | None:
    return qname[1:].split("}", 1)[0] if qname.startswith("{") else None


def item_class(item: Any, ignorable: frozenset[str]) -> str:
    """:data:`DROPPED` or :data:`LOST`, for one item of ``part.skipped``, given the namespaces the root makes ignorable."""
    from docx4j_py.child import understood_namespaces

    if isinstance(item, TakenAsWord):
        return DROPPED
    namespace = _namespace(item.qname)
    understood = namespace is not None and namespace in understood_namespaces()
    if item.kind == "attribute":
        if namespace == _W:
            name = item.qname.split("}", 1)[1]
            return LOST if name in _model_w_attributes() or name in ISO_W_ATTRIBUTES else DROPPED  # 76j
        if namespace is not None and not understood:
            return DROPPED  # ignorable or not (76i)
        return LOST
    if namespace is not None and not understood and namespace in ignorable:
        return DROPPED
    if namespace == _W and item.qname.split("}", 1)[1] not in _model_w_elements() and _parent(item) in _measured_hosts():
        return DROPPED
    return LOST


#: One step of a skipped item's path: a Clark name, whose namespace may hold ``/``, or a plain name.
_STEP = re.compile(r"@?\{[^}]*\}[^/]*|[^/]+")


def _parent(item: Any) -> str | None:
    """The element holding `item`, from its path: the fork's ``parent_qname`` is its schema type (``CT_PPr``)."""
    steps = _STEP.findall(item.path or "")
    return steps[-2] if len(steps) >= 2 else None


@functools.cache
def _model_w_elements() -> frozenset[str]:
    from docx4j_py.el_index import WML_ELEMENTS

    return frozenset(WML_ELEMENTS)


@functools.cache
def _measured_hosts() -> frozenset[str]:
    """Where check 76 measured an unknown ``w:`` element: the twenty hosts CR-037 reads through, and ``w:pPr`` (``76g``)."""
    from docx4j_py.openpackaging.read_through import _HOSTS

    return frozenset(_HOSTS | {f"{{{_W}}}pPr"})


def _display(item: Any) -> str:
    from docx4j_py.namespaces import PREFIXES

    namespace = _namespace(item.qname)
    local = item.qname.split("}", 1)[1] if namespace is not None else item.qname
    prefix = next((p for p, uri in PREFIXES.items() if uri == namespace), None) if namespace else None
    name = f"{prefix}:{local}" if prefix else item.qname
    return f"@{name}" if item.kind == "attribute" else name


def _record(part_name: str, items: list[Any]) -> ContentLost:
    return ContentLost(part_name, "skipped", len(items), tuple(dict.fromkeys(_display(item) for item in items)))


def gate(package: OpcPackage) -> Gate:
    """What the save of `package` would drop, part by part, before anything is written. Raises nothing."""
    from docx4j_py.openpackaging.parts.xml_part import XmlPart

    copied: dict[str, bytes] = {}
    dropped: list[ContentLost] = []
    lost: list[ContentLost] = []
    for part in package.parts.parts():
        if not isinstance(part, XmlPart) or not part.is_unmarshalled or not part.skipped:
            continue
        ignorable = part.ignorable_namespaces()
        classed = [(item, item_class(item, ignorable)) for item in part.skipped]
        losing = [item for item, kind in classed if kind == LOST]
        if losing:
            read = part.read_unchanged()
            if read is not None:
                copied[part.part_name.key] = read
                continue
            lost.append(_record(str(part.part_name), losing))
        dropping = [item for item, kind in classed if kind == DROPPED]
        if dropping:
            dropped.append(_record(str(part.part_name), dropping))
    return Gate(copied, dropped, lost)
