"""Writing a package to a container. docx4j ``io3.Save``.

CR-002 section 5.5, and the order is docx4j's:

1. ``[Content_Types].xml`` **first**, as Word writes it;
2. ``/_rels/.rels``;
3. every part reachable through relationships, depth first, each written once,
   and each part's own ``.rels`` after it (skipped when it holds nothing, as
   docx4j skips it).

What each part contributes is :attr:`Part.bytes_for_save`: a relationships part
and an unmarshalled :class:`XmlPart` are marshalled; everything else is the
bytes it was loaded with, copied from the source store **without being decoded**.
There is no dirty tracking (decided question 2): a part the caller unmarshalled
is re-marshalled even if nothing in it changed, which is docx4j's rule and is
the safe one, and the cost is bounded by what the caller chose to unmarshal.

Before any of it, the package's ``save_hooks`` run (:func:`run_save_hooks`,
CR-019 section 4.9): what the content API keeps for the save, such as the
glossary entries a placeholder names, goes into the parts then.

**The core properties' times** (CR-025 Phase A, the portfolio's date rule's
point 6). Off by default: a save leaves ``dcterms:created`` and
``dcterms:modified`` as they are. ``pkg.write_times_on_save = True`` makes each
save write its time there first (:func:`write_core_times`), as docx4j's
``docx4j.dcterms.write`` and docx4j-core-ts's ``writeTimesOnSave`` do.

**The check** (CR-020 Phase B, Q5; CR-033 Phase A). Every save runs the
validator (:func:`docx4j_py.validator.save_findings`) over every part it
re-marshals, before the hooks and before the target is opened, unless given
``check=False``. What the source already held is saved as it is and recorded on
``package.last_save.findings``. What this session introduced is:

* under ``check=True``, refused: :class:`~docx4j_py.model.content.errors.SaveCheckError`,
  and nothing is written;
* under ``check=None``, the default, written and recorded on
  ``package.last_save.introduced``, with one WARNING log line (the repair
  policy's P6), unless :func:`checking` is on, as the test suite has it
  (``tests/conftest.py``), when it is refused as under ``check=True``;
* under ``check=False``, not looked for: no walk, the documented opt-out.
"""

from __future__ import annotations

import dataclasses
import datetime
import logging
from collections.abc import Iterator
from contextlib import contextmanager
from contextvars import ContextVar
from typing import TYPE_CHECKING, Any

from docx4j_py.openpackaging.content_types import ContentTypes
from docx4j_py.openpackaging.exceptions import Docx4JException
from docx4j_py.openpackaging.part_name import CONTENT_TYPES_NAME
from docx4j_py.openpackaging.parts.namespaces import Namespaces
from docx4j_py.openpackaging.parts.part import Part
from docx4j_py.openpackaging.parts.relationships_part import (
    RelationshipsPart,
    is_external,
)
from docx4j_py.openpackaging.stores import PartSink

if TYPE_CHECKING:  # pragma: no cover
    from docx4j_py.openpackaging.packages.opc_package import OpcPackage

__all__ = [
    "SaveCheck",
    "check_before_save",
    "checking",
    "run_save_hooks",
    "save_package",
    "saves_check",
    "write_core_times",
]

logger = logging.getLogger(__name__)

#: What a save does when its own `check` is not given (CR-020 Q5): False, unless :func:`checking` says otherwise.
#: A context variable, so per thread and per asyncio task, as :func:`docx4j_py.child.unchecked` is.
_CHECKING: ContextVar[bool] = ContextVar("docx4j_py.openpackaging.save.checking", default=False)


@contextmanager
def checking(enabled: bool = True) -> Iterator[None]:
    """Make every save in the block whose `check` is not given refuse what the session introduced (or not), CR-020 Q5.

    ``tests/conftest.py`` turns it on for the whole suite; a test that saves a
    tree it built invalid on purpose turns it off around that save, or passes
    ``check=False``. The default outside any block is off, and such a save
    records what the session introduced instead (CR-033 Phase A).
    """
    token = _CHECKING.set(enabled)
    try:
        yield
    finally:
        _CHECKING.reset(token)


def saves_check(check: bool | None = None) -> bool:
    """Whether a save given `check` refuses what the session introduced: `check` itself, or :func:`checking`'s for None."""
    return _CHECKING.get() if check is None else bool(check)


@dataclasses.dataclass(frozen=True, slots=True)
class SaveCheck:
    """What a save found before anything was written (:func:`check_before_save`).

    Attributes:
        checked: whether the validator walked (every save but one given ``check=False``).
        carried: what the source already held, saved as it is (``last_save.findings``).
        introduced: what this session introduced, written under the default
            (``last_save.introduced``); empty where the check refused instead.
        gate: what writing each part would drop of what its load skipped
            (:func:`~docx4j_py.openpackaging.save_gate.gate`, CR-033 Phase B).
    """

    checked: bool
    carried: list[Any]
    introduced: list[Any]
    gate: Any


def check_before_save(package: OpcPackage, check: bool | None = None) -> SaveCheck:
    """What a save finds before it writes anything: the validator's findings and the gate's (CR-033 Phases A and B).

    The validator: ``check=True``, or None under :func:`checking`, refuses what
    this session introduced (:func:`docx4j_py.validator.check_for_save`). None
    otherwise, the default outside the test suite, walks the same parts and
    records it (:func:`docx4j_py.validator.save_findings`); False skips the walk.

    The gate, whatever `check` says: a part that would lose content Word keeps
    refuses the save, unless ``pkg.check_loss_on_save`` is False
    (:mod:`~docx4j_py.openpackaging.save_gate`). The save logs one WARNING line
    for each kind of thing it wrote, once it has written them.

    Before either, under ``LoadOptions(repair="word")`` or ``"all"``, a content
    control bound round more than one value's place is repaired as the load
    repairs one (:mod:`docx4j_py.model.customxml.repairs`).

    Raises:
        SaveCheckError: what this session introduced, where the check refuses.
        SaveLossError: what a save would lose, where the gate refuses.
    """
    from docx4j_py.openpackaging.save_gate import SaveLossError, gate
    from docx4j_py.validator import check_for_save, save_findings

    if getattr(getattr(package, "load_options", None), "repair", "refuse") != "refuse":
        # by the data the package holds now, which may have come after the load (CR-049 section 15)
        from docx4j_py.model.customxml.repairs import repair_bound_controls

        repair_bound_controls(package)

    if check is not None and not check:
        checked, carried, introduced = False, [], []
    elif saves_check(check):
        checked, carried, introduced = True, check_for_save(package), []
    else:
        checked = True
        introduced, carried = save_findings(package)
    found = gate(package)
    if found.lost and getattr(package, "check_loss_on_save", True):
        raise SaveLossError(found.lost)
    return SaveCheck(checked=checked, carried=carried, introduced=introduced, gate=found)


def _log_dropped(dropped: list[Any], lost: list[Any]) -> None:
    """One WARNING line for what Word's save drops too, and one for what it keeps, once written (CR-033 Q3)."""
    if dropped:
        count = sum(record.count for record in dropped)
        logger.warning(
            "save left out %d item%s the load skipped that Word's own save leaves out too: %s; last_save.dropped holds %s",
            count,
            "" if count == 1 else "s",
            "; ".join(f"{record.part_name}: {', '.join(record.items)}" for record in dropped),
            "it" if count == 1 else "them",
        )
    if lost:
        count = sum(record.count for record in lost)
        logger.warning(
            "save lost %d item%s the load skipped that Word keeps, since pkg.check_loss_on_save is False: %s; "
            "last_save.lost holds %s",
            count,
            "" if count == 1 else "s",
            "; ".join(f"{record.part_name}: {', '.join(record.items)}" for record in lost),
            "it" if count == 1 else "them",
        )


def _log_introduced(introduced: list[Any]) -> None:
    """One WARNING line for what a save wrote that this session introduced, once it is written (CR-033 Q3)."""
    if not introduced:
        return
    first = introduced[0]
    logger.warning(
        "save wrote %d finding%s this session introduced; the first: %s at %s %s: %s; last_save.introduced holds %s",
        len(introduced),
        "" if len(introduced) == 1 else "s",
        first.code,
        first.part_name,
        first.path or "",
        first.message,
        "it" if len(introduced) == 1 else "them",
    )


def save_package(
    package: OpcPackage,
    sink: PartSink,
    *,
    normalise: bool | None = None,
    check: bool | None = None,
    _checked: SaveCheck | None = None,
) -> Any:
    """Write a package to a sink and return whatever the sink produces.

    `normalise` (CR-018 section 4.7): write each value a parse kept as its text
    in Word's normal form, for this save only
    (:func:`~docx4j_py.openpackaging.normalise.normalised_package`). None is the
    package's ``load_options.normalise_on_save``. What it rewrote is
    ``package.last_save``.

    `check` (CR-020 Phase B, CR-033 Phase A): the validator first, before the
    hooks and before anything is put in the sink (:func:`check_before_save`):
    True refuses what the session introduced, None records it (or refuses, under
    :func:`checking`), False skips the walk. `_checked` is the check's result
    where the caller ran it already, before it opened the sink
    (:meth:`~docx4j_py.openpackaging.packages.opc_package.OpcPackage.save`).
    """
    from docx4j_py.openpackaging.normalise import normalised_package

    checked = _checked if _checked is not None else check_before_save(package, check)
    copied = checked.gate.copied
    if normalise is None:
        normalise = bool(getattr(getattr(package, "load_options", None), "normalise_on_save", True))
    times = write_core_times(package)
    added = run_save_hooks(package)
    with normalised_package(package, enabled=normalise, skip=copied) as report:
        sink.put(
            CONTENT_TYPES_NAME,
            package.content_type_manager.to_bytes(),
            content_type=ContentTypes.CONTENT_TYPES_PART,
        )
        saver = _Saver(package, sink, copied)
        saver.save_rels(package.relationships_part)
        result = sink.finish()
    report.added = added
    report.times = times
    report.checked = checked.checked
    report.findings = list(checked.carried)
    report.introduced = list(checked.introduced)
    report.dropped = list(checked.gate.dropped)
    report.lost = list(checked.gate.lost)
    _log_introduced(report.introduced)
    _log_dropped(report.dropped, report.lost)
    if hasattr(package, "last_save"):
        package.last_save = report
    return result


def _now() -> datetime.datetime:
    """Now, in UTC: the save's time (a test replaces it)."""
    return datetime.datetime.now(datetime.UTC)


def write_core_times(package: OpcPackage) -> str | None:
    """Where ``pkg.write_times_on_save``: the save's time into the core properties; the stamp written, or None.

    CR-025 D4, after docx4j's ``DocPropsCorePart.writeTimes()`` (17.3.3, its
    CR-036; under ``docx4j.dcterms.write``) and docx4j-core-ts's
    ``writeTimesOnSave``: ``dcterms:modified`` is now, and ``dcterms:created``
    too where the core part has none and was not read from the source (a part
    ``create_package`` or the caller made). In UTC with a ``Z``, to the
    second, as docx4j and core-ts write them and as ``create_package`` writes
    ``created``, so that ``modified`` is never before it; Word writes the
    minute (CR-025 section 2, Q3). A package with no core part gets none, as
    docx4j leaves it.
    ``cp:lastModifiedBy`` is not touched (docx4j's is ``docx4j.dc.write``).
    The part is unmarshalled for the write, so this save marshals it.
    """
    if not getattr(package, "write_times_on_save", False):
        return None
    part = getattr(package, "doc_props_core_part", None)
    if part is None:
        return None
    core = part.contents
    if core is None:
        return None
    from docx4j_xsdata.models.datatype import XmlDateTime

    from docx4j_py.docprops.dcterms import W3CDTF

    stamp = XmlDateTime.from_datetime(_now().astimezone(datetime.UTC).replace(microsecond=0))
    if getattr(core, "created", None) is None and not _from_source(package, part):
        core.created = W3CDTF(value=stamp)
    core.modified = W3CDTF(value=stamp)
    return str(stamp)


def _from_source(package: OpcPackage, part: Part) -> bool:
    """Whether `part` was read from the package's source container, rather than made in this session."""
    store = getattr(package, "source_part_store", None)
    if store is None:
        return False
    try:
        return bool(store.has(part.part_name.store_name))
    except Exception:  # noqa: BLE001 - a store that cannot say holds nothing of ours
        return False


def run_save_hooks(package: OpcPackage) -> list[str]:
    """Run the package's :attr:`~OpcPackage.save_hooks`, in order, before anything is written; what they added.

    CR-019 section 4.9: the content API's writes that wait for the save (a
    glossary entry a placeholder names) reach the package here, so that this
    layer imports nothing from it. Each hook is given the package and returns
    the names of the parts it added, or None.
    """
    added: list[str] = []
    for hook in tuple(getattr(package, "save_hooks", None) or ()):
        names = hook(package)
        if names:
            added.extend(str(name) for name in names)
    return added


class _Saver:
    """The recursion. docx4j's ``Save`` methods, as one object."""

    __slots__ = ("copied", "handled", "package", "sink")

    def __init__(self, package: OpcPackage, sink: PartSink, copied: dict[str, bytes] | None = None) -> None:
        self.package = package
        self.sink = sink
        self.handled: set[str] = set()
        #: The parts read and not changed, by key, with the bytes they were read from (CR-033 Q8).
        self.copied = copied or {}

    def save_rels(self, rels: RelationshipsPart) -> None:
        """Write a relationships part, then every part it targets."""
        self.sink.put(
            rels.part_name.store_name,
            rels.bytes_for_save,
            content_type=ContentTypes.RELATIONSHIPS_PART,
        )
        for rel in rels.list:
            if rel.type_value == Namespaces.HYPERLINK or is_external(rel):
                continue
            name = rels.resolve_target(rel)
            part = self.package.get_part(name)
            if part is None:
                raise Docx4JException(
                    f"Part {name} (target of {rel.id} in {rels.part_name}) is not in the package"
                )
            self.save_part(part)

    def save_part(self, part: Part) -> None:
        """Write one part and, after it, its own relationships."""
        key = part.part_name.key
        if key in self.handled:
            return
        self.handled.add(key)
        try:
            data = self.copied[key] if key in self.copied else part.bytes_for_save
        except Docx4JException:
            raise
        except Exception as exc:  # noqa: BLE001 - name the part
            raise Docx4JException(f"Problem saving part {part.part_name}: {exc}") from exc
        self.sink.put(
            part.part_name.store_name,
            data,
            content_type=part.content_type,
            compress=part.compress,
        )
        own = part.relationships_part
        if own is not None and len(own.list) > 0:
            self.save_rels(own)
