"""docx4j's ``TextsAdapter``, over this package's text model. CR-011 sections 3.6 and 12; CR-027 section 4.4.

Not a test: the :class:`~conformance.Engine` the conformance harness runs,
:meth:`TextsAdapter.implemented` and :meth:`TextsAdapter.extract`, with no
``inspect`` or ``counts`` (the inspector is out of scope, CR-011 section 3.7).
Since Phase B it reads the text model, as docx4j's adapter reads its own:

* plain text (``txt``): :func:`docx4j_py.model.text.plain_text` of
  :func:`~docx4j_py.model.text.extract`, the scenario's options set by their
  specification names (docx4j's ``TextsAdapter.options``: ``; `` apart, each
  ``name: value``; ``default``, ``markdown`` and the HTML reader scenarios set
  none);
* Markdown (``md``): :func:`docx4j_py.model.text.markdown` of the same
  result, with the package (docx4j's ``new MarkdownExporter().export(result,
  pkg)``), since Phase D;
* the findings: each warning by ``warning<TAB>kind<TAB>selector``, counted, and
  the metadata by ``metadata<TAB>name<TAB>`` (``fields_update_on_open``, and
  each core, application and custom property by its own name, as docx4j's
  adapter flattens them).

It advertises what docx4j's adapter advertises at ``docx4j-17.3.5``
(:data:`DOCX4J_IMPLEMENTED`), less the inspector's statements and what this
package does not build yet (:data:`NOT_ADVERTISED`, each with its reason), and
``html reader absent``: the target, not what the package meets; and what this
package builds beyond docx4j's tag (:data:`BEYOND_DOCX4J`), REQ-206 since
CR-032, whose option, ``duplicate_entries``, a scenario passes to the load. So every check
docx4j makes over what this package builds is made here, a gap is a ``FAIL``
row rather than a pending one, and a phase's progress shows as checks going
from ``FAIL`` to ``PASS`` in the committed reports (CR-011 sections 3.6 and
11). Pending are the checks that need an HTML reader, the inspector's, those of
the statements in :data:`NOT_ADVERTISED`, and the 60 checks of the content
CR-011 Q7 defers (embedded SpreadsheetML and PresentationML packages and OLE
1.0 objects), each named in :data:`DEFERRED`.
"""

from __future__ import annotations

from collections.abc import Collection
from pathlib import Path
from typing import Any

from conformance import HTML_READER_ABSENT, Engine, Output

from docx4j_py import load
from docx4j_py.model.text import TextOptions, extract, markdown, plain_text
from docx4j_py.openpackaging.load import LoadOptions

__all__ = ["BEYOND_DOCX4J", "DEFERRED", "DOCX4J_IMPLEMENTED", "INSPECTOR", "NOT_ADVERTISED", "TextsAdapter"]

#: docx4j's ``TextsAdapter.IMPLEMENTED`` at ``docx4j-17.3.5``: the statements
#: its CR-046 phases 1 to 3 implement, ``profile: word-text`` (REQ-1002), CR-069's
#: case mapping, drop-cap join, superscript tags and inspector kind (REQ-607,
#: REQ-521, REQ-710, ``text.formatting_join``), the chart description case 34
#: needs (``CR-047``), and the inspector's (CR-050) with the suite's check of it.
DOCX4J_IMPLEMENTED = frozenset(
    {
        *(
            f"REQ-{n}"
            for n in (
                201, 202, 203, 204,
                301, 302, 303, 304, 305, 306, 307,
                401, 402, 403, 404, 405, 406,
                501, 502, 503, 504, 505, 506, 507, 508, 509, 510,
                511, 512, 513, 514, 515, 516, 517, 518, 520,
                601, 602, 603, 604, 605, 606,
                701, 702, 703, 704, 705, 706, 707, 708, 709,
                801, 802, 1001, 1202, 1203,
                1002,
                607, 521, 710,
                901, 902, 903, 904, 905, 906, 907, 1204,
            )
        ),
        "text.formatting_join",
        "CR-047",
    }
)  # fmt: skip

#: The inspector's statements (WD section 9) and REQ-1204, its check: out of
#: scope here (CR-011 section 3.7), so never advertised.
INSPECTOR = frozenset({*(f"REQ-{n}" for n in range(901, 908)), "REQ-1204"})

#: What docx4j advertises at the tag that this package does not build yet, and
#: why: their checks pend, with the CR-069 phase docx4j built them in
#: (``conformance.pending_reason``), until the CR named here advertises them.
NOT_ADVERTISED = {
    "REQ-607": "w:caps by the run's language and small_caps, the port of docx4j CR-069 (CR-029)",
    "REQ-521": "a drop cap joined to its word and drop_caps, the port of docx4j CR-069 (CR-029)",
    "REQ-710": "<sup> and <sub> in Markdown, the port of docx4j CR-069 (CR-029)",
    "text.formatting_join": "an inspector kind (CR-069 phase 4): the inspector is not ported (CR-011 section 3.7)",
}

#: What this package builds that docx4j's adapter does not advertise at the
#: tag, and the CR that builds it. No check of the suite at the tag needs one,
#: so the committed reports do not move.
BEYOND_DOCX4J = {
    "REQ-206": "two entries of one name refused, duplicate_entries: first (CR-032)",
}

_WORKBOOK = "deferred (CR-011 Q7): an embedded SpreadsheetML package"
_PRESENTATION = "deferred (CR-011 Q7): an embedded PresentationML package"
_OLE10 = "deferred (CR-011 Q7): an OLE 1.0 package"
_EMBEDDED = "embedded: true"
_EMBEDDED_HIDDEN = "embedded: true; hidden: true"

#: The checks of the content CR-011 Q7 defers, by (fixture, case, item,
#: scenario): each a token the embedded package holds, under the scenario that
#: reads it (a hidden sheet or slide under ``hidden: true`` only, since
#: without it the token's absence is checked and holds), and case 53's order.
#: REQ-512 covers an embedded WordprocessingML package too, which is read, so
#: the statement stays advertised and these are named instead (60 checks).
DEFERRED: dict[tuple[str, str, str, str], str] = {
    ("extraction-probe.docx", "39", "EMB39_XLSX_CELL", _EMBEDDED): _WORKBOOK,
    ("extraction-probe.docx", "41", "OLE41_NATIVE_TEXT", _EMBEDDED): _OLE10,
    **{
        ("extraction-probe.docx", "53", token, _EMBEDDED): _PRESENTATION
        for token in (
            "EMB53_SLIDE_ONE", "EMB53_GROUP_FIRST", "EMB53_GROUP_NESTED", "EMB53_AFTER_GROUP", "EMB53_TABLE_A",
            "EMB53_TABLE_B", "EMB53_TABLE_C", "EMB53_TABLE_D", "EMB53_SLIDE_TWO", "order",
        )
    },
    ("extraction-probe.docx", "53", "EMB53_HIDDEN_SLIDE", _EMBEDDED_HIDDEN): _PRESENTATION,
    ("extraction-probe-structure.docx", "57", "SHT57_SHOWN", _EMBEDDED): _WORKBOOK,
    ("extraction-probe-structure.docx", "57", "SHT57_LAST", _EMBEDDED): _WORKBOOK,
    ("extraction-probe-structure.docx", "57", "SHT57_HIDDEN", _EMBEDDED_HIDDEN): _WORKBOOK,
    ("extraction-probe-structure.docx", "57", "SHT57_VERY_HIDDEN", _EMBEDDED_HIDDEN): _WORKBOOK,
    **{
        ("extraction-probe-inspect.docx", "66", token, _EMBEDDED): _WORKBOOK
        for token in ("ROW66_SHOWN", "COL66_HIDDEN_CELL", "ROW66_HIDDEN")
    },
}  # fmt: skip


def options(view: str, scenario: str) -> TextOptions:
    """A scenario as options, by the specification's names. docx4j ``TextsAdapter.options``."""
    out = TextOptions(view=view)
    if "profile" not in scenario:
        # the suite is docx4j-17.3.5's, whose labels were off by default and struck text unmarked (REQ-510 and REQ-712
        # before WD 0.111); goes with the re-pin at 17.3.10 (CR-052 Phase D)
        if "list_labels" not in scenario:
            out.list_labels = False
        if "struck" not in scenario:
            out.struck = "asis"
    if scenario in ("default", "markdown") or scenario.startswith("html reader"):
        return out
    for option in scenario.split(";"):
        name, colon, value = option.partition(":")
        if not colon:
            raise ValueError(f"Unknown scenario: {scenario}")
        out.set(name.strip(), value.strip())
    return out


class TextsAdapter(Engine):
    """The harness's engine over the text model, in plain text and Markdown.

    Each fixture is loaded once per ``repair`` (``duplicate_entries: first`` as ``word``) and read as
    often as the harness asks, as docx4j's adapter caches its packages. Those options
    are the load's (REQ-206, REQ-207, CR-032 Q5), so a scenario's values are passed to
    :class:`~docx4j_py.openpackaging.load.LoadOptions`.
    """

    def __init__(self) -> None:
        """An adapter with no package loaded yet."""
        self._packages: dict[tuple[Path, str], Any] = {}

    def implemented(self) -> Collection[str]:
        """docx4j's statements less the inspector's and :data:`NOT_ADVERTISED`, and ``html reader absent``.

        With :data:`BEYOND_DOCX4J`'s, which no check of the suites at docx4j's tag needs.
        """
        return (DOCX4J_IMPLEMENTED - INSPECTOR - NOT_ADVERTISED.keys()) | BEYOND_DOCX4J.keys() | {HTML_READER_ABSENT}

    def deferred(self, fixture: str, case: str, item: str, scenario: str) -> str | None:
        """The checks of CR-011 Q7's deferred content (:data:`DEFERRED`), pending by name."""
        return DEFERRED.get((fixture, case, item, scenario))

    def extract(self, fixture: Path, view: str, scenario: str, format: str) -> Output:
        """One fixture in one view under one scenario, as plain text or Markdown."""
        if format not in ("txt", "md"):
            raise NotImplementedError(f"format {format}")
        opts = options(view, scenario)
        # duplicate_entries: first is repair: word to the load (REQ-207; CR-033 Phase C)
        repair = "word" if opts.repair == "refuse" and opts.duplicate_entries == "first" else opts.repair
        key = (fixture, repair)
        package = self._packages.get(key)
        if package is None:
            load_options = LoadOptions(repair=repair)
            package = self._packages[key] = load(fixture, options=load_options)
        result = extract(package, opts)
        findings: dict[str, str] = {}
        for warning in result.warnings:
            key = f"warning\t{warning.kind}\t{warning.selector or ''}"
            findings[key] = str(int(findings.get(key, "0")) + 1)
        # the properties (core, app, custom) by their own names, as the findings table names them
        for name, value in result.metadata.items():
            for key, item in value.items() if isinstance(value, dict) else ((name, value),):
                findings[f"metadata\t{key}\t"] = str(item).lower() if isinstance(item, bool) else str(item)
        if format == "md":
            return Output(markdown(result, package), findings)
        return Output(plain_text(result), findings)
