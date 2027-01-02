#!/usr/bin/env python
"""Delete the previous generation's modules from ``docx4j_py/``.

Called by ``codegen/generate.sh`` before the generator runs, so that a
namespace that has been renamed or removed cannot leave a stale module behind
and so that the generator's own import check sees only what it just wrote.

Everything hand written under ``docx4j_py/`` is listed in :data:`KEEP`, by path
rather than by name: after CR-001 Phase C a namespace is a *package*
(``docx4j_py/wml/``) whose ``__init__.py`` and ``el.py`` are generated and
whose ``builders.py``, ``pictures.py`` and ``sdt.py`` are not, so
whole-directory deletion is no longer enough.
"""

from pathlib import Path

#: Paths under ``docx4j_py/`` that ``codegen/generate.sh`` does not own,
#: relative to the package root.
KEEP = {
    "py.typed",  # CR-007 section 4.2: the PEP 561 marker, an empty file; Typing :: Typed
    "child.py",  # CR-001 section 5: Child, ChildList, link_parents, deep_copy
    "namespaces.py",  # section 7: docx4j's prefix table
    "runtime.py",  # section 8: the shared context, warm_up
    "fragments.py",  # section 6.2: wml(...) and to_xml(...)
    "traversal.py",  # section 6.2: walk, find, text_of
    "placement.py",  # CR-020 Phase A: what each typed list may hold, the rule and the messages
    "validator.py",  # CR-020 Phase B: misplaced(root), the findings, the save's check
    "mc_declarations.py",  # CR-011 Q3: where a save declares the prefixes mc attributes name
    "resources",  # the parts warm_up parses, and docx4j's default styles etc.
    "wml/builders.py",  # section 6.2: the p/r/t/tbl/tr/tc sugar
    "wml/pictures.py",  # CR-003 Phase A: inline_picture, image_size, emu_for
    "wml/sdt.py",  # CR-003 Phase A: the w:sdt family
    "openpackaging",  # CR-002: the engine, all of it hand written
    "model",  # CR-003: the content API, all hand written; CR-010: model/revisions/, the revisions engine
    "model/content/placeholders.py",  # CR-019 Phase B: the glossary's placeholder entries (inside "model" too)
    "model/word_integers.py",  # CR-020 Phase B: Word's reading of an integer, per row of the limits table (inside "model" too)
    "model/dates.py",  # CR-025 Phase A: the package's time zone, where an instant meets a clock (inside "model" too)
    "model/customxml/store_items.py",  # CR-014 phase 1c: docx4j's StoreItemResolver (inside "model" too)
    "model/revisions/dates.py",  # CR-027 Phase B: RevisionDates, a stamp as the author's clock (inside "model" too)
    "model/text/ole.py",  # CR-027 Phase C: an OLE compound file's one stream, an OLE 1.0 package's names (inside "model" too)
    "model/fields/instruction.py",  # CR-025 Phase B: FieldInstruction, docx4j's one parser (inside "model" too)
    "model/fields/context.py",  # CR-025 Phase B: FieldContext and FieldUser (inside "model" too)
    "model/fields/evaluators.py",  # CR-025 Phase B: the field evaluators by name (inside "model" too)
    "model/fields/sources.py",  # CR-025 Phase B: note numbers, bookmark texts, the W3CDTF parser (inside "model" too)
    "model/fields/date_names.py",  # CR-014 phase 1b: the names of a language, from resources/date-names.json (inside "model" too)
    "model/fields/word_dates.py",  # CR-053: a field's date in a language, from word-date-names.tsv and windows-date-time-formats.tsv (inside "model" too)
    "model/fields/date_texts.py",  # CR-053: whether a text is wholly a date, which no number format adds up (inside "model" too)
    "model/listnumbering/default_definition.py",  # CR-034 Phase B: Word's default list definition (inside "model" too)
    "model/document_defaults.py",  # CR-047 Phase A: DocumentDefaults, Word's defaults where none are stated (inside "model" too)
    "model/letter_case.py",  # CR-053: capital and small letters by a language, as Word has them (inside "model" too)
    "docx",  # CR-003 Phase J: the python-docx facade, all hand written
}

ROOT = Path(__file__).resolve().parent.parent / "docx4j_py"


def main() -> int:
    kept = {ROOT / k for k in KEEP}

    for pycache in sorted(ROOT.rglob("__pycache__"), key=lambda p: -len(p.parts)):
        for item in pycache.iterdir():
            item.unlink()
        pycache.rmdir()

    removed = 0
    for path in sorted(ROOT.rglob("*"), key=lambda p: -len(p.parts)):
        if path in kept or any(parent in kept for parent in path.parents):
            continue
        if path.is_file():
            path.unlink()
            removed += 1
    # then whatever directory is left with nothing in it. A directory that only
    # a kept file lives in (docx4j_py/wml/, which keeps builders.py) survives,
    # and with no __init__.py in it the generator's fresh docx4j_py/wml.py
    # still wins the import, which is why generate_el.py can merge the two.
    for path in sorted(ROOT.rglob("*"), key=lambda p: -len(p.parts)):
        if path.is_dir() and not any(path.iterdir()):
            path.rmdir()
            removed += 1

    print(f"removed {removed} generated path(s) from docx4j_py/")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
