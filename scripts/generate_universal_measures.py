#!/usr/bin/env python
"""Write ``docx4j_py/resources/universal-measures.json``: the attributes a universal measure is read in (CR-043 D2).

CR-043 Q2 (a): docx4j's binding set, read off this repository's schema copy, which is
docx4j's ``xsd/`` tree (``schemas/PATCHES.md``), and resolved through the model's
``XmlContext``. docx4j's ``xsd/bindings.xjb`` (``8005a5dda``) binds
``LenientInteger.parseTwips``, ``parseSignedTwips`` and ``parseSignedHps`` to the simple
types ``ST_TwipsMeasure``, ``ST_SignedTwipsMeasure`` and ``ST_SignedHpsMeasure``, and
``parseHps`` to ``CT_HpsMeasure/@w:val`` by path, since docx4j's ``wml.xsd`` types that one
``xsd:unsignedLong`` with ``ST_HpsMeasure`` commented out. Those four are the measures that
read a universal measure (``10mm``, ``0.5in``, ``36pt``). So the table is:

* every attribute of ``schemas/wml/wml.xsd`` typed one of the three simple types, in
  twips or, for ``ST_SignedHpsMeasure``, in half-points;
* ``CT_HpsMeasure``'s ``w:val``, in half-points;
* ``CT_TblWidth``'s ``w:w``, a table width, in ``"width"`` (CR-043 Phase D): added by name, as
  ``CT_HpsMeasure``'s is, but **not docx4j's binding**. It is ``ST_DecimalNumber`` in this copy
  (the first edition's) and ``ST_MeasurementOrPercent`` in the second edition, and Word 365 reads a
  universal measure there (round ``cr043-d1``, Q7 to Q9), so the rule is the round's: twips with the
  sign kept, the width ``dxa`` whatever ``w:type`` says, and a percentage under ``pct`` in fiftieths
  of a percent (:func:`docx4j_py.model.values.table_width`). Its holders are the type's
  elements, 12 names: ``w:tblW``, ``w:tblInd``, ``w:tblCellSpacing`` (``w:tblPr``'s and
  ``w:trPr``'s), ``w:tcW``, ``w:wBefore``, ``w:wAfter``, and the cell margins ``w:top``,
  ``w:left``, ``w:start``, ``w:bottom``, ``w:right`` and ``w:end`` (``w:tblCellMar``'s six, and
  ``w:tcMar``'s six since schema patch 8, CR-044, which gave it ``w:start`` and ``w:end``; the
  rows are by name, so that patch moved none). ``wml.xsd`` declares 22 elements of the type.

No other schema of the copy declares a ``w:`` attribute of those types (the math
namespace's ``CT_TwipsMeasure`` is its own, a union holding the text, and out of scope).

**Resolved through the model.** Each attribute's complex type, named or anonymous, is
found as the model's class: a named type as the class whose own ``Meta.name`` is the
type's (``CT_TwipsMeasure``, ``CTTwipsMeasure``), with its subclasses; an anonymous type
as the class the model binds that element to in each class of the type or group that
declares it (``w:pgMar`` in ``EG_SectPrContents``, so both ``CtSectPrPgMar`` and
``CtSectPrBasePgMar``). Each row is then keyed two ways:

* ``fields``: the class and the field, as the fork's ``KeptValue`` names them
  (``parent_class``, ``field_name``), with the class's module, for the load pass
  (:mod:`docx4j_py.openpackaging.universal_measures`);
* ``attributes``: the element and the attribute, ``w:pgMar/@w:top``, for the lxml readers
  (the normaliser's mirror, ``scripts/canon.py``'s), with a holder first where the element
  name also binds a class whose attribute of that name is not a measure (``w:rPr/w:sz/@w:val``:
  a frame's ``w:sz`` is text), as ``resources/integer-limits.json`` spells it. The element
  names are the model's (:func:`docx4j_py.openpackaging.normalise._bound`, the canon's own
  rule, CR-021 Q5: only a class that declares the attribute counts).

Never hand-edited: a schema refresh is followed by this run again::

    .venv-fork/bin/python scripts/generate_universal_measures.py           # write the table
    .venv-fork/bin/python scripts/generate_universal_measures.py --check   # compare it with the committed one

``tests/content/test_universal_measures.py`` runs ``--check``.
"""

from __future__ import annotations

import argparse
import dataclasses
import inspect
import json
import sys
from collections.abc import Iterable
from importlib import import_module
from pathlib import Path
from typing import Any

from lxml import etree

ROOT = Path(__file__).resolve().parent.parent
SCHEMA = ROOT / "schemas" / "wml" / "wml.xsd"
OUT = ROOT / "docx4j_py" / "resources" / "universal-measures.json"

XS = "http://www.w3.org/2001/XMLSchema"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

#: docx4j's binding set (``xsd/bindings.xjb``): the simple types, and each one's unit.
SIMPLE_TYPES = {
    "ST_TwipsMeasure": "twips",
    "ST_SignedTwipsMeasure": "twips",
    "ST_SignedHpsMeasure": "half-points",
}
#: The one attribute docx4j binds by path: ``CT_HpsMeasure``'s ``w:val`` (``xsd:unsignedLong`` in the copy).
DOCX4J_BY_PATH = {("CT_HpsMeasure", "val"): "half-points"}
#: The attribute this package adds by name from Word's round, beyond docx4j's binding set (CR-043 Phase D):
#: ``CT_TblWidth``'s ``w:w`` (``ST_DecimalNumber`` in the copy), a table width.
WORD_BY_PATH = {("CT_TblWidth", "w"): "width"}
#: Every attribute added by name: docx4j's, then the round's.
BY_PATH = {**DOCX4J_BY_PATH, **WORD_BY_PATH}


def _q(tag: str) -> str:
    return f"{{{XS}}}{tag}"


def _prefixed(qname: str) -> str:
    namespace, local = qname[1:].split("}", 1)
    if namespace != W:
        raise ValueError(f"{qname}: not a w: name")
    return f"w:{local}"


@dataclasses.dataclass(frozen=True)
class Declared:
    """One measure attribute of the schema: its name, its type's name and unit, and the complex type declaring it."""

    attribute: str  # the local name, ``top``
    schema: str  # ``ST_SignedTwipsMeasure``, or ``CT_HpsMeasure/@w:val``
    unit: str
    owner: Any  # the xsd:complexType element


def declared(schema: etree._ElementTree) -> list[Declared]:
    """Every attribute of the binding set, with the complex type that declares it.

    Raises:
        ValueError: a measure attribute not in a complex type (in an attribute group,
            or global), which this generator does not resolve; a schema refresh that
            moves one there must teach it to.
    """
    out: list[Declared] = []
    for attribute in schema.getroot().iter(_q("attribute")):
        name, kind = attribute.get("name"), attribute.get("type")
        owner = next((a for a in attribute.iterancestors() if a.tag in (_q("complexType"), _q("attributeGroup"))), None)
        owner_name = owner.get("name") if owner is not None else None
        if kind in SIMPLE_TYPES:
            unit, label = SIMPLE_TYPES[kind], kind
        elif (owner_name, name) in BY_PATH:
            unit, label = BY_PATH[(owner_name, name)], f"{owner_name}/@w:{name}"
        else:
            continue
        if owner is None or owner.tag != _q("complexType"):
            raise ValueError(f"w:{name} ({label}) is declared outside a complex type, which this script does not resolve")
        out.append(Declared(name, label, unit, owner))
    return out


class Model:
    """The model's classes for the schema's complex types, through its ``XmlContext``."""

    def __init__(self, schema: etree._ElementTree) -> None:
        from docx4j_py.el_index import EL_MODULES
        from docx4j_py.runtime import context

        self.context = context()
        self.root = schema.getroot()
        self.classes: list[type] = []
        seen: set[type] = set()
        for module_name in sorted(set(EL_MODULES.values())):
            module = import_module(module_name.removesuffix(".el"))
            for cls in vars(module).values():
                if inspect.isclass(cls) and dataclasses.is_dataclass(cls) and cls not in seen:
                    seen.add(cls)
                    self.classes.append(cls)
        self.w_module = import_module("docx4j_py.wml")
        self.groups = {group.get("name"): group for group in self.root.iterchildren(_q("group"))}
        #: each xsd:group reference, by the group it names
        self.group_refs: dict[str, list[Any]] = {}
        for ref in self.root.iter(_q("group")):
            if ref.get("ref"):
                self.group_refs.setdefault(ref.get("ref").split(":")[-1], []).append(ref)

    def named(self, name: str) -> list[type]:
        """The class whose own ``Meta.name`` is the type `name`, in ``docx4j_py.wml``, with every subclass of it."""
        found = [
            cls
            for cls in vars(self.w_module).values()
            if inspect.isclass(cls)
            and dataclasses.is_dataclass(cls)
            and cls.__module__ == self.w_module.__name__
            and getattr(vars(cls).get("Meta"), "name", None) == name
        ]
        if len(found) != 1:
            raise ValueError(f"{name}: {len(found)} classes in docx4j_py.wml declare it ({found})")
        base = found[0]
        return [base, *sorted((cls for cls in self.classes if cls is not base and issubclass(cls, base)), key=_key)]

    def container(self, node: Any) -> Any:
        """The nearest complex type or group around `node`."""
        return next(a for a in node.iterancestors() if a.tag in (_q("complexType"), _q("group")))

    def classes_of(self, node: Any) -> list[type]:
        """The model's classes for a complex type (named or anonymous) or a named group."""
        if node.tag == _q("group"):
            name = node.get("name")
            out: list[type] = []
            for ref in self.group_refs.get(name, ()):
                out.extend(self.classes_of(self.container(ref)))
            return _unique(out)
        name = node.get("name")
        if name:
            return self.named(name)
        element = node.getparent()
        if element.tag != _q("element") or not element.get("name"):
            raise ValueError(f"an anonymous complex type at line {node.sourceline} is not an element's")
        qname = f"{{{W}}}{element.get('name')}"
        if element.getparent() is self.root:
            raise ValueError(f"{qname}: a global element with an anonymous type, which this script does not resolve")
        out = []
        for holder in self.classes_of(self.container(element)):
            for var in self.context.build(holder).get_element_vars():
                for each in (var, *(var.elements or {}).values()):
                    if each.qname == qname:
                        out.extend(tp for tp in each.types if dataclasses.is_dataclass(tp))
        if not out:
            raise ValueError(f"{qname} (line {element.sourceline}): no class of the model binds it")
        return _unique(out)


def _key(cls: type) -> tuple[str, str]:
    return cls.__module__, cls.__name__


def _unique(classes: Iterable[type]) -> list[type]:
    return sorted(set(classes), key=_key)


def table() -> dict[str, Any]:
    """The table: its fields (class, field) and its attributes (element, attribute), each with its unit."""
    from docx4j_py.openpackaging.normalise import _bound

    schema = etree.parse(str(SCHEMA))
    model = Model(schema)
    # (class, attribute qname) -> (field name, unit, the schema's type)
    measures: dict[tuple[type, str], tuple[str, str, str]] = {}
    for item in declared(schema):
        qname = f"{{{W}}}{item.attribute}"
        for cls in model.classes_of(item.owner):
            var = next((v for v in model.context.build(cls).get_attribute_vars() if v.qname == qname), None)
            if var is None:
                raise ValueError(f"{cls.__name__} declares no {qname}, which {item.schema} says it has")
            if tuple(var.types) != (int,):
                raise ValueError(f"{cls.__name__}.{var.name} is typed {var.types}, not int")
            previous = measures.get((cls, qname))
            if previous is not None and previous[1] != item.unit:
                raise ValueError(f"{cls.__name__}.{var.name}: two units, {previous[1]} and {item.unit}")
            measures[(cls, qname)] = (var.name, item.unit, item.schema)

    fields = [
        {
            "class": cls.__name__,
            "module": cls.__module__,
            "field": name,
            "attribute": _prefixed(qname),
            "unit": unit,
            "schema": kind,
        }
        for (cls, qname), (name, unit, kind) in sorted(measures.items(), key=lambda kv: (*_key(kv[0][0]), kv[0][1]))
    ]

    bound, holders, broken = _bound()
    names_of: dict[type, set[str]] = {}
    for element, classes in bound.items():
        for cls in classes:
            names_of.setdefault(cls, set()).add(element)

    def declares(cls: type, qname: str) -> bool:
        if cls in broken:
            return False
        return any(var.qname == qname for var in model.context.build(cls).get_attribute_vars())

    def unit_of(classes: Iterable[type], qname: str) -> str | None:
        """The one unit every class here that declares `qname` gives it; None where one is no measure, or they differ."""
        units = {measures.get((cls, qname), (None, None, None))[1] for cls in classes if declares(cls, qname)}
        return units.pop() if len(units) == 1 and None not in units else None

    attributes: dict[str, dict[str, str]] = {}
    for (cls, qname), (_name, unit, kind) in measures.items():
        for element in sorted(names_of.get(cls, ())):
            if not element.startswith("{"):
                continue  # a type's own name, which no element in a part has
            if unit_of(bound[element], qname) == unit:
                attributes[f"{_prefixed(element)}/@{_prefixed(qname)}"] = {"unit": unit, "schema": kind}
                continue
            # the element name binds a class whose attribute of that name is no measure: by the holder
            for holder in sorted(holders.get((element, cls), ()), key=_key):
                for holder_name in sorted(names_of.get(holder, ())):
                    if not holder_name.startswith("{"):
                        continue
                    # every class the element name binds under a holder of that name
                    under = {
                        c
                        for c in bound[element]
                        for h in holders.get((element, c), ())
                        if holder_name in names_of.get(h, ())
                    }
                    if unit_of(under, qname) != unit:
                        raise ValueError(f"{_prefixed(holder_name)}/{_prefixed(element)}/@{_prefixed(qname)}: not settled")
                    path = f"{_prefixed(holder_name)}/{_prefixed(element)}/@{_prefixed(qname)}"
                    attributes[path] = {"unit": unit, "schema": kind}

    rows = [{"attribute": path, **attributes[path]} for path in sorted(attributes)]
    units = [row["unit"] for row in rows]
    return {
        "about": (
            "CR-043 D2: the WordprocessingML attributes a universal measure (10mm, 0.5in, 36pt) is read in, as Word 365 "
            "reads it (values.universal_measure). docx4j's binding set (xsd/bindings.xjb at 8005a5dda): every w: "
            "attribute typed ST_TwipsMeasure, ST_SignedTwipsMeasure or ST_SignedHpsMeasure, and CT_HpsMeasure/@w:val, "
            "read off schemas/wml/wml.xsd and resolved through the model's XmlContext. Beyond docx4j's set, by name: "
            "CT_TblWidth/@w:w, a table width (unit width: twips with the sign kept, read as dxa whatever w:type says, "
            "and a percentage under pct in fiftieths; CR-043 Phase D, Word's round cr043-d1). Written by "
            "scripts/generate_universal_measures.py; never hand-edited. fields: each by its class and field, as the "
            "fork's KeptValue names them (parent_class, field_name), for the load pass. attributes: each by element and "
            "attribute, a holder first where the element name also binds a class whose attribute of that name is no "
            "measure (w:rPr/w:sz: a frame's w:sz is text), for the lxml readers."
        ),
        "source": str(SCHEMA.relative_to(ROOT)),
        "units": {**SIMPLE_TYPES, **{f"{owner}/@w:{name}": unit for (owner, name), unit in BY_PATH.items()}},
        "counts": {
            "attributes": len(rows),
            "twips": units.count("twips"),
            "half-points": units.count("half-points"),
            "width": units.count("width"),
            "fields": len(fields),
        },
        "attributes": rows,
        "fields": fields,
    }


def text() -> str:
    """The file's text: the head indented, each row of a list on a line of its own."""
    data = table()
    lines = ["{"]
    keys = list(data)
    for index, key in enumerate(keys):
        comma = "," if index < len(keys) - 1 else ""
        value = data[key]
        if isinstance(value, list):
            rows = [f"  {json.dumps(row, ensure_ascii=False)}" for row in value]
            lines.append(f" {json.dumps(key)}: [")
            lines.extend(row + ("," if i < len(rows) - 1 else "") for i, row in enumerate(rows))
            lines.append(f" ]{comma}")
        else:
            lines.append(f" {json.dumps(key)}: {json.dumps(value, ensure_ascii=False)}{comma}")
    lines.append("}")
    written = "\n".join(lines) + "\n"
    assert json.loads(written) == data
    return written


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--check", action="store_true", help="compare the committed table instead of writing it")
    args = parser.parse_args(argv)
    written = text()
    counts = json.loads(written)["counts"]
    summary = (
        f"{counts['attributes']} attributes ({counts['twips']} twips, {counts['half-points']} half-points, "
        f"{counts['width']} width), {counts['fields']} fields"
    )
    if args.check:
        same = OUT.exists() and OUT.read_text(encoding="utf-8") == written
        print(f"{OUT.relative_to(ROOT)}: {'as generated' if same else 'differs from what this writes'} ({summary})")
        return 0 if same else 1
    OUT.write_text(written, encoding="utf-8")
    print(f"{OUT.relative_to(ROOT)}: {summary}")
    return 0


if __name__ == "__main__":
    sys.path.insert(0, str(ROOT))
    raise SystemExit(main())
