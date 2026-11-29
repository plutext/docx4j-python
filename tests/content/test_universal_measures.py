"""CR-043 Phase A: a universal measure (``10mm``, ``0.5in``, ``36pt``) in a twips or half-point attribute, read as Word reads it.

The oracle is docx4j's Word round ``cr089-j1`` (``tests/fixtures/universal-measures/``, its
``README.md``): 13 inputs and Word 365's save of each, every one opened silently. The rule is
docx4j's ``LenientInteger.universal`` at ``8005a5dda``: a millimetre 56.7 twips, a centimetre
567, an inch 1,440, a point 20, a pica (``pc``, ``pi``) 240, truncated; a half-point measure a
tenth of the twips; the minus sign dropped in twips (WD-005) and kept in half-points, as Word does
(round ``cr043-c``, p01 to p04; the user's ruling of 2026-11-29).
"""

from __future__ import annotations

import copy
import hashlib
import io
import pickle
import zipfile
from pathlib import Path
from typing import Any

import pytest
from lxml import etree

from docx4j_py.model.values import (
    MeasureText,
    integer,
    universal_measure,
    universal_measures,
)

#: Each universal measure, and each form that is none, is a ``ConverterWarning`` from the fork's parse (Q4: unchanged).
pytestmark = pytest.mark.filterwarnings("ignore::docx4j_xsdata.exceptions.ConverterWarning")

ROOT = Path(__file__).resolve().parents[2]
FIXTURES = ROOT / "tests" / "fixtures" / "universal-measures"
ROUND = FIXTURES / "cr089-j1"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"

#: Each job: (the element, its attributes as written, Word's save of each), the element the first of its
#: name in the document part; ``paragraph``: whether the element is the measured paragraph's (the second).
JOBS: dict[str, tuple[str, dict[str, tuple[str, str]], bool]] = {
    "j00-twips": ("pgMar", {a: ("567", "567") for a in ("top", "right", "bottom", "left")}, False),
    "j01-mm": ("pgMar", {a: ("10mm", "567") for a in ("top", "right", "bottom", "left")}, False),
    "j02-cm": ("pgMar", {a: ("1cm", "567") for a in ("top", "right", "bottom", "left")}, False),
    "j03-in": ("pgMar", {a: ("0.5in", "720") for a in ("top", "right", "bottom", "left")}, False),
    "j04-pt": ("pgMar", {a: ("36pt", "720") for a in ("top", "right", "bottom", "left")}, False),
    "j05-pc": ("pgMar", {a: ("3pc", "720") for a in ("top", "right", "bottom", "left")}, False),
    "j06-pi": ("pgMar", {a: ("3pi", "720") for a in ("top", "right", "bottom", "left")}, False),
    "j07-mm-decimal": ("pgMar", {a: ("12.7mm", "720") for a in ("top", "right", "bottom", "left")}, False),
    "j08-pgsz-mm": ("pgSz", {"w": ("148mm", "8391"), "h": ("210mm", "11907")}, False),
    "j09-ind-cm": ("ind", {"left": ("2cm", "1134")}, True),
    "j10-ind-neg": ("ind", {"left": ("-0.5cm", "283")}, True),
    "j11-spacing-pt": ("spacing", {"before": ("36pt", "720")}, True),
    "j12-sz-pt": ("sz", {"val": ("24pt", "48")}, True),
}
#: The unit of each measured attribute.
UNITS = {"pgMar": "twips", "pgSz": "twips", "ind": "twips", "spacing": "twips", "sz": "half-points"}

#: Round ``cr043-d1`` (CR-043 Phase D, section 13.5): the table widths.
WIDTHS = FIXTURES / "cr043-d1"
#: Each probe: (the measured element's path below ``w:tbl``, as an lxml ``find`` path with ``w:``; its ``w:w`` as
#: written and its ``w:type`` as written; Word's save of each). The element is the first the path finds.
PROBES: dict[str, tuple[str, tuple[str, str | None], tuple[str, str | None]]] = {
    "d01-tblw-5cm": ("w:tblPr/w:tblW", ("5cm", "dxa"), ("2835", "dxa")),
    "d02-tcw-3cm": ("w:tr/w:tc/w:tcPr/w:tcW", ("3cm", "dxa"), ("1701", "dxa")),
    "d03-tblind-1cm": ("w:tblPr/w:tblInd", ("1cm", "dxa"), ("567", "dxa")),
    "d04-tblind-neg": ("w:tblPr/w:tblInd", ("-1cm", "dxa"), ("-567", "dxa")),
    "d05-tblcellmar-5mm": ("w:tblPr/w:tblCellMar/w:left", ("5mm", "dxa"), ("283", "dxa")),
    "d06-tcmar-5mm": ("w:tr/w:tc/w:tcPr/w:tcMar/w:left", ("5mm", "dxa"), ("283", "dxa")),
    "d07-cellspacing-2mm": ("w:tblPr/w:tblCellSpacing", ("2mm", "dxa"), ("113", "dxa")),
    "d08-wbefore-2cm": ("w:tr/w:trPr/w:wBefore", ("2cm", "dxa"), ("1134", "dxa")),
    "d09-tblw-50pct": ("w:tblPr/w:tblW", ("50%", "pct"), ("2500", "pct")),
    "d10-tblw-5cm-pct": ("w:tblPr/w:tblW", ("5cm", "pct"), ("2835", "dxa")),
    "d11-tblw-5cm-auto": ("w:tblPr/w:tblW", ("5cm", "auto"), ("2835", "dxa")),
    "d12-tblw-5cm-notype": ("w:tblPr/w:tblW", ("5cm", None), ("2835", "dxa")),
    "d13-tcw-50pct": ("w:tr/w:tc/w:tcPr/w:tcW", ("50%", "pct"), ("2500", "pct")),
    "d14-tblw-neg": ("w:tblPr/w:tblW", ("-5cm", "dxa"), ("-2835", "dxa")),
}


def _document(path: Path) -> etree._Element:
    return etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))


def _values(root: etree._Element, job: str) -> dict[str, str | None]:
    element, attributes, _paragraph = JOBS[job]
    found = next(root.iter(W + element))
    return {name: found.get(W + name) for name in attributes}


def _load(path: Path | bytes) -> Any:
    from docx4j_py.openpackaging.api import load

    return load(io.BytesIO(path) if isinstance(path, bytes) else path)


def _with_body(body: str) -> bytes:
    """j00's package, its document part's body replaced by `body`: a source made from the round's control."""
    source = zipfile.ZipFile(ROUND / "j00-twips.docx")
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for info in source.infolist():
            data = source.read(info)
            if info.filename == "word/document.xml":
                data = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    f'<w:document xmlns:w="{W_NS}"><w:body>{body}</w:body></w:document>'
                ).encode()
            target.writestr(info, data)
    return out.getvalue()


# ---------------------------------------------------------------------------
# the fixtures
# ---------------------------------------------------------------------------


def test_the_fixtures_are_as_copied() -> None:
    """Every file ``SHA1SUMS`` lists, byte for byte, and nothing else: each round's inputs and Word's saves.

    ``cr089-j1``'s 13 and 13 (Phase A), and ``cr043-d1``'s 14 and 14, the a runs (Phase D).
    """
    listed = {}
    for line in (FIXTURES / "SHA1SUMS").read_text(encoding="utf-8").splitlines():
        digest, name = line.split("  ", 1)
        listed[name] = digest
    for name, digest in listed.items():
        assert hashlib.sha1((FIXTURES / name).read_bytes()).hexdigest() == digest, name
    on_disk = sorted(f"{folder.name}/{p.name}" for folder in (ROUND, WIDTHS) for p in folder.iterdir())
    assert on_disk == sorted(listed)
    expected = [f"cr089-j1/{job}{suffix}" for job in JOBS for suffix in (".docx", ".word.docx")]
    expected += [f"cr043-d1/{probe}{suffix}" for probe in PROBES for suffix in (".docx", ".word.docx")]
    assert sorted(listed) == sorted(expected)
    assert len(JOBS) == 13 and len(PROBES) == 14


@pytest.mark.parametrize("job", sorted(JOBS))
def test_each_input_and_word_s_save_hold_section_3_s_values(job: str) -> None:
    """CR-043 section 3, read off the files: the input's text, and the integer Word's save wrote for it."""
    _element, attributes, _paragraph = JOBS[job]
    assert _values(_document(ROUND / f"{job}.docx"), job) == {name: written for name, (written, _w) in attributes.items()}
    assert _values(_document(ROUND / f"{job}.word.docx"), job) == {name: word for name, (_t, word) in attributes.items()}


def _width(root: etree._Element, probe: str) -> tuple[str | None, str | None]:
    """The probe's measured ``CT_TblWidth`` element's ``w:w`` and ``w:type``, in the document's first table."""
    path, _written, _word = PROBES[probe]
    found = next(root.iter(W + "tbl")).find(path, namespaces={"w": W_NS})
    assert found is not None, (probe, path)
    return found.get(W + "w"), found.get(W + "type")


@pytest.mark.parametrize("probe", sorted(PROBES))
def test_each_probe_and_word_s_save_hold_section_13_5_s_values(probe: str) -> None:
    """CR-043 section 13.5, read off the files: the input's ``w:w`` and ``w:type``, and what Word's save wrote."""
    _path, written, word = PROBES[probe]
    assert _width(_document(WIDTHS / f"{probe}.docx"), probe) == written
    assert _width(_document(WIDTHS / f"{probe}.word.docx"), probe) == word


# ---------------------------------------------------------------------------
# the reading (D1)
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("job", sorted(JOBS))
def test_universal_measure_gives_word_s_value_for_each_job(job: str) -> None:
    element, attributes, _paragraph = JOBS[job]
    for written, word in attributes.values():
        if job == "j00-twips":
            assert universal_measure(written, "twips") is None  # an integer is no universal measure
            assert integer(written, measure="twips") == int(word)
        else:
            assert universal_measure(written, UNITS[element]) == int(word), written


def test_the_arithmetic_is_exact() -> None:
    """56.7 a millimetre, not 1440/25.4 (11,905 and 8,390) nor 56.7 rounded (8,392); decimal, never a float."""
    assert universal_measure("210mm", "twips") == 11907
    assert universal_measure("148mm", "twips") == 8391
    assert universal_measure("12.7mm", "twips") == 720  # 720.09
    # a float reads 0.7 * 1440 as 1007.9999999999999, and 0.35 * 1440 as 503.99999999999994
    assert 0.7 * 1440 < 1008 and 0.35 * 1440 < 504
    assert universal_measure("0.7in", "twips") == 1008
    assert universal_measure("0.35in", "twips") == 504
    # more digits than a double holds, each one kept
    assert universal_measure("1" * 30 + "cm", "twips") == int("1" * 30) * 567
    assert universal_measure("0.0000000000000000000001in", "twips") == 0


def test_a_half_point_measure_is_a_tenth_truncated_once() -> None:
    assert universal_measure("24pt", "half-points") == 48
    assert universal_measure("1mm", "half-points") == 5  # 5.67
    assert universal_measure("1cm", "half-points") == 56  # 56.7
    assert universal_measure("0.5pt", "half-points") == 1
    assert universal_measure("0.4pt", "half-points") == 0  # 0.8


def test_the_sign_is_dropped_in_twips() -> None:
    """WD-005: ``-0.5cm`` is +283, as Word lays it out and saves it (j10; cr043-c p01 to p03); a negative integer keeps its sign (Q3)."""
    assert universal_measure("-0.5cm", "twips") == 283
    assert universal_measure("+1cm", "twips") == 567
    assert integer("-283", measure="twips") == -283
    assert integer("-283") == -283


def test_the_sign_is_kept_in_half_points() -> None:
    """Round ``cr043-c`` p04: ``w:position w:val="-3pt"`` is -6, as Word saves it and lowers the text (the user, 2026-11-29)."""
    assert universal_measure("-3pt", "half-points") == -6
    assert universal_measure("-24pt", "half-points") == -48
    assert universal_measure("-1mm", "half-points") == -5  # -5.67, toward zero
    assert universal_measure("+3pt", "half-points") == 6
    assert integer("-3pt", measure="half-points") == -6
    assert integer(MeasureText("-3pt", -6, "half-points")) == -6


def test_a_lowered_run_reads_and_saves_lowered() -> None:
    """The load pass gives ``w:position``'s ``-3pt`` -6, and the default save writes ``-6``, as Word's save does (p04)."""
    from docx4j_py import load
    from docx4j_py.wml import wml

    p = wml('<w:p><w:r><w:rPr><w:position w:val="-3pt"/></w:rPr><w:t>x</w:t></w:r></w:p>')
    position = p.content[0].r_pr.position.val
    assert isinstance(position, MeasureText)
    assert integer(position) == -6

    source = zipfile.ZipFile(ROUND / "j00-twips.docx")
    document = source.read("word/document.xml").replace(
        b"<w:body>", b'<w:body><w:p><w:r><w:rPr><w:position w:val="-3pt"/></w:rPr><w:t>x</w:t></w:r></w:p>', 1
    )
    built = io.BytesIO()
    with zipfile.ZipFile(built, "w") as z:
        for info in source.infolist():
            z.writestr(info, document if info.filename == "word/document.xml" else source.read(info))
    pkg = load(io.BytesIO(built.getvalue()))
    _ = pkg.body.paragraphs  # read: the part is saved anew, in Word's normal form
    out = io.BytesIO()
    pkg.save(out)
    saved = zipfile.ZipFile(io.BytesIO(out.getvalue())).read("word/document.xml")
    assert b'<w:position w:val="-6"/>' in saved


def test_docx4j_s_pattern_and_nothing_else() -> None:
    """Q5: docx4j's pattern, so ``.5in`` and ``10.mm`` are read; ``10MM``, ``10 mm``, ``10px`` and the rest not."""
    assert universal_measure(".5in", "twips") == 720
    assert universal_measure("10.mm", "twips") == 567
    assert universal_measure("0010mm", "twips") == 567
    # docx4j's assertNull cases, and the forms section 4.8 keeps CR-021's
    for text in ("10px", "10 mm", "10MM", "10Mm", "1e1mm", "1.5e2pt", " 10mm", "10mm ", "10mm\n", "\t10mm",
                 "", ".", "mm", ".mm", "+mm", "10", "10.5", "1,5cm", "١٠mm", "１０mm", "10mmm"):
        assert universal_measure(text, "twips") is None, text
    assert universal_measure(None, "twips") is None
    assert universal_measure(10, "twips") is None
    with pytest.raises(ValueError, match="twips, half-points"):
        universal_measure("10mm", "eighths")


def test_integer_reads_a_universal_measure_only_where_it_is_told_the_unit_or_given_a_measure_text() -> None:
    """A plain ``str`` reads as CR-021 reads it: ``"10mm"`` is None (docx4j's ``parse("10mm")``)."""
    assert integer("10mm") is None
    assert integer("10mm", measure="twips") == 567
    assert integer("24pt", measure="half-points") == 48
    # not a universal measure: CR-021's reading, as docx4j's parseMeasure falls back to parse
    assert integer("720.5", measure="twips") == 720
    assert integer("", measure="twips") == 0
    assert integer("10px", measure="twips") is None
    assert integer(567, measure="twips") == 567
    with pytest.raises(ValueError):
        integer("10mm", measure="mm")
    text = MeasureText("10mm", 567, "twips")
    assert integer(text) == 567
    assert integer(text, measure="half-points") == 567  # the reading is the load pass's, in the field's own unit


def test_a_measure_text_is_its_text() -> None:
    text = MeasureText("10mm", 567, "twips")
    assert text == "10mm" and isinstance(text, str) and hash(text) == hash("10mm")
    assert str(text) == "10mm" and type(str(text)) is str
    assert (text.reading, text.unit) == (567, "twips")
    assert repr(text) == "MeasureText('10mm', reading=567, unit='twips')"
    assert copy.copy(text) is text and copy.deepcopy(text) is text
    again = pickle.loads(pickle.dumps(text))
    assert again == "10mm" and (again.reading, again.unit) == (567, "twips")
    with pytest.raises(ValueError):
        MeasureText("10mm", 567, "mm")


# ---------------------------------------------------------------------------
# the table (D2, Q2)
# ---------------------------------------------------------------------------


def test_the_script_would_write_what_is_committed() -> None:
    import sys

    sys.path.insert(0, str(ROOT / "scripts"))
    import generate_universal_measures

    assert generate_universal_measures.main(["--check"]) == 0


def test_the_table_s_counts() -> None:
    """62 element and attribute pairs, 54 in twips and 8 in half-points; 55 fields."""
    import json

    data = json.loads((ROOT / "docx4j_py" / "resources" / "universal-measures.json").read_text(encoding="utf-8"))
    rows = data["attributes"]
    assert len(rows) == 62
    assert sum(row["unit"] == "twips" for row in rows) == 54
    assert sum(row["unit"] == "half-points" for row in rows) == 8
    assert len(data["fields"]) == 55
    assert data["counts"] == {"attributes": 62, "twips": 54, "half-points": 8, "fields": 55}
    half = sorted(row["attribute"] for row in rows if row["unit"] == "half-points")
    assert half == [
        "w:hps/@w:val", "w:hpsBaseText/@w:val", "w:hpsRaise/@w:val", "w:kern/@w:val",
        "w:position/@w:val", "w:rPr/w:sz/@w:val", "w:size/@w:val", "w:szCs/@w:val",
    ]
    # two pairs need their holder: a frame's w:sz is text, and a run's w:w a text scale
    assert sorted(row["attribute"] for row in rows if row["attribute"].count("/") == 2) == [
        "w:framesetSplitbar/w:w/@w:val", "w:rPr/w:sz/@w:val",
    ]
    table = universal_measures()
    assert len(table.attributes) == 60 and len(table.by_holder) == 2
    assert table.by_holder[(W + "rPr", W + "sz", W + "val")] == "half-points"


def test_every_row_s_class_and_field_exist_in_the_model() -> None:
    from importlib import import_module

    from docx4j_py.runtime import context

    for (module, name, field), unit in universal_measures().fields.items():
        cls = getattr(import_module(module), name)
        var = next(v for v in context().build(cls).get_attribute_vars() if v.name == field)
        assert tuple(var.types) == (int,), (name, field)
        assert var.qname.startswith(W), (name, field)
        assert unit in ("twips", "half-points")


def test_what_is_not_in_the_table() -> None:
    """``ST_DecimalNumber`` (``w:numId``; in this copy ``w:tblW``'s ``w:w``), borders' eighth-points, text scale."""
    table = universal_measures()
    for element, attribute in (("numId", "val"), ("tblW", "w"), ("tcW", "w"), ("top", "sz"), ("w", "val"),
                               ("ilvl", "val"), ("tblInd", "w"), ("pgNumType", "start")):
        assert table.unit_of(W + element, W + attribute) is None, element
    assert table.unit_of(W + "w", W + "val", W + "rPr") is None
    assert table.unit_of(W + "sz", W + "val") is None  # by its holder only
    assert table.unit_of(W + "sz", W + "val", W + "frame") is None
    assert table.unit_of(W + "sz", W + "val", W + "rPr") == "half-points"
    assert table.unit_of(W + "w", W + "val", W + "framesetSplitbar") == "twips"


def test_math_s_twips_measure_is_its_own() -> None:
    """``m:lMargin`` (math's ``CT_TwipsMeasure``, a union holding the text) is untouched, and never kept (section 4.2).

    Its class shares ``CTTwipsMeasure``'s name, the one name the table's trigger keys share with another module, so
    were one kept it would cost a walk and read nothing: the walk matches the table's classes, not their names.
    """
    from docx4j_py.runtime import parser
    from docx4j_py.wml import wml

    margin = wml('<m:mathPr><m:lMargin m:val="10mm"/></m:mathPr>').l_margin
    assert type(margin).__module__ == "docx4j_py.math" and type(margin).__name__ == "CTTwipsMeasure"
    assert type(margin.val) is str and margin.val == "10mm"
    reading = parser()
    reading.from_bytes(
        b'<m:mathPr xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:lMargin m:val="10mm"/>'
        b"</m:mathPr>",
        type(margin.parent),
    )
    assert reading.skipped.kept == []


# ---------------------------------------------------------------------------
# the readers, over the round (D3)
# ---------------------------------------------------------------------------


def _readings(path: Path) -> dict[str, Any]:
    """The facade's and the content API's readings of the round's measured values."""
    import docx4j_py.docx as facade

    document = facade.Document(str(path))
    section = document.sections[0]
    measured = document.paragraphs[1]
    package = _load(path)
    paragraph = package.body.paragraphs[1]
    return {
        "margins": (section.top_margin, section.right_margin, section.bottom_margin, section.left_margin),
        "page": (section.page_width, section.page_height),
        "left_indent": measured.paragraph_format.left_indent,
        "space_before": measured.paragraph_format.space_before,
        "run_size": measured.runs[0].font.size,
        "api_left_indent": paragraph.left_indent,
        "api_space_before": paragraph.space_before,
        "api_size": paragraph.font.size,
    }


@pytest.mark.parametrize("job", sorted(JOBS))
def test_the_facade_and_the_content_api_read_word_s_value(job: str) -> None:
    """Over the input as over Word's save: every reading the same.

    The content API's ``font.size`` is the effective size, and Word's save adds a styles part (Normal at
    12 pt) the inputs don't have, so it is compared where the run states its size, j12.
    """
    source, word = _readings(ROUND / f"{job}.docx"), _readings(ROUND / f"{job}.word.docx")
    if job != "j12-sz-pt":
        assert (source.pop("api_size"), word.pop("api_size")) == (10.0, 12.0)
    assert source == word


def test_the_readings_in_numbers() -> None:
    """j01's margins 567 twips (360,045 EMU), j08's page 8,391 by 11,907, j09 to j11 the indents and spacing, j12 24 pt."""
    j01 = _readings(ROUND / "j01-mm.docx")
    assert j01["margins"] == (360045,) * 4
    assert _readings(ROUND / "j08-pgsz-mm.docx")["page"] == (8391 * 635, 11907 * 635)
    j09 = _readings(ROUND / "j09-ind-cm.docx")
    assert (j09["left_indent"], j09["api_left_indent"]) == (1134 * 635, 56.7)
    j10 = _readings(ROUND / "j10-ind-neg.docx")
    assert (j10["left_indent"], j10["api_left_indent"]) == (283 * 635, 14.15)
    j11 = _readings(ROUND / "j11-spacing-pt.docx")
    assert (j11["space_before"], j11["api_space_before"]) == (720 * 635, 36.0)
    j12 = _readings(ROUND / "j12-sz-pt.docx")
    assert (j12["run_size"], j12["api_size"]) == (24 * 12700, 24.0)


def test_the_tree_holds_the_text_and_its_reading() -> None:
    package = _load(ROUND / "j01-mm.docx")
    margin = package.main_document_part.contents.body.sect_pr.pg_mar
    assert margin.top == "10mm" and isinstance(margin.top, MeasureText) and margin.top.reading == 567
    assert type(margin.header) is int
    # part.kept lists it, as before (D6): the value is read, not repaired
    kept = package.main_document_part.kept
    assert [(k.field_name, k.text, k.reason) for k in kept] == [(a, "10mm", "invalid") for a in ("top", "right", "bottom", "left")]
    sz = _load(ROUND / "j12-sz-pt.docx").body.paragraphs[1].element.content[0].r_pr.sz.val
    assert (sz, sz.reading, sz.unit) == ("24pt", 48, "half-points")


def test_describe_reads_the_page_of_a_main_part_never_read() -> None:
    """The lxml branch (``describe()`` over a main part not yet read) names the unit, as the typed one reads the tree."""
    from docx4j_py.model.content.describe import describe_package

    package = _load(ROUND / "j08-pgsz-mm.docx")
    page = describe_package(package).page
    assert not package.main_document_part.is_unmarshalled
    assert (page.width_pt, page.height_pt) == (8391 / 20, 11907 / 20)
    package = _load(ROUND / "j01-mm.docx")
    page = describe_package(package).page
    assert not package.main_document_part.is_unmarshalled
    assert page.margins == {"top": 28.35, "bottom": 28.35, "left": 28.35, "right": 28.35, "header": 35.4, "footer": 35.4}
    _ = package.main_document_part.contents
    assert describe_package(package).page == page


def test_the_numbering_emulator_s_lxml_readers_read_a_universal_measure() -> None:
    """A level's ``w:ind`` and a style's, read with lxml: twips, so ``1cm`` is 567 (CR-043; the ``*Chars`` are not)."""
    from docx4j_py.model.listnumbering import emulator
    from docx4j_py.model.listnumbering.definitions import Indent

    lvl = etree.fromstring(
        f'<w:lvl xmlns:w="{W_NS}"><w:pPr><w:ind w:left="1cm" w:hanging="0.25in"/></w:pPr></w:lvl>'
    )
    assert Indent.of(lvl) == Indent(left=567, right=None, hanging=360, first_line=None)
    ind = emulator._ind_model(
        etree.fromstring(f'<w:ind xmlns:w="{W_NS}" w:start="1cm" w:firstLine="12pt" w:leftChars="2cm"/>')
    )
    assert (ind.start, ind.first_line, ind.left_chars) == (567, 240, None)


# ---------------------------------------------------------------------------
# the saves (D4)
# ---------------------------------------------------------------------------


def _saved(job: str, **save: Any) -> tuple[Any, bytes, bytes]:
    """The input loaded, its document part read (so re-marshalled), and saved: (package, source part, saved part)."""
    path = ROUND / f"{job}.docx"
    package = _load(path)
    _ = package.main_document_part.contents
    data = package.save(**save)
    return package, zipfile.ZipFile(path).read("word/document.xml"), zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml")


@pytest.mark.parametrize("job", sorted(JOBS))
def test_the_default_save_writes_word_s_integer(job: str) -> None:
    """Each measured attribute as Word's own save wrote it, and recorded: ``before="10mm"``, ``after="567"``."""
    package, _source, saved = _saved(job)
    word = _values(_document(ROUND / f"{job}.word.docx"), job)
    assert _values(etree.fromstring(saved), job) == word
    _element, attributes, _paragraph = JOBS[job]
    rows = [(n.before, n.after) for n in package.last_save.normalised]
    expected = [(written, after) for written, after in attributes.values() if written != after]
    assert rows == expected
    assert all(type(n.before) is str for n in package.last_save.normalised)


@pytest.mark.parametrize("job", sorted(JOBS))
def test_a_save_that_keeps_the_spelling_writes_the_input_s_text(job: str) -> None:
    package, source, saved = _saved(job, normalise=False)
    assert _values(etree.fromstring(saved), job) == _values(etree.fromstring(source), job)
    assert package.last_save.normalised == []


@pytest.mark.parametrize("job", sorted(JOBS))
def test_the_canon_is_at_zero_both_ways(job: str) -> None:
    """``compare(normalise=True)`` writes Word's integer into the source too; ``normalise=False`` moves nothing."""
    import canon

    package, source, saved = _saved(job)
    report = canon.compare(source, saved, normalise=True)
    assert report.identical, report.diffs[:5]
    assert report.counts.get("word-normal-form", 0) == len(package.last_save.normalised)
    _package, source, kept = _saved(job, normalise=False)
    report = canon.compare(source, kept)
    assert report.identical, report.diffs[:5]
    assert "word-normal-form" not in report.counts


def test_the_tree_keeps_the_measure_after_a_save() -> None:
    """The save's rows are put back: the field is the ``MeasureText`` again, and a second save the same."""
    package = _load(ROUND / "j09-ind-cm.docx")
    ind = package.body.paragraphs[1].element.p_pr.ind
    first = zipfile.ZipFile(io.BytesIO(package.save())).read("word/document.xml")
    assert isinstance(ind.left, MeasureText) and ind.left.reading == 1134
    assert package.body.paragraphs[1].left_indent == 56.7
    second = zipfile.ZipFile(io.BytesIO(package.save())).read("word/document.xml")
    assert first == second
    third = zipfile.ZipFile(io.BytesIO(package.save(normalise=False))).read("word/document.xml")
    assert b'w:left="2cm"' in third


def test_a_part_never_read_is_written_byte_for_byte() -> None:
    package = _load(ROUND / "j01-mm.docx")
    data = package.save()
    assert zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml") == zipfile.ZipFile(ROUND / "j01-mm.docx").read(
        "word/document.xml"
    )
    assert package.last_save.normalised == []


def test_the_sz_pair_is_settled_by_its_holder_both_ways() -> None:
    """``w:sz@w:val``, one of CR-021's three pairs a holder settles: ``w:rPr/w:sz`` a half-point measure, a frame's text.

    The typed path by the table's field key (``HpsMeasure.val``, the class only ``w:rPr``'s ``w:sz`` binds), the
    lxml path by its holder key (``w:rPr/w:sz/@w:val``), so the save and the canon agree on j12 and a frame's
    ``w:sz`` is neither's.
    """
    from docx4j_py.openpackaging.normalise import normalise_tree

    root = etree.fromstring(
        f'<w:document xmlns:w="{W_NS}"><w:body><w:p><w:r><w:rPr><w:sz w:val="24pt"/><w:szCs w:val="1cm"/>'
        '<w:w w:val="10mm"/></w:rPr></w:r></w:p></w:body></w:document>'
    )
    rows = {(path.rsplit("/", 1)[-1], after) for path, _attribute, _before, after in normalise_tree(root)}
    assert rows == {("w:sz", "48"), ("w:szCs", "56"), ("w:w", None)}
    frameset = etree.fromstring(
        f'<w:frameset xmlns:w="{W_NS}"><w:sz w:val="10mm"/><w:framesetSplitbar><w:w w:val="1cm"/>'
        "</w:framesetSplitbar></w:frameset>"
    )
    rows = {(path.rsplit("/", 1)[-1], before, after) for path, _attribute, before, after in normalise_tree(frameset)}
    assert rows == {("w:w", "1cm", "567")}  # a frameset's w:sz is text, and left
    assert frameset.find(f"{W}sz").get(W + "val") == "10mm"


def test_a_form_that_is_no_universal_measure_is_dropped_as_cr_021_drops_it() -> None:
    """``10px``, ``10 mm``, ``10MM``; a unit on ``w:numId`` or ``w:tblW``; a border's eighth-points: unset, dropped."""
    import canon

    body = (
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="10mm"/></w:numPr>'
        '<w:pBdr><w:top w:val="single" w:sz="4pt" w:space="0" w:color="auto"/></w:pBdr>'
        '<w:spacing w:before="10px" w:after="10 mm" w:line="10MM"/><w:ind w:left="1cm"/></w:pPr>'
        "<w:r><w:t>x</w:t></w:r></w:p>"
        '<w:tbl><w:tblPr><w:tblW w:w="5cm" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1in"/></w:tblGrid>'
        "<w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>"
    )
    source = _with_body(body)
    package = _load(source)
    paragraph = package.body.paragraphs[0]
    p_pr = paragraph.element.p_pr
    assert type(p_pr.num_pr.num_id.val) is str and integer(p_pr.num_pr.num_id.val) is None
    assert type(p_pr.p_bdr.top.sz) is str and integer(p_pr.p_bdr.top.sz) is None
    for name in ("before", "after", "line"):
        assert type(getattr(p_pr.spacing, name)) is str
    assert (paragraph.space_before, paragraph.left_indent) == (0.0, 28.35)
    data = package.save()
    rows = {(n.before, n.after) for n in package.last_save.normalised}
    assert rows == {("10mm", None), ("4pt", None), ("10px", None), ("10 mm", None), ("10MM", None), ("1cm", "567"),
                    ("5cm", None), ("1in", "1440")}
    saved = zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml")
    before = zipfile.ZipFile(io.BytesIO(source)).read("word/document.xml")
    report = canon.compare(before, saved, normalise=True)
    assert report.identical, report.diffs[:5]
    assert report.counts["word-normal-form"] == 8


def test_a_value_beyond_word_s_range_is_reported_not_clamped() -> None:
    """Section 4.8: ``100cm`` on ``w:ind/@w:left`` is 56,700 twips, past its 32,767: ``value.out_of_range``."""
    package = _load(_with_body('<w:p><w:pPr><w:ind w:left="100cm"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>'))
    findings = [f for f in package.misplaced() if f.code == "value.out_of_range"]
    assert len(findings) == 1
    assert (findings[0].value, type(findings[0].value), findings[0].range) == ("100cm", str, (-32768, 32767))
    assert findings[0].word_reads == 56700 - 65536  # CR-022's 16-bit reading of the 56,700 twips
    assert package.body.paragraphs[0].left_indent == 2835.0


# ---------------------------------------------------------------------------
# the cost: no walk without a kept measure
# ---------------------------------------------------------------------------


def test_a_part_with_no_kept_measure_starts_no_walk(monkeypatch: pytest.MonkeyPatch) -> None:
    """Counted: the pass walks a tree only where its parse kept a measure field's text ending in a letter."""
    from docx4j_py.openpackaging import universal_measures as measures

    walks: list[Any] = []
    real = measures._walk
    monkeypatch.setattr(measures, "_walk", lambda root: walks.append(root) or real(root))
    calls: list[Any] = []
    real_read = measures.read
    monkeypatch.setattr(measures, "read", lambda root, kept: calls.append(kept) or real_read(root, kept))

    for name in ("Symbols.docx", "sample-docx.docx"):
        package = _load(ROOT / "samples" / name)
        assert package.main_document_part.contents is not None
        assert package.main_document_part.kept == []
    _ = _load(ROUND / "j00-twips.docx").main_document_part.contents
    assert walks == [] and calls == []  # nothing kept: the pass is not even asked

    # kept, but no measure: a decimal in a measure field, and a letter in a field outside the table
    for body in ('<w:p><w:pPr><w:ind w:left="720.5"/></w:pPr></w:p>', '<w:p><w:pPr><w:jc w:val="Centre"/></w:pPr></w:p>',
                 '<w:p><w:pPr><w:numPr><w:numId w:val="1mm"/></w:numPr></w:pPr></w:p>'):
        package = _load(_with_body(body))
        assert package.main_document_part.contents is not None and package.main_document_part.kept
    assert len(calls) == 3 and walks == []

    _ = _load(ROUND / "j01-mm.docx").main_document_part.contents
    assert len(walks) == 1
    # a form that is no universal measure, in a measure field: walked, nothing read
    package = _load(_with_body('<w:p><w:pPr><w:ind w:left="10px"/></w:pPr></w:p>'))
    assert type(package.main_document_part.contents.body.content[0].p_pr.ind.left) is str
    assert len(walks) == 2


def test_the_pass_reads_every_mc_branch() -> None:
    """A block-level ``mc:AlternateContent`` kept whole (``preserve``): both branches' paragraphs read, and saved so."""
    from docx4j_py.runtime import context
    from docx4j_py.traversal import iter_nodes
    from docx4j_py.wml import CtPprBaseInd

    body = (
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">'
        '<mc:Choice Requires="w14"><w:p><w:pPr><w:ind w:left="1cm"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p></mc:Choice>'
        '<mc:Fallback><w:p><w:pPr><w:ind w:left="2cm"/></w:pPr><w:r><w:t>b</w:t></w:r></w:p></mc:Fallback>'
        "</mc:AlternateContent>"
    )
    package = _load(_with_body(body))
    root = package.main_document_part.contents
    lefts = [node.left for node in iter_nodes(root, context=context(), mce="all") if isinstance(node, CtPprBaseInd)]
    assert [(left, type(left).__name__, integer(left)) for left in lefts] == [
        ("1cm", "MeasureText", 567), ("2cm", "MeasureText", 1134),
    ]
    package.save()
    assert sorted((n.before, n.after) for n in package.last_save.normalised) == [("1cm", "567"), ("2cm", "1134")]


# ---------------------------------------------------------------------------
# fragments and copies (D7)
# ---------------------------------------------------------------------------


def test_a_fragment_reads_its_universal_measure() -> None:
    from docx4j_py.child import deep_copy
    from docx4j_py.wml import wml

    ind = wml('<w:ind w:left="1cm"/>')
    assert integer(ind.left) == 567 and isinstance(ind.left, MeasureText)
    copied = deep_copy(ind)
    assert copied.left == "1cm" and integer(copied.left) == 567
    assert copy.deepcopy(ind).left.reading == 567
    p_pr = wml('<w:pPr><w:spacing w:before="0.5in"/><w:rPr><w:sz w:val="11pt"/></w:rPr></w:pPr>')
    assert (integer(p_pr.spacing.before), integer(p_pr.r_pr.sz.val)) == (720, 22)
    assert integer(wml('<w:numId w:val="1cm"/>').val) is None


def test_insert_ooxml_reads_its_universal_measure() -> None:
    package = _load(ROUND / "j00-twips.docx")
    package.body.insert_ooxml('<w:p><w:pPr><w:ind w:left="2cm"/></w:pPr><w:r><w:t>new</w:t></w:r></w:p>')
    inserted = package.body.paragraphs[-1]
    assert inserted.text == "new" and inserted.left_indent == 56.7


def test_a_reject_reads_a_recorded_measure_back() -> None:
    """A ``w:pPrChange``'s recorded ``w:ind`` is read back through its XML on a Reject (``props.convert``): still read."""
    body = (
        '<w:p><w:pPr><w:ind w:left="720"/><w:pPrChange w:id="1" w:author="a" w:date="2026-11-29T00:00:00Z">'
        '<w:pPr><w:ind w:left="1cm"/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>x</w:t></w:r></w:p>'
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="567" w:right="567" w:bottom="567" w:left="567" '
        'w:header="708" w:footer="708" w:gutter="0"/><w:sectPrChange w:id="2" w:author="a" '
        'w:date="2026-11-29T00:00:00Z"><w:sectPr><w:pgMar w:top="10mm" w:right="10mm" w:bottom="10mm" w:left="10mm" '
        'w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:sectPrChange></w:sectPr>'
    )
    package = _load(_with_body(body))
    assert package.body.paragraphs[0].left_indent == 36.0
    package.body.reject_all()
    assert package.body.paragraphs[0].left_indent == 28.35
    margin = package.main_document_part.contents.body.sect_pr.pg_mar
    assert integer(margin.top) == 567 and integer(margin.left) == 567
