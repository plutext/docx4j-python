"""CR-043 Phase A: a universal measure (``10mm``, ``0.5in``, ``36pt``) in a twips or half-point attribute, read as Word reads it.

The oracle is docx4j's Word round ``cr089-j1`` (``tests/fixtures/universal-measures/``, its
``README.md``): 13 inputs and Word 365's save of each, every one opened silently. The rule is
docx4j's ``LenientInteger.universal`` at ``8005a5dda``: a millimetre 56.7 twips, a centimetre
567, an inch 1,440, a point 20, a pica (``pc``, ``pi``) 240, truncated; a half-point measure a
tenth of the twips; the minus sign dropped in twips (WD-005) and kept in half-points, as Word does
(round ``cr043-c``, p01 to p04; the user's ruling of 2026-11-29).

Phase D (section 13) reads a table width, ``CT_TblWidth/@w:w``, over this package's round
``cr043-d1`` (``fixtures/universal-measures/cr043-d1/``): a universal measure is twips with the sign
kept, the width ``dxa`` whatever ``w:type`` says (Q9), and a percentage under ``pct`` fiftieths of a
percent (Q8); the default save writes Word's ``w:w`` and, for a universal measure, ``w:type="dxa"``.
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

import docx4j_py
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
#: The imported package's table: the checkout's, or the installed wheel's (scripts/release_check.sh).
TABLE = Path(docx4j_py.__file__).parent / "resources" / "universal-measures.json"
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
#: docx4j's round ``cr089-w1`` (Word 16.0.20326.20318, 2026-11-29; the a runs): the percentages Q8 was amended to.
PERCENTS = FIXTURES / "cr089-w1"

#: Each ``cr089-w1`` case: the element measured, and its (``w:w``, ``w:type``) in Word's save (None: no ``w:w``).
W1: dict[str, tuple[str, tuple[str | None, str | None]]] = {
    "w01-tblw-50pct-dxa": ("tblW", ("2500", "pct")),
    "w02-tblw-50pct-auto": ("tblW", ("2500", "pct")),
    "w03-tblw-50pct-notype": ("tblW", ("2500", "pct")),
    "w04-tblw-50pct-nil": ("tblW", ("2500", "pct")),
    "w05-tblw-33.3pct": ("tblW", ("1650", "pct")),
    "w06-tblw-33.339pct": ("tblW", ("1650", "pct")),
    "w07-tblw-neg50pct": ("tblW", ("-2500", "pct")),
    "w08-tblw-100.0pct": ("tblW", ("5000", "pct")),
    "w09-tblw-plus50pct": ("tblW", ("2500", "pct")),
    "w10-tblw-dot5pct": ("tblW", ("0", "pct")),
    "w11-tblw-5dotpct": ("tblW", ("250", "pct")),
    "w12-tblw-5cm-nil": ("tblW", ("2835", "dxa")),
    "w13-tblind-10pct": ("tblInd", ("10", "dxa")),  # Word ignores the percentage and writes its own default
    "w14-wbefore-10pct": ("wBefore", ("500", "pct")),
    "w15-tblcellmar-start-5.40pt": ("start", (None, None)),  # 108, Word's default, which its save leaves out
    "w16-tblcellmar-start-14pt": ("left", ("280", "dxa")),  # Word writes the start margin as w:left
}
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

    ``cr089-j1``'s 13 and 13 (Phase A), ``cr043-d1``'s 14 and 14, the a runs (Phase D), and docx4j's
    ``cr089-w1``'s 16 and 16, the a runs (Q8 as amended).
    """
    listed = {}
    for line in (FIXTURES / "SHA1SUMS").read_text(encoding="utf-8").splitlines():
        digest, name = line.split("  ", 1)
        listed[name] = digest
    for name, digest in listed.items():
        assert hashlib.sha1((FIXTURES / name).read_bytes()).hexdigest() == digest, name
    on_disk = sorted(f"{folder.name}/{p.name}" for folder in (ROUND, WIDTHS, PERCENTS) for p in folder.iterdir())
    assert on_disk == sorted(listed)
    expected = [f"cr089-j1/{job}{suffix}" for job in JOBS for suffix in (".docx", ".word.docx")]
    expected += [f"cr043-d1/{probe}{suffix}" for probe in PROBES for suffix in (".docx", ".word.docx")]
    expected += [f"cr089-w1/{case}{suffix}" for case in W1 for suffix in (".docx", ".word.docx")]
    assert sorted(listed) == sorted(expected)
    assert len(JOBS) == 13 and len(PROBES) == 14 and len(W1) == 16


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

    assert generate_universal_measures.text() == TABLE.read_text(encoding="utf-8")


def test_the_table_s_counts() -> None:
    """74 element and attribute pairs, 54 in twips, 8 in half-points and 12 table widths (Phase D); 59 fields."""
    import json

    data = json.loads(TABLE.read_text(encoding="utf-8"))
    rows = data["attributes"]
    assert len(rows) == 74
    assert sum(row["unit"] == "twips" for row in rows) == 54
    assert sum(row["unit"] == "half-points" for row in rows) == 8
    assert sum(row["unit"] == "width" for row in rows) == 12
    assert len(data["fields"]) == 59
    assert data["counts"] == {"attributes": 74, "twips": 54, "half-points": 8, "width": 12, "fields": 59}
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
    assert len(table.attributes) == 72 and len(table.by_holder) == 2
    assert table.by_holder[(W + "rPr", W + "sz", W + "val")] == "half-points"


def test_every_row_s_class_and_field_exist_in_the_model() -> None:
    from importlib import import_module

    from docx4j_py.runtime import context

    for (module, name, field), unit in universal_measures().fields.items():
        cls = getattr(import_module(module), name)
        var = next(v for v in context().build(cls).get_attribute_vars() if v.name == field)
        assert tuple(var.types) == (int,), (name, field)
        assert var.qname.startswith(W), (name, field)
        assert unit in ("twips", "half-points", "width")


def test_what_is_not_in_the_table() -> None:
    """``ST_DecimalNumber`` (``w:numId``, ``w:ilvl``), borders' eighth-points, text scale.

    ``w:tblW``'s, ``w:tcW``'s and ``w:tblInd``'s ``w:w`` (``ST_DecimalNumber`` in this copy) were here until
    Phase D added ``CT_TblWidth/@w:w`` by name (``test_the_width_rows_are_ct_tbl_width_s``).
    """
    table = universal_measures()
    for element, attribute in (("numId", "val"), ("top", "sz"), ("w", "val"), ("ilvl", "val"),
                               ("pgNumType", "start"), ("gridSpan", "val"), ("gridBefore", "val")):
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

    The content API's ``font.size`` is the effective size. The inputs have no styles part, so Word's own
    defaults stand in, 12 pt, and Word's save states them (Normal at 12 pt): the same since CR-047, where
    the input read the standard's 10 pt. j12's run states its size, 24 pt.
    """
    source, word = _readings(ROUND / f"{job}.docx"), _readings(ROUND / f"{job}.word.docx")
    assert source["api_size"] == (24.0 if job == "j12-sz-pt" else 12.0)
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
    """``10px``, ``10 mm``, ``10MM``; a unit on ``w:numId``; a border's eighth-points: unset, dropped.

    ``w:tblW``'s ``5cm`` under ``dxa`` beside them was dropped too until Phase D, which reads it as Word does: 2835.
    """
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
                    ("5cm", "2835"), ("1in", "1440")}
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


# ---------------------------------------------------------------------------
# Phase D: a table width (CT_TblWidth/@w:w), round cr043-d1 (section 13)
# ---------------------------------------------------------------------------


def _measured(package: Any, probe: str) -> Any:
    """The probe's measured ``CT_TblWidth`` node in a loaded package: what ``_width``'s path finds, in the typed tree."""
    from docx4j_py.child import iter_children
    from docx4j_py.runtime import context

    def find(node: Any, steps: list[str]) -> Any:
        if not steps:
            return node
        for qname, child in iter_children(node, context=context()):
            if qname == W + steps[0].removeprefix("w:"):
                found = find(child, steps[1:])
                if found is not None:
                    return found
        return None

    found = find(package.main_document_part.contents.body, ["w:tbl", *PROBES[probe][0].split("/")])
    assert found is not None, probe
    return found


def test_a_width_keeps_its_sign_and_twips_still_drop_it() -> None:
    """d04 and d14: ``-1cm`` on ``w:tblInd`` is -567 and ``-5cm`` on ``w:tblW`` -2835; ``ST_TwipsMeasure`` still +567."""
    assert universal_measure("-1cm", "width") == -567
    assert universal_measure("-5cm", "width") == -2835
    assert universal_measure("5cm", "width") == 2835
    assert universal_measure("2mm", "width") == 113  # 113.4, d07
    assert universal_measure("5mm", "width") == 283  # 283.5, d05 and d06
    assert universal_measure("+1cm", "width") == 567
    assert universal_measure("-0.5mm", "width") == -28  # -28.35, toward zero
    assert universal_measure("-1cm", "twips") == 567  # WD-005, unchanged
    assert integer("-1cm", measure="width") == -567
    assert integer("50%", measure="width") is None  # a percentage needs its type: table_width reads it
    assert integer("-2835", measure="width") == -2835


def test_a_percentage_is_fiftieths_of_a_percent() -> None:
    """Q8 as amended (docx4j's round ``cr089-w1``): a whole percent, truncated toward zero, times 50, the sign applied."""
    from docx4j_py.model.values import percentage

    assert percentage("50%") == 2500  # cr043-d1 d09, d13; cr089-w1 w01 to w04
    assert percentage("33.3%") == 1650  # w05: 33, not 33.3, times 50
    assert percentage("33.339%") == 1650  # w06
    assert percentage("-50%") == -2500  # w07
    assert percentage("100.0%") == 5000  # w08
    assert percentage("+50%") == 2500  # w09
    assert percentage(".5%") == 0  # w10
    assert percentage("5.%") == 250  # w11
    assert percentage("0%") == 0
    assert percentage("-0.5%") == 0  # toward zero
    assert percentage("-33.9%") == -1650  # toward zero, then the sign
    assert percentage("1" * 30 + "%") == int("1" * 30) * 50
    for text in ("50", "50 %", " 50%", "50% ", "50%%", "%", ".%", "+%", "1e2%", "５０%", "٥٠%", "50%\n",
                 "", "5cm", "50pct"):
        assert percentage(text) is None, text
    assert percentage(None) is None and percentage(50) is None


def test_width_type_is_the_enumeration_exactly() -> None:
    from docx4j_py.model.values import width_type
    from docx4j_py.wml import CtTblWidthType

    assert [width_type(m) for m in CtTblWidthType] == ["nil", "pct", "dxa", "auto"]
    assert (width_type("dxa"), width_type("pct"), width_type(None)) == ("dxa", "pct", None)
    assert (width_type("DXA"), width_type(" pct"), width_type("")) == (None, None, None)


def test_table_width_text_is_word_s_reading_of_the_two_attributes() -> None:
    """Q9: a universal measure is ``dxa`` whatever ``w:type`` says; Q8 as amended: a percentage ``pct`` whatever it says."""
    from docx4j_py.model.values import table_width_text

    cases = {
        ("5cm", "dxa"): (2835, "dxa"), ("5cm", "pct"): (2835, "dxa"), ("5cm", "auto"): (2835, "dxa"),
        ("5cm", None): (2835, "dxa"), ("5cm", "nil"): (2835, "dxa"), ("5cm", "PCT"): (2835, "dxa"),
        ("-5cm", "dxa"): (-2835, "dxa"),
        ("50%", "pct"): (2500, "pct"), ("50%", "dxa"): (2500, "pct"), ("50%", "auto"): (2500, "pct"),
        ("50%", None): (2500, "pct"), ("50%", "nil"): (2500, "pct"), ("50%", "PCT"): (2500, "pct"),
        ("33.3%", "pct"): (1650, "pct"), ("+50%", "pct"): (2500, "pct"),
        ("2835", "pct"): (2835, "pct"), ("720.5", "dxa"): (720, "dxa"), ("", "dxa"): (0, "dxa"),
        ("10px", "dxa"): (None, "dxa"), (None, "dxa"): (None, "dxa"), (None, None): (None, None),
    }
    for (w, kind), expected in cases.items():
        assert table_width_text(w, kind) == expected, (w, kind)
    # on w:tblInd Word ignores a percentage (cr089-w1 w13): unread, under any type
    assert table_width_text("10%", "pct", indent=True) == (None, "pct")
    assert table_width_text("1cm", "dxa", indent=True) == (567, "dxa")


def test_a_width_s_measure_text_says_what_it_read() -> None:
    """``kind``: a universal measure or a percentage; ``copy``, ``deepcopy``, pickle and ``repr`` keep it."""
    measure = MeasureText("5cm", 2835, "width")
    percent = MeasureText("50%", 2500, "width", kind="percent")
    assert (measure.kind, percent.kind) == ("measure", "percent")
    assert MeasureText("10mm", 567, "twips").kind == "measure"
    assert percent == "50%" and hash(percent) == hash("50%") and str(percent) == "50%"
    assert repr(measure) == "MeasureText('5cm', reading=2835, unit='width')"
    assert repr(percent) == "MeasureText('50%', reading=2500, unit='width', kind='percent')"
    for each in (measure, percent):
        assert copy.copy(each) is each and copy.deepcopy(each) is each
        again = pickle.loads(pickle.dumps(each))
        assert type(again) is MeasureText and again == each
        assert (again.reading, again.unit, again.kind) == (each.reading, each.unit, each.kind)
    with pytest.raises(ValueError, match="a table width only"):
        MeasureText("50%", 2500, "twips", kind="percent")
    with pytest.raises(ValueError, match="kind must be"):
        MeasureText("5cm", 2835, "width", kind="pct")


def test_the_width_rows_are_ct_tbl_width_s() -> None:
    """``CT_TblWidth/@w:w`` by name: its four classes, and its holders under 12 element names, each a width.

    CR-044 gave ``w:tcMar`` ``w:start`` and ``w:end`` (schema patch 8): two more holders under names the table
    already had from ``w:tblCellMar``, so no row and no count here moved.
    """
    import json

    from docx4j_py.model.values import WIDTH_TYPE_FIELD
    from docx4j_py.runtime import context
    from docx4j_py.wml import TblCellSpacing, TblWidth, WAfter, WBefore

    data = json.loads(TABLE.read_text(encoding="utf-8"))
    assert data["units"]["CT_TblWidth/@w:w"] == "width"
    fields = sorted(row["class"] for row in data["fields"] if row["unit"] == "width")
    assert fields == ["TblCellSpacing", "TblWidth", "WAfter", "WBefore"]
    assert all(row["schema"] == "CT_TblWidth/@w:w" and row["field"] == "w" for row in data["fields"] if row["unit"] == "width")
    widths = sorted(row["attribute"] for row in data["attributes"] if row["unit"] == "width")
    assert widths == [
        f"w:{name}/@w:w" for name in sorted(
            ("bottom", "end", "left", "right", "start", "tblCellSpacing", "tblInd", "tblW", "tcW", "top", "wAfter",
             "wBefore")
        )
    ]
    table = universal_measures()
    assert table.widths == frozenset((name, "w") for name in fields)
    for element in ("tblW", "tcW", "tblInd", "tblCellSpacing", "wBefore", "wAfter", "left", "start"):
        assert table.unit_of(W + element, W + "w") == "width", element
    # the field the load pass and the readers read the sibling w:type through, in each class
    for cls in (TblWidth, TblCellSpacing, WAfter, WBefore):
        var = next(v for v in context().build(cls).get_attribute_vars() if v.qname == W + "type")
        assert var.name == WIDTH_TYPE_FIELD


@pytest.mark.parametrize("probe", sorted(PROBES))
def test_the_load_pass_reads_each_probe_as_word_s_save(probe: str) -> None:
    """Each measured node, a ``MeasureText`` of its kind, read with its type as Word's save states the pair."""
    from docx4j_py.model.values import table_width

    _path, (written, _kind), (word_w, word_type) = PROBES[probe]
    node = _measured(_load(WIDTHS / f"{probe}.docx"), probe)
    assert isinstance(node.w, MeasureText) and node.w == written
    assert node.w.kind == ("percent" if written.endswith("%") else "measure")
    assert table_width(node) == (int(word_w), word_type)
    word = _measured(_load(WIDTHS / f"{probe}.word.docx"), probe)
    assert type(word.w) is int and table_width(word) == (int(word_w), word_type)


def test_part_kept_lists_each_width_as_before() -> None:
    package = _load(WIDTHS / "d09-tblw-50pct.docx")
    _ = package.main_document_part.contents
    assert [(k.parent_class, k.field_name, k.text, k.reason) for k in package.main_document_part.kept] == [
        ("TblWidth", "w", "50%", "invalid")
    ]


def test_a_percentage_is_pct_under_any_type_but_not_on_an_indent() -> None:
    """Q8 as amended: ``50%`` is 2500 ``pct`` under ``dxa``, ``auto``, ``nil``, none or ``pct`` (w01 to w04); on ``w:tblInd``, unread (w13)."""
    from docx4j_py.model.values import table_width
    from docx4j_py.wml import wml

    for attributes in ('w:type="dxa"', 'w:type="auto"', 'w:type="nil"', "", 'w:type="PCT"', 'w:type="pct"'):
        node = wml(f'<w:tblW w:w="50%" {attributes}/>')
        assert isinstance(node.w, MeasureText) and node.w.kind == "percent", attributes
        assert table_width(node) == (2500, "pct"), attributes
    # its type changed in code since: still pct, as the save writes it
    node.type_value = "dxa"
    assert table_width(node) == (2500, "pct")
    # on w:tblInd, Word ignores a percentage: a plain str, unread
    tbl_pr = wml('<w:tblPr><w:tblW w:w="50%" w:type="pct"/><w:tblInd w:w="10%" w:type="pct"/></w:tblPr>')
    assert isinstance(tbl_pr.tbl_w.w, MeasureText)
    assert type(tbl_pr.tbl_ind.w) is str and table_width(tbl_pr.tbl_ind) == (None, "pct")


def test_a_universal_measure_in_a_twips_field_still_drops_a_percentage() -> None:
    """A ``%`` is read in a table width only: ``w:ind w:left="50%"`` is as CR-021 reads it, unset."""
    from docx4j_py.wml import wml

    ind = wml('<w:ind w:left="50%"/>')
    assert type(ind.left) is str and integer(ind.left) is None


def test_the_content_api_s_cell_width_reads_the_pair() -> None:
    """``TableCell.width``: ``3cm`` is 85.05 pt (d02), under ``pct`` too (Q9); a cell's ``50%`` is ``pct``, so 0 (d13)."""
    package = _load(WIDTHS / "d02-tcw-3cm.docx")
    assert package.body.tables[0].rows[0].cells[0].width == 85.05
    assert _load(WIDTHS / "d02-tcw-3cm.word.docx").body.tables[0].rows[0].cells[0].width == 85.05
    package = _load(WIDTHS / "d13-tcw-50pct.docx")
    assert package.body.tables[0].rows[0].cells[0].width == 0.0
    body = (
        '<w:tbl><w:tblGrid><w:gridCol w:w="1701"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3cm" w:type="pct"/>'
        "</w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:p/>"
    )
    assert _load(_with_body(body)).body.tables[0].rows[0].cells[0].width == 85.05


def test_the_facade_reads_a_cell_s_width_as_word_s_save() -> None:
    """``_Cell.width`` reads ``w:w`` through ``values.integer`` alone (CR-021): Word's save's integer, over the input."""
    import docx4j_py.docx as facade

    for probe in ("d02-tcw-3cm", "d13-tcw-50pct"):
        source = facade.Document(str(WIDTHS / f"{probe}.docx")).tables[0].cell(0, 0).width
        word = facade.Document(str(WIDTHS / f"{probe}.word.docx")).tables[0].cell(0, 0).width
        assert source == word, probe
    assert facade.Document(str(WIDTHS / "d02-tcw-3cm.docx")).tables[0].cell(0, 0).width == 1701 * 635


def test_a_rejected_cell_widens_its_neighbour_in_dxa() -> None:
    """The revision engine's sum (check 27) reads each width with its type: ``3cm`` under ``pct`` is 1701 ``dxa``.

    The sum is written as an integer, so the neighbour's type is written ``dxa`` with it, as Word reads the width.
    """
    from docx4j_py.model.values import table_width

    body = (
        '<w:tbl><w:tblGrid><w:gridCol w:w="1701"/><w:gridCol w:w="1000"/></w:tblGrid><w:tr>'
        '<w:tc><w:tcPr><w:tcW w:w="3cm" w:type="pct"/></w:tcPr><w:p><w:r><w:t>one</w:t></w:r></w:p></w:tc>'
        '<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/><w:cellIns w:id="1" w:author="A"/></w:tcPr>'
        "<w:p><w:r><w:t>two</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>"
    )
    package = _load(_with_body(body))
    package.body.reject_all()
    row = package.body.tables[0].rows[0]
    assert len(row.cells) == 1
    tc_w = row.cells[0].element.tc_pr.tc_w
    assert table_width(tc_w) == (2701, "dxa") and tc_w.w == 2701
    # under dxa already, the sum alone, as before
    package = _load(_with_body(body.replace('w:w="3cm" w:type="pct"', 'w:w="3cm" w:type="dxa"')))
    package.body.reject_all()
    tc_w = package.body.tables[0].rows[0].cells[0].element.tc_pr.tc_w
    assert (tc_w.w, tc_w.type_value.value) == (2701, "dxa")
    # a percentage is not dxa: no sum, as for an integer under pct
    package = _load(_with_body(body.replace('w:w="3cm" w:type="pct"', 'w:w="50%" w:type="pct"')))
    package.body.reject_all()
    tc_w = package.body.tables[0].rows[0].cells[0].element.tc_pr.tc_w
    assert table_width(tc_w) == (2500, "pct") and tc_w.w == "50%"


def _with_width(attributes: str, more: str = "") -> bytes:
    """A one-cell table whose ``w:tblW`` is written `attributes`, and `more` after it in its ``w:tblPr``."""
    return _with_body(
        f'<w:tbl><w:tblPr><w:tblW {attributes}/>{more}</w:tblPr><w:tblGrid><w:gridCol w:w="2835"/></w:tblGrid>'
        "<w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>"
    )


def test_the_range_report_reads_a_width_in_word_s_type() -> None:
    """CR-022's report, unchanged but for the type: ``100cm`` under ``auto`` is ``dxa`` (Q9) and past its range.

    ``40000`` under ``auto`` has no row (CR-022 Q3) and is not reported, as before; ``1000%`` under ``pct`` is 50,000
    fiftieths, past its range, and so under ``dxa``, since a percentage is read as ``pct`` whatever the type (Q8 as
    amended); ``-5cm`` (d14) is in range. A value is reported, never clamped.
    """
    def findings(attributes: str) -> list[Any]:
        return [f for f in _load(_with_width(attributes)).misplaced() if f.code == "value.out_of_range"]

    found = findings('w:w="100cm" w:type="auto"')
    assert [(f.value, type(f.value), f.word_reads, f.range) for f in found] == [("100cm", str, 56700 - 65536, (-32768, 32767))]
    assert len(findings('w:w="100cm"')) == 1
    assert findings('w:w="40000" w:type="auto"') == []
    assert [f.word_reads for f in findings('w:w="1000%" w:type="pct"')] == [50000 - 65536]
    assert [f.word_reads for f in findings('w:w="1000%" w:type="dxa"')] == [50000 - 65536]  # pct whatever the type
    assert findings('w:w="-5cm" w:type="dxa"') == []
    assert _load(WIDTHS / "d14-tblw-neg.docx").misplaced() == []


# -- the saves (Q9) -----------------------------------------------------------


def _saved_width(probe: str, **save: Any) -> tuple[Any, bytes, bytes]:
    path = WIDTHS / f"{probe}.docx"
    package = _load(path)
    _ = package.main_document_part.contents
    data = package.save(**save)
    return package, zipfile.ZipFile(path).read("word/document.xml"), zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml")


@pytest.mark.parametrize("probe", sorted(PROBES))
def test_the_default_save_writes_word_s_width_and_type(probe: str) -> None:
    """The measured ``w:w`` and ``w:type`` as Word's save wrote them, and recorded: a universal measure's type ``dxa``.

    Only the measured element is compared: Word's save adds a ``w:tblInd``, a ``w:tblCellMar`` and fits the grid.
    """
    package, _source, saved = _saved_width(probe)
    _path, (written, kind), word = PROBES[probe]
    assert _width(etree.fromstring(saved), probe) == _width(_document(WIDTHS / f"{probe}.word.docx"), probe) == word
    rows = [(n.path.rsplit("/", 1)[-1], n.before, n.after) for n in package.last_save.normalised]
    expected = [("@w:w", written, word[0])]
    if kind != word[1]:
        expected.append(("@w:type", kind, "dxa"))  # d10 to d12: pct, auto and none
    assert rows == expected
    assert all(n.path.rsplit("/", 2)[-2] == _path.rsplit("/", 1)[-1] for n in package.last_save.normalised)


def test_the_type_rows_are_d10_to_d12_s() -> None:
    """The first rows that write a sibling attribute: ``before`` the stated type, or None where there was none."""
    for probe, before in (("d10-tblw-5cm-pct", "pct"), ("d11-tblw-5cm-auto", "auto"), ("d12-tblw-5cm-notype", None)):
        package, _source, _saved = _saved_width(probe)
        (row,) = [n for n in package.last_save.normalised if n.path.endswith("/@w:type")]
        assert (row.path, row.before, row.after) == (
            "w:document/w:body/w:tbl/w:tblPr/w:tblW/@w:type", before, "dxa"
        ), probe
        assert type(row.before) in (str, type(None))


@pytest.mark.parametrize("probe", sorted(PROBES))
def test_a_save_that_keeps_the_spelling_keeps_w_and_type(probe: str) -> None:
    package, source, saved = _saved_width(probe, normalise=False)
    assert _width(etree.fromstring(saved), probe) == _width(etree.fromstring(source), probe) == PROBES[probe][1]
    assert package.last_save.normalised == []


@pytest.mark.parametrize("probe", sorted(PROBES))
def test_the_canon_is_at_zero_both_ways_on_each_probe(probe: str) -> None:
    import canon

    package, source, saved = _saved_width(probe)
    report = canon.compare(source, saved, normalise=True)
    assert report.identical, report.diffs[:5]
    assert report.counts.get("word-normal-form", 0) == len(package.last_save.normalised)
    _package, source, kept = _saved_width(probe, normalise=False)
    report = canon.compare(source, kept)
    assert report.identical, report.diffs[:5]
    assert "word-normal-form" not in report.counts


def test_the_tree_keeps_the_width_and_its_type_after_a_save() -> None:
    """The rows are put back: d10's field the ``MeasureText`` and its type ``pct`` again; a second save the same."""
    from docx4j_py.wml import CtTblWidthType

    for probe, stated in (("d10-tblw-5cm-pct", CtTblWidthType.PCT), ("d12-tblw-5cm-notype", None)):
        package = _load(WIDTHS / f"{probe}.docx")
        node = _measured(package, probe)
        first = zipfile.ZipFile(io.BytesIO(package.save())).read("word/document.xml")
        assert isinstance(node.w, MeasureText) and node.type_value is stated
        assert b'<w:tblW w:w="2835" w:type="dxa"/>' in first
        second = zipfile.ZipFile(io.BytesIO(package.save())).read("word/document.xml")
        assert first == second
        third = zipfile.ZipFile(io.BytesIO(package.save(normalise=False))).read("word/document.xml")
        assert _width(etree.fromstring(third), probe) == PROBES[probe][1]


def test_normalise_tree_writes_the_width_rows_by_name() -> None:
    """The canon's mirror: the width and its type by element name, a margin's by its own; a border's edge untouched."""
    from docx4j_py.openpackaging.normalise import normalise_tree

    root = etree.fromstring(
        f'<w:tbl xmlns:w="{W_NS}"><w:tblPr><w:tblW w:w="5cm" w:type="pct"/><w:tblInd w:w="-1cm"/>'
        '<w:tblBorders><w:left w:val="single" w:sz="4"/></w:tblBorders>'
        '<w:tblCellMar><w:left w:w="5mm" w:type="dxa"/><w:right w:w="50%" w:type="dxa"/></w:tblCellMar></w:tblPr>'
        '<w:tr><w:trPr><w:wBefore w:w="2cm"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="50%" w:type="pct"/></w:tcPr>'
        "<w:p/></w:tc></w:tr></w:tbl>"
    )
    rows = [(path.rsplit("/", 1)[-1], attribute.split("}")[1], before, after)
            for path, attribute, before, after in normalise_tree(root)]
    assert rows == [
        ("w:tblW", "w", "5cm", "2835"), ("w:tblW", "type", "pct", "dxa"),
        ("w:tblInd", "w", "-1cm", "-567"), ("w:tblInd", "type", None, "dxa"),
        ("w:left", "w", "5mm", "283"),
        ("w:right", "w", "50%", "2500"), ("w:right", "type", "dxa", "pct"),  # pct whatever the type (Q8 as amended)
        ("w:wBefore", "w", "2cm", "1134"), ("w:wBefore", "type", None, "dxa"),
        ("w:tcW", "w", "50%", "2500"),
    ]
    assert root.find(f".//{W}tblW").attrib == {W + "w": "2835", W + "type": "dxa"}
    assert root.find(f".//{W}tblBorders/{W}left").attrib == {W + "val": "single", W + "sz": "4"}


def test_a_width_s_type_row_is_saved_and_mirrored_alike() -> None:
    """``w:tblInd w:w="-1cm"`` with no type: the save writes ``-567`` and ``w:type="dxa"``, and the canon agrees."""
    import canon

    source = _with_width(
        'w:w="5cm" w:type="auto"', '<w:tblInd w:w="-1cm"/><w:tblCellMar><w:right w:w="50%" w:type="dxa"/></w:tblCellMar>'
    )
    package = _load(source)
    _ = package.main_document_part.contents
    saved = zipfile.ZipFile(io.BytesIO(package.save())).read("word/document.xml")
    assert b'<w:tblInd w:w="-567" w:type="dxa"/>' in saved
    assert b'<w:right w:w="2500" w:type="pct"/>' in saved  # a percentage is pct whatever the type (Q8 as amended)
    rows = [(n.path.rsplit("/", 2)[-2:], n.before, n.after) for n in package.last_save.normalised]
    assert rows == [
        (["w:tblW", "@w:w"], "5cm", "2835"), (["w:tblW", "@w:type"], "auto", "dxa"),
        (["w:tblInd", "@w:w"], "-1cm", "-567"), (["w:tblInd", "@w:type"], None, "dxa"),
        (["w:right", "@w:w"], "50%", "2500"), (["w:right", "@w:type"], "dxa", "pct"),
    ]
    report = canon.compare(zipfile.ZipFile(io.BytesIO(source)).read("word/document.xml"), saved, normalise=True)
    assert report.identical, report.diffs[:5]
    assert report.counts["word-normal-form"] == 6



def test_a_type_outside_the_enumeration_beside_a_measure_is_written_dxa() -> None:
    """Q9's "whatever ``w:type`` says": ``DXA`` (kept as its text, unset) beside ``5cm`` is written ``dxa``, both ways."""
    import canon

    source = _with_width('w:w="5cm" w:type="DXA"')
    package = _load(source)
    tbl_w = package.main_document_part.contents.body.content[0].tbl_pr.tbl_w
    assert tbl_w.type_value == "DXA" and type(tbl_w.type_value) is str
    saved = zipfile.ZipFile(io.BytesIO(package.save())).read("word/document.xml")
    assert b'<w:tblW w:w="2835" w:type="dxa"/>' in saved
    assert [(n.before, n.after) for n in package.last_save.normalised] == [("5cm", "2835"), ("DXA", "dxa")]
    report = canon.compare(zipfile.ZipFile(io.BytesIO(source)).read("word/document.xml"), saved, normalise=True)
    assert report.identical, report.diffs[:5]
    assert report.counts["word-normal-form"] == 2
    assert tbl_w.type_value == "DXA"  # put back

# -- the cost, fragments and copies --------------------------------------------


def test_a_percentage_starts_a_walk_only_in_a_width(monkeypatch: pytest.MonkeyPatch) -> None:
    """A kept ``%`` outside a width (``w:ind``) costs no walk; in a width, read under any type, but not on ``w:tblInd``."""
    from docx4j_py.openpackaging import universal_measures as measures

    walks: list[Any] = []
    real = measures._walk
    monkeypatch.setattr(measures, "_walk", lambda root: walks.append(root) or real(root))
    package = _load(_with_body('<w:p><w:pPr><w:ind w:left="50%"/></w:pPr></w:p>'))
    assert package.main_document_part.contents is not None and package.main_document_part.kept
    assert walks == []
    package = _load(_with_width('w:w="50%" w:type="dxa"'))
    assert isinstance(package.main_document_part.contents.body.content[0].tbl_pr.tbl_w.w, MeasureText)
    assert len(walks) == 1
    package = _load(_with_width('w:w="50%" w:type="pct"'))
    assert isinstance(package.main_document_part.contents.body.content[0].tbl_pr.tbl_w.w, MeasureText)
    assert len(walks) == 2
    package = _load(_with_width('w:w="5000" w:type="dxa"', '<w:tblInd w:w="10%" w:type="pct"/>'))
    assert type(package.main_document_part.contents.body.content[0].tbl_pr.tbl_ind.w) is str  # cr089-w1 w13
    assert len(walks) == 3


def test_a_fragment_reads_a_width_and_a_copy_keeps_it() -> None:
    from docx4j_py.child import deep_copy
    from docx4j_py.model.values import table_width
    from docx4j_py.wml import wml

    tbl_pr = wml('<w:tblPr><w:tblW w:w="50%" w:type="pct"/><w:tblInd w:w="-1cm" w:type="dxa"/></w:tblPr>')
    assert table_width(tbl_pr.tbl_w) == (2500, "pct") and table_width(tbl_pr.tbl_ind) == (-567, "dxa")
    copied = deep_copy(tbl_pr)
    assert copied.tbl_w.w.kind == "percent" and table_width(copied.tbl_w) == (2500, "pct")
    assert table_width(copy.deepcopy(tbl_pr).tbl_ind) == (-567, "dxa")
    tr_pr = wml('<w:trPr><w:wAfter w:w="1in" w:type="auto"/><w:tblCellSpacing w:w="2mm"/></w:trPr>')
    assert [table_width(m) for m in tr_pr.content] == [(1440, "dxa"), (113, "dxa")]
    # a plain str set in code reads as CR-021 reads it
    tbl_pr.tbl_w.w = "5cm"
    assert table_width(tbl_pr.tbl_w) == (None, "pct")


def test_insert_ooxml_reads_a_width() -> None:
    package = _load(ROUND / "j00-twips.docx")
    package.body.insert_ooxml(
        '<w:tbl><w:tblGrid><w:gridCol w:w="1701"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3cm" w:type="auto"/>'
        "</w:tcPr><w:p><w:r><w:t>new</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
    )
    assert package.body.tables[-1].rows[0].cells[0].width == 85.05


def test_the_facade_s_cell_width_is_python_docx_s_over_word_s_reading() -> None:
    """``_Cell.width``: python-docx's rule, None unless the width is ``dxa``, over :func:`table_width`.

    python-docx 1.2.0's ``CT_TblWidth.width`` returns None unless ``w:type`` is
    ``dxa``, and its ``XsdInt`` raises ``ValueError`` on ``3cm``. The facade
    reads the width as Word does (CR-043 Phase D) and then applies that rule:
    ``3cm`` is Word's 1701 twips, a percentage None, as python-docx gives it.
    """
    from docx4j_py.docx import Document
    from docx4j_py.docx.shared import Twips

    d1 = WIDTHS
    first, second = Document(d1 / "d02-tcw-3cm.docx").tables[0].rows[0].cells
    assert first.width == Twips(1701)  # 3cm under dxa: python-docx raises here
    assert second.width == Twips(3000)
    assert [cell.width for cell in Document(d1 / "d13-tcw-50pct.docx").tables[0].rows[0].cells] == [None, None]
    assert Document(d1 / "d01-tblw-5cm.docx").tables[0].rows[0].cells[0].width is None  # no w:tcW
    # Word's own saves read the same
    assert Document(d1 / "d02-tcw-3cm.word.docx").tables[0].rows[0].cells[0].width == Twips(1701)
    assert [cell.width for cell in Document(d1 / "d13-tcw-50pct.word.docx").tables[0].rows[0].cells] == [None, None]


def _width_attributes(document: bytes, local: str) -> tuple[str | None, str | None]:
    """The first ``w:<local>`` holding a width in a main part's table (``w:tblPr``, ``w:trPr``, the cell margins): (``w:w``, ``w:type``)."""
    root = etree.fromstring(document)
    for element in root.iter(W + local):
        if element.getparent() is not None and element.getparent().tag in (W + "tblPr", W + "trPr", W + "tblCellMar"):
            return element.get(W + "w"), element.get(W + "type")
    return None, None


@pytest.mark.parametrize("case", sorted(W1))
def test_cr089_w1_word_s_saves_hold_the_percentages_q8_follows(case: str) -> None:
    """docx4j's round ``cr089-w1``, read off Word's saves: what Q8 as amended follows."""
    element, expected = W1[case]
    word = zipfile.ZipFile(PERCENTS / f"{case}.word.docx").read("word/document.xml")
    assert _width_attributes(word, element) == expected


@pytest.mark.parametrize("case", sorted(W1))
def test_a_default_save_writes_word_s_percentage(case: str) -> None:
    """Q8 as amended: this package's default save of each ``cr089-w1`` input writes Word's width and type.

    Where Word's save differs from the reading itself it is noted: w13's indent, a percentage Word ignores and
    replaces with its default (this package drops the ``w:tblInd`` whole, since Word reads one with no ``w:w`` as 0:
    round ``cr043-d3``, x13; CR-043 section 17); w15's start margin,
    Word's default, which its save leaves out; w16's, which Word writes as ``w:left`` and this package keeps as
    ``w:start``, the same 280.
    """
    import canon

    source = (PERCENTS / f"{case}.docx").read_bytes()
    package = _load(source)
    _ = package.main_document_part.contents
    saved = zipfile.ZipFile(io.BytesIO(package.save())).read("word/document.xml")
    element, expected = W1[case]
    if case.startswith("w13"):
        assert etree.fromstring(saved).find(f".//{W}tblInd") is None  # dropped whole, so Word's default applies
        assert [(n.path.rsplit("/", 1)[-1], n.before, n.after) for n in package.last_save.normalised] == [
            ("w:tblInd", "10%", None)
        ]
    elif case.startswith("w15"):
        assert _width_attributes(saved, "start") == ("108", "dxa")
    elif case.startswith("w16"):
        assert _width_attributes(saved, "start") == ("280", "dxa")
    else:
        assert _width_attributes(saved, element) == expected
    raw = _load(source)
    _ = raw.main_document_part.contents
    kept = zipfile.ZipFile(io.BytesIO(raw.save(normalise=False))).read("word/document.xml")
    source_xml = zipfile.ZipFile(io.BytesIO(source)).read("word/document.xml")
    assert canon.compare(source_xml, kept).identical
    assert canon.compare(source_xml, saved, normalise=True).identical



# -- section 19: a negative size counts as absent when run properties are merged ---------------------------------


def test_a_negative_size_is_the_inherited_size() -> None:
    """CR-043 section 19, docx4j 17.3.8's rule (``5a2d20619``; Word draws one at its largest size, WD-006).

    A negative ``w:sz``, ``w:szCs`` or ``w:kern`` is empty in the merge, so the style's stands; ``w:position``'s
    sign is kept, since a negative position lowers the text. The direct view reads the run's own value.
    """
    from docx4j_py.model import property_catalogue as catalogue
    from docx4j_py.model.property_resolver import PropertyResolver
    from docx4j_py.wml import wml

    styles = wml(
        "<w:styles><w:style w:type='paragraph' w:styleId='Big'>"
        "<w:rPr><w:kern w:val='16'/><w:sz w:val='28'/><w:szCs w:val='30'/></w:rPr></w:style></w:styles>"
    )
    resolver = PropertyResolver(styles=styles)
    p_pr = wml("<w:pPr><w:pStyle w:val='Big'/></w:pPr>")
    r_pr = wml(
        "<w:rPr><w:kern w:val='-2'/><w:position w:val='-6'/><w:sz w:val='-24'/><w:szCs w:val='-12pt'/></w:rPr>"
    )
    effective = resolver.get_effective_rpr(r_pr, p_pr)
    assert integer(effective.sz.val) == 28 and integer(effective.sz_cs.val) == 30 and integer(effective.kern.val) == 16
    assert integer(effective.position.val) == -6
    positive = resolver.get_effective_rpr(wml("<w:rPr><w:sz w:val='24'/></w:rPr>"), p_pr)
    assert integer(positive.sz.val) == 24
    assert catalogue.is_empty_size(wml("<w:sz w:val='-1'/>")) and not catalogue.is_empty_size(wml("<w:sz w:val='0'/>"))


def test_a_negative_size_reads_inherited_through_font() -> None:
    """``Font.size`` is the merged size, so a run sized ``-12pt`` reads its paragraph style's; the direct view, its own."""
    source = _with_body(
        '<w:p><w:r><w:rPr><w:sz w:val="-12pt"/></w:rPr><w:t>neg</w:t></w:r></w:p>'
        '<w:p><w:r><w:rPr><w:sz w:val="28"/></w:rPr><w:t>pos</w:t></w:r></w:p>'
    )
    package = _load(source)
    negative, positive = package.body.paragraphs[0], package.body.paragraphs[1]
    default = _load(_with_body('<w:p><w:r><w:t>plain</w:t></w:r></w:p>')).body.paragraphs[0].font.size
    assert negative.font.size == default
    assert negative.get_font(direct=True).size == -12.0
    assert positive.font.size == 14.0
