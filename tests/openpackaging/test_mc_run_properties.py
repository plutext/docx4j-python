"""CR-042: an ``mc:AlternateContent`` in run properties, resolved on load as Word reads it (docx4j CR-091; WD REQ-302).

    .venv-fork/bin/python -m pytest tests/openpackaging/test_mc_run_properties.py -q

The oracles are three Word rounds, each input beside Word's save and its text (``tests/fixtures/mc-rpr/``): the
portfolio's ``mcvanish1`` (hidden text and capitals from a branch, in a run, a mark and styles), core-ts's check 86
(a branch nested in a branch, a property a branch gives twice) and docx4j's ``reparts-w1`` (a property given twice,
plainly and in a branch, in every part). symex1 to symex4's files are covered by no leave, so their cases are built
here, as docx4j's ``McRunPropertiesTest`` builds them; ``branchRepeatsInEveryPart`` and
``branchRepeatsInTrackedOriginals`` are ported by name. Word 365 understands ``w14`` and ``w16se``; ``zz`` (``urn:zz``)
is no namespace it knows.
"""

from __future__ import annotations

import hashlib
import io
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

import pytest
from lxml import etree

ROOT = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "scripts"))

import canon  # noqa: E402

from docx4j_py import load, wml  # noqa: E402
from docx4j_py.fragments import to_xml  # noqa: E402
from docx4j_py.model.content.body import body_of  # noqa: E402
from docx4j_py.model.property_resolver import PropertyResolver  # noqa: E402
from docx4j_py.model.text import extract, plain_text  # noqa: E402
from docx4j_py.openpackaging import LoadOptions, mc_run_properties  # noqa: E402
from docx4j_py.openpackaging.breaks import TakenAsWord  # noqa: E402
from docx4j_py.openpackaging.mc_run_properties import (  # noqa: E402
    RUN_PROPERTIES,
    ResolvedInRunProperties,
)
from docx4j_py.openpackaging.repeated import ReadAsWord  # noqa: E402
from docx4j_py.runtime import parser  # noqa: E402
from docx4j_py.traversal import find, text_of  # noqa: E402
from tests.text.mini_docx import NS, MiniDocx  # noqa: E402

FIXTURES = ROOT / "tests" / "fixtures" / "mc-rpr"
SAMPLES = ROOT / "samples"
W_URI = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_URI}}}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
W16SE = "http://schemas.microsoft.com/office/word/2015/wordml/symex"
_STYLES = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
)
_HEADER = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
)
_NUMBERING = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering",
)

RED = '<w:color w:val="FF0000"/><w:sz w:val="40"/>'
BLUE = '<w:color w:val="0000FF"/><w:sz w:val="20"/>'
TWO_FONTS = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:rFonts w:eastAsia="MS Mincho"/>'
TWO_COLOURS = '<w:color w:val="FF0000"/><w:color w:val="00B050"/>'


# ---------------------------------------------------------------------------
# building
# ---------------------------------------------------------------------------


def ac(requires: str, choice: str, fallback: str | None = "") -> str:
    """The element, as docx4j's probes write it: ``zz`` (and ``w16se``) declared on it, ``mc`` and ``w14`` on the root."""
    declared = ' xmlns:zz="urn:zz"' if "zz" in requires.split() else ""
    declared += f' xmlns:w16se="{W16SE}"' if "w16se" in requires.split() else ""
    tail = "" if fallback is None else f"<mc:Fallback>{fallback}</mc:Fallback>"
    return f'<mc:AlternateContent{declared}><mc:Choice Requires="{requires}">{choice}</mc:Choice>{tail}</mc:AlternateContent>'


def fonts(face: str) -> str:
    return f'<w:rFonts w:ascii="{face}" w:hAnsi="{face}" w:cs="{face}" w:eastAsia="{face}"/>'


def run(r_pr: str, text: str) -> str:
    return f"<w:r><w:rPr>{r_pr}</w:rPr><w:t>{text}</w:t></w:r>"


def styles_part(inner: str) -> str:
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles {NS}>{inner}</w:styles>'


def with_styles(body: str, styles: str) -> MiniDocx:
    return MiniDocx.body(body).part("styles.xml", *_STYLES, "rIdS", styles_part(styles))


def part_named(pkg: Any, name: str) -> Any:
    return next(part for part in pkg.parts.parts() if str(part.part_name) == name)


def paragraphs(pkg: Any) -> list[Any]:
    return [item for item in pkg.main_document_part.contents.body.content if isinstance(item, wml.P)]


def first_run(paragraph: Any) -> Any:
    return next(item for item in paragraph.content if isinstance(item, wml.R))


def saved(pkg: Any, **kwargs: Any) -> bytes:
    out = io.BytesIO()
    pkg.save(out, **kwargs)
    return out.getvalue()


def entry(data: bytes, name: str) -> bytes:
    return zipfile.ZipFile(io.BytesIO(data)).read(name)


# ---------------------------------------------------------------------------
# reading run properties as Word's save holds them
# ---------------------------------------------------------------------------

#: The run properties the rounds set, each compared as it applies; the rest (``w:lang``, ``w:kern``) aren't asked.
_ASKED = ("rFonts", "b", "i", "caps", "smallCaps", "vanish", "noProof", "color", "sz", "szCs", "u")
_ON_OFF = frozenset({"b", "i", "caps", "smallCaps", "vanish", "noProof"})


def props(r_pr: Any) -> dict[str, Any]:
    """`r_pr`'s asked properties as Word's reading has them: an on/off off and an underline ``none`` as absent."""
    if r_pr is None:
        return {}
    out: dict[str, Any] = {}
    for child in etree.fromstring(to_xml(r_pr, name="rPr")):
        if not isinstance(child.tag, str):
            continue
        local = etree.QName(child).localname
        if local not in _ASKED:
            continue
        values = {etree.QName(name).localname: value for name, value in child.attrib.items()}
        if local in _ON_OFF:
            if values.get("val", "1") in ("0", "false", "off"):
                continue
            values = {}
        if local == "u" and values.get("val") == "none":
            continue
        if local == "color" and "val" in values:
            values["val"] = values["val"].upper()
        out[local] = values
    return out


def segments(pkg: Any, root: Any) -> list[tuple[Any, ...]]:
    """Each paragraph under `root`: its mark's effective properties, then its text in runs of one reading, adjacent
    runs that read alike joined (Word's save joins them). Each reading is what differs from the document's defaults,
    since Word's save of a file with no styles part writes one with its own."""
    resolver = PropertyResolver.of(pkg)
    defaults = props(resolver.get_document_default_rpr())

    def reading(r_pr: Any) -> dict[str, Any]:
        return {name: value for name, value in props(r_pr).items() if defaults.get(name) != value}

    out: list[tuple[Any, ...]] = []
    for paragraph in find(root, wml.P):
        p_pr = paragraph.p_pr
        pieces: list[list[Any]] = []
        for r in find(paragraph, wml.R):
            text = text_of(r)
            if not text:
                continue
            read = reading(resolver.get_effective_rpr(r.r_pr, p_pr))
            if pieces and pieces[-1][1] == read:
                pieces[-1][0] += text
            else:
                pieces.append([text, read])
        mark = reading(resolver.get_effective_paragraph_mark_rpr(p_pr))
        out.append((mark, *((piece[0], piece[1]) for piece in pieces)))
    return out


def stories(pkg: Any) -> list[tuple[str, Any]]:
    """The story parts a probe uses: the main part, and any header and the footnotes."""
    out = [("/word/document.xml", pkg.main_document_part.contents)]
    for part in sorted(pkg.parts.parts(), key=lambda part: str(part.part_name)):
        name = str(part.part_name)
        if re.fullmatch(r"/word/(header\d*|footnotes)\.xml", name):
            out.append((name, part.contents))
    return out


def canonical(element: etree._Element) -> bytes:
    """`element` in canon's prefix-free form, a tracked change's ``w:id`` (Word renumbers them) left out."""
    copy = etree.fromstring(etree.tostring(element))
    for node in copy.iter():
        node.attrib.pop(f"{W}id", None)
    return canon.normalize(etree.tostring(copy))


def tracked_originals(part_xml: bytes) -> list[bytes]:
    root = etree.fromstring(part_xml)
    return [canonical(node) for node in root.iter(f"{W}rPrChange", f"{W}pPrChange")]


def property_holders(part_xml: bytes, path: str) -> list[bytes]:
    """Each element `path` finds (an ElementPath), canonical."""
    return [canonical(node) for node in etree.fromstring(part_xml).iterfind(path, {"w": W_URI})]


def read_as_words_save(stem: str, folder: Path) -> None:
    """The input, read here, held to Word's save: every story's text and run properties, read through the
    resolver; every tracked original; the styles' and the numbering levels' own run and paragraph properties. Our side
    is read back from an edited-free save of every part, so the save is held too."""
    pkg = load(folder / f"{stem}.docx")
    pkg.unmarshal_all()
    ours = saved(pkg)
    again = load(ours)
    word_bytes = (folder / f"{stem}.word.docx").read_bytes()
    word = load(word_bytes)
    theirs = dict(stories(word))
    for name, root in stories(again):
        # Word's save adds parts of its own (notes' separators), whose stories the probes don't use
        assert segments(again, root) == segments(word, theirs[name]), f"{stem} {name}"
    for name in ("word/document.xml", "word/header1.xml", "word/footnotes.xml"):
        if name in zipfile.ZipFile(io.BytesIO(ours)).namelist():
            assert tracked_originals(entry(ours, name)) == tracked_originals(entry(word_bytes, name)), f"{stem} {name}"
    source = zipfile.ZipFile(folder / f"{stem}.docx")
    if "word/numbering.xml" in source.namelist():
        for path in ("w:abstractNum/w:lvl/w:rPr", "w:abstractNum/w:lvl/w:pPr"):
            mine = property_holders(entry(ours, "word/numbering.xml"), path)
            assert mine == property_holders(entry(word_bytes, "word/numbering.xml"), path), f"{stem} {path}"
    probe_styles = [
        style.get(f"{W}styleId")
        for style in etree.fromstring(source.read("word/styles.xml")).iterfind("w:style", {"w": W_URI})
    ]
    for style_id in probe_styles:
        for holder in ("w:rPr", "w:pPr"):
            path = f"w:style[@w:styleId='{style_id}']/{holder}"
            mine = property_holders(entry(ours, "word/styles.xml"), path)
            theirs = property_holders(entry(word_bytes, "word/styles.xml"), path)
            assert mine == theirs, f"{stem} {style_id}"
    if source.read("word/styles.xml").find(b"docDefaults") >= 0:
        # the defaults' asked properties; Word's save adds a w:cs font of its own to the defaults' w:rFonts
        mine, word_defaults = (PropertyResolver.of(each).get_document_default_rpr() for each in (again, word))
        assert _less_cs(props(mine)) == _less_cs(props(word_defaults)), f"{stem} w:docDefaults"
        path = "w:docDefaults/w:pPrDefault/w:pPr"
        assert property_holders(entry(ours, "word/styles.xml"), path) == property_holders(
            entry(word_bytes, "word/styles.xml"), path
        ), f"{stem} {path}"


def _less_cs(read: dict[str, Any]) -> dict[str, Any]:
    if "rFonts" in read:
        read["rFonts"] = {name: value for name, value in read["rFonts"].items() if name != "cs"}
    return read


def colour(color: Any) -> str:
    """A ``w:color``'s value as Word writes it: ``hexBinary`` is bound as bytes."""
    value = color.val
    return value.hex().upper() if isinstance(value, bytes) else str(value)


def resolved_records(part: Any) -> list[ResolvedInRunProperties]:
    return [record for record in part.resolved_alternate_content if record.level == RUN_PROPERTIES]


# ---------------------------------------------------------------------------
# the fixtures
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("folder", ["mcvanish1", "check86", "reparts-w1"])
def test_the_fixtures_are_the_rounds_files(folder: str) -> None:
    """Each file is its round's, unedited: ``SHA1SUMS`` names every file, and nothing else is there."""
    here = FIXTURES / folder
    sums = dict(line.split()[::-1] for line in (here / "SHA1SUMS").read_text().splitlines() if line.strip())
    present = {path.name for path in here.iterdir()} - {"SHA1SUMS", "README.md"}
    assert set(sums) == present
    for name, digest in sums.items():
        assert hashlib.sha1((here / name).read_bytes()).hexdigest() == digest, name  # noqa: S324 - the manifest's


# ---------------------------------------------------------------------------
# mcvanish1: hidden text from the branch Word reads, by extract and Body.text
# ---------------------------------------------------------------------------

#: Word's rows (CR-042 section 2), as ``extract`` writes them at the default options: hidden V0 V1 V4 V6, shown
#: V2 V3 V5; no line for M0 M1 S3, an empty line for M2 M3; S1 hidden, S2 shown. Caps as stored (C2, C3, K0 to K2
#: at ``small_caps: asis`` are Word's reading too; C0, C1, C4 and S4 are pending, below).
MV01 = (
    "mcvanish1 mv01-runs\nV0[]\nV1[]\nV2[vtwofallbackhides]\nV3[vthreezzchoicehides]\nV4[]\nV5[vfiveplainthenunhide]\n"
    "V6[]\nC0[czeroplaincaps]\nC1[conechoicecaps]\nC2[ctwofallbackcaps]\nC3[cthreezzchoicecaps]\n"
    "C4[cfourzzfallbackcaps]\nK0[kzeroplainsmallcaps]\nK1[konechoicesmallcaps]\nK2[ktwofallbacksmallcaps]\n"
    "N1[nonechoicewhitetiny]\nEND\n"
)
MV02 = (
    "mcvanish1 mv02-marks-styles\nM0-before\nM0-after\nM1-before\nM1-after\nM2-before\n\nM2-after\nM3-before\n\n"
    "M3-after\nS1[]\nS2[stwocharstylezz]\nS3-before\nS3-after\nS4[sfourcharstylecaps]\nEND\n"
)


def mcvanish(stem: str) -> Any:
    return load(FIXTURES / "mcvanish1" / f"{stem}.docx")


@pytest.mark.parametrize(("stem", "expected"), [("mv01-runs", MV01), ("mv02-marks-styles", MV02)])
def test_every_hidden_row_reads_as_word_by_extract(stem: str, expected: str) -> None:
    result = extract(mcvanish(stem))
    assert plain_text(result) == expected
    assert not result.warnings


@pytest.mark.parametrize(
    ("stem", "label", "shown"),
    [
        ("mv01-runs", "V0", ""),
        ("mv01-runs", "V1", ""),
        ("mv01-runs", "V2", "vtwofallbackhides"),
        ("mv01-runs", "V3", "vthreezzchoicehides"),
        ("mv01-runs", "V4", ""),
        ("mv01-runs", "V5", "vfiveplainthenunhide"),
        ("mv01-runs", "V6", ""),
        ("mv02-marks-styles", "S1", ""),
        ("mv02-marks-styles", "S2", "stwocharstylezz"),
    ],
)
def test_every_hidden_run_reads_as_word_by_body_text(stem: str, label: str, shown: str) -> None:
    lines = body_of(mcvanish(stem)).text.split("\r")
    assert f"{label}[{shown}]" in lines


@pytest.mark.parametrize(("label", "line"), [("M0", False), ("M1", False), ("M2", True), ("M3", True), ("S3", False)])
def test_a_hidden_mark_reads_as_word_by_extract(label: str, line: bool) -> None:
    """A paragraph Word hides whole leaves no line in ``extract``; ``Body.text`` keeps one, as for one hidden plainly."""
    text = plain_text(extract(mcvanish("mv02-marks-styles")))
    assert (f"{label}-before\n\n{label}-after" in text) is line
    assert f"{label}-before\n" in text


@pytest.mark.parametrize(
    ("stem", "row", "capitals"),
    [
        ("mv01-runs", "C0", "CZEROPLAINCAPS"),
        ("mv01-runs", "C1", "CONECHOICECAPS"),
        ("mv01-runs", "C4", "CFOURZZFALLBACKCAPS"),
        ("mv02-marks-styles", "S4", "SFOURCHARSTYLECAPS"),
    ],
)
@pytest.mark.xfail(strict=True, reason="pending CR-029 Phase A: the text model applies no w:caps yet")
def test_a_caps_row_reads_in_capitals(stem: str, row: str, capitals: str) -> None:
    assert f"{row}[{capitals}]" in plain_text(extract(mcvanish(stem)))


@pytest.mark.parametrize("row", ["K0", "K1"])
@pytest.mark.xfail(strict=True, reason="pending CR-029 Phase A: small_caps: upper is unbuilt")
def test_a_small_caps_row_reads_in_capitals_under_upper(row: str) -> None:
    from docx4j_py.model.text import TextOptions

    text = plain_text(extract(mcvanish("mv01-runs"), TextOptions(small_caps="upper")))
    assert re.search(rf"^{row}\[[A-Z]+\]$", text, re.MULTILINE)


@pytest.mark.parametrize("stem", ["mv01-runs", "mv02-marks-styles"])
def test_mcvanish_reads_as_words_save(stem: str) -> None:
    """Every row's run properties (hidden, capitals, small capitals, the rest) as Word's save holds them, caps included:
    the property is read as Word reads it now; only the text model's capitals wait on CR-029."""
    read_as_words_save(stem, FIXTURES / "mcvanish1")


def test_mcvanish_loads_silently_but_for_a_value_given_twice() -> None:
    """Q3 (a): an element resolved says nothing; V5's and V6's two ``w:vanish`` are CR-039's case, as it reports one."""
    runs = mcvanish("mv01-runs").main_document_part
    runs.contents
    assert len(resolved_records(runs)) == 13
    assert [type(item) for item in runs.skipped] == [TakenAsWord, TakenAsWord]
    assert runs.warnings == [ReadAsWord("/word/document.xml", None, 2)]
    marks = mcvanish("mv02-marks-styles")
    marks.unmarshal_all()
    assert not marks.skipped and not marks.warnings
    assert len(resolved_records(marks.main_document_part)) == 2
    assert len(resolved_records(marks.main_document_part.style_definitions_part)) == 4


def test_mv02_loads_under_strict() -> None:
    pkg = load(FIXTURES / "mcvanish1" / "mv02-marks-styles.docx", options=LoadOptions(strict=True))
    pkg.unmarshal_all()


# ---------------------------------------------------------------------------
# check 86 and reparts-w1: held to Word's saves
# ---------------------------------------------------------------------------

CHECK86 = [
    "86a-nested-select",
    "86b-nested-combine",
    "86c-nested-positions",
    "86d-repeated",
    "86e-two-elements",
    "86f-repeated-positions",
]
REPARTS = [
    "rp1-styles",
    "rp2-defaults-plain",
    "rp3-defaults-branch",
    "rp4-header",
    "rp5-footnote",
    "rp6-numbering",
    "rp7-tracked",
]


@pytest.mark.parametrize("stem", CHECK86)
def test_check86_reads_as_words_save(stem: str) -> None:
    """Nested (N1 to N11, P1 to P3, M1), repeated in a branch (R1 to R7, P4 to P6, M2), two elements (T1 to T3)."""
    read_as_words_save(stem, FIXTURES / "check86")


@pytest.mark.parametrize("stem", REPARTS)
def test_reparts_w1_reads_as_words_save(stem: str) -> None:
    """In a branch (S2, S4, D2, H2, F2, L2, T2, T4) and, with Q7 (a), plainly (S1, S3, D1, H1, H3, F1, F3, L1, T1,
    T3, T5, T6), in every part and in the tracked originals."""
    read_as_words_save(stem, FIXTURES / "reparts-w1")


def test_p5_merges_a_character_styles_two_fonts_and_p6_keeps_the_later_colour() -> None:
    """check 86's two cases docx4j read otherwise before ``8dc4f5b03``: P5, Word merges; P6, one ``w:color``, green."""
    pkg = load(FIXTURES / "check86" / "86f-repeated-positions.docx")
    style = PropertyResolver.of(pkg).get_style("ProbeChar")
    assert (style.r_pr.r_fonts.ascii, style.r_pr.r_fonts.h_ansi, style.r_pr.r_fonts.east_asia) == (
        "Courier New",
        "Courier New",
        "MS Mincho",
    )
    p6 = next(p for p in paragraphs(pkg) if text_of(p).startswith("P6"))
    original = find(p6, wml.CtRprChangeRPr)[0]
    assert [colour(each) for each in original.color] == ["00B050"]


def test_n5_selects_nothing_and_the_outer_fallback_is_not_taken() -> None:
    pkg = load(FIXTURES / "check86" / "86a-nested-select.docx")
    n5 = next(p for p in paragraphs(pkg) if text_of(p).startswith("N5"))
    assert [r.r_pr for r in find(n5, wml.R) if r.r_pr is not None and r.r_pr.color is not None] == []


# ---------------------------------------------------------------------------
# each position, w14 and zz (symex2 and symex3), and the later winning (symex4)
# ---------------------------------------------------------------------------


def test_run_and_mark_take_the_branch_word_reads() -> None:
    """docx4j ``runAndMarkTakeTheBranchWordReads`` (symex2 p04 and p01)."""
    bold_red, italic_blue = '<w:b/><w:color w:val="FF0000"/>', '<w:i/><w:color w:val="0000FF"/>'
    pkg = MiniDocx.body(
        f"<w:p>{run(ac('w14', bold_red, italic_blue), 'R1')}</w:p>"
        f"<w:p>{run(ac('zz', bold_red, italic_blue), 'R2')}</w:p>"
        f"<w:p><w:pPr><w:rPr>{ac('w14', RED, BLUE)}</w:rPr></w:pPr><w:r><w:t>M1</w:t></w:r></w:p>"
        f"<w:p><w:pPr><w:rPr>{ac('zz', RED, BLUE)}</w:rPr></w:pPr><w:r><w:t>M2</w:t></w:r></w:p>"
        f'<w:p><w:pPr><w:rPr>{ac("w14", "<w:sz w:val=\"144\"/>", "<w:sz w:val=\"24\"/>")}</w:rPr></w:pPr></w:p>'
    ).load()
    ps = paragraphs(pkg)
    r1, r2 = first_run(ps[0]).r_pr, first_run(ps[1]).r_pr
    assert r1.b is not None and r1.i is None and colour(r1.color) == "FF0000"
    assert r2.i is not None and r2.b is None and colour(r2.color) == "0000FF"
    assert (colour(ps[2].p_pr.r_pr.color), ps[2].p_pr.r_pr.sz.val) == ("FF0000", 40)
    assert colour(ps[3].p_pr.r_pr.color) == "0000FF"
    assert ps[4].p_pr.r_pr.sz.val == 144
    part = pkg.main_document_part
    assert part.skipped == [] and part.warnings == []
    assert len(resolved_records(part)) == 5


def test_styles_and_defaults() -> None:
    """docx4j ``stylesAndDefaults`` (symex2 p02 and p03): a style's and the defaults', their plain properties kept."""
    styles = (
        f"<w:docDefaults><w:rPrDefault><w:rPr>{fonts('Aptos')}"
        f'{ac("w14", "<w:color w:val=\"00A000\"/>", "<w:color w:val=\"A000A0\"/>")}<w:sz w:val="22"/>'
        "</w:rPr></w:rPrDefault></w:docDefaults>"
        f'<w:style w:type="paragraph" w:styleId="ProbeW14"><w:name w:val="ProbeW14"/><w:rPr>{ac("w14", RED, BLUE)}</w:rPr></w:style>'
        f'<w:style w:type="character" w:styleId="ProbeZz"><w:name w:val="ProbeZz"/><w:rPr>{ac("zz", RED, BLUE)}</w:rPr></w:style>'
    )
    pkg = with_styles("<w:p><w:r><w:t>D1</w:t></w:r></w:p>", styles).load()
    resolver = PropertyResolver.of(pkg)
    defaults = resolver.get_document_default_rpr()
    assert (colour(defaults.color), defaults.r_fonts.ascii, defaults.sz.val) == ("00A000", "Aptos", 22)
    assert colour(resolver.get_effective_rpr("ProbeW14").color) == "FF0000"
    assert colour(resolver.get_effective_rpr("ProbeZz").color) == "0000FF"
    part = pkg.main_document_part.style_definitions_part
    assert part.skipped == [] and len(resolved_records(part)) == 3
    assert not part.is_unmarshalled, "the resolver's read is private"


def test_tracked_originals() -> None:
    """docx4j ``trackedOriginals`` (symex3): a run's original and a mark's, replaced in place."""
    change = '<w:rPrChange w:id="1" w:author="probe" w:date="2026-11-28T00:00:00Z"><w:rPr>{}</w:rPr></w:rPrChange>'
    pkg = MiniDocx.body(
        f"<w:p>{run('<w:b/>' + change.format(ac('w14', RED, BLUE)), 'R1')}</w:p>"
        f"<w:p><w:pPr><w:rPr><w:b/>{change.format(ac('zz', RED, BLUE))}</w:rPr></w:pPr><w:r><w:t>M2</w:t></w:r></w:p>"
    ).load()
    ps = paragraphs(pkg)
    run_original = first_run(ps[0]).r_pr.r_pr_change.r_pr
    assert ([colour(c) for c in run_original.color], [s.val for s in run_original.sz]) == (["FF0000"], [40])
    mark_original = ps[1].p_pr.r_pr.r_pr_change.r_pr
    assert ([colour(c) for c in mark_original.color], [s.val for s in mark_original.sz]) == (["0000FF"], [20])
    data = entry(saved(pkg), "word/document.xml")
    assert b"AlternateContent" not in data


def test_a_style_a_numbering_level_and_a_header() -> None:
    """The other positions: a style's tracked original, a numbering level's run properties, a header's run."""
    styles = (
        '<w:style w:type="character" w:styleId="Changed"><w:name w:val="Changed"/><w:rPr><w:i/>'
        f'<w:rPrChange w:id="9" w:author="probe" w:date="2026-11-28T00:00:00Z"><w:rPr>{ac("w14", RED, BLUE)}</w:rPr>'
        "</w:rPrChange></w:rPr></w:style>"
    )
    numbering = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering {NS}>'
        '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
        f'<w:lvlText w:val="%1."/><w:rPr>{ac("zz", RED, BLUE)}</w:rPr></w:lvl></w:abstractNum>'
        '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>'
    )
    header = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {NS}><w:p>{run(ac("w14", RED, BLUE), "H")}</w:p></w:hdr>'
    pkg = (
        with_styles("<w:p><w:r><w:t>body</w:t></w:r></w:p>", styles)
        .part("numbering.xml", *_NUMBERING, "rIdN", numbering)
        .part("header1.xml", *_HEADER, "rIdH", header)
        .load()
    )
    style = PropertyResolver.of(pkg).get_style("Changed")
    assert [colour(c) for c in style.r_pr.r_pr_change.r_pr.color] == ["FF0000"]
    level = part_named(pkg, "/word/numbering.xml").contents.abstract_num[0].lvl[0]
    assert colour(level.r_pr.color) == "0000FF"
    hdr = part_named(pkg, "/word/header1.xml")
    assert colour(first_run(hdr.contents.content[0]).r_pr.color) == "FF0000"
    for part in (pkg.main_document_part.style_definitions_part, hdr, part_named(pkg, "/word/numbering.xml")):
        part.contents
        assert part.skipped == [] and len(resolved_records(part)) == 1, part.part_name


def test_a_numbering_levels_branch_reaches_a_reader_of_the_bytes() -> None:
    """``read_xml()``, which the numbering emulator reads without unmarshalling, holds the branch Word reads."""
    numbering = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering {NS}>'
        '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
        f'<w:lvlText w:val="%1."/><w:rPr>{ac("w14", fonts("Wingdings"), fonts("Arial"))}</w:rPr></w:lvl></w:abstractNum>'
        '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>'
    )
    pkg = MiniDocx.body("<w:p><w:r><w:t>x</w:t></w:r></w:p>").part("numbering.xml", *_NUMBERING, "rIdN", numbering).load()
    part = part_named(pkg, "/word/numbering.xml")
    read = part.read_xml()
    assert b"AlternateContent" not in read and b'w:ascii="Wingdings"' in read
    assert not part.is_unmarshalled
    assert part.xml == zipfile.ZipFile(io.BytesIO(MiniDocx.body("").part("numbering.xml", *_NUMBERING, "rIdN", numbering).save())).read("word/numbering.xml")


def test_later_in_document_order_wins() -> None:
    """docx4j ``laterInDocumentOrderWins`` (symex4): Word's answer for each of the ten rows, in a run and in a style."""
    f14, fzz = ac("w14", fonts("Times New Roman"), fonts("Arial")), ac("zz", fonts("Times New Roman"), fonts("Arial"))
    c14 = ac("w14", '<w:color w:val="FF0000"/>', '<w:color w:val="0000FF"/>')
    czz = ac("zz", '<w:color w:val="FF0000"/>', '<w:color w:val="0000FF"/>')
    courier, green = fonts("Courier New"), '<w:color w:val="00A000"/>'
    rows = [
        (f14, "Times New Roman"),
        (courier + f14, "Times New Roman"),
        (f14 + courier, "Courier New"),
        (courier + fzz, "Arial"),
        (fzz + courier, "Courier New"),
        (c14, "FF0000"),
        (green + c14, "FF0000"),
        (c14 + green, "00A000"),
        (green + czz, "0000FF"),
        (czz + green, "00A000"),
    ]
    body = "".join(f"<w:p>{run(r_pr, 'x')}</w:p>" for r_pr, _ in rows)
    styles = "".join(
        f'<w:style w:type="character" w:styleId="Row{i}"><w:name w:val="Row{i}"/><w:rPr>{r_pr}</w:rPr></w:style>'
        for i, (r_pr, _) in enumerate(rows)
    )
    pkg = with_styles(body, styles).load()
    resolver = PropertyResolver.of(pkg)
    for i, (paragraph, (_, expected)) in enumerate(zip(paragraphs(pkg), rows, strict=True)):
        r_pr = first_run(paragraph).r_pr
        in_style = resolver.get_style(f"Row{i}").r_pr
        if i < 5:
            assert (r_pr.r_fonts.ascii, in_style.r_fonts.ascii) == (expected, expected), f"row {i}"
        else:
            assert (colour(r_pr.color), colour(in_style.color)) == (expected, expected), f"row {i}"


def test_nested_and_repeated_in_a_branch() -> None:
    """docx4j ``nestedAndRepeatedInABranch``: a nested element resolved, a branch's repeat merged."""
    pkg = MiniDocx.body(
        f"<w:p>{run(ac('w14', ac('w14', '<w:b/>', '<w:i/>'), ''), 'N1')}</w:p>"
        f'<w:p>{run(ac("w14", "<w:rFonts w:ascii=\"A\"/><w:rFonts w:cs=\"C\"/>", ""), "N2")}</w:p>'
    ).load()
    ps = paragraphs(pkg)
    nested = first_run(ps[0]).r_pr
    assert nested.b is not None and nested.i is None
    merged = first_run(ps[1]).r_pr.r_fonts
    assert (merged.ascii, merged.cs) == ("A", "C")
    assert len(resolved_records(pkg.main_document_part)) == 2, "a nested element is its outer one's record"


def test_a_nested_elements_requires_is_read_where_it_was_written() -> None:
    """core-ts CR-034 section 2.2's defect, not had here: ``w14`` declared on the outer element only, so the inner one
    is decided before it is moved out of that scope (check 86's N1)."""
    inner = '<mc:AlternateContent><mc:Choice Requires="w14"><w:color w:val="00B050"/></mc:Choice><mc:Fallback><w:color w:val="0070C0"/></mc:Fallback></mc:AlternateContent>'
    outer = (
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        f'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><mc:Choice Requires="w14">{inner}</mc:Choice>'
        '<mc:Fallback><w:color w:val="7030A0"/></mc:Fallback></mc:AlternateContent>'
    )
    data = f'<w:document xmlns:w="{W_URI}"><w:body><w:p><w:r><w:rPr>{outer}</w:rPr></w:r></w:p></w:body></w:document>'
    resolved, records, merged = mc_run_properties.resolve_bytes(data.encode())
    assert b'w:val="00B050"' in resolved and b"AlternateContent" not in resolved
    assert (len(records), merged) == (1, 0)


def test_two_elements_in_one_run_properties() -> None:
    """docx4j ``twoElementsInOneRunProperties``: the later wins."""
    c1 = ac("w14", '<w:color w:val="111111"/>', "")
    c2 = ac("w14", '<w:color w:val="222222"/>', "")
    pkg = MiniDocx.body(f"<w:p>{run(c1 + c2, 'x')}</w:p>").load()
    assert colour(first_run(paragraphs(pkg)[0]).r_pr.color) == "222222"


def test_branch_repeats_in_every_part() -> None:
    """docx4j ``branchRepeatsInEveryPart``: a property the branch gives twice, outside the main part: the later colour,
    the two ``w:rFonts`` merged (check 86's P5; ``reparts-w1`` S2, S4, D2, H2, L2), and a branch's ``w:rFonts`` merged
    over a plain one before it in a style."""
    branch = ac("w14", TWO_FONTS + TWO_COLOURS, '<w:color w:val="0070C0"/>')
    styles = (
        f'<w:docDefaults><w:rPrDefault><w:rPr>{branch}<w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>'
        f'<w:style w:type="character" w:styleId="CharBranch"><w:name w:val="CharBranch"/><w:rPr>{branch}</w:rPr></w:style>'
        f'<w:style w:type="paragraph" w:styleId="ParaBranch"><w:name w:val="ParaBranch"/><w:rPr>{branch}</w:rPr></w:style>'
        '<w:style w:type="character" w:styleId="PlainThenBranch"><w:name w:val="PlainThenBranch"/><w:rPr>'
        f'<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>{ac("w14", "<w:rFonts w:eastAsia=\"MS Mincho\"/>", "")}'
        "</w:rPr></w:style>"
    )
    header = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {NS}><w:p>{run(branch, "H2")}</w:p></w:hdr>'
    numbering = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering {NS}>'
        '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
        f'<w:lvlText w:val="%1."/><w:rPr>{branch}</w:rPr></w:lvl></w:abstractNum>'
        '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>'
    )
    pkg = (
        with_styles("<w:p><w:r><w:t>body</w:t></w:r></w:p>", styles)
        .part("header1.xml", *_HEADER, "rIdH", header)
        .part("numbering.xml", *_NUMBERING, "rIdN", numbering)
        .load()
    )

    def merged(where: str, r_fonts: Any) -> None:
        assert (r_fonts.ascii, r_fonts.h_ansi, r_fonts.east_asia) == ("Courier New", "Courier New", "MS Mincho"), where

    styles_part_ = pkg.main_document_part.style_definitions_part.contents
    defaults = styles_part_.doc_defaults.r_pr_default.r_pr
    merged("D2", defaults.r_fonts)
    assert colour(defaults.color) == "00B050"
    for style in styles_part_.style:
        if style.style_id in ("CharBranch", "ParaBranch"):
            merged(style.style_id, style.r_pr.r_fonts)
            assert colour(style.r_pr.color) == "00B050", style.style_id
        if style.style_id == "PlainThenBranch":
            merged("PlainThenBranch", style.r_pr.r_fonts)
    h2 = first_run(part_named(pkg, "/word/header1.xml").contents.content[0]).r_pr
    merged("H2", h2.r_fonts)
    assert colour(h2.color) == "00B050"
    l2 = part_named(pkg, "/word/numbering.xml").contents.abstract_num[0].lvl[0].r_pr
    merged("L2", l2.r_fonts)
    assert colour(l2.color) == "00B050"


def test_branch_repeats_in_tracked_originals() -> None:
    """docx4j ``branchRepeatsInTrackedOriginals``: once, as Word's save writes it, the later colour and the two
    ``w:rFonts`` merged (check 86's P6; ``reparts-w1`` T2 and T4)."""
    change = '<w:rPrChange w:id="{}" w:author="Probe" w:date="2026-12-20T00:00:00Z"><w:rPr>{}</w:rPr></w:rPrChange>'
    pkg = MiniDocx.body(
        f"<w:p>{run('<w:i/>' + change.format(1, ac('w14', TWO_COLOURS, '<w:color w:val=\"0070C0\"/>')), 'P6')}</w:p>"
        f"<w:p>{run('<w:i/>' + change.format(2, ac('w14', TWO_FONTS, '')), 'T2')}</w:p>"
        f"<w:p><w:pPr><w:rPr><w:i/>{change.format(3, ac('w14', TWO_FONTS + TWO_COLOURS, '<w:color w:val=\"0070C0\"/>'))}"
        "</w:rPr></w:pPr><w:r><w:t>T4</w:t></w:r></w:p>"
    ).load()
    pkg.main_document_part.contents
    root = etree.fromstring(entry(saved(pkg), "word/document.xml"))
    p6, t2, t4 = (etree.tostring(p).decode() for p in root.iter(f"{W}p"))
    once = 'w:ascii="Courier New" w:hAnsi="Courier New" w:eastAsia="MS Mincho"'
    assert p6.count("<w:color ") == 1 and '<w:color w:val="00B050"/>' in p6
    assert t2.count("<w:rFonts ") == 1 and _attributes(t2, "rFonts") == _attributes(f"<w:rFonts {once}/>", "rFonts")
    assert t4.count("<w:rFonts ") == 1 and t4.count("<w:color ") == 1
    assert _attributes(t4, "rFonts") == _attributes(f"<w:rFonts {once}/>", "rFonts") and 'w:val="00B050"' in t4
    assert "AlternateContent" not in p6 + t2 + t4


def _attributes(xml: str, local: str) -> dict[str, str]:
    found = re.search(rf"<w:{local} ([^>]*?)/>", xml)
    assert found is not None
    return dict(re.findall(r'(\S+)="([^"]*)"', found.group(1)))


def test_a_tracked_originals_own_repeats_are_merged_with_its_branch() -> None:
    """The departure from docx4j (CR-042 section 4.7): in a tracked original that held an element, the original's own
    items outside it are merged too, as Word reads them plainly (``reparts-w1`` T1, T3); docx4j leaves them."""
    change = (
        '<w:rPrChange w:id="1" w:author="Probe" w:date="2026-12-20T00:00:00Z"><w:rPr>'
        f'<w:color w:val="FF0000"/><w:color w:val="00B050"/>{ac("w14", "<w:b/>", "")}</w:rPr></w:rPrChange>'
    )
    pkg = MiniDocx.body(f"<w:p>{run('<w:i/>' + change, 'x')}</w:p>").load()
    original = first_run(paragraphs(pkg)[0]).r_pr.r_pr_change.r_pr
    assert [colour(c) for c in original.color] == ["00B050"]
    assert len(original.b) == 1


# ---------------------------------------------------------------------------
# Word's own emoji run (symex1)
# ---------------------------------------------------------------------------


def emoji_body() -> str:
    emoji = fonts("Segoe UI Emoji")
    return (
        f'<w:p xmlns:w16se="{W16SE}"><w:r><w:t xml:space="preserve">Smile </w:t></w:r><w:r><w:rPr>'
        f'<mc:AlternateContent><mc:Choice Requires="w16se">{emoji}</mc:Choice><mc:Fallback>{emoji}</mc:Fallback>'
        "</mc:AlternateContent></w:rPr>"
        '<mc:AlternateContent><mc:Choice Requires="w16se"><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F600"/>'
        "</mc:Choice><mc:Fallback><w:t>\U0001f600</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>"
    )


def test_words_emoji_run() -> None:
    """docx4j ``wordsEmojiRun``: the ``w:rPr``'s pair resolved, the run's own element kept whole."""
    pkg = MiniDocx.body(emoji_body()).load()
    r = find(paragraphs(pkg)[0], wml.R)[1]
    assert r.r_pr.r_fonts.ascii == "Segoe UI Emoji"
    assert any(type(item).__name__ == "AlternateContent" for item in r.content), "the run's own element is kept whole"
    # the text model reads no w16se:symEx (the Choice Word takes), so the emoji itself isn't in the text: not this CR's
    assert plain_text(extract(pkg)).startswith("Smile")


def test_an_emoji_document_loads_under_strict_and_an_edited_save_writes_the_plain_fonts() -> None:
    """Section 1's four failures gone: no skipped content, ``strict=True`` loads, an edited save is written."""
    data = MiniDocx.body(emoji_body()).save()
    strict = load(data, options=LoadOptions(strict=True))
    part = strict.main_document_part
    part.contents
    assert part.skipped == [] and part.warnings == []
    (record,) = part.resolved_alternate_content
    assert (record.container_name, record.level, record.index, record.promoted) == ("w:rPr", RUN_PROPERTIES, 0, 1)
    assert record.address == "w:document/w:body[0]/w:p[0]/w:r[1]/w:rPr"
    assert repr(record) == (
        'mc:AlternateContent at w:document/w:body[0]/w:p[0]/w:r[1]/w:rPr index 0: Choice Requires="w16se", 1 promoted'
    )
    assert type(record.element).__name__ == "AlternateContent" and record.branch is record.element.choice[0]
    body_of(strict).insert_paragraph("an edit")
    written = entry(saved(strict), "word/document.xml")
    root = etree.fromstring(written)
    run_properties = root.find(f"{W}body/{W}p/{W}r[2]/{W}rPr")
    assert [child.tag for child in run_properties] == [f"{W}rFonts"]
    assert run_properties[0].get(f"{W}ascii") == "Segoe UI Emoji"
    assert len(root.findall(f".//{MC}AlternateContent")) == 1, "the symEx element in content, kept"


def test_a_part_never_read_saves_its_source_bytes() -> None:
    """Section 4.4: a part never read is written byte for byte, the element kept, and so is one only the text model
    read (a private read, CR-002 section 6.1)."""
    data = MiniDocx.body(emoji_body()).save()
    source = entry(data, "word/document.xml")
    assert entry(saved(load(data)), "word/document.xml") == source
    pkg = load(data)
    plain_text(extract(pkg))
    assert entry(saved(pkg), "word/document.xml") == source


def test_a_save_is_the_source_resolved_and_canon_says_so() -> None:
    """Section 4.4: a save of a part read is its source as Word reads it; ``canon.compare(..., repaired=True)`` counts
    each element as ``mc-resolved`` and nothing else, ``normalise`` or not."""
    data = (FIXTURES / "mcvanish1" / "mv02-marks-styles.docx").read_bytes()
    for normalise in (True, False):
        pkg = load(data)
        pkg.unmarshal_all()
        out = saved(pkg, normalise=normalise)
        for name in ("word/document.xml", "word/styles.xml"):
            report = canon.compare(entry(data, name), entry(out, name), normalise=normalise, repaired=True)
            assert report.identical, (name, report.differences, report.diffs[:5])
            assert report.counts.get("mc-resolved") == {"word/document.xml": 2, "word/styles.xml": 4}[name]
            plain = canon.compare(entry(data, name), entry(out, name), normalise=normalise)
            assert not plain.identical, "without the pass, the element is a difference"


# ---------------------------------------------------------------------------
# what stays as it was
# ---------------------------------------------------------------------------


def test_the_fork_still_skips_the_element_so_nothing_reaches_it_silently() -> None:
    """Section 8's backstop, pinned (Q2 (a)): the model has no slot for the element in run properties, so a parse
    without the pass skips and reports it. A schema refresh that admitted it would fail here."""
    data = f'<w:document {NS}><w:body><w:p>{run(ac("w14", "<w:b/>", ""), "x")}</w:p></w:body></w:document>'.encode()
    report_parser = parser(lenient=True, skipped_report=True)
    report_parser.from_bytes(data, wml.Document)
    (item,) = report_parser.skipped.items
    assert item.qname == f"{MC}AlternateContent" and item.path.endswith(f"{W}rPr/{MC}AlternateContent")


@pytest.mark.parametrize("holder", ["w:pPr", "w:tblPr", "w:sectPr"])
def test_an_element_in_other_properties_is_skipped_as_before(holder: str) -> None:
    """Section 4.6: not measured, so not taken: the fork skips and reports it."""
    element = ac("w14", "<w:jc w:val=\"center\"/>" if holder == "w:pPr" else "", "")
    if holder == "w:pPr":
        body = f"<w:p><w:pPr>{element}</w:pPr><w:r><w:t>x</w:t></w:r></w:p>"
    elif holder == "w:tblPr":
        body = f'<w:tbl><w:tblPr>{element}</w:tblPr><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>'
    else:
        body = f"<w:p/><w:sectPr>{element}</w:sectPr>"
    pkg = MiniDocx.body(body).load()
    part = pkg.main_document_part
    part.contents
    assert [item.qname for item in part.skipped] == [f"{MC}AlternateContent"]
    assert part.resolved_alternate_content == []


def test_mce_preprocess_still_resolves_every_element_and_records_none() -> None:
    """Section 4.6: ``mce_preprocess=True`` already did all this; it records nothing."""
    pkg = load(MiniDocx.body(emoji_body()).save(), options=LoadOptions(mce_preprocess=True))
    part = pkg.main_document_part
    assert first_run(paragraphs(pkg)[0]) is not None
    assert part.skipped == [] and part.resolved_alternate_content == []
    assert b"AlternateContent" not in entry(saved(pkg), "word/document.xml")


def test_word_mode_records_a_block_level_element_and_one_in_run_properties() -> None:
    """``mc_load_mode="word"``'s records first, then the pass's, on one list; the text model reads it as before."""
    block = ac("w14", "<w:p><w:r><w:t>chosen</w:t></w:r></w:p>", "<w:p><w:r><w:t>fallback</w:t></w:r></w:p>")
    data = MiniDocx.body(block + f"<w:p>{run(ac('w14', '<w:b/>', ''), 'bold')}</w:p>").save()
    pkg = load(data, options=LoadOptions(mc_load_mode="word"))
    part = pkg.main_document_part
    part.contents
    assert [record.level for record in part.resolved_alternate_content] == ["block", RUN_PROPERTIES]
    assert plain_text(extract(pkg)) == "chosen\nbold\n"
    preserve = load(data)
    assert [record.level for record in (preserve.main_document_part.contents and preserve.main_document_part.resolved_alternate_content)] == [RUN_PROPERTIES]
    assert plain_text(extract(preserve)) == "chosen\nbold\n"


# ---------------------------------------------------------------------------
# the gate and its cost
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("xml", "opens"),
    [
        (b"<w:p><w:r><w:t>no element</w:t></w:r></w:p>", False),
        (b"<w:r><w:rPr><mc:AlternateContent/></w:rPr></w:r>", True),
        (b'<w:r><w:rPr><w:b/>\n  <w:color w:val="FF0000"/><mc:AlternateContent/></w:rPr></w:r>', True),
        (b"<w:r><w:rPr><w:b/><!-- a note --><?pi x?><mc:AlternateContent/></w:rPr></w:r>", True),
        (b"<w:r><w:rPr><x:rPr><w:b/></x:rPr><mc:AlternateContent/></w:rPr></w:r>", False),
        (b"<w:r><w:rPr><w:noProof/></w:rPr><mc:AlternateContent><mc:Choice/></mc:AlternateContent></w:r>", False),
        (b'<w:r w:rsidR="00A1"><mc:AlternateContent/></w:r>', False),
        (b"<w:r><w:rPr><w:noProof/></w:rPr><!-- </w:rPr> --><mc:AlternateContent/></w:r>", False),
        (b"<w:p><w:r><w:t>x</w:t></w:r><mc:AlternateContent/></w:p>", True),
        (b"<w:p>AlternateContent in text</w:p>", False),
        (b'<w:r><w:rPr><w:b w:val=">"/><mc:AlternateContent/></w:rPr></w:r>', True),
        (b"<w:rPr><mc:AlternateContent><mc:Choice><mc:AlternateContent/></mc:Choice></mc:AlternateContent></w:rPr>", True),
    ],
)
def test_the_gate(xml: bytes, opens: bool) -> None:
    """Yes where the element may stand in a ``w:rPr``; no only where its parent is plainly something else (a drawing's
    ``w:r``, after the run's own ``w:rPr``). An end tag of another name is a yes the pass then finds nothing for."""
    assert mc_run_properties.gate(xml) is opens


@pytest.mark.parametrize("sample", ["2010-glow-then-AlternateContent.docx", "DrawingML_GraphicData_wps.docx"])
def test_a_drawings_element_passes_the_gate_without_a_parse(sample: str) -> None:
    data = entry((SAMPLES / sample).read_bytes(), "word/document.xml")
    assert b"AlternateContent" in data
    assert not mc_run_properties.gate(data)
    assert mc_run_properties.resolve_bytes(data)[0] is data


def test_xml_not_well_formed_under_the_gate_is_refused_as_ever() -> None:
    from docx4j_py.openpackaging.exceptions import Docx4JException

    pkg = MiniDocx.body("").load()
    part = pkg.main_document_part
    part.set_bytes(f"<w:document {NS}><w:body><w:p><w:r><w:rPr><mc:AlternateContent></w:rPr></w:r></w:p>".encode())
    with pytest.raises(Docx4JException, match="Problem with part /word/document.xml"):
        part.contents


# ---------------------------------------------------------------------------
# Phase B: the fragment routes (Q5 (a))
# ---------------------------------------------------------------------------


def fragment_of_words_emoji_run() -> str:
    emoji = fonts("Segoe UI Emoji")
    return (
        f'<w:p xmlns:w="{W_URI}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        f'xmlns:w16se="{W16SE}"><w:r><w:rPr><mc:AlternateContent><mc:Choice Requires="w16se">{emoji}</mc:Choice>'
        f"<mc:Fallback>{emoji}</mc:Fallback></mc:AlternateContent><w:b/></w:rPr><w:t>pasted</w:t></w:r></w:p>"
    )


def test_insert_ooxml_resolves_the_element_as_a_load_does() -> None:
    """docx4j's review item 1 (``XmlUtils.unmarshal``): a fragment copied from a Word document holds Word's pair."""
    pkg = MiniDocx.body("<w:p><w:r><w:t>first</w:t></w:r></w:p>").load()
    body_of(pkg).insert_ooxml(fragment_of_words_emoji_run())
    pasted = paragraphs(pkg)[-1]
    r_pr = first_run(pasted).r_pr
    assert (r_pr.r_fonts.ascii, r_pr.b is not None) == ("Segoe UI Emoji", True)
    assert text_of(pasted) == "pasted"
    written = entry(saved(pkg), "word/document.xml")
    assert b"AlternateContent" not in written and b'w:ascii="Segoe UI Emoji"' in written


def test_insert_ooxml_reads_a_branch_and_a_repeat_in_a_fragment_as_word_does() -> None:
    """symex4 in a fragment: the later wins, a branch's ``w:rFonts`` merged over the plain one before it."""
    fragment = (
        f'<w:p xmlns:w="{W_URI}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:r><w:rPr>'
        f'<w:rFonts w:ascii="Courier New"/>{ac("w14", "<w:rFonts w:eastAsia=\"MS Mincho\"/>", "")}</w:rPr>'
        "<w:t>x</w:t></w:r></w:p>"
    )
    pkg = MiniDocx.body("<w:p/>").load()
    body_of(pkg).insert_ooxml(fragment)
    r_fonts = first_run(paragraphs(pkg)[-1]).r_pr.r_fonts
    assert (r_fonts.ascii, r_fonts.east_asia) == ("Courier New", "MS Mincho")


def test_insert_ooxml_refuses_a_value_the_merge_replaced_as_a_strict_load_does() -> None:
    """The fragment route refuses what its passes take out unless lenient (CR-030 Q4, CR-037 Q2): a plain ``w:vanish``
    replaced by the branch's, V5's shape, is listed by a load and refused by a strict one, and so here."""
    from docx4j_py.fragments import FragmentError

    fragment = (
        f'<w:p xmlns:w="{W_URI}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:r><w:rPr><w:vanish/>'
        f'{ac("w14", "<w:vanish w:val=\"0\"/>", "")}</w:rPr><w:t>x</w:t></w:r></w:p>'
    )
    pkg = MiniDocx.body("<w:p/>").load()
    with pytest.raises(FragmentError, match="skipped: TakenAsWord.*vanish"):
        body_of(pkg).insert_ooxml(fragment)


def test_wml_refuses_the_element() -> None:
    """Q5 (a): code's own fragment is strict, and the model has no place for the element (a departure from docx4j's
    D4, building it in code, which Word never needs)."""
    from docx4j_py.fragments import FragmentError
    from docx4j_py.fragments import wml as fragment

    with pytest.raises(FragmentError, match="AlternateContent"):
        fragment(fragment_of_words_emoji_run())
    lenient = fragment(fragment_of_words_emoji_run(), lenient=True)
    assert first_run(lenient).r_pr.r_fonts is None, "lenient: the element skipped, as any skipped content"
