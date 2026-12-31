"""CR-046: ``xsi:nil`` read as Word reads it, ignored on every element (WD REQ-324; docx4j CR-089 phase 9, ``5636c75d7``).

    .venv-fork/bin/python -m pytest tests/openpackaging/test_xsi_nil.py -q

The oracles are three Word rounds, each input beside Word's save (``tests/fixtures/xsi-nil/``): docx4j's ``cr089-nil1``
(``xsi:nil="true"`` on one element still holding its content, a marker in it: a ``w:p``, a ``w:r``, a block
``w:sdt``, a ``w:tbl``, a ``w:tr``, a ``w:tc``, a paragraph style, a comment, the ``w:hdr`` root), the portfolio's
``xsinil-w1`` (a ``w:t`` holding text, ``"true"``, ``"1"`` and ``"false"``) and docx4j's ``cr089-p9`` (Apache POI's
empty ``<w:t xsi:nil="true"/>``). Word read each as though the attribute weren't there, and its save wrote none
(docx4j CR-089 section 8, U19 and U20). docx4j's ``XsiNilTest`` and ``PdfNotLostTest.arXsiNilAsWordReadsIt`` are the
behaviour ported; what Word has not been seen to do (the values ``"0"``, ``" true "`` and ``"maybe"``, the main part's
root, the document properties, DrawingML) follows REQ-324's rule and is marked unmeasured.
"""

from __future__ import annotations

import hashlib
import io
import logging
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

import docx4j_py  # noqa: E402
from docx4j_py import load, runtime, wml  # noqa: E402
from docx4j_py.docx import Document  # noqa: E402
from docx4j_py.model.content.body import body_of  # noqa: E402
from docx4j_py.model.text import extract, plain_text  # noqa: E402
from docx4j_py.openpackaging import LoadOptions  # noqa: E402
from docx4j_py.openpackaging.parts.xml_part import XmlPart  # noqa: E402
from docx4j_py.runtime import (  # noqa: E402
    XSI_NIL,
    XSI_URI,
    UncheckedXmlParser,
    may_hold_xsi_nil,
    parser,
)
from tests.text.mini_docx import NS, MiniDocx  # noqa: E402

FIXTURES = ROOT / "tests" / "fixtures" / "xsi-nil"
W_URI = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_URI}}}"
XSI = f'xmlns:xsi="{XSI_URI}"'
_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

#: Each input, and the part holding its ``xsi:nil`` with how many it holds.
CASES: dict[str, tuple[str, int]] = {
    "cr089-nil1/n00-control": ("", 0),
    "cr089-nil1/n01-p": ("word/document.xml", 1),
    "cr089-nil1/n02-r": ("word/document.xml", 1),
    "cr089-nil1/n03-sdt": ("word/document.xml", 1),
    "cr089-nil1/n04-tbl": ("word/document.xml", 1),
    "cr089-nil1/n05-tr": ("word/document.xml", 1),
    "cr089-nil1/n06-tc": ("word/document.xml", 1),
    "cr089-nil1/n07-style": ("word/styles.xml", 1),
    "cr089-nil1/n08-comment": ("word/comments.xml", 1),
    "cr089-nil1/n09-hdr": ("word/header1.xml", 1),
    "xsinil-w1/xn0-control": ("", 0),
    "xsinil-w1/xn2-nil-text": ("word/document.xml", 2),
    "xsinil-w1/xn3-nil1-text": ("word/document.xml", 2),
    "xsinil-w1/xn4-nilfalse-text": ("word/document.xml", 2),
    "cr089-p9/r01-nil": ("word/document.xml", 2),
}

#: Word's save of each, the SHA-256 its job's ``result.json`` names (the bridge share's ``portfolio/<job>-a/``).
WORD_SAVES = {
    "cr089-nil1/n00-control": "2fb1ebacd8f275d3bf19fd60bd7f594d0f9b472ddfba62a37aef1aaf8fe12009",
    "cr089-nil1/n01-p": "98478d4417fc344761e4a1f58136377c46fa8cbfb468f47e238f2ff67c945e1e",
    "cr089-nil1/n02-r": "649f69849d05597f29d298bfcf195d87c860c3aa02efc8ef87eec6ddd2d52aac",
    "cr089-nil1/n03-sdt": "a58a1256eebeb0791d1d767369c09709e59eb9d964e75e2eef27c963d4527d3a",
    "cr089-nil1/n04-tbl": "7611eb4968874eeef4b5d6c5aa7264f4abd4d55ef0ad3fb35a90dd18a8fa9ffa",
    "cr089-nil1/n05-tr": "1430524b94bf1dce91de7774fc8b4cbd70362528e2be640400291e9cbe6ad14e",
    "cr089-nil1/n06-tc": "9cc698fa40229a7237e50c7538031caff4bb79e531785405789e1c6d0e74bdd9",
    "cr089-nil1/n07-style": "e6504544fdbdd2a3502ef20896a0f309c070078fa31d58cfc0765962cb97191b",
    "cr089-nil1/n08-comment": "d9b5ad31671d3e2860e3b5bfc6140cf4c675430ae618b8ac91b3416e567ab593",
    "cr089-nil1/n09-hdr": "34b923d7d94d98abf965c00bdc88530011a627056a6a287c5b6f518ed66121e7",
    "xsinil-w1/xn0-control": "b94d90a793bfe7e10035bd949322a7a4e464dda9d24e8f4db6307c07acedb01f",
    "xsinil-w1/xn2-nil-text": "da1db290c23e2e8a892ce0f1c369ecec0344075f07ddd57b68f7efb36ccc2e69",
    "xsinil-w1/xn3-nil1-text": "dfa55eb13467150b1c12a3b402ab5057392b0f69fd1e7447734ec9447543af19",
    "xsinil-w1/xn4-nilfalse-text": "749c7594409d0a1b75d3e4d77bf4425f31fb7bb9d1b9ac57dc5f7f814d929663",
    "cr089-p9/r01-nil": "1ea8bb9dd6ef9209d0b4858ff6533bab00471525c5d9261fa2b5522deb0d2d91",
}

#: cr089-nil1's markers, each prefixed with its case's label (``N04``): every one is in Word's PDF and save.
NIL1_MARKERS = (
    "FIRST", "PTEXT", "RBEFORE", "RTEXT", "RAFTER", "SDTTEXT", "TBLTEXT", "CELL12", "BETWEEN", "ROW1", "ROW1B",
    "TRTEXT", "ROW2B", "BETWEEN2", "CELL1", "TCTEXT", "STYLETEXT", "COMMENTED", "COMMENTTEXT", "HEADERTEXT", "LAST",
)  # fmt: skip

#: xsinil-w1's: the text of a nil ``w:t`` (``NILMID``, ``NILEND``) in every case but the control's empty one.
XN_MARKERS = ("BEFORE", "NILMID", "AFTER", "LINE2", "NILEND", "LINE3")


def source(case: str) -> Path:
    return FIXTURES / f"{case}.docx"


def word_save(case: str) -> Path:
    return FIXTURES / f"{case}.word.docx"


def entries(data: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return {name: z.read(name) for name in z.namelist()}


def saved(pkg: Any, **kwargs: Any) -> bytes:
    out = io.BytesIO()
    pkg.save(out, **kwargs)
    return out.getvalue()


def nils(xml: bytes) -> int:
    """How many elements carry ``xsi:nil``, parsed (never a grep over the bytes)."""
    return sum(1 for element in etree.fromstring(xml).iter() if isinstance(element.tag, str) and XSI_NIL in element.attrib)


def words_text(pkg: Any) -> str:
    """The text with every story Word's PDF and save hold a marker in: the body, the comments, the headers."""
    return plain_text(extract(pkg, comments=True, include="headers, footers"))


def read_every_part(pkg: Any) -> None:
    for part in pkg.parts.parts():
        if isinstance(part, XmlPart) and part.model_class is not None:
            part.contents


# ---------------------------------------------------------------------------
# the fixtures
# ---------------------------------------------------------------------------


def test_the_fixtures_are_the_rounds_files() -> None:
    """Each file is its round's, unedited: ``SHA1SUMS`` names every file, nothing else is there, and each of Word's
    saves is the bytes its job's ``result.json`` names."""
    sums = dict(line.split()[::-1] for line in (FIXTURES / "SHA1SUMS").read_text().splitlines() if line.strip())
    present = {str(path.relative_to(FIXTURES)) for path in FIXTURES.rglob("*") if path.is_file()}
    assert set(sums) == present - {"SHA1SUMS", "README.md"}
    for name, digest in sums.items():
        assert hashlib.sha1((FIXTURES / name).read_bytes()).hexdigest() == digest, name  # noqa: S324 - the manifest's
    assert {f"{case}.docx" for case in CASES} | {f"{case}.word.docx" for case in CASES} == set(sums)
    for case, digest in WORD_SAVES.items():
        assert hashlib.sha256(word_save(case).read_bytes()).hexdigest() == digest, case


@pytest.mark.parametrize("case", CASES)
def test_each_input_holds_the_attribute_where_the_round_put_it(case: str) -> None:
    """The shape this file tests: the ``xsi:nil`` count of every part, and none in Word's save."""
    where, count = CASES[case]
    for name, data in entries(source(case).read_bytes()).items():
        if name.endswith(".xml"):
            assert nils(data) == (count if name == where else 0), name
    assert all(nils(data) == 0 for name, data in entries(word_save(case).read_bytes()).items() if name.endswith(".xml"))


# ---------------------------------------------------------------------------
# section 5, each input: the load, the reading, the saves
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("case", CASES)
def test_every_part_reads_with_nothing_skipped_and_strict_reads_it_all(case: str) -> None:
    """Section 3's skips gone: no part skips anything or is unreadable (n09's ``Hdr``), and ``strict=True`` reads all."""
    pkg = load(source(case))
    read_every_part(pkg)
    assert pkg.skipped == []
    assert not any(getattr(part, "unreadable", None) for part in pkg.parts.parts())
    strict = load(source(case), options=LoadOptions(strict=True))
    read_every_part(strict)
    assert strict.skipped == []


@pytest.mark.parametrize("case", CASES)
def test_the_text_is_words_save_marker_for_marker(case: str) -> None:
    """Every marker Word's PDF and save hold is in the text model, under ``comments`` with the headers, and the whole
    text is Word's save's."""
    text = words_text(load(source(case)))
    assert text == words_text(load(word_save(case)))
    label = Path(case).name.split("-")[0].upper()
    if case.startswith("cr089-nil1/"):
        expected = [f"{label}_{marker}" for marker in NIL1_MARKERS]
    elif case.startswith("xsinil-w1/"):
        expected = [f"{label}_{marker}" for marker in XN_MARKERS if label != "XN0" or "NIL" not in marker]
    else:
        expected = ["BEFORE", "AFTER", "LINE2 ends with the empty run", "LINE3 r01"]
    # ROW1 is not ROW1B, CELL1 not CELL12 and BETWEEN not BETWEEN2; XN2_LINE2 runs into XN2_NILEND, as Word's does
    missing = [marker for marker in expected if not re.search(rf"{re.escape(marker)}(?![0-9]|B\b)", text)]
    assert not missing, (missing, text)


@pytest.mark.parametrize(
    "options", [LoadOptions(mce_preprocess=True), LoadOptions(mc_load_mode="word")], ids=["mce_preprocess", "word"]
)
@pytest.mark.parametrize("case", CASES)
def test_the_mc_routes_read_it_whole_too(case: str, options: LoadOptions) -> None:
    """docx4j's ``theMcPreprocessorRoute``: the passes that rewrite a part's bytes before the parse leave the attribute
    to it, so the part reads as by the default route."""
    pkg = load(source(case), options=options)
    read_every_part(pkg)
    assert pkg.skipped == []
    assert words_text(pkg) == words_text(load(word_save(case)))


@pytest.mark.parametrize("case", CASES)
def test_each_paragraphs_text_in_document_order_is_words_save(case: str) -> None:
    """The content API reads each element as Word's save holds it: every paragraph's text in document order, tables
    and controls descended into, each comment's and the header's."""
    ours, words = load(source(case)), load(word_save(case))
    assert [p.text for p in body_of(ours).paragraphs] == [p.text for p in body_of(words).paragraphs]
    assert [c.content for c in body_of(ours).get_comments()] == [c.content for c in body_of(words).get_comments()]
    if case.startswith("cr089-nil1/"):
        header = [p.text for p in Document(str(source(case))).sections[0].header.paragraphs]
        assert header == [p.text for p in Document(str(word_save(case))).sections[0].header.paragraphs]
        assert header == [f"{Path(case).name.split('-')[0].upper()}_HEADERTEXT the header"]


def edited(case: str) -> Any:
    """Phase B's edit: every part's contents read, a paragraph appended to the body."""
    pkg = load(source(case))
    read_every_part(pkg)
    body_of(pkg).insert_paragraph("CR046_ADDED")
    return pkg


@pytest.mark.parametrize("normalise", [True, False], ids=["normalise", "normalise=False"])
@pytest.mark.parametrize("case", CASES)
def test_an_edited_save_raises_nothing_and_writes_no_xsi_nil(case: str, normalise: bool) -> None:
    """D6: every part written anew, by the default save (its check on, as the suite has it) and under
    ``normalise=False``, writes no ``xsi:nil``; the gate has nothing lost to report."""
    pkg = edited(case)
    out = entries(saved(pkg, normalise=normalise))
    assert not pkg.last_save.lost and not pkg.last_save.dropped
    for name, data in out.items():
        if name.endswith(".xml"):
            assert nils(data) == 0, name
    assert b"CR046_ADDED" in out["word/document.xml"]
    again = load(saved(pkg, normalise=normalise))
    assert words_text(again).replace("CR046_ADDED\n", "") == words_text(load(word_save(case)))


@pytest.mark.parametrize("case", CASES)
def test_an_untouched_save_is_byte_for_byte(case: str) -> None:
    """D6: a part never read is copied, its ``xsi:nil`` with it, and so is one only the text model read (a private
    read)."""
    data = source(case).read_bytes()
    before = entries(data)
    untouched, private = load(data), load(data)
    words_text(private)
    for pkg in (untouched, private):
        after = entries(saved(pkg))
        for name, original in before.items():
            if name.startswith("word/") and name.endswith(".xml"):
                assert after[name] == original, name


@pytest.mark.parametrize("case", CASES)
def test_canon_counts_each_xsi_nil_as_read_as_word_whatever_the_flags(case: str) -> None:
    """D7: a save of every part, compared with its source, is identical, each ``xsi:nil`` counted ``read-as-word``,
    under ``normalise`` or not, ``repaired`` or not. ``xsinil-w1`` and ``r01`` spell their bold ``w:val="on"``,
    which a normalising save writes in Word's form, counted ``word-normal-form`` as any such value is."""
    data = source(case).read_bytes()
    where, count = CASES[case]
    for normalise in (True, False):
        pkg = load(data)
        pkg.unmarshal_all()
        out = entries(saved(pkg, normalise=normalise))
        for name, original in entries(data).items():
            if not (name.startswith("word/") and name.endswith(".xml")):
                continue
            for repaired in (False, True):
                main_part = repaired and name == "word/document.xml"
                report = canon.compare(original, out[name], normalise=normalise, repaired=repaired, main_part=main_part)
                assert report.identical, (name, normalise, repaired, report.differences, report.diffs[:5])
                assert report.counts.get("read-as-word", 0) == (count if name == where else 0), (name, report.counts)
                allowed = {"read-as-word", "word-normal-form"} if normalise else {"read-as-word"}
                assert set(report.counts) <= allowed, (name, normalise, repaired, report.counts)


def test_canon_still_sees_a_save_that_kept_the_attribute() -> None:
    """D7's other half: only the source's ``xsi:nil`` is taken out, so one a save wrote is ``attribute-added``."""
    nil = f'<w:document xmlns:w="{W_URI}" {XSI}><w:body><w:p xsi:nil="true"/></w:body></w:document>'.encode()
    plain = f'<w:document xmlns:w="{W_URI}"><w:body><w:p/></w:body></w:document>'.encode()
    for flags in ({}, {"normalise": True}, {"repaired": True}, {"repaired": True, "main_part": True}):
        assert canon.compare(nil, plain, **flags).counts == {"read-as-word": 1}
        kept = canon.compare(nil, nil, **flags)
        assert kept.counts == {"read-as-word": 1, "attribute-added": 1} and not kept.identical


# ---------------------------------------------------------------------------
# D9: the readers after
# ---------------------------------------------------------------------------


def test_n07s_paragraph_has_its_style() -> None:
    """The style Word read (bold, red, 20 pt), where the skip left the paragraph unstyled."""
    pkg = load(source("cr089-nil1/n07-style"))
    paragraph = next(p for p in body_of(pkg).paragraphs if "STYLETEXT" in p.text)
    assert (paragraph.font.bold, paragraph.font.size, paragraph.font.color) == (True, 20.0, "#FF0000")
    styles = pkg.main_document_part.style_definitions_part.contents
    assert [s.style_id for s in styles.style] == ["Normal", "NilStyle"]


def test_n08s_comment_and_n09s_header_are_read() -> None:
    comments = body_of(load(source("cr089-nil1/n08-comment"))).get_comments()
    assert [c.content for c in comments] == ["N08_COMMENTTEXT the comment"]
    header = Document(str(source("cr089-nil1/n09-hdr"))).sections[0].header
    assert [p.text for p in header.paragraphs] == ["N09_HEADERTEXT the header"]


def test_n04s_table_is_in_the_outline() -> None:
    outline = body_of(load(source("cr089-nil1/n04-tbl"))).outline()
    tables = [entry for entry in outline.entries if entry.kind == "table"]
    assert len(tables) == 3
    assert tables[0].text == "N04_TBLTEXT a table | N04_CELL12"


def test_pois_empty_nil_text_is_an_empty_text_written_empty() -> None:
    """U19, AR: ``<w:t xsi:nil="true"/>`` reads as ``<w:t/>`` does (xn0's control), an empty text, not None and not
    gone, and an edited save writes it ``<w:t/>``."""

    def empty_texts(pkg: Any) -> list[Any]:
        paragraphs = [p for p in pkg.main_document_part.contents.body.content if isinstance(p, wml.P)]
        runs = [r for p in paragraphs[:2] for r in p.content if isinstance(r, wml.R)]
        return [item for r in runs if r.r_pr is not None for item in r.content]

    nil, control = load(source("cr089-p9/r01-nil")), load(source("xsinil-w1/xn0-control"))
    assert [type(t).__name__ for t in empty_texts(nil)] == ["RT", "RT"]
    assert [t.value for t in empty_texts(nil)] == [t.value for t in empty_texts(control)]
    assert all(t.value in ("", None) and t.space is None for t in empty_texts(nil))
    nil.main_document_part.contents.body.content.append(wml.P())
    written = etree.fromstring(entries(saved(nil))["word/document.xml"])
    texts = [t for t in written.iter(f"{W}t") if not (t.text or "").strip()]
    assert len(texts) == 2 and all(not t.attrib and not len(t) and not t.text for t in texts)


def test_nothing_is_reported_or_logged(caplog: pytest.LogCaptureFixture) -> None:
    """D8, Q3 (a): no warning on the package, its parts or the text, and nothing logged about the attribute."""
    with caplog.at_level(logging.DEBUG):
        for case in ("cr089-nil1/n01-p", "cr089-nil1/n09-hdr", "xsinil-w1/xn2-nil-text"):
            pkg = load(source(case))
            read_every_part(pkg)
            assert pkg.warnings == []
            result = extract(pkg, comments=True, include="headers, footers")
            assert not any("nil" in str(warning).lower() for warning in result.warnings)
    assert not any("nil" in record.getMessage().lower() or "skipped" in record.getMessage().lower() for record in caplog.records)


# ---------------------------------------------------------------------------
# D2: every value
# ---------------------------------------------------------------------------

#: Word's round measured these (xsinil-w1); the rest follow REQ-324's rule, unmeasured.
MEASURED = ("true", "1", "false")


@pytest.mark.parametrize(
    "value", [*MEASURED, *(pytest.param(v, id=f"{v.strip() or v}-unmeasured") for v in ("0", " true ", "maybe"))]
)
def test_every_value_reads_whole(value: str) -> None:
    """D2: a ``w:t`` holding text reads whole whatever its ``xsi:nil`` holds, and a save writes no ``xsi:nil``."""
    body = f'<w:p><w:r><w:t {XSI} xsi:nil="{value}">held</w:t></w:r></w:p>'
    pkg = MiniDocx.body(body).load()
    read_every_part(pkg)
    assert pkg.skipped == []
    assert plain_text(extract(pkg)) == "held\n"
    pkg.main_document_part.contents.body.content.append(wml.P())
    assert nils(entries(saved(pkg))["word/document.xml"]) == 0


def test_any_prefix() -> None:
    """D2: matched by expanded name, so a prefix other than ``xsi`` is hidden too."""
    body = '<w:p xmlns:i="http://www.w3.org/2001/XMLSchema-instance" i:nil="true"><w:r><w:t>prefixed</w:t></w:r></w:p>'
    pkg = MiniDocx.body(body).load()
    assert plain_text(extract(pkg)) == "prefixed\n"
    assert pkg.skipped == []


# ---------------------------------------------------------------------------
# D3 and D4: every typed parse, and only those
# ---------------------------------------------------------------------------


def test_a_fragment_reads_whole() -> None:
    """Q2 (a): ``wml(...)``, strict, reads a nil element as a part's parse does (a departure from docx4j, whose
    ``XmlUtils.unmarshalString`` doesn't filter)."""
    from docx4j_py.fragments import wml as fragment

    p = fragment(f'<w:p xmlns:w="{W_URI}" {XSI} xsi:nil="true"><w:r xsi:nil="1"><w:t xsi:nil="true">frag</w:t></w:r></w:p>')
    assert isinstance(p, wml.P)
    assert p.content[0].content[0].value == "frag"


def test_insert_ooxml_inserts_a_nil_element_whole() -> None:
    pkg = MiniDocx.body("<w:p/>").load()
    body_of(pkg).insert_ooxml(
        f'<w:tbl xmlns:w="{W_URI}" {XSI} xsi:nil="true"><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    )
    assert [t.text for t in body_of(pkg).tables] == ["cell"]
    assert nils(entries(saved(pkg))["word/document.xml"]) == 0


def test_a_typed_branch_child_reads_whole() -> None:
    """A nil ``w:r`` in an ``mc:Choice`` is bound as the run it is (CR-012 Phase B), and Word's branch is read."""
    body = (
        f'<w:p {XSI}><mc:AlternateContent><mc:Choice Requires="w14"><w:r xsi:nil="true"><w:t>chosen</w:t></w:r>'
        "</mc:Choice><mc:Fallback><w:r><w:t>fallback</w:t></w:r></mc:Fallback></mc:AlternateContent></w:p>"
    )
    pkg = MiniDocx.body(body).load()
    alternate = pkg.main_document_part.contents.body.content[0].content[0]
    assert [type(child) for child in alternate.choice[0].any_element] == [wml.R]
    assert pkg.skipped == []
    assert plain_text(extract(pkg)) == "chosen\n"


def test_the_repair_passes_reparse_hides_it_too() -> None:
    """CR-030's reparse goes through the same parser: a nil paragraph holding a ``w:br`` outside a run is read whole and
    repaired."""
    pkg = MiniDocx.body(f'<w:p {XSI} xsi:nil="true"><w:br/><w:r><w:t>after</w:t></w:r></w:p>').load()
    read_every_part(pkg)
    assert pkg.skipped == []
    assert [type(w).__name__ for w in pkg.warnings] == ["BrOutsideRun"]
    assert plain_text(extract(pkg)) == "\nafter\n"


def test_the_main_parts_root_reads_whole() -> None:
    """Unmeasured (D3): a nil ``w:document`` root, where the fork made no object and the part was unreadable."""
    mini = MiniDocx.body("")
    mini.parts["word/document.xml"] = (
        f'{_DECLARATION}<w:document {NS} {XSI} xsi:nil="true"><w:body><w:p><w:r><w:t>root</w:t></w:r></w:p>'
        "</w:body></w:document>"
    ).encode()
    pkg = mini.load()
    assert plain_text(extract(pkg)) == "root\n"
    load(mini.save(), options=LoadOptions(strict=True)).main_document_part.contents


def test_a_core_property_reads_whole() -> None:
    """Unmeasured (D3): ``docProps/core.xml`` is a typed parse too, so a nil ``dc:title`` keeps its title."""
    core = (
        f'{_DECLARATION}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        f'xmlns:dc="http://purl.org/dc/elements/1.1/" {XSI}><dc:title xsi:nil="true">The title</dc:title>'
        "</cp:coreProperties>"
    )
    mini = MiniDocx.body("<w:p/>").package_part(
        "docProps/core.xml",
        "application/vnd.openxmlformats-package.core-properties+xml",
        "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
        "rId2",
        core,
    )
    pkg = mini.load()
    part = next(p for p in pkg.parts.parts() if str(p.part_name) == "/docProps/core.xml")
    assert part.contents.title.any_element.text == "The title"
    assert part.skipped == []


def test_a_part_held_as_an_lxml_tree_keeps_the_attribute() -> None:
    """D4: a ``DefaultXmlPart`` and a custom XML data part aren't typed parses; their ``xsi:nil`` stays, in the tree
    and in a save."""
    custom = f'<?xml version="1.0"?><x:root xmlns:x="urn:x" {XSI}><x:v xsi:nil="true">v</x:v></x:root>'
    mini = MiniDocx.body("<w:p/>").part("other.xml", "application/vnd.example+xml", "urn:example:rel", "rIdX", custom)
    mini.entry("customXml/item1.xml", None, custom)
    mini.relationship(
        "rIdC", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml", "../customXml/item1.xml"
    )
    pkg = mini.load()
    pkg.unmarshal_all()
    for name in ("/word/other.xml", "/customXml/item1.xml"):
        part = next(p for p in pkg.parts.parts() if str(p.part_name) == name)
        assert type(part).__name__ in ("DefaultXmlPart", "CustomXmlDataStoragePart")
        assert nils(etree.tostring(part.tree)) == 1
    out = entries(saved(pkg))
    assert nils(out["word/other.xml"]) == 1 and nils(out["customXml/item1.xml"]) == 1


# ---------------------------------------------------------------------------
# D1: the gate
# ---------------------------------------------------------------------------


def _symbols_main_part() -> bytes:
    with zipfile.ZipFile(ROOT / "samples" / "Symbols.docx") as z:
        return z.read("word/document.xml")


def test_the_gate() -> None:
    """D1: two substring tests on the source's bytes; whatever they can't read opens it."""
    assert may_hold_xsi_nil(io.BytesIO(_symbols_main_part())) is False
    assert may_hold_xsi_nil(io.BytesIO(f"<w:p xmlns:w='{W_URI}'/>".encode())) is False
    assert may_hold_xsi_nil(io.BytesIO(f"<a {XSI}/>".encode())) is True
    assert may_hold_xsi_nil(io.BytesIO(b"<a b='&#45;'/>")) is True, "a character reference could spell the URI"
    assert may_hold_xsi_nil(io.BytesIO("<a/>".encode("utf-16"))) is True, "a UTF-16 byte order mark"
    assert may_hold_xsi_nil(io.BytesIO("<a/>".encode("utf-16-le"))) is True, "UTF-16 without one"
    assert may_hold_xsi_nil(str(ROOT / "samples" / "Symbols.docx")) is True, "not a BytesIO"


@pytest.fixture
def hiding_calls(monkeypatch: pytest.MonkeyPatch) -> list[str]:
    """Every element the hiding ``start`` sees, by name."""
    calls: list[str] = []
    hide = UncheckedXmlParser._start_hiding_xsi_nil

    def spy(self: Any, clazz: Any, queue: Any, objects: Any, qname: str, attrs: Any, ns_map: Any) -> None:
        calls.append(qname)
        hide(self, clazz, queue, objects, qname, attrs, ns_map)

    monkeypatch.setattr(UncheckedXmlParser, "_start_hiding_xsi_nil", spy)
    return calls


def test_a_part_with_no_xsi_namespace_is_not_filtered(hiding_calls: list[str]) -> None:
    """A part from Word pays the gate and nothing per element; the parser's ``start`` is its class's after."""
    xml_parser = parser()
    document = xml_parser.from_bytes(_symbols_main_part(), wml.Document)
    assert document.body is not None
    assert hiding_calls == []
    assert "start" not in vars(xml_parser)


def test_a_part_with_the_namespace_is_filtered_for_that_parse_alone(hiding_calls: list[str]) -> None:
    xml_parser = parser()
    data = f'<w:p xmlns:w="{W_URI}" {XSI} xsi:nil="true"><w:r><w:t>x</w:t></w:r></w:p>'.encode()
    assert xml_parser.from_bytes(data, wml.P).content[0].content[0].value == "x"
    assert hiding_calls == [f"{W}p", f"{W}r", f"{W}t"]
    assert "start" not in vars(xml_parser)
    with pytest.raises(Exception):  # noqa: B017, PT011 - the fork's own error; only the cleanup matters here
        xml_parser.from_bytes(f'<w:p xmlns:w="{W_URI}" {XSI}><w:r>'.encode(), wml.P)
    assert "start" not in vars(xml_parser), "gone when the parse raises too"


def test_a_utf16_part_is_filtered() -> None:
    """D1: a part the substring tests can't read is filtered unconditionally."""
    xml = f'<?xml version="1.0" encoding="UTF-16"?><w:p xmlns:w="{W_URI}" {XSI} xsi:nil="true"><w:r><w:t>wide</w:t></w:r></w:p>'
    p = parser().from_bytes(xml.encode("utf-16"), wml.P)
    assert p.content[0].content[0].value == "wide"
    mini = MiniDocx.body("")
    mini.parts["word/document.xml"] = (
        f'<?xml version="1.0" encoding="UTF-16" standalone="yes"?><w:document {NS} {XSI}><w:body>'
        '<w:p xsi:nil="true"><w:r><w:t>wide</w:t></w:r></w:p></w:body></w:document>'
    ).encode("utf-16")
    pkg = mini.load()
    assert plain_text(extract(pkg)) == "wide\n"
    assert pkg.skipped == []


def test_a_namespace_spelled_with_character_references_is_filtered() -> None:
    """The gate's second test: ``&#45;`` is the hyphen, so the URI never appears as written."""
    spelled = XSI_URI.replace("-", "&#45;")
    xml = f'<w:p xmlns:w="{W_URI}" xmlns:xsi="{spelled}" xsi:nil="true"><w:r><w:t>refs</w:t></w:r></w:p>'
    assert XSI_URI.encode() not in xml.encode()
    assert parser().from_bytes(xml.encode(), wml.P).content[0].content[0].value == "refs"


# ---------------------------------------------------------------------------
# D5: nothing in the model is nillable
# ---------------------------------------------------------------------------


def test_nothing_in_the_model_or_the_schema_copy_is_nillable() -> None:
    """D5: hiding the attribute changes no binding the model meant. A schema refresh that brings a nillable element
    fails here, so that its reading under CR-046 (bound as a value, as Word reads it) is decided, not inherited."""
    declared = re.compile(r'"nillable"\s*:\s*True|\bnillable\s*=\s*True')
    modules = list(Path(docx4j_py.__file__).parent.rglob("*.py"))  # the installed wheel's, in its own check
    found = [
        str(path)
        for path in modules
        if declared.search(path.read_text(encoding="utf-8"))
    ]
    assert len(modules) > 300 and found == []
    schemas = [
        str(path.relative_to(ROOT))
        for path in (ROOT / "schemas").rglob("*.xsd")
        if re.search(r'nillable\s*=\s*["\']true', path.read_text(encoding="utf-8", errors="replace"))
    ]
    assert schemas == []
    meta = runtime.context().build(wml.RT)
    assert not meta.nillable and not any(var.nillable for var in meta.get_all_vars())
