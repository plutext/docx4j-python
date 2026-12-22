"""A relationships part not well formed, read as far as its error under ``repair="word"``: CR-033 Phase D (D6).

Word repairs such a part and keeps every ``Relationship`` before the break (WD 0.76 (3)): docx4j's broken-part family,
``tests/fixtures/broken-part/`` (copied at ``6e6483a0f``), whose ``broken-part-document-rels.docx`` cuts
``word/_rels/document.xml.rels`` after its third relationship and ``broken-part-package-rels.docx`` cuts ``_rels/.rels``
after its first. Word 365 read the styles, numbering and settings of the first and the main part of the second, the
parts only a lost relationship named as absent (``-word365.docx``, ``-word365-utf8.txt``; rows 119 and 120 of
``expected-tokens.tsv``, and ``expected-findings.tsv``).

Under ``LoadOptions(repair="word")`` or ``"all"`` this package reads the same prefix, records one
``RelationshipsCut`` (``part.not_read``, ``detail`` the count kept), and a save writes the prefix and none of the parts
the lost relationships named, its ``[Content_Types].xml`` declaring none of them. The default refuses the load, as
CR-031 D5 has it, the message naming the option. ``_rels/.rels`` cut before its main relationship is refused at every
value, with the part's own parse error, as docx4j refuses it. The save's gate doesn't see the repair: it is the
caller's, chosen at the load (CR-033 section 4.3).

**The property fields are CR-034's** (Phase A, 2026-11-10): over ``broken-part-package-rels.docx`` under ``fields:
update`` the properties parts only a lost relationship named are absent, and each field reads as Word's save has it, an
empty title and company and "Error! Unknown document property name." for the custom one, with no warning, a part that
isn't in the package being no part that couldn't be read
(:func:`test_the_property_fields_read_as_word_reads_them_over_the_lost_parts`). Until Phase A they kept their cached
results.
"""

from __future__ import annotations

import functools
import hashlib
import io
import logging
import sys
import zipfile
from pathlib import Path
from typing import Any

import pytest
from lxml import etree

from docx4j_py import load
from docx4j_py.model.text import TextOptions, TextWarning, extract, plain_text
from docx4j_py.openpackaging import LoadOptions, RelationshipsCut
from docx4j_py.openpackaging.exceptions import Docx4JException
from docx4j_py.openpackaging.parts.xml_part import syntax_error_of

# the conformance harness and its adapter, beside docx4j's text-extraction suite
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "text"))

from adapter import options as scenario_options
from conformance import CheckFailed, table, verify

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures" / "broken-part"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
DOCUMENT_RELS = "/word/_rels/document.xml.rels"
PACKAGE_RELS = "/_rels/.rels"
WORD = LoadOptions(repair="word")
VIEWS = ("accepted", "original", "markup")

#: Each file, the relationships part cut, how many relationships it keeps, lxml's reason, and the parts only a lost
#: relationship named.
CUT = {
    "broken-part-document-rels.docx": (
        DOCUMENT_RELS,
        3,
        "Premature end of data in tag Relationships line 2, line 2, column 476",
        ("/word/comments.xml", "/word/commentsExtended.xml"),
    ),
    "broken-part-package-rels.docx": (
        PACKAGE_RELS,
        1,
        "Premature end of data in tag Relationships line 2, line 2, column 227",
        ("/docProps/core.xml", "/docProps/app.xml", "/docProps/custom.xml"),
    ),
}


def source(name: str) -> bytes:
    return (FIXTURES / name).read_bytes()


def _unzip(data: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return {name: z.read(name) for name in z.namelist()}


def _zip(entries: dict[str, bytes]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in entries.items():
            z.writestr(name, data)
    return out.getvalue()


def _saved(package: Any) -> dict[str, bytes]:
    out = io.BytesIO()
    package.save(out)
    return _unzip(out.getvalue())


def _relationships(data: bytes) -> list[tuple[str | None, str | None, str | None]]:
    root = etree.fromstring(data)
    assert root.tag == f"{{{REL}}}Relationships"
    return [(r.get("Id"), r.get("Type"), r.get("Target")) for r in root]


def _overrides(data: bytes) -> set[str]:
    return {o.get("PartName") for o in etree.fromstring(data) if o.tag == f"{{{CT}}}Override"}


def _intact(entry: str, change: Any) -> bytes:
    """The intact twin with one entry changed."""
    entries = _unzip(source("broken-part-intact.docx"))
    entries[entry] = change(entries[entry])
    return _zip(entries)


@functools.cache
def _package(name: str) -> Any:
    """A fixture loaded under ``repair="word"``, once: the readings below never change it."""
    return load(source(name), options=WORD)


# ---------------------------------------------------------------------------
# the copy, and the oracle
# ---------------------------------------------------------------------------


def test_the_copy_is_docx4js() -> None:
    """63 files, each to ``SHA1SUMS`` (docx4j's at ``6e6483a0f``, its README as ``docx4j-README.md``); our README is not among them."""
    listed = dict(reversed(line.split(maxsplit=1)) for line in (FIXTURES / "SHA1SUMS").read_text().splitlines())
    on_disk = {p.relative_to(FIXTURES).as_posix() for p in FIXTURES.rglob("*") if p.is_file()}
    assert set(listed) == on_disk - {"SHA1SUMS", "README.md"}
    assert len(listed) == 63
    for name, digest in listed.items():
        assert hashlib.sha1((FIXTURES / name).read_bytes()).hexdigest() == digest, name


def test_word_s_saves_hold_the_prefix() -> None:
    """The oracle: each cut part's whole relationships are in Word's repaired save, and the lost ones' parts are not
    read: the comments are two empty comments, the properties absent (Word's own core and app parts, no custom)."""
    intact = _unzip(source("broken-part-intact.docx"))
    for name, (part_name, kept, _reason, _lost) in CUT.items():
        entry = part_name.removeprefix("/")
        cut = _relationships(intact[entry])[:kept]
        word = _relationships(_unzip(source(name.replace(".docx", "-word365.docx")))[entry])
        assert {(t, target) for _i, t, target in cut} <= {(t, target) for _i, t, target in word}
    word = _unzip(source("broken-part-document-rels-word365.docx"))
    comments = etree.fromstring(word["word/comments.xml"]).findall(f"{{{W}}}comment")
    assert len(comments) == 2 and all("".join(c.itertext()) == "" for c in comments)
    word = _unzip(source("broken-part-package-rels-word365.docx"))
    assert "docProps/custom.xml" not in word
    assert b"META_CORE_TITLE" not in word["docProps/core.xml"] and b"META_APP_COMPANY" not in word["docProps/app.xml"]
    text = (FIXTURES / "broken-part-package-rels-word365-utf8.txt").read_text(encoding="utf-8-sig").splitlines()
    assert ["title: ", "company: ", "custom: Error! Unknown document property name."] == text[12:15]


# ---------------------------------------------------------------------------
# the load, at each repair value
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("strict", [False, True], ids=["lenient", "strict"])
@pytest.mark.parametrize("name", CUT)
def test_the_default_refuses_it_naming_the_part_and_the_option(name: str, strict: bool) -> None:
    """CR-031 D5's refusal stands at ``refuse``, lxml's error the deepest cause."""
    part_name, _kept, reason, _lost = CUT[name]
    with pytest.raises(Docx4JException) as raised:
        load(source(name), options=LoadOptions(strict=strict))
    assert str(raised.value) == (
        f"Problem with part {part_name}: {reason}. "
        'LoadOptions(repair="word") reads the relationships before the error, as Word\'s repair does'
    )
    assert syntax_error_of(raised.value) is not None


@pytest.mark.parametrize("repair", ["word", "all"])
@pytest.mark.parametrize("name", CUT)
def test_under_word_s_repair_the_prefix_is_read_and_said_once(name: str, repair: str, caplog: pytest.LogCaptureFixture) -> None:
    part_name, kept, reason, lost = CUT[name]
    with caplog.at_level(logging.WARNING, logger="docx4j_py.openpackaging"):
        package = load(source(name), options=LoadOptions(repair=repair))
    assert package.warnings == [RelationshipsCut(part_name, kept, reason)]
    assert [r.getMessage() for r in caplog.records if "not well formed" in r.getMessage()] == [
        (
            f"{part_name} is not well formed ({reason}): {kept} relationship{'' if kept == 1 else 's'} read before the "
            "error, as Word's repair reads them (REQ-207)"
        )
    ]
    assert package.skipped == []
    for absent in lost:
        assert package.get_part(absent) is None, absent
    result = extract(package)
    assert [(w.kind, w.selector, w.detail) for w in result.warnings] == [(TextWarning.PART_NOT_READ, part_name, kept)]
    assert result.metadata["repaired"] == "word"


def test_strict_doesn_t_refuse_it_under_the_option() -> None:
    package = load(source("broken-part-document-rels.docx"), options=LoadOptions(strict=True, repair="word"))
    main = package.main_document_part
    assert main.style_definitions_part is not None and main.comments_part is None


def test_the_document_rels_cut_keeps_styles_numbering_and_settings_and_no_comments() -> None:
    """Rows 119's reading: rId5 to rId7 kept; the comments read as absent, their references as nothing."""
    package = _package("broken-part-document-rels.docx")
    main = package.main_document_part
    assert [r.id for r in main.relationships_part.list] == ["rId5", "rId6", "rId7"]
    assert main.style_definitions_part is not None and main.numbering_definitions_part is not None
    assert main.document_settings_part is not None
    assert main.comments_part is None
    markup = plain_text(extract(package, TextOptions(view="markup")))
    assert "commented text\n" in markup and "COMMENT_TEXT_A" not in markup and "COMMENT_REPLY_B" not in markup


def test_the_package_rels_cut_keeps_the_main_part_and_no_properties() -> None:
    package = _package("broken-part-package-rels.docx")
    assert [r.id for r in package.relationships_part.list] == ["rId1"]
    assert package.main_document_part is not None
    assert package.doc_props_core_part is None and package.doc_props_extended_part is None
    assert package.doc_props_custom_part is None
    metadata = extract(package, TextOptions(metadata=True)).metadata
    assert not ({"META_CORE_TITLE", "META_APP_COMPANY", "META_CUSTOM_VALUE"} & set(map(str, _values(metadata))))


def _values(value: Any) -> list[Any]:
    if isinstance(value, dict):
        return [v for item in value.values() for v in _values(item)]
    return [value]


def test_the_property_fields_read_as_word_reads_them_over_the_lost_parts() -> None:
    """Word's three lines, ``title: ``, ``company: `` and ``custom: Error! Unknown document property name.`` (row 120's
    ``defect (e)``, CR-034 Phase A): a property field over a part read as absent reads as over a part removed, and
    nothing is said of the parts beyond the relationships part's cut. Until Phase A each kept its cached result."""
    package = _package("broken-part-package-rels.docx")
    result = extract(package, scenario_options("accepted", "profile: word-text; list_labels: true; fields: update"))
    word = (FIXTURES / "broken-part-package-rels-word365-utf8.txt").read_text(encoding="utf-8-sig").splitlines()
    assert ["title: ", "company: ", "custom: Error! Unknown document property name."] == word[12:15]
    assert plain_text(result).splitlines()[12:15] == word[12:15]
    assert [(w.kind, w.selector) for w in result.warnings] == [(TextWarning.PART_NOT_READ, PACKAGE_RELS)]


# ---------------------------------------------------------------------------
# docx4j's rows 119 and 120
# ---------------------------------------------------------------------------

TOKENS = table(FIXTURES / "expected-tokens.tsv")
SUITE = tuple(row["token"] for row in TOKENS)
ROWS = [row for row in TOKENS if row["case"] in ("119", "120")]

_CR029 = "w:caps by the run's language and by a style, and small_caps (REQ-607): CR-029"

#: The checks of rows 119 and 120 this package doesn't meet yet, by (case, token, view, scenario), each with the CR
#: that moves it; every other check passes. Row 120's twelve property-field checks (``defect (e)``) pended on CR-034
#: Phase A until 2026-11-10, and are checked since.
PENDING = {
    **{
        ("119", token, view, scenario): _CR029
        for token in ("ISTANBUL_THEME", "CAPS_BY_STYLE", "caps_by_style")
        for view in VIEWS
        for scenario in ("default", "option")
    },
    **{
        ("119", token, view, "option"): _CR029
        for token in ("SMALL_CAPS_BY_STYLE", "small_caps_by_style")
        for view in VIEWS
    },
}


@functools.cache
def _text(name: str, view: str, scenario: str) -> str:
    return plain_text(extract(_package(name), scenario_options(view, scenario)))


def test_rows_119_and_120_read_as_word_read_them_but_the_pending() -> None:
    """Each token in each view, under the default and the row's option, as docx4j's harness checks it: 168 checks,
    every one as Word read the file but :data:`PENDING`'s 24, each the CR-029 reading (row 120's twelve CR-034 ones
    checked since its Phase A)."""
    assert len(ROWS) == 28
    failed = {}
    for row in ROWS:
        for view in VIEWS:
            for scenario, column in (("default", view), (row["option"], "with_option")):
                try:
                    verify(_text(row["fixture"], view, scenario), row["token"], row[column], SUITE)
                except CheckFailed as error:
                    key = (row["case"], row["token"], view, "default" if scenario == "default" else "option")
                    failed[key] = str(error)
    assert len(PENDING) == 24
    assert failed.keys() == PENDING.keys()


@pytest.mark.parametrize("view", VIEWS)
def test_the_findings_rows_hold(view: str) -> None:
    """``expected-findings.tsv``'s rows 119 and 120: one ``part.not_read``, the relationships part, in every view."""
    rows = [row for row in table(FIXTURES / "expected-findings.tsv") if row["case"] in ("119", "120")]
    assert len(rows) == 2
    for row in rows:
        result = extract(_package(row["fixture"]), scenario_options(view, row["scenario"]))
        found = [w for w in result.warnings if (w.kind, w.selector) == (row["kind"], row["selector"])]
        assert len(found) == int(row["expected"])


# ---------------------------------------------------------------------------
# the save
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("repair", ["word", "all"])
@pytest.mark.parametrize("name", CUT)
def test_a_save_writes_the_prefix_and_none_of_the_lost_parts(name: str, repair: str) -> None:
    """The relationships kept, in the relationships namespace; no part only a lost one named, and no ``Override``
    declaring one; and the save reloads under the default with nothing said."""
    part_name, kept, _reason, lost = CUT[name]
    entry = part_name.removeprefix("/")
    saved = _saved(load(source(name), options=LoadOptions(repair=repair)))
    intact = _unzip(source("broken-part-intact.docx"))
    assert _relationships(saved[entry]) == _relationships(intact[entry])[:kept]
    for absent in lost:
        assert absent.removeprefix("/") not in saved, absent
        assert absent not in _overrides(saved["[Content_Types].xml"]), absent
    assert set(saved) | {absent.removeprefix("/") for absent in lost} == set(intact)
    again = load(_zip(saved))
    assert again.warnings == [] and again.skipped == []


def test_the_saved_document_keeps_its_comment_references_where_word_writes_empty_comments() -> None:
    """A difference from Word's save, recorded in CR-033 section 13: Word writes a comments part holding an empty comment
    for each reference; this save leaves the references and writes no comments part."""
    saved = _saved(load(source("broken-part-document-rels.docx"), options=WORD))
    document = etree.fromstring(saved["word/document.xml"])
    assert len(list(document.iter(f"{{{W}}}commentReference"))) == 2
    assert "word/comments.xml" not in saved


def test_the_gate_doesn_t_see_the_repair() -> None:
    """A repair the caller chose at the load, not content the load skipped (CR-033 section 4.3): an edited main part
    saves with nothing dropped or lost, under the switch's default."""
    package = load(source("broken-part-document-rels.docx"), options=WORD)
    package.main_document_part.contents.body.content.pop(0)
    assert package.check_loss_on_save is True
    saved = _saved(package)
    assert package.last_save.dropped == [] and package.last_save.lost == []
    assert b"BP_BEGIN" not in saved["word/document.xml"]
    assert _relationships(saved["word/_rels/document.xml.rels"]) == _relationships(
        _unzip(source("broken-part-intact.docx"))["word/_rels/document.xml.rels"]
    )[:3]


def test_an_override_is_dropped_only_after_a_cut() -> None:
    """The intact twin, read under the option, keeps every ``Override`` (an orphan's too, CR-032 section 11)."""
    orphan = b'<Override PartName="/word/orphan.xml" ContentType="application/xml"/></Types>'
    data = _intact("[Content_Types].xml", lambda d: d.replace(b"</Types>", orphan))
    saved = _saved(load(data, options=WORD))
    assert "/word/orphan.xml" in _overrides(saved["[Content_Types].xml"])


# ---------------------------------------------------------------------------
# cuts built from the intact twin
# ---------------------------------------------------------------------------


def _cut_in(entry: str, after: bytes, extra: int) -> bytes:
    """The intact twin with `entry` cut `extra` bytes after the first `after`."""
    return _intact(entry, lambda d: d[: d.index(after) + len(after) + extra])


@pytest.mark.parametrize(
    ("after", "extra", "kept"),
    [
        (b'Target="settings.xml"/>', 0, 3),  # the fixture's cut, between two relationships
        (b'Target="settings.xml"/>', 30, 3),  # inside the fourth's start tag
        (b"<Relationships ", 20, 0),  # inside the root's start tag
        (b'?>', 0, 0),  # before the root
    ],
    ids=["between", "inside-a-relationship", "inside-the-root", "no-root"],
)
def test_a_cut_keeps_each_whole_relationship_before_it(after: bytes, extra: int, kept: int) -> None:
    """A cut inside a ``Relationship`` keeps none of it, and one before the first whole child keeps none: the document
    is read without its styles, numbering and settings. Where no root could be read docx4j's reading is followed: none,
    and the cut recorded (Word's is unmeasured)."""
    package = load(_cut_in("word/_rels/document.xml.rels", after, extra), options=WORD)
    [cut] = package.warnings
    assert isinstance(cut, RelationshipsCut) and (cut.part_name, cut.kept) == (DOCUMENT_RELS, kept)
    assert len(package.main_document_part.relationships_part.list) == kept
    assert "BP_BEGIN" in plain_text(extract(package))


def test_an_error_inside_the_part_keeps_each_whole_relationship_before_it_as_a_cut_does() -> None:
    """A tag mismatch after two whole relationships, the rest well formed: both kept, and one ``RelationshipsCut`` with
    lxml's reason, as for a part cut there. lxml 6.2's ``iterparse`` lost every event of the 32 KB it was reading when
    it met the error, so the part read as no root and no relationships, with nothing said (``runtime.parse_events``)."""

    def change(data: bytes) -> bytes:
        cut = data.index(b'<Relationship Id="rId7"')
        return data[:cut] + b"<x></y>" + data[cut:]

    package = load(_intact("word/_rels/document.xml.rels", change), options=WORD)
    [cut] = package.warnings
    assert isinstance(cut, RelationshipsCut) and (cut.part_name, cut.kept) == (DOCUMENT_RELS, 2)
    assert cut.reason.startswith("Opening and ending tag mismatch: x line 2 and y")
    assert [r.id for r in package.main_document_part.relationships_part.list] == ["rId5", "rId6"]
    assert "BP_BEGIN" in plain_text(extract(package))
    saved = _saved(package)
    assert [i for i, _t, _target in _relationships(saved["word/_rels/document.xml.rels"])] == ["rId5", "rId6"]


def test_a_cut_inside_an_open_relationship_keeps_none_of_it() -> None:
    """A ``Relationship`` with content, its end tag never reached: not kept."""

    def change(data: bytes) -> bytes:
        cut = data.index(b'<Relationship Id="rId6"')
        return data[:cut] + b'<Relationship Id="rId6" Type="t" Target="numbering.xml"><x/>'

    package = load(_intact("word/_rels/document.xml.rels", change), options=WORD)
    assert [r.id for r in package.main_document_part.relationships_part.list] == ["rId5"]
    assert package.warnings[0].kept == 1


def test_a_relationship_word_s_reader_couldn_t_use_is_left_out() -> None:
    """docx4j's rule: a whole ``Relationship`` with no ``Id``, ``Type`` or ``Target`` before the break isn't kept."""

    def change(data: bytes) -> bytes:
        cut = data.index(b'<Relationship Id="rId6"')
        return data[:cut] + b'<Relationship Id="rId6" Type="t"/><Relationship Id="rId7"'

    package = load(_intact("word/_rels/document.xml.rels", change), options=WORD)
    assert [r.id for r in package.main_document_part.relationships_part.list] == ["rId5"]


def test_a_cut_in_a_wrong_namespace_is_read_by_local_name_and_recorded_as_a_cut() -> None:
    """As docx4j has it, one finding: the cut, not the namespace too."""

    def change(data: bytes) -> bytes:
        data = data.replace(REL.encode(), b"urn:docx4j:wrong")
        return data[: data.index(b'Target="settings.xml"/>') + 23]

    package = load(_intact("word/_rels/document.xml.rels", change), options=WORD)
    assert [type(w).__name__ for w in package.warnings] == ["RelationshipsCut"]
    assert [r.id for r in package.main_document_part.relationships_part.list] == ["rId5", "rId6", "rId7"]
    saved = _saved(package)
    assert [i for i, _t, _target in _relationships(saved["word/_rels/document.xml.rels"])] == ["rId5", "rId6", "rId7"]


def test_a_root_of_another_name_cut_is_refused_under_the_option_too() -> None:
    """A wrong local name is unmeasured (WD section 8's NOTE), as Phase C has it, cut or not."""
    data = _intact(
        "word/_rels/document.xml.rels",
        lambda d: d.replace(b"<Relationships ", b"<Relations ")[: d.index(b'Target="settings.xml"/>')],
    )
    with pytest.raises(Docx4JException, match=r"its root is \{.*\}Relations, not"):
        load(data, options=WORD)


@pytest.mark.parametrize("repair", ["refuse", "word", "all"])
@pytest.mark.parametrize(
    ("after", "extra"),
    [(b"<Relationship ", 10), (b"?>", 3)],
    ids=["inside-the-main-relationship", "inside-the-root"],
)
def test_the_package_relationships_cut_before_the_main_one_is_refused_naming_the_part(
    after: bytes, extra: int, repair: str
) -> None:
    """docx4j's rule (CR-075 D6): the part's own parse error, not "No relationship of type officeDocument"."""
    with pytest.raises(Docx4JException) as raised:
        load(_cut_in("_rels/.rels", after, extra), options=LoadOptions(repair=repair))
    message = str(raised.value)
    assert message.startswith(f"Problem with part {PACKAGE_RELS}: ")
    assert "officeDocument" not in message
    assert syntax_error_of(raised.value) is not None


def test_the_main_relationship_after_another_is_lost_with_the_cut() -> None:
    """The core properties' relationship first, the main one cut: refused, naming the part."""

    def change(data: bytes) -> bytes:
        rels = _relationships(data)
        core = next(f'<Relationship Id="{i}" Type="{t}" Target="{target}"/>' for i, t, target in rels if i == "rId2")
        head = data[: data.index(b"<Relationship ")]
        return head + core.encode() + b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Targ'

    with pytest.raises(Docx4JException, match=r"^Problem with part /_rels/\.rels: Specification mandates value"):
        load(_intact("_rels/.rels", change), options=WORD)


def test_the_record_is_plain_data() -> None:
    record = RelationshipsCut(DOCUMENT_RELS, 1, "Premature end of data")
    assert record.code == "part.not_read" and record.detail == 1
    assert record.to_dict() == {
        "code": "part.not_read",
        "part_name": DOCUMENT_RELS,
        "kept": 1,
        "reason": "Premature end of data",
        "message": record.message,
    }
    assert str(record) == (
        "/word/_rels/document.xml.rels is not well formed (Premature end of data): 1 relationship read before the error, "
        "as Word's repair reads them (REQ-207)"
    )
