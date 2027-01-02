"""A numbering or properties part absent or unreadable, read as Word reads it. CR-034 Phases A and B.

**Phase B, numbering** (the last part of this file): WD 0.76 REQ-510, a numbered paragraph with no numbering part, or
one that can't be read, counted by Word's default definition (``model/listnumbering/default_definition.py``), with
``part.absent`` or ``part.not_read`` once, at the first paragraph naming a list (REQ-801). Held to Word 365's text saves
of docx4j's broken-part family's four list files, to docx4j's harness rows 103, 104 and 107 to 109, and to the CR-033
section 14 round's relationships cuts of the intact twin; the WD's three unmeasured cases pinned as the model predicts
them.

**Phase A, properties:**

The WD's NOTE of 7 November 2026 to 0.72 (4), as docx4j built it at ``6e6483a0f`` (its CR-067 section 16): under
``fields: update`` a property field reads **by the property, not the part**, a part absent, cut, named by no
relationship or present without the property all one (CR-034 section 11.1). The oracles are Word's own text saves:

* docx4j's ``fields/cr067-absent-properties/`` (``tests/fixtures/absent-properties-cr067/``): six files of 36 fields,
  docx4j's ``AbsentPropertyFieldsTest`` ported (its ``FieldUpdater`` case has no counterpart, this repository having no
  updater; the public route's None and a reading that writes nothing stand for it);
* the ``core-dates-word-check`` round (``tests/fixtures/core-dates/``, CR-034 section 10): the core part cut (``cd-02``,
  ``part.not_read``) and named by no relationship (``cd-04``), and ``cd-00``'s ``\\@`` lines (section 11.4, Q9);
* docx4j's broken-part family (``tests/fixtures/broken-part/``): rows 115 to 117, the core, application and custom
  parts each cut early, checked as docx4j's harness checks them, with this package's ``part.not_read`` (section 11.3).

What Word takes from its clock, its user and its layout keeps the cached result (REQ-506): AUTHOR, CREATEDATE,
SAVEDATE, PRINTDATE (never computed), DOCPROPERTY CreateTime and Word's own values.
"""

from __future__ import annotations

import datetime
import functools
import hashlib
import io
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

import pytest
from mini_docx import MiniDocx

from docx4j_py import load
from docx4j_py.model.fields import DocPropertyResolver, FieldContext, FieldInstruction, evaluate
from docx4j_py.model.listnumbering.default_definition import (
    DefaultNumberingEmulator,
    DefaultNumberingResolver,
    default_numbering,
)
from docx4j_py.model.text import TextNumbering, markdown
from docx4j_py.openpackaging import LoadOptions
from docx4j_py.openpackaging.exceptions import Docx4JException
from docx4j_py.model.fields import evaluators as registry
from docx4j_py.model.fields.formatting import FieldValueError, PropertyAbsentError
from docx4j_py.model.fields.resolvers import UNKNOWN_PROPERTY
from docx4j_py.model.text import TextOptions, TextWarning, extract, plain_text
from docx4j_py.model.text.field_values import FieldValues

sys.path.insert(0, str(Path(__file__).resolve().parent))

from adapter import options as scenario_options
from conformance import CheckFailed, table, verify

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures"
ABSENT = FIXTURES / "absent-properties-cr067"
CORE_DATES = FIXTURES / "core-dates"
BROKEN = FIXTURES / "broken-part"

#: The VM's zone when Word read the core-dates round (UTC+11, Australian daylight time in November).
VM_ZONE = datetime.timezone(datetime.timedelta(hours=11))
UPDATE = TextOptions(fields="update")
CORE_PART, APP_PART, CUSTOM_PART = "/docProps/core.xml", "/docProps/app.xml", "/docProps/custom.xml"


def _checksums(folder: Path) -> dict[str, str]:
    return dict(reversed(line.split(maxsplit=1)) for line in (folder / "SHA1SUMS").read_text().splitlines())


def _warnings(result: Any) -> list[tuple[str, str | None]]:
    return [(w.kind, w.selector) for w in result.warnings]


def _unzip(data: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return {name: z.read(name) for name in z.namelist()}


def _zip(entries: dict[str, bytes]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in entries.items():
            z.writestr(name, data)
    return out.getvalue()


# ---------------------------------------------------------------------------
# the copies
# ---------------------------------------------------------------------------


def test_the_absent_properties_copy_is_docx4js() -> None:
    """21 files, each to ``SHA1SUMS`` (docx4j's at ``6e6483a0f``, its README as ``docx4j-README.md``); our README is
    not among them."""
    listed = _checksums(ABSENT)
    assert set(listed) == {p.name for p in ABSENT.iterdir()} - {"SHA1SUMS", "README.md"}
    assert len(listed) == 21
    for name, digest in listed.items():
        assert hashlib.sha1((ABSENT / name).read_bytes()).hexdigest() == digest, name


def test_the_core_dates_copy_is_the_round_word_read() -> None:
    """Six inputs and Word's two saves of each, run ``-a``; nothing else."""
    listed = _checksums(CORE_DATES)
    assert set(listed) == {p.name for p in CORE_DATES.iterdir()} - {"SHA1SUMS", "README.md"}
    assert len(listed) == 18
    for name, digest in listed.items():
        assert hashlib.sha1((CORE_DATES / name).read_bytes()).hexdigest() == digest, name


# ---------------------------------------------------------------------------
# docx4j's AbsentPropertyFieldsTest, over fields/cr067-absent-properties/
# ---------------------------------------------------------------------------

FILES = (
    "fp-00-control",
    "fp-01-no-core",
    "fp-02-no-app",
    "fp-03-no-custom",
    "fp-04-no-properties",
    "fp-05-properties-missing",
)

#: What this package computes as Word does, in every file (docx4j's ``AS_WORD``).
AS_WORD = (
    "TITLE", "SUBJECT", "KEYWORDS", "COMMENTS", "LASTSAVEDBY", "REVNUM", "INFO_TITLE",
    "DOCPROPERTY_TITLE", "DOCPROPERTY_SUBJECT", "DOCPROPERTY_AUTHOR", "DOCPROPERTY_KEYWORDS", "DOCPROPERTY_COMMENTS",
    "DOCPROPERTY_LASTSAVEDBY", "DOCPROPERTY_REVISIONNUMBER", "DOCPROPERTY_COMPANY", "DOCPROPERTY_MANAGER",
    "DOCPROPERTY_HYPERLINKBASE", "DOCPROPERTY_TOTALEDITINGTIME", "DOCPROPERTY_CUSTOM1", "DOCPROPERTY_NOSUCHNAME",
)  # fmt: skip

#: Word's user, its clock and its own values: an extractor has none of them, so the cached result stands (REQ-506).
WORDS_OWN = (
    "AUTHOR", "CREATEDATE", "SAVEDATE", "PRINTDATE", "DOCPROPERTY_CREATETIME", "DOCPROPERTY_TEMPLATE",
    "DOCPROPERTY_NAMEOFAPPLICATION", "DOCPROPERTY_PAGES", "DOCPROPERTY_WORDS", "DOCPROPERTY_CHARACTERS",
    "DOCPROPERTY_CHARACTERSWITHSPACES", "DOCPROPERTY_LINES", "DOCPROPERTY_PARAGRAPHS", "DOCPROPERTY_SECURITY",
)  # fmt: skip


def _fields(text: str) -> dict[str, str]:
    """Each line's field and its result, as docx4j's ``lines`` splits them: ``NAME = result``."""
    out = {}
    for line in re.split(r"\r?\n", text):
        at = line.find(" =")
        if at > 0:
            out[line[:at]] = line[at + 2 :].strip()
    return out


def _fp(name: str) -> Any:
    return load(ABSENT / f"{name}.docx")


@functools.cache
def _updated(name: str) -> dict[str, str]:
    return _fields(plain_text(extract(_fp(name), UPDATE)))


def _word(name: str) -> dict[str, str]:
    return _fields((ABSENT / f"{name}-word365.txt").read_text(encoding="utf-8"))


@pytest.mark.parametrize("name", FILES)
def test_reads_as_word_s_own_text_saves(name: str) -> None:
    """The 20 fields docx4j computes as Word does, in all six files (``readsAsWordsOwnTextSaves``)."""
    word, ours = _word(name), _updated(name)
    assert {field: ours.get(field) for field in AS_WORD} == {field: word[field] for field in AS_WORD}


@pytest.mark.parametrize("name", ["fp-01-no-core", "fp-04-no-properties", "fp-05-properties-missing"])
def test_a_date_property_with_no_value_is_empty(name: str) -> None:
    """Absent, DOCPROPERTY LastSavedTime and LastPrinted are empty; present, Word writes a date in its locale, which
    this package doesn't (docx4j's open item, CR-034 section 11.4)."""
    word, ours = _word(name), _updated(name)
    for field in ("DOCPROPERTY_LASTSAVEDTIME", "DOCPROPERTY_LASTPRINTED"):
        assert word[field] == "" and ours[field] == "", field


@pytest.mark.parametrize("name", ["fp-01-no-core", "fp-04-no-properties", "fp-05-properties-missing"])
def test_the_two_forms_differ_and_the_part_makes_no_difference(name: str) -> None:
    """TITLE is empty and DOCPROPERTY Title Word's error, the part there with nothing in it as the part gone."""
    ours = _updated(name)
    assert ours["TITLE"] == "" and ours["INFO_TITLE"] == ""
    assert ours["DOCPROPERTY_TITLE"] == UNKNOWN_PROPERTY
    assert ours["REVNUM"] == ours["DOCPROPERTY_REVISIONNUMBER"] == "1"
    assert ours["DOCPROPERTY_TOTALEDITINGTIME"] == ("44" if name == "fp-01-no-core" else "0")  # fp-01 has the app part


def test_word_s_own_keep_the_cached_result() -> None:
    """``wordsOwnKeepTheCachedResult``: fp-04, no properties part at all."""
    ours = _updated("fp-04-no-properties")
    assert {field: ours[field] for field in WORDS_OWN} == {field: f"STALE_{field}" for field in WORDS_OWN}


def test_word_s_own_values_where_the_file_holds_them_are_the_file_s() -> None:
    """docx4j's "left" item: where the application part holds a value, it is read, though Word shows its own."""
    ours, word = _updated("fp-00-control"), _word("fp-00-control")
    assert ours["DOCPROPERTY_TEMPLATE"] == "META_TEMPLATE.dotm" and word["DOCPROPERTY_TEMPLATE"] == "Normal.dotm"
    assert ours["DOCPROPERTY_PAGES"] == "77" and word["DOCPROPERTY_PAGES"] == "1"


def test_the_public_route_keeps_the_cached_result() -> None:
    """``theRegistrysAnswerIsNull`` (docx4j's D5): Word's result reaches only the text model."""
    context = FieldContext(_fp("fp-04-no-properties"))
    for instruction in (
        "TITLE", "INFO Title", "REVNUM", "AUTHOR", "SAVEDATE", "DOCPROPERTY Company", "DOCPROPERTY Custom1",
        "DOCPROPERTY Title", "DOCPROPERTY RevisionNumber", "DOCPROPERTY TotalEditingTime", "DOCPROPERTY NoSuchName",
    ):  # fmt: skip
        assert evaluate(f" {instruction} ", context) is None, instruction
    assert evaluate(" DOCPROPERTY Company ", FieldContext(_fp("fp-00-control"))) == "META_COMPANY"


def test_a_reading_writes_nothing() -> None:
    """In place of docx4j's ``anUpdaterKeepsTheCachedResult``: a reading under ``fields: update`` leaves the package as it
    was, and a reading with the cached results reads them."""
    package = _fp("fp-04-no-properties")
    before = package.save()
    extract(package, UPDATE)
    assert package.save() == before
    cached = _fields(plain_text(extract(package)))
    assert (cached["TITLE"], cached["DOCPROPERTY_COMPANY"]) == ("STALE_TITLE", "STALE_DOCPROPERTY_COMPANY")


def test_a_missing_property_reads_as_its_part_gone_with_nothing_said() -> None:
    """fp-05's parts are there and empty: no warning, as for fp-04's, none of them being unreadable."""
    for name in FILES:
        assert extract(_fp(name), TextOptions(fields="update", metadata=True)).warnings == [], name


# ---------------------------------------------------------------------------
# the resolver and the evaluators
# ---------------------------------------------------------------------------


def test_the_resolver_raises_word_s_result_or_the_cached_one() -> None:
    resolver = DocPropertyResolver(_fp("fp-04-no-properties"))
    expected = {
        "Title": UNKNOWN_PROPERTY,
        "author": UNKNOWN_PROPERTY,  # any case, as Word matches a name
        "Company": "",
        "Manager": "",
        "LastSavedTime": "",
        "LastPrinted": "",
        "RevisionNumber": "1",
        "TotalEditingTime": "0",
        "Custom1": UNKNOWN_PROPERTY,
    }
    for key, result in expected.items():
        with pytest.raises(PropertyAbsentError) as raised:
            resolver.value(key)
        assert raised.value.result == result, key
    for key in ("CreateTime", "Template", "Pages", "Security", "Category", "Format", "HiddenSlides", "MMClips", "Notes"):
        with pytest.raises(FieldValueError) as raised:
            resolver.value(key)
        assert type(raised.value) is FieldValueError, key
    assert resolver.value("Bytes") is None


def test_manager_is_a_built_in_read_from_the_application_part() -> None:
    """docx4j ``6e6483a0f``: ``DOCPROPERTY Manager`` reads ``Manager``, where it was taken for a custom name."""
    package = _fp("fp-00-control")
    assert DocPropertyResolver(package).value("Manager") == "META_MANAGER"
    assert evaluate(" DOCPROPERTY manager ", FieldContext(package)) == "META_MANAGER"


def _core_part(xml: str) -> MiniDocx:
    return MiniDocx.body("<w:p/>").package_part(
        "docProps/core.xml",
        "application/vnd.openxmlformats-package.core-properties+xml",
        "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
        "rIdCore",
        xml,
    )


CORE_OPEN = (
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
    'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
)


def test_word_s_result_takes_no_switch() -> None:
    """Q4: the error text and the empty title are Word's, written as they are; a value read takes the switch."""
    body = "".join(
        f'<w:p><w:fldSimple w:instr=" {instr} "><w:r><w:t>old</w:t></w:r></w:fldSimple></w:p>'
        for instr in ("DOCPROPERTY Nope \\* Upper", "TITLE \\* Upper", "REVNUM \\* Roman", "DOCPROPERTY Kept \\* Upper")
    )
    package = (
        MiniDocx.body(body)
        .package_part(
            "docProps/custom.xml",
            "application/vnd.openxmlformats-officedocument.custom-properties+xml",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties",
            "rIdCustom",
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Kept"><vt:lpwstr>kept</vt:lpwstr>'
            "</property></Properties>",
        )
        .load()
    )
    assert plain_text(extract(package, UPDATE)).splitlines() == [UNKNOWN_PROPERTY, "", "1", "KEPT"]


def test_info_passes_the_absent_property_on() -> None:
    """docx4j's ``evaluateOrAbsent``: ``INFO`` as the field it names, in the text model; None on the public route."""
    body = "".join(
        f'<w:p><w:fldSimple w:instr=" INFO {name} "><w:r><w:t>old</w:t></w:r></w:fldSimple></w:p>'
        for name in ("Title", "Subject", "RevNum", "Author", "CreateDate")
    )
    package = _core_part(CORE_OPEN + "</cp:coreProperties>").save()
    entries = _unzip(package)
    entries["word/document.xml"] = entries["word/document.xml"].replace(b"<w:p/>", body.encode())
    package = load(_zip(entries))
    assert plain_text(extract(package, UPDATE)).splitlines() == ["", "", "1", "old", "old"]
    assert evaluate(" INFO Title ", FieldContext(package)) is None


# ---------------------------------------------------------------------------
# part.not_read (section 11.3, 4.6), over the broken-part family's rows 115 to 117
# ---------------------------------------------------------------------------

#: Each file, its part cut early, and the property line of Word's save it moves.
CUT = {
    "broken-part-core.docx": (CORE_PART, "title: "),
    "broken-part-app.docx": (APP_PART, "company: "),
    "broken-part-custom.docx": (CUSTOM_PART, f"custom: {UNKNOWN_PROPERTY}"),
}
PRESET = "profile: word-text; list_labels: true; fields: update"
VIEWS = ("accepted", "original", "markup")


def _property_lines(text: str) -> list[str]:
    return [line for line in text.splitlines() if line.startswith(("title: ", "company: ", "custom: "))]


def _word_lines(name: str) -> list[str]:
    return _property_lines((BROKEN / name.replace(".docx", "-word365-utf8.txt")).read_text(encoding="utf-8-sig"))


@functools.cache
def _broken(name: str, view: str = "accepted", scenario: str = PRESET) -> Any:
    return extract(load(BROKEN / name), scenario_options(view, scenario))


def test_rows_115_to_117_read_as_word_read_them() -> None:
    """docx4j's harness over the three properties files: each token in each view, under the default and the preset,
    72 checks, every one as Word read the file (``WD 0.72 (4)`` and ``defect (d)`` pended in docx4j until ``6e6483a0f``)."""
    tokens = table(BROKEN / "expected-tokens.tsv")
    suite = tuple(row["token"] for row in tokens)
    rows = [row for row in tokens if row["case"] in ("115", "116", "117")]
    assert len(rows) == 27
    failed, checks = {}, 0
    for row in rows:
        for view in VIEWS:
            for scenario, column in (("default", view), (row["option"], "with_option")):
                checks += 1
                try:
                    verify(plain_text(_broken(row["fixture"], view, scenario)), row["token"], row[column], suite)
                except CheckFailed as error:
                    failed[(row["case"], row["token"], view, scenario)] = str(error)
    assert checks == 162 and failed == {}


@pytest.mark.parametrize("name", CUT)
def test_a_cut_properties_part_reads_as_absent_with_one_part_not_read(name: str) -> None:
    """Word's three property lines, and ``part.not_read`` once, naming the part a field read, in every view."""
    part_name, _line = CUT[name]
    for view in VIEWS:
        result = _broken(name, view)
        assert _property_lines(plain_text(result)) == _word_lines(name), view
        assert _warnings(result) == [(TextWarning.PART_NOT_READ, part_name)], view


@pytest.mark.parametrize("name", CUT)
def test_the_metadata_over_a_cut_part_leaves_its_section_out_and_says_so_where_metadata_is_on(name: str) -> None:
    """REQ-801: under ``metadata: true`` the part's section is absent and ``part.not_read`` names it; under the default
    the maps are filled still, the part left out, and nothing is said, the text holding no metadata."""
    part_name, _line = CUT[name]
    section = {CORE_PART: "core", APP_PART: "app", CUSTOM_PART: "custom"}[part_name]
    on = _broken(name, scenario="metadata: true")
    assert section not in on.metadata and {"core", "app", "custom"} - {section} <= set(on.metadata)
    assert _warnings(on) == [(TextWarning.PART_NOT_READ, part_name)]
    off = _broken(name, scenario="default")
    assert section not in off.metadata and off.warnings == []


@pytest.mark.parametrize("name", CUT)
def test_a_part_read_by_a_field_and_the_metadata_is_said_once(name: str) -> None:
    part_name, _line = CUT[name]
    result = _broken(name, scenario=f"{PRESET}; metadata: true")
    assert _warnings(result) == [(TextWarning.PART_NOT_READ, part_name)]


def test_a_part_no_field_reads_raises_nothing() -> None:
    """DOCPROPERTY Company over the cut custom part: updated, the custom part not read, nothing said."""
    entries = _unzip((BROKEN / "broken-part-custom.docx").read_bytes())
    document = entries["word/document.xml"].decode("utf-8")
    kept = [p for p in re.findall(r"<w:p[ >].*?</w:p>", document, re.DOTALL) if "DOCPROPERTY" in p and "Company" in p]
    assert len(kept) == 1
    body = document[document.index("<w:body>") + len("<w:body>") : document.index("<w:sectPr")]
    entries["word/document.xml"] = document.replace(body, kept[0]).encode("utf-8")
    result = extract(load(_zip(entries)), scenario_options("accepted", PRESET))
    assert plain_text(result) == "company: META_APP_COMPANY\n"
    assert result.warnings == []
    resolver = DocPropertyResolver(load(BROKEN / "broken-part-custom.docx"))
    assert resolver.value("Company") == "META_APP_COMPANY" and resolver.unreadable_parts == []
    with pytest.raises(PropertyAbsentError):
        resolver.value("Custom1")
    with pytest.raises(PropertyAbsentError):
        resolver.value("Custom2")
    assert [str(p.part_name) for p in resolver.unreadable_parts] == [CUSTOM_PART], "each part once"


def _without(entries: dict[str, bytes], part_name: str) -> bytes:
    """The package with a part removed: its entry, its relationship and its ``Override``, as CR-034 section 1's probe."""
    out = dict(entries)
    del out[part_name.removeprefix("/")]
    target = part_name.removeprefix("/").encode()
    out["_rels/.rels"] = re.sub(rb'<Relationship [^>]*Target="/?' + re.escape(target) + rb'"[^>]*/>', b"", out["_rels/.rels"])
    out["[Content_Types].xml"] = re.sub(
        rb'<Override PartName="' + re.escape(part_name.encode()) + rb'"[^>]*/>', b"", out["[Content_Types].xml"]
    )
    return _zip(out)


@pytest.mark.parametrize("name", CUT)
def test_the_intact_twin_without_the_part_reads_as_the_cut_file_with_nothing_said(name: str) -> None:
    """Q1: a part absent reads as one that can't be read, and raises nothing."""
    part_name, line = CUT[name]
    package = load(_without(_unzip((BROKEN / "broken-part-intact.docx").read_bytes()), part_name))
    assert getattr(package, {CORE_PART: "doc_props_core_part", APP_PART: "doc_props_extended_part"}.get(
        part_name, "doc_props_custom_part")) is None  # fmt: skip
    result = extract(package, scenario_options("accepted", f"{PRESET}; metadata: true"))
    assert line in _property_lines(plain_text(result))
    assert _property_lines(plain_text(result)) == _word_lines(name)
    assert result.warnings == []


def test_one_level_down_the_outer_part_is_named() -> None:
    """A chunk whose core part is cut: ``part.not_read`` names the chunk's part, by ``read_nested``'s rule."""
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk"
    ct = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
    package = (
        MiniDocx.body("<w:p><w:r><w:t>OUTER</w:t></w:r></w:p><w:altChunk r:id='rIdC'/>")
        .part("chunk.docx", ct, rel, "rIdC", (BROKEN / "broken-part-core.docx").read_bytes())
        .load()
    )
    result = extract(package, scenario_options("accepted", PRESET))
    assert "title: \n" in plain_text(result)
    assert _warnings(result) == [(TextWarning.PART_NOT_READ, "/word/chunk.docx")]
    assert extract(package).warnings == []


# ---------------------------------------------------------------------------
# the core-dates round (section 10), its cut and orphaned core parts, and Q9
# ---------------------------------------------------------------------------

CD_FILES = (
    "cd-00-control",
    "cd-01-core-absent",
    "cd-02-core-cut",
    "cd-03-core-no-dates",
    "cd-04-core-orphan",
    "cd-05-no-properties",
)
#: The lines held to Word's text where the property has no value: by the property, as section 11.1's table has it.
HELD = ("title", "revnum", "docproperty-lastsavedtime", "docproperty-lastprinted", "docproperty-revisionnumber", "company", "custom")
#: The lines from Word's clock: cached where the property has no value (REQ-506).
CLOCK = (
    "createdate", "createdate-picture", "savedate", "savedate-picture", "docproperty-createtime",
    "docproperty-createtime-picture",
)  # fmt: skip
#: PRINTDATE, never computed (REQ-506), whatever the core part holds.
PRINTDATE = ("printdate", "printdate-picture")
#: cd-00's lines with a ``\\@`` picture, Word's at the VM's zone (section 11.4).
PICTURES = ("createdate-picture", "savedate-picture", "docproperty-createtime-picture")


def _cd_lines(text: str) -> dict[str, str]:
    """``name: result |`` lines, the result as written between the colon's space and the bar's."""
    out = {}
    for line in re.split(r"\r?\n", text):
        found = re.fullmatch(r"([a-z-]+): (.*) \|", line)
        if found:
            out[found.group(1)] = found.group(2)
    return out


def _cd(name: str) -> Any:
    package = load(CORE_DATES / f"{name}.docx")
    package.date_time_zone = VM_ZONE
    return package


@functools.cache
def _cd_read(name: str, fields: str = "update") -> tuple[dict[str, str], list[tuple[str, str | None]]]:
    result = extract(_cd(name), TextOptions(fields=fields))
    return _cd_lines(plain_text(result)), _warnings(result)


def _cd_word(name: str) -> dict[str, str]:
    # the bridge's text save is Windows-1252
    return _cd_lines((CORE_DATES / f"{name}-word365.txt").read_text(encoding="cp1252"))


@pytest.mark.parametrize("name", CD_FILES)
def test_the_property_lines_read_as_word_s_text_save(name: str) -> None:
    ours, _warned = _cd_read(name)
    word = _cd_word(name)
    held = [line for line in HELD if name != "cd-00-control" or not line.startswith("docproperty-last")]
    assert {line: ours[line] for line in held} == {line: word[line] for line in held}


@pytest.mark.parametrize("name", CD_FILES[1:])
def test_the_clock_lines_keep_their_cached_results(name: str) -> None:
    """Word's time of opening and its zero date are not computed: each line is its cached result."""
    ours, _warned = _cd_read(name)
    cached, _ = _cd_read(name, "cached")
    lines = CLOCK + PRINTDATE
    assert {line: ours[line] for line in lines} == {line: cached[line] for line in lines}
    assert all(cached[line].endswith("_STALE") for line in lines)


def test_the_control_s_pictures_are_word_s_at_the_vm_s_zone() -> None:
    """Q9: DOCPROPERTY CreateTime with ``\\@`` reads the instant as CREATEDATE does, to the minute in the package's zone.
    PRINTDATE keeps its cached result; DOCPROPERTY of a date with no picture is the US short date and time, where Word
    writes its computer's (CR-053 section 3.6; the property's lexical form until then)."""
    ours, warned = _cd_read("cd-00-control")
    word = _cd_word("cd-00-control")
    assert {line: ours[line] for line in PICTURES} == {line: word[line] for line in PICTURES}
    assert ours["docproperty-createtime-picture"] == "2001-02-03 15:05:00"
    assert (ours["printdate"], ours["printdate-picture"]) == ("PRINTDATE_STALE", "PRINTDATE_PICTURE_STALE")
    assert ours["docproperty-createtime"] == "2/3/2001 3:05 PM" and word["docproperty-createtime"] == "3/02/2001 3:05 PM"
    assert ours["docproperty-lastsavedtime"] == "3/4/2002 4:06 PM"
    assert warned == []


def test_the_cut_core_part_raises_part_not_read_once() -> None:
    """cd-02: Word repairs it, reading the part as absent; here it reads as cd-01, with one ``part.not_read``."""
    ours, warned = _cd_read("cd-02-core-cut")
    absent, nothing = _cd_read("cd-01-core-absent")
    assert warned == [(TextWarning.PART_NOT_READ, CORE_PART)] and nothing == []
    assert {k: v for k, v in ours.items() if k != "case"} == {k: v for k, v in absent.items() if k != "case"}
    metadata = extract(_cd("cd-02-core-cut"), TextOptions(fields="update", metadata=True))
    assert _warnings(metadata) == [(TextWarning.PART_NOT_READ, CORE_PART)]


def test_a_core_part_no_relationship_names_reads_as_absent_with_nothing_said() -> None:
    """cd-04, ``package-rels``'s shape: the part and its ``Override`` there, no relationship: not in the package."""
    package = _cd("cd-04-core-orphan")
    assert package.doc_props_core_part is None
    ours, warned = _cd_read("cd-04-core-orphan")
    assert warned == []
    assert {line: ours[line] for line in HELD} == {line: _cd_word("cd-04-core-orphan")[line] for line in HELD}


def test_a_core_part_without_dates_reads_as_one_gone() -> None:
    """cd-03: the title read, the revision 1, the dates cached, as without the part."""
    ours, _warned = _cd_read("cd-03-core-no-dates")
    assert ours["title"] == "CORE_TITLE" and ours["revnum"] == ours["docproperty-revisionnumber"] == "1"
    assert ours["savedate"] == "SAVEDATE_STALE" and ours["docproperty-lastsavedtime"] == ""


def test_q9_on_the_public_route() -> None:
    """The picture applies through :func:`evaluate` too, and the registry says so for the instruction alone."""
    context = FieldContext(_cd("cd-00-control"))
    picture = ' DOCPROPERTY CreateTime \\@ "yyyy-MM-dd HH:mm:ss" '
    assert evaluate(picture, context) == "2001-02-03 15:05:00"
    assert evaluate(' DOCPROPERTY lastsavedtime \\@ "d MMMM yyyy HH:mm" ', context) == "4 March 2002 16:06"
    assert evaluate(' DOCPROPERTY LastPrinted \\@ "HH:mm:ss" ', context) == "17:07:00", "to the minute"
    assert evaluate(" DOCPROPERTY CreateTime ", context) == "2/3/2001 3:05 PM", "no picture"
    assert registry.formats_itself(FieldInstruction(picture))
    assert not registry.formats_itself("DOCPROPERTY")
    assert not registry.formats_itself(FieldInstruction(' DOCPROPERTY Company \\@ "yyyy" '))
    assert not registry.formats_itself(FieldInstruction(" DOCPROPERTY CreateTime \\@ "))
    absent = FieldContext(_cd("cd-01-core-absent"))
    assert evaluate(picture, absent) is None and evaluate(' DOCPROPERTY LastPrinted \\@ "yyyy" ', absent) is None
    # the text model: the table's empty value for LastPrinted, no picture on it; CreateTime's cached result
    values = FieldValues(_cd("cd-01-core-absent"))
    assert values.compute(' DOCPROPERTY LastPrinted \\@ "yyyy" ') == "" and values.compute(picture) is None
    assert values.unreadable_parts == []


def test_a_picture_over_a_date_that_is_no_date_keeps_the_cached_result() -> None:
    package = _core_part(CORE_OPEN + '<dcterms:created xsi:type="dcterms:W3CDTF">soon</dcterms:created></cp:coreProperties>')
    context = FieldContext(package.load())
    assert evaluate(' DOCPROPERTY CreateTime \\@ "yyyy" ', context) is None
    assert evaluate(" DOCPROPERTY CreateTime ", context) == "soon"


# ---------------------------------------------------------------------------
# Phase B: a numbering part absent or unreadable, read as Word's default definition (REQ-510, WD 0.76)
# ---------------------------------------------------------------------------

NUMBERING_PART = "/word/numbering.xml"
#: docx4j's four list files, the warning each raises, and Word's labels, in the order of its save.
LISTS = {
    "broken-part-numbering.docx": (TextWarning.PART_NOT_READ, ["1.", "2.", "1.", "2."]),
    "broken-part-numbering-absent.docx": (TextWarning.PART_ABSENT, ["1.", "2.", "1.", "2."]),
    "broken-part-numbering-order.docx": (TextWarning.PART_NOT_READ, ["1.", "1.", "2.", "3.", "4."]),
    "broken-part-numbering-order-absent.docx": (TextWarning.PART_ABSENT, ["1.", "1.", "2.", "3.", "4."]),
}
LABELS = TextOptions(list_labels=True)


def _list_lines(text: str) -> list[str]:
    """The list paragraphs' lines, the separator after a label normalised: Word's text save writes one space where this
    package writes the level's suffix, a tab (the converter difference REQ-1002's NOTE records)."""
    lines = [re.sub(r"^(\d+\.)\t", r"\1 ", line) for line in text.splitlines()]
    return [line for line in lines if re.search(r"\b(heading|item)\b", line)]


@functools.cache
def _list_package(name: str) -> Any:
    return load(BROKEN / name)


@pytest.mark.parametrize("view", VIEWS)
@pytest.mark.parametrize("scenario", ["list_labels: true", PRESET])
@pytest.mark.parametrize("name", LISTS)
def test_the_four_list_files_read_as_word_s_text_saves(name: str, scenario: str, view: str) -> None:
    """``1. 2. 1. 2.`` and ``1. 1. 2. 3. 4.``: the headings' style instance plain, the direct one restarting at its
    first paragraph and then sharing the count; and the one warning, the part's own kind."""
    kind, labels = LISTS[name]
    result = extract(_list_package(name), scenario_options(view, scenario))
    word = _list_lines((BROKEN / name.replace(".docx", "-word365-utf8.txt")).read_text(encoding="utf-8-sig"))
    assert _list_lines(plain_text(result)) == word
    assert [line.split(" ", 1)[0] for line in word] == labels
    assert _warnings(result) == [(kind, NUMBERING_PART)]


@pytest.mark.parametrize("name", LISTS)
def test_the_warning_is_raised_with_labels_off_too(name: str) -> None:
    """At the first paragraph naming a list, whatever the options: the reading needed the definitions."""
    kind, _labels = LISTS[name]
    for view in VIEWS:
        result = extract(_list_package(name), TextOptions(view=view))
        assert _warnings(result) == [(kind, NUMBERING_PART)], view
        (warning,) = result.warnings
        assert warning.address is None
        assert warning.to_dict() == {"kind": kind, "address": None, "selector": NUMBERING_PART}


def test_part_absent_is_its_own_kind() -> None:
    assert TextWarning.PART_ABSENT == "part.absent"
    (warning,) = extract(_list_package("broken-part-numbering-absent.docx")).warnings
    assert str(warning) == "part.absent (/word/numbering.xml)"


@pytest.mark.parametrize("name", LISTS)
def test_the_numbering_is_the_default_definition_s(name: str) -> None:
    """``TextNumbering``: format decimal, level text ``%1.``, start 1, abstract definition 0 and a counted value; and
    each paragraph at Word's indents, left 720 and hanging 720 at level 0 (Q5)."""
    _kind, labels = LISTS[name]
    blocks = [b for b in extract(_list_package(name)).blocks if b.numbering is not None]
    assert [b.numbering.value for b in blocks] == [int(label[:-1]) for label in labels]
    for b in blocks:
        assert isinstance(b.numbering, TextNumbering)
        n = b.numbering
        assert (n.format, n.level_text, n.start, n.level, n.abstract_num_id) == ("decimal", "%1.", 1, 0, "0")
        assert not n.bullet and not n.label
        assert (b.indent_left, b.indent_hanging) == (720, 720)
    assert {b.numbering.num_id for b in blocks} == {"1", "2"}  # the direct list and the headings' style's


def test_markdown_writes_ordered_lists() -> None:
    """With labels off, the direct items are an ordered list where they were bullets, and the headings headings; the
    list interrupted by a heading goes on at its count (``4.``)."""
    two = markdown(extract(_list_package("broken-part-numbering-absent.docx"), list_labels=False))
    assert "# first heading\n\n# second heading\n\n1. first item\n2. second item\n\n" in two
    order = markdown(extract(_list_package("broken-part-numbering-order.docx"), list_labels=False))
    assert "# heading one\n\n1. item one\n2. item two\n\n# heading two\n\n4. item three\n\n" in order
    labelled = markdown(extract(_list_package("broken-part-numbering-order-absent.docx"), LABELS))
    assert "# 1. heading one\n\n1. item one\n2. item two\n\n# 3. heading two\n\n4. item three\n\n" in labelled
    assert "- " not in two.split("BP\\_END")[0].split("caps: ")[-1]


@pytest.mark.parametrize("list_labels", [False, True])
def test_a_numbering_part_no_paragraph_needs_raises_nothing(list_labels: bool) -> None:
    """``numbering-unneeded``: the cut part never read, nothing said, no label anywhere."""
    package = load(BROKEN / "broken-part-numbering-unneeded.docx")
    for view in VIEWS:
        result = extract(package, TextOptions(view=view, list_labels=list_labels))
        assert result.warnings == [] and _list_lines(plain_text(result)) == []
        assert not [b for b in result.blocks if b.numbering is not None or b.list_label]
    assert "BP_END" in markdown(extract(package), package).replace("\\", "")
    assert not package.main_document_part.numbering_definitions_part.is_content_unreadable


def _cut(entries: dict[str, bytes], name: str) -> None:
    entries[name] = entries[name][: len(entries[name]) * 2 // 3]


@pytest.mark.parametrize("name", ["broken-part-numbering.docx", "broken-part-numbering-absent.docx"])
def test_styles_and_numbering_both_lost_count_the_direct_items(name: str) -> None:
    """CR-031's fix (a) still: the styles cut too, the default definition reads no style, so no ``w:numId`` is a style's
    and the direct items restart at their first, ``1.`` and ``2.``; the headings, their style lost, have no label."""
    entries = _unzip((BROKEN / name).read_bytes())
    _cut(entries, "word/styles.xml")
    result = extract(load(_zip(entries)), LABELS)
    assert _list_lines(plain_text(result)) == ["first heading", "second heading", "1. first item", "2. second item"]
    numbering = LISTS[name][0]
    assert _warnings(result) == [(TextWarning.PART_NOT_READ, "/word/styles.xml"), (numbering, NUMBERING_PART)]


def _intact_rels(change: Any) -> bytes:
    """The intact twin with ``word/_rels/document.xml.rels`` changed, as ``test_relationships_cut.py`` builds cuts."""
    entries = _unzip((BROKEN / "broken-part-intact.docx").read_bytes())
    entries["word/_rels/document.xml.rels"] = change(entries["word/_rels/document.xml.rels"])
    return _zip(entries)


def _rels_cut_in(after: bytes, extra: int) -> Any:
    return lambda data: data[: data.index(after) + len(after) + extra]


def _rels_open(data: bytes) -> bytes:
    cut = data.index(b'<Relationship Id="rId6"')
    return data[:cut] + b'<Relationship Id="rId6" Type="t" Target="numbering.xml"><x/>'


def _rels_no_target(data: bytes) -> bytes:
    cut = data.index(b'<Relationship Id="rId6"')
    return data[:cut] + b'<Relationship Id="rId6" Type="t"/><Relationship Id="rId7"'


#: CR-033 section 14's round (``rr-s02`` to ``rr-s05``), the intact twin's document relationships cut so that the styles
#: and the numbering are lost, or the numbering alone, each read under ``repair="word"``, and Word's labels of each.
_BOTH_LOST = ["first heading", "second heading", "1. first item", "2. second item"]
_LABELLED = ["1. first heading", "2. second heading", "1. first item", "2. second item"]
RELS_CUTS = {
    "rr-s02": (_rels_cut_in(b"<Relationships ", 20), _BOTH_LOST),
    "rr-s03": (_rels_cut_in(b"?>", 0), _BOTH_LOST),
    "rr-s04": (_rels_open, _LABELLED),
    "rr-s05": (_rels_no_target, _LABELLED),
}


@pytest.mark.parametrize("cut", RELS_CUTS)
def test_the_relationships_cuts_read_as_word_read_them(cut: str) -> None:
    """Word's text of each cut (CR-033 section 14): the styles and numbering both lost, the headings unlabelled and the
    direct items ``1.`` and ``2.``; the styles kept, the headings ``1.`` and ``2.`` too. The numbering part no
    relationship names is absent here, so ``part.absent`` follows the relationships part's own warning."""
    change, labels = RELS_CUTS[cut]
    package = load(_intact_rels(change), options=LoadOptions(repair="word"))
    assert package.main_document_part.numbering_definitions_part is None
    result = extract(package, LABELS)
    assert _list_lines(plain_text(result)) == labels
    assert _warnings(result) == [
        (TextWarning.PART_NOT_READ, "/word/_rels/document.xml.rels"),
        (TextWarning.PART_ABSENT, NUMBERING_PART),
    ]


@pytest.mark.parametrize(("name", "kind"), [(n, k) for n, (k, _labels) in LISTS.items() if "order" not in n])
def test_one_level_down_the_outer_part_is_named_for_the_numbering(name: str, kind: str) -> None:
    """A chunk with its numbering part cut or absent: its paragraphs counted by the default definition, and the warning
    naming the chunk's part, by ``read_nested``'s rule."""
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk"
    ct = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
    package = (
        MiniDocx.body("<w:p><w:r><w:t>OUTER</w:t></w:r></w:p><w:altChunk r:id='rIdC'/>")
        .part("chunk.docx", ct, rel, "rIdC", (BROKEN / name).read_bytes())
        .load()
    )
    result = extract(package, LABELS)
    assert _list_lines(plain_text(result)) == _LABELLED
    assert _warnings(result) == [(kind, "/word/chunk.docx")]


def test_rows_103_104_and_107_to_109_read_as_word_read_them() -> None:
    """docx4j's harness over the five list files: each token in each view, under the default and the row's option, 264
    checks, every one as Word read the file. docx4j gives no label in any of them (its CR-046 section 11, to come), so
    nothing ran them here before."""
    tokens = table(BROKEN / "expected-tokens.tsv")
    suite = tuple(row["token"] for row in tokens)
    rows = [row for row in tokens if row["case"] in ("103", "104", "107", "108", "109")]
    assert len(rows) == 44
    failed, checks = {}, 0
    for row in rows:
        for view in VIEWS:
            for scenario, column in (("default", view), (row["option"], "with_option")):
                checks += 1
                try:
                    verify(plain_text(_broken(row["fixture"], view, scenario)), row["token"], row[column], suite)
                except CheckFailed as error:
                    failed[(row["case"], row["token"], view, scenario)] = str(error)
    assert checks == 264 and failed == {}


@pytest.mark.parametrize("view", VIEWS)
def test_the_findings_rows_103_and_108_hold(view: str) -> None:
    """``expected-findings.tsv``: one ``part.not_read``, the numbering part, in every view. docx4j's table has no
    ``part.absent`` row for 104 and 109 (WD 0.76, this package's own here): those raise one each, and nothing else."""
    rows = [row for row in table(BROKEN / "expected-findings.tsv") if row["case"] in ("103", "108")]
    assert len(rows) == 2
    for row in rows:
        result = _broken(row["fixture"], view, row["scenario"])
        found = [w for w in result.warnings if (w.kind, w.selector) == (row["kind"], row["selector"])]
        assert len(found) == int(row["expected"])
    for name in ("broken-part-numbering-absent.docx", "broken-part-numbering-order-absent.docx"):
        assert _warnings(_broken(name, view, "default")) == [(TextWarning.PART_ABSENT, NUMBERING_PART)]


def test_the_content_api_is_unchanged() -> None:
    """Q7: the content API's lists are Office JS's. An absent numbering part is no list there, and an unreadable one is
    refused, as CR-031 A2 has it; the text model's reading is attached to nothing."""
    absent = load(BROKEN / "broken-part-numbering-absent.docx")
    extract(absent, LABELS)
    paragraphs = [p for p in absent.body.paragraphs if "item" in p.text or "heading" in p.text]
    assert len(paragraphs) == 4 and not any(p.is_list_item for p in paragraphs)
    assert absent.body.lists == []
    cut = load(BROKEN / "broken-part-numbering.docx")
    extract(cut, LABELS)
    with pytest.raises(Docx4JException) as raised:
        cut.body.lists  # noqa: B018
    assert raised.value is cut.main_document_part.numbering_definitions_part.unreadable
    assert cut.get_property_resolver() is not None and type(cut.get_property_resolver()).__name__ == "PropertyResolver"


def test_a_reading_writes_nothing_over_the_default_definition() -> None:
    """Built in memory and never attached: the absent part stays absent, a save writes what was read."""
    for name in ("broken-part-numbering-absent.docx", "broken-part-numbering.docx"):
        package = load(BROKEN / name)
        before = package.save()
        extract(package, LABELS)
        markdown(extract(package), package)
        assert package.save() == before, name
    assert load(BROKEN / "broken-part-numbering-absent.docx").main_document_part.numbering_definitions_part is None


# --- the definition itself --------------------------------------------------------------

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def test_the_definition_is_word_s_repaired_save_s_less_the_level_s_style() -> None:
    """Nine decimal levels on one ``w:abstractNum`` 0, Word's indents and ``num`` tabs, no ``w:pStyle`` (section 4.1);
    Word's own repaired numbering part has the same levels, with ``w:pStyle`` Heading1 on level 0 (section 2)."""
    tree = default_numbering(["2", "2", "5"])
    (abstract,) = tree.findall(f"{_W}abstractNum")
    assert abstract.get(f"{_W}abstractNumId") == "0"
    assert abstract.find(f"{_W}multiLevelType").get(f"{_W}val") == "multilevel"
    levels = abstract.findall(f"{_W}lvl")
    assert len(levels) == 9 and tree.find(f".//{_W}pStyle") is None
    word = _unzip((BROKEN / "broken-part-numbering-word365.docx").read_bytes())["word/numbering.xml"]
    from lxml import etree

    word_levels = etree.fromstring(word).find(f"{_W}abstractNum").findall(f"{_W}lvl")
    for n, (ours, theirs) in enumerate(zip(levels, word_levels, strict=True)):
        assert ours.get(f"{_W}ilvl") == theirs.get(f"{_W}ilvl") == str(n)
        for path in ("start", "numFmt", "lvlText", "lvlJc", "pPr/tabs/tab", "pPr/ind"):
            qualified = _W + path.replace("/", "/" + _W)
            assert dict(ours.find(qualified).attrib) == dict(theirs.find(qualified).attrib), (n, path)
        assert (theirs.find(f"{_W}pStyle") is not None) == (n == 0)
    assert [num.get(f"{_W}numId") for num in tree.findall(f"{_W}num")] == ["2", "5"]
    assert all(num.find(f"{_W}lvlOverride") is None for num in tree.findall(f"{_W}num"))


def test_an_instance_is_made_for_a_num_id_the_first_time_it_is_asked_for() -> None:
    """A ``w:numId`` no style names restarts, one a style names is plain, 0 and a form Word refuses name none; the
    instances are made into the definition's tree, which no part holds."""
    package = load(BROKEN / "broken-part-numbering-absent.docx")
    emulator = DefaultNumberingEmulator(package)
    instances = emulator.instance_list_definitions
    assert sorted(instances) == ["2"]  # Heading1's
    assert instances.get("7") is not None and "7" in instances and "9" in instances
    assert instances.get("0") is None and "0" not in instances and instances.get("x") is None
    assert sorted(instances) == ["2", "7", "9"]
    assert not instances["2"].level("0").has_start_override and instances["7"].level("8").has_start_override
    assert instances["7"].abstract_definition is instances["2"].abstract_definition
    assert [num.get(f"{_W}numId") for num in emulator.part.findall(f"{_W}num")] == ["2", "7", "9"]
    assert isinstance(emulator.resolver, DefaultNumberingResolver) and emulator.resolver.numbering_indents is emulator
    assert package.main_document_part.numbering_definitions_part is None
    assert DefaultNumberingEmulator(package, read_styles=False).resolver is None
    assert sorted(DefaultNumberingEmulator(package, read_styles=False).instance_list_definitions) == []


# --- the WD's unmeasured cases, pinned as the model predicts them (REQ-510, section 5.2) ------

_STYLES = (
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:numPr><w:numId w:val="2"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:numPr><w:numId w:val="4"/></w:numPr><w:outlineLvl w:val="1"/></w:pPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Indented"><w:name w:val="Indented"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:numPr><w:numId w:val="2"/></w:numPr><w:ind w:left="1440" w:right="360"/></w:pPr></w:style>'
    "</w:styles>"
)
_STYLES_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"
_STYLES_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"


def _heading(text: str, style: str = "Heading1") -> str:
    return f'<w:p><w:pPr><w:pStyle w:val="{style}"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>'


def _item(text: str, num_id: str = "1", ilvl: int = 0) -> str:
    return (
        f'<w:p><w:pPr><w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/></w:numPr></w:pPr>'
        f"<w:r><w:t>{text}</w:t></w:r></w:p>"
    )


def _without_numbering(*paragraphs: str, styles: bool = True) -> Any:
    document = MiniDocx.body("".join(paragraphs))
    if styles:
        document = document.part("styles.xml", _STYLES_TYPE, _STYLES_REL, "rIdStyles", _STYLES)
    return document.load()


def _labelled(package: Any) -> list[str]:
    result = extract(package, LABELS)
    return [(b.list_label or "").replace("\t", " ") + b.text for b in result.blocks]


def test_unmeasured_a_plain_instance_after_the_restarting_one_continues_the_count() -> None:
    """Predicted (REQ-510): the headings' plain instance, used after the direct one counted, goes on at 3."""
    package = _without_numbering(_item("item one"), _item("item two"), _heading("heading one"), _item("item three"))
    assert _labelled(package) == ["1. item one", "2. item two", "3. heading one", "4. item three"]


def test_unmeasured_two_direct_num_ids_each_restart_at_their_first() -> None:
    """Predicted: each direct ``w:numId`` has its own restarting instance, so each restarts at its first paragraph, and
    the shared count goes on from the last."""
    package = _without_numbering(
        _heading("heading one"), _item("a1"), _item("a2"), _item("b1", "3"), _item("b2", "3"), _heading("heading two")
    )
    assert _labelled(package) == ["1. heading one", "1. a1", "2. a2", "1. b1", "2. b2", "3. heading two"]


@pytest.mark.parametrize("styles", [True, False])
def test_unmeasured_no_style_numbered_paragraph(styles: bool) -> None:
    """Predicted: the direct items alone count 1, 2, 3, whether or not a style names a list."""
    package = _without_numbering(_item("one"), _item("two"), _item("three"), styles=styles)
    assert _labelled(package) == ["1. one", "2. two", "3. three"]
    assert _warnings(extract(package)) == [(TextWarning.PART_ABSENT, NUMBERING_PART)]


def test_each_paragraph_at_its_own_level() -> None:
    """``%{n+1}.`` at level n, its indent 720·(n+1), hanging 720, and a deeper level restarted by a shallower one."""
    items = (_item("a"), _item("a.a", ilvl=1), _item("a.b", ilvl=1), _item("b"), _item("b.a", ilvl=1))
    package = _without_numbering(*items)
    result = extract(package, LABELS)
    assert [(b.list_label or "").replace("\t", " ") + b.text for b in result.blocks] == [
        "1. a", "1. a.a", "2. a.b", "2. b", "1. b.a",
    ]  # fmt: skip
    assert [(b.indent_left, b.indent_hanging, b.numbering.level_text) for b in result.blocks][:2] == [
        (720, 720, "%1."),
        (1440, 720, "%2."),
    ]


def test_a_second_style_numbered_at_the_same_level_owns_nothing() -> None:
    """The model's owner rule over one abstract definition (unmeasured): Heading1 and Heading2 each name a plain
    instance at level 0, the level is the first style's in styles.xml order, so a Heading2 paragraph has no label and
    isn't counted; it still needed the definitions, and raises ``part.absent``."""
    package = _without_numbering(_heading("one"), _heading("other", "Heading2"), _heading("two"))
    assert _labelled(package) == ["1. one", "other", "2. two"]
    assert _warnings(extract(package, LABELS)) == [(TextWarning.PART_ABSENT, NUMBERING_PART)]


def test_a_list_named_nowhere_raises_nothing() -> None:
    """No paragraph naming a list, or one naming ``w:numId`` 0: nothing needed, nothing said."""
    package = _without_numbering(_heading("x", "Normal"), _item("off", "0"))
    result = extract(package, LABELS)
    assert result.warnings == [] and [b.list_label for b in result.blocks] == [None, None]
    assert extract(_without_numbering(_item("off", "0"), styles=False)).warnings == []


def test_a_num_id_0_reads_the_same_before_and_after_the_first_list() -> None:
    """Section 13.4: a paragraph reads as it would were the default definition the document's from the start. A style
    naming a list with an indent of its own, under a paragraph's ``w:numId`` 0, loses its inherited left and hanging
    indents (CR-036's rule, the list existing on the default definition), the right one staying, before the first
    numbered paragraph as after it; and the reading's resolver is the package's until a merge meets a ``w:numPr``."""
    off = (
        '<w:p><w:pPr><w:pStyle w:val="Indented"/><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr>'
        "<w:r><w:t>off</w:t></w:r></w:p>"
    )
    package = _without_numbering(off, _item("item"), off)
    blocks = extract(package, LABELS).blocks
    assert [(b.text, b.list_label, b.indent_left, b.indent_hanging) for b in blocks] == [
        ("off", None, None, None),
        ("item", "1.\t", 720, 720),
        ("off", None, None, None),
    ]
    plain = _without_numbering(_heading("x", "Normal"))
    from docx4j_py.model.text.trees import PackageTrees

    trees = PackageTrees(plain)
    assert trees.resolver is plain.get_property_resolver() and trees._default_numbering is None
