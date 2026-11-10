"""A property field, or the metadata, over a properties part absent or unreadable, read as Word reads it. CR-034 Phase A.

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
    PRINTDATE keeps its cached result; DOCPROPERTY of a date with no picture is the property's lexical form, where Word
    writes its locale's date (docx4j's open item)."""
    ours, warned = _cd_read("cd-00-control")
    word = _cd_word("cd-00-control")
    assert {line: ours[line] for line in PICTURES} == {line: word[line] for line in PICTURES}
    assert ours["docproperty-createtime-picture"] == "2001-02-03 15:05:00"
    assert (ours["printdate"], ours["printdate-picture"]) == ("PRINTDATE_STALE", "PRINTDATE_PICTURE_STALE")
    assert ours["docproperty-createtime"] == "2001-02-03T04:05:06Z" and word["docproperty-createtime"] == "3/02/2001 3:05 PM"
    assert ours["docproperty-lastsavedtime"] == "2002-03-04T05:06:07Z"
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
    assert evaluate(" DOCPROPERTY CreateTime ", context) == "2001-02-03T04:05:06Z", "no picture: as before"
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
