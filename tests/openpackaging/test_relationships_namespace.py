"""A relationships part in a wrong namespace, read by local name under ``repair="word"``: CR-033 Phase C (D5).

Word repairs such a part and reads every ``Relationship`` by its local name, element by element: the root's
namespace and each child's are ignored (the portfolio's ``rels-namespace`` round, ``tests/fixtures/rels-namespace/``;
WD REQ-207 and section 8's NOTE). Under ``LoadOptions(repair="word")`` or ``"all"`` this package does the same, records
one ``RelationshipsNamespace`` (``package.relationships_namespace``) per part, and a save writes the part in the
relationships namespace. The default refuses the load, as CR-031 section 13 has it, the message naming the option.
"""

from __future__ import annotations

import hashlib
import io
import logging
import zipfile
from pathlib import Path

import pytest
from lxml import etree

from docx4j_py import load
from docx4j_py.model.text import TextWarning, extract, plain_text
from docx4j_py.openpackaging import LoadOptions, RelationshipsNamespace
from docx4j_py.openpackaging.exceptions import Docx4JException

FIXTURES = Path(__file__).resolve().parents[1] / "fixtures" / "rels-namespace"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"

#: Each file Word repairs, the relationships part it reads by local name, how many it holds, and its control.
WRONG = {
    "rn-02-plain-wrong": ("/word/_rels/document.xml.rels", 2, "rn-00-control-plain"),
    "rn-03-rich-wrong": ("/word/_rels/document.xml.rels", 4, "rn-01-control-rich"),
    "rn-04-plain-no-namespace": ("/word/_rels/document.xml.rels", 2, "rn-00-control-plain"),
    "rn-05-plain-root-wrong": ("/word/_rels/document.xml.rels", 2, "rn-00-control-plain"),
    "rn-06-plain-children-wrong": ("/word/_rels/document.xml.rels", 2, "rn-00-control-plain"),
    "rn-07-plain-one-wrong": ("/word/_rels/document.xml.rels", 2, "rn-00-control-plain"),
    "rn-09-package-rels-wrong": ("/_rels/.rels", 1, "rn-00-control-plain"),
}
WORD = LoadOptions(repair="word")


def source(name: str) -> bytes:
    return (FIXTURES / f"{name}.docx").read_bytes()


def words(package: object) -> list[str]:
    return plain_text(extract(package)).split()


def word_words(name: str) -> list[str]:
    return (FIXTURES / f"{name}-word365.txt").read_text(encoding="utf-8").split()


def test_every_fixture_is_the_file_word_read() -> None:
    listed = dict(reversed(line.split()) for line in (FIXTURES / "SHA1SUMS").read_text().splitlines())
    assert set(listed) == {path.name for path in FIXTURES.iterdir()} - {"SHA1SUMS", "README.md"}
    for name, digest in listed.items():
        assert hashlib.sha1((FIXTURES / name).read_bytes()).hexdigest() == digest, name


@pytest.mark.parametrize("name", WRONG)
def test_word_reads_each_as_its_control(name: str) -> None:
    """The oracle: Word's text save of each is its control's."""
    assert word_words(name) == word_words(WRONG[name][2])


@pytest.mark.parametrize("name", WRONG)
def test_the_default_refuses_it_naming_the_option(name: str) -> None:
    with pytest.raises(Docx4JException) as raised:
        load(source(name))
    message = str(raised.value)
    assert message.startswith(f"Problem with part {WRONG[name][0]}: ")
    assert message.endswith('LoadOptions(repair="word") reads its relationships by local name, as Word\'s repair does')


@pytest.mark.parametrize("repair", ["word", "all"])
@pytest.mark.parametrize("name", WRONG)
def test_under_word_s_repair_it_reads_as_its_control_and_says_so_once(name: str, repair: str, caplog: pytest.LogCaptureFixture) -> None:
    part_name, count, control = WRONG[name]
    with caplog.at_level(logging.WARNING, logger="docx4j_py.openpackaging"):
        package = load(source(name), options=LoadOptions(repair=repair))
    assert [w for w in package.warnings if isinstance(w, RelationshipsNamespace)] == [RelationshipsNamespace(part_name, count)]
    assert [r.getMessage() for r in caplog.records if "wrong namespace" in r.getMessage()] == [
        f"{part_name} is in a wrong namespace: {count} relationship{'' if count == 1 else 's'} read by local name, "
        "as Word's repair reads them (REQ-207)"
    ]
    result = extract(package)
    assert plain_text(result).split() == words(load(source(control)))
    raised = [(w.selector, w.detail) for w in result.warnings if w.kind == TextWarning.PACKAGE_RELATIONSHIPS_NAMESPACE]
    assert raised == [(part_name, count)]
    assert result.metadata["repaired"] == "word"


@pytest.mark.parametrize("name", WRONG)
def test_a_save_writes_them_in_the_relationships_namespace_and_reloads_with_nothing_said(name: str) -> None:
    saved = load(source(name), options=WORD).save()
    with zipfile.ZipFile(io.BytesIO(saved)) as z:
        for entry in z.namelist():
            if entry.endswith(".rels"):
                root = etree.fromstring(z.read(entry))
                assert root.tag == f"{{{REL}}}Relationships" and all(child.tag == f"{{{REL}}}Relationship" for child in root), entry
        assert len(z.namelist()) == len(zipfile.ZipFile(io.BytesIO(source(WRONG[name][2]))).namelist())
    again = load(saved)
    assert again.warnings == []
    assert words(again) == words(load(source(WRONG[name][2])))


def test_strict_doesn_t_refuse_it_under_the_option() -> None:
    package = load(source("rn-02-plain-wrong"), options=LoadOptions(strict=True, repair="word"))
    assert words(package) == ["STYLED_WORDS"]


@pytest.mark.parametrize("name", ["rn-00-control-plain", "rn-01-control-rich"])
def test_a_control_says_nothing_under_the_option(name: str) -> None:
    package = load(source(name), options=WORD)
    assert package.warnings == []
    assert extract(package).metadata["repaired"] == "none"


def test_a_root_of_another_name_is_refused_under_the_option_too() -> None:
    """A wrong local name is unmeasured (WD section 8's NOTE)."""
    with zipfile.ZipFile(io.BytesIO(source("rn-00-control-plain"))) as zin:
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w") as zout:
            for info in zin.infolist():
                data = zin.read(info.filename)
                if info.filename == "word/_rels/document.xml.rels":
                    data = data.replace(b"<Relationships ", b"<Relations ").replace(b"</Relationships>", b"</Relations>")
                zout.writestr(info, data)
    with pytest.raises(Docx4JException, match=r"its root is \{.*\}Relations, not"):
        load(out.getvalue(), options=WORD)


def test_the_record_is_plain_data() -> None:
    record = RelationshipsNamespace("/_rels/.rels", 1)
    assert record.code == "package.relationships_namespace" and record.detail == 1
    assert record.to_dict() == {"code": record.code, "part_name": "/_rels/.rels", "count": 1, "message": record.message}
    assert str(record) == "/_rels/.rels is in a wrong namespace: 1 relationship read by local name, as Word's repair reads them (REQ-207)"
