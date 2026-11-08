"""The session's findings recorded on every save: CR-033 Phase A (D1, D2; the repair policy's P6).

The default save, outside the test suite's :func:`checking`, walks the validator over the parts it re-marshals and
records what this session introduced in ``last_save.introduced``, with one WARNING log line, where it wrote it
silently before. ``check=True`` still refuses; ``check=False`` skips the walk. A part's source findings are computed
once per source, so a document already holding one no longer parses its source again on every save.
"""

from __future__ import annotations

import logging
from pathlib import Path
from typing import Any

import pytest

import docx4j_py.wml as W
from docx4j_py import validator
from docx4j_py.child import unchecked
from docx4j_py.model.content import SaveCheckError
from docx4j_py.openpackaging.api import create_package, load
from docx4j_py.openpackaging.parts.xml_part import XmlPart
from docx4j_py.openpackaging.save import checking
from docx4j_py.wml import el, p, r, tbl

LOGGER = "docx4j_py.openpackaging"


def _table(*cells: Any) -> Any:
    return W.Tbl(content=[W.Tr(content=list(cells))])


def _wrong_single_field(body: Any) -> None:
    """A ``PPr`` in ``w:pPrChange``, declared ``CT_PPrBase``: written with an ``xsi:type``, which Word doesn't write."""
    change = el.pPrChange(id=1, author="a")
    change.p_pr = W.PPr()  # a single-valued field is never adopted, so only the validator sees it
    paragraph = p("x")
    paragraph.p_pr = el.pPr(p_pr_change=change)
    body.content.append(paragraph)


def _list_assigned_whole(body: Any) -> None:
    body.content = [p("kept"), r("a run in the body")]  # a plain list: no add-time check


def _cell_emptied(body: Any) -> None:
    with unchecked():
        body.content.append(_table(W.Tc()))


def _value_out_of_range(body: Any) -> None:
    paragraph = p("x")
    with unchecked():
        paragraph.p_pr = el.pPr(ind=el.ind(left=70000))
    body.content.append(paragraph)


ROUTES = {
    "a wrong single-valued field": (_wrong_single_field, "target.misplaced"),
    "a list assigned whole": (_list_assigned_whole, "target.misplaced"),
    "a cell emptied": (_cell_emptied, "cell.no_end_paragraph"),
    "a value out of range": (_value_out_of_range, "value.out_of_range"),
}


def _built(route: str) -> Any:
    package = create_package()
    ROUTES[route][0](package.main_document_part.contents.body)
    return package


@pytest.mark.parametrize("route", ROUTES)
def test_the_default_save_writes_what_the_session_introduced_and_records_it(route: str, caplog: pytest.LogCaptureFixture) -> None:
    package = _built(route)
    with checking(False), caplog.at_level(logging.WARNING, logger=LOGGER):
        data = package.save()
    assert data
    report = package.last_save
    assert report.checked is True
    assert [finding.code for finding in report.introduced] == [ROUTES[route][1]]
    assert report.introduced[0].part_name == "/word/document.xml" and report.findings == []
    [line] = [record.getMessage() for record in caplog.records if record.name.startswith(LOGGER)]
    assert line.startswith(f"save wrote 1 finding this session introduced; the first: {ROUTES[route][1]} at /word/document.xml /w:")
    assert line.endswith("last_save.introduced holds it")


@pytest.mark.parametrize("route", ROUTES)
def test_check_true_still_refuses_it_and_so_does_the_suite_s_default(route: str) -> None:
    package = _built(route)
    with pytest.raises(SaveCheckError) as raised:
        package.save(check=True)
    assert raised.value.code == ROUTES[route][1]
    with checking(True), pytest.raises(SaveCheckError):
        package.save()


def test_check_false_records_nothing_and_walks_nothing(monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture) -> None:
    package = _built("a list assigned whole")
    calls: list[Any] = []
    real = validator.part_findings
    monkeypatch.setattr(validator, "part_findings", lambda *args, **kwargs: calls.append(args) or real(*args, **kwargs))
    with caplog.at_level(logging.WARNING, logger=LOGGER):
        package.save(check=False)
    assert calls == []
    assert package.last_save.checked is False and package.last_save.introduced == [] and package.last_save.findings == []
    assert not [record for record in caplog.records if record.name.startswith(LOGGER)]


def test_two_findings_say_so_in_the_plural(caplog: pytest.LogCaptureFixture) -> None:
    package = create_package()
    body = package.main_document_part.contents.body
    _cell_emptied(body)
    _wrong_single_field(body)
    with checking(False), caplog.at_level(logging.WARNING, logger=LOGGER):
        package.save()
    assert [finding.code for finding in package.last_save.introduced] == ["cell.no_end_paragraph", "target.misplaced"]
    [line] = [record.getMessage() for record in caplog.records if record.name.startswith(LOGGER)]
    assert line.startswith("save wrote 2 findings this session introduced; the first: cell.no_end_paragraph")
    assert line.endswith("last_save.introduced holds them")


def _carrying(tmp_path: Path) -> Path:
    """A file whose main part already holds a cell that ends with a table."""
    package = create_package()
    with unchecked():
        package.main_document_part.contents.body.content.append(_table(W.Tc(content=[p("a"), tbl([["x"]])])))
    path = tmp_path / "cell.docx"
    package.save(path, check=False)
    return path


def test_a_finding_the_source_held_is_carried_not_introduced(tmp_path: Path, caplog: pytest.LogCaptureFixture) -> None:
    loaded = load(_carrying(tmp_path))
    loaded.main_document_part.contents.body.content.append(p("an edit elsewhere"))
    with checking(False), caplog.at_level(logging.WARNING, logger=LOGGER):
        loaded.save()
    assert [finding.code for finding in loaded.last_save.findings] == ["cell.no_end_paragraph"]
    assert loaded.last_save.introduced == []
    assert not [record for record in caplog.records if record.name.startswith(LOGGER)]


def test_a_clean_save_records_nothing(caplog: pytest.LogCaptureFixture) -> None:
    package = create_package()
    package.main_document_part.contents.body.content.append(p("fine"))
    with checking(False), caplog.at_level(logging.WARNING, logger=LOGGER):
        package.save()
    assert package.last_save.checked is True and package.last_save.introduced == [] and package.last_save.findings == []
    assert not [record for record in caplog.records if record.name.startswith(LOGGER)]


def test_the_source_s_findings_are_read_once_per_source(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """D2: a document carrying a finding parses its source once, not on every save; a reopen reads the new source."""
    path = tmp_path / "over.docx"
    path.write_bytes(_carrying(tmp_path).read_bytes())
    loaded = load(path)
    loaded.main_document_part.contents.body.content.append(p("an edit elsewhere"))
    parses: list[str] = []
    real = XmlPart.source_tree
    monkeypatch.setattr(XmlPart, "source_tree", lambda self: parses.append(str(self.part_name)) or real(self))
    for check in (None, None, True):
        with checking(False):
            loaded.save(check=check)
        assert [finding.code for finding in loaded.last_save.findings] == ["cell.no_end_paragraph"]
    assert parses == ["/word/document.xml"]
    loaded.save(path, check=False)  # over its own source: the store is reopened, a new generation
    with checking(False):
        loaded.save()
    assert parses == ["/word/document.xml", "/word/document.xml"]
    assert [finding.code for finding in loaded.last_save.findings] == ["cell.no_end_paragraph"]


def test_the_cache_hands_out_a_copy() -> None:
    package = create_package()
    with unchecked():
        package.main_document_part.contents.body.content.append(_table(W.Tc()))
    part = package.main_document_part
    first = part.source_findings()
    first["anything"] += 1
    assert "anything" not in part.source_findings()
