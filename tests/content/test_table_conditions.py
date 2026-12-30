"""Which conditional formats a cell is under. CR-008 section 3.1: docx4j's ``TableStyleConditionsTest``, ported."""

from __future__ import annotations

import pytest

from docx4j_py import wml
from docx4j_py.model.table import conditions as c
from docx4j_py.model.table.conditions import DEFAULT_LOOK, PRECEDENCE, Look
from docx4j_py.model.values import colour
from docx4j_py.wml import CTCnf, CTTblLook, el

ALL = Look(True, True, True, True, True, True)
NONE = Look(False, False, False, False, False, False)


def held(*names: str) -> frozenset[str]:
    return frozenset(names)


def cnf(mask: str) -> CTCnf:
    return CTCnf(val=mask)


# ---- w:tblLook


def test_the_look_from_its_attributes() -> None:
    """The attributes win over the mask where both are there, and one absent is off."""
    look = wml.wml(
        '<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="true" w:lastColumn="off" w:noHBand="0" w:noVBand="1" w:val="0000"/>'
    )
    assert Look.of(look) == Look(True, False, True, False, True, False)
    assert Look.of(wml.wml('<w:tblLook w:lastRow="on"/>')) == Look(False, True, False, False, True, True)


@pytest.mark.parametrize(
    ("mask", "look"),
    [
        ("04A0", DEFAULT_LOOK),
        ("01E0", ALL),
        ("0600", NONE),
        (" 04a0 ", DEFAULT_LOOK),
        ("", DEFAULT_LOOK),
        ("0x20", DEFAULT_LOOK),
        ("zz", DEFAULT_LOOK),
    ],
)
def test_the_look_from_the_mask(mask: str, look: Look) -> None:
    assert Look.of(CTTblLook(val=mask)) == look


def test_no_look_is_words_default() -> None:
    assert Look.of(None) == Look.of(CTTblLook()) == DEFAULT_LOOK == Look(True, False, True, False, True, False)


# ---- w:cnfStyle


def test_the_cache_mask() -> None:
    names = [
        "firstRow", "lastRow", "firstCol", "lastCol", "band1Vert", "band2Vert",
        "band1Horz", "band2Horz", "neCell", "nwCell", "seCell", "swCell",
    ]  # fmt: skip
    for index, name in enumerate(names):
        mask = "".join("1" if i == index else "0" for i in range(12))
        assert c.from_cnf(mask) == c.from_cnf(cnf(mask)) == {name}
    assert c.from_cnf("000000000000") == c.from_cnf(None) == c.from_cnf(CTCnf()) == frozenset()
    assert c.from_cnf("1") == {"firstRow"}, "a short one is read as far as it goes"


def test_the_caches_twelve_attributes() -> None:
    """docx4j ``cnfAttributes`` (CR-088 part 2): alone, beside a mask that disagrees, and an element stating nothing."""
    assert c.from_cnf(wml.wml('<w:cnfStyle w:firstRow="1"/>')) == {"firstRow"}
    assert c.from_cnf(wml.wml('<w:cnfStyle w:firstRow="1" w:val="010000000000"/>')) == {"firstRow"}
    assert c.from_cnf(wml.wml('<w:cnfStyle w:firstRow="false" w:val="010000000000"/>')) == frozenset()
    assert c.from_cnf(wml.wml('<w:cnfStyle w:firstRowFirstColumn="on"/>')) == {"nwCell"}
    assert c.from_cnf(wml.wml('<w:cnfStyle w:lastRowLastColumn="true"/>')) == {"seCell"}
    assert c.from_cnf(wml.wml('<w:cnfStyle w:oddVBand="1" w:evenHBand="1"/>')) == {"band1Vert", "band2Horz"}
    nothing = CTCnf()
    assert c.resolve(DEFAULT_LOOK, 1, 1, 0, 9, 0, 1, 4, nothing, nothing, nothing) == held("firstRow", "firstCol", "nwCell")
    assert c.row_conditions(DEFAULT_LOOK, 1, 0, 9, nothing) == {"firstRow"}


# ---- the position


def test_bands_skip_the_first_row_and_column_where_they_have_their_own() -> None:
    def at(row: int, col: int) -> frozenset[str]:
        return c.at_position(DEFAULT_LOOK, 1, 1, row, 4, col, 1, 3)

    assert at(0, 0) == held("firstRow", "firstCol", "nwCell")
    assert at(0, 1) == held("firstRow")
    assert at(1, 0) == held("band1Horz", "firstCol")
    assert [at(1, 1), at(2, 2), at(3, 2)] == [held("band1Horz"), held("band2Horz"), held("band1Horz")]


def test_bands_count_from_row_zero_where_the_first_row_has_none() -> None:
    look = Look(False, False, False, False, True, True)
    found = [c.at_position(look, 1, 1, i, 4, i, 1, 3) for i in range(3)]
    assert found == [held("band1Horz", "band1Vert"), held("band2Horz", "band2Vert"), held("band1Horz", "band1Vert")]


def test_band_sizes() -> None:
    look = Look(True, False, True, False, True, True)
    rows = [c.at_position(look, 2, 3, row, 6, 1, 1, 8) & {"band1Horz", "band2Horz"} for row in range(1, 6)]
    assert rows == [{"band1Horz"}, {"band1Horz"}, {"band2Horz"}, {"band2Horz"}, {"band1Horz"}]
    cols = [c.at_position(look, 2, 3, 1, 6, col, 1, 8) & {"band1Vert", "band2Vert"} for col in range(1, 8)]
    assert cols == [{"band1Vert"}] * 3 + [{"band2Vert"}] * 3 + [{"band1Vert"}]


def test_a_band_size_stated_nowhere_bands_nothing() -> None:
    """Word's probes T9, T10 and T11, whatever the look says."""
    assert c.row_band_size(wml.TblPr()) == c.col_band_size(None) == 0
    assert c.at_position(ALL, 0, 0, 1, 6, 1, 1, 8) == frozenset()
    assert c.h_band_rows(ALL, 0, 1, 6) is c.v_band_cols(ALL, 0, 1, 8) is None
    stated = wml.wml('<w:tblPr><w:tblStyleRowBandSize w:val="2"/><w:tblStyleColBandSize w:val="0"/></w:tblPr>')
    assert (c.row_band_size(stated), c.col_band_size(stated)) == (2, 1), "one stated is at least 1"


def test_the_last_row_and_column_and_the_corners() -> None:
    def at(row: int, col: int, span: int = 1) -> frozenset[str]:
        return c.at_position(ALL, 1, 1, row, 3, col, span, 3)

    assert at(0, 0) == held("firstRow", "firstCol", "nwCell")
    assert at(0, 2) == held("firstRow", "lastCol", "neCell")
    assert at(2, 0) == held("lastRow", "firstCol", "swCell")
    assert at(2, 2) == held("lastRow", "lastCol", "seCell")
    assert at(1, 1) == held("band1Horz", "band1Vert"), "the outer rows and columns are in no band"
    assert at(0, 1, span=2) == held("firstRow", "lastCol", "neCell"), "a cell reaching the last column is in it"
    assert at(2, 1) == held("lastRow", "band1Vert")


# ---- the caches with the position, and the look over both


def test_the_look_gates_everything() -> None:
    everything = frozenset(PRECEDENCE) - {"wholeTable"}
    assert c.gate(everything, NONE) == frozenset()
    assert c.gate(everything, DEFAULT_LOOK) == held("firstRow", "firstCol", "band1Horz", "band2Horz", "nwCell")
    assert all(ALL.allows(name) for name in PRECEDENCE) and not ALL.allows("nothing")


@pytest.mark.parametrize(
    ("look", "row", "col", "caches", "found"),
    [
        # Word's own: the row's on w:tr, the column's on w:tc, the row's again on w:p
        (DEFAULT_LOOK, 5, 0, ("000000100000", "001000000000", "000000100000"), held("band1Horz", "firstCol")),
        # a cache wins over the position
        (DEFAULT_LOOK, 5, 0, ("100000000000", "001000000000", None), held("firstRow", "firstCol", "nwCell")),
        # but a stale one can't bring in what the look has turned off
        (Look(False, False, True, False, True, False), 0, 0, ("100000000000", "001000000000", None), held("firstCol")),
        # an axis with no cache is worked out
        (DEFAULT_LOOK, 2, 0, ("000000010000", None, None), held("band2Horz", "firstCol")),
        (DEFAULT_LOOK, 0, 3, (None, None, None), held("firstRow")),
        # a paragraph's empty one doesn't silence the row's, and a paragraph's own is enough for its axis
        (DEFAULT_LOOK, 3, 1, ("000000100000", "000000000000", "000000000000"), held("band1Horz")),
        (DEFAULT_LOOK, 3, 1, (None, None, "100000000000"), held("firstRow")),
    ],
)
def test_the_caches_and_the_position(look: Look, row: int, col: int, caches: tuple, found: frozenset[str]) -> None:
    elements = [None if mask is None else cnf(mask) for mask in caches]
    assert c.resolve(look, 1, 1, row, 9, col, 1, 4, *elements) == found


def test_a_rows_own_conditions_and_the_extent_of_a_band() -> None:
    assert [c.row_conditions(DEFAULT_LOOK, 2, row, 6) for row in (0, 2, 4)] == [{"firstRow"}, {"band1Horz"}, {"band2Horz"}]
    assert c.row_conditions(DEFAULT_LOOK, 2, 4, 6, cnf("100000000000")) == {"firstRow"}
    assert c.row_conditions(NONE, 2, 4, 6, cnf("100000000000")) == frozenset()
    assert c.row_conditions(DEFAULT_LOOK, 2, 4, 6, cnf("001000000000")) == frozenset()

    assert [c.h_band_rows(DEFAULT_LOOK, 2, row, 6) for row in (0, 1, 2, 3, 5)] == [None, (1, 2), (1, 2), (3, 4), (5, 5)]
    assert c.h_band_rows(ALL, 1, 5, 6) is None and c.h_band_rows(NONE, 1, 0, 6) == (0, 0)
    look = Look(True, False, True, False, True, True)
    assert c.v_band_cols(look, 1, 0, 4) is None and c.v_band_cols(look, 2, 3, 6) == (3, 4)


def test_a_rows_cache_and_header_are_read_from_its_properties() -> None:
    tr_pr = wml.TrPr()
    assert c.row_cnf(tr_pr) is c.row_cnf(None) is None and not c.has_tbl_header(tr_pr)
    tr_pr = wml.TrPr(content=[el.cnfStyle(val="100000000000"), el.tblHeader()])
    assert c.row_cnf(tr_pr).val == "100000000000" and c.has_tbl_header(tr_pr)
    assert not c.has_tbl_header(wml.TrPr(content=[el.tblHeader(val=False)]))


# ---- a style's entries


def _style(*entries: str) -> wml.Style:
    return wml.wml(f'<w:style w:type="table" w:styleId="T">{"".join(entries)}</w:style>')


def _entry(condition: str, inside: str = "<w:rPr><w:b/></w:rPr>") -> str:
    return f'<w:tblStylePr w:type="{condition}">{inside}</w:tblStylePr>'


def test_entries_come_in_the_standards_order_whatever_the_styles() -> None:
    style = _style(*(_entry(name) for name in reversed(PRECEDENCE)))
    assert tuple(c.condition_of(e) for e in c.applicable(style, PRECEDENCE)) == PRECEDENCE
    some = c.applicable(style, {"firstRow", "band1Vert"})
    assert [c.condition_of(e) for e in some] == ["wholeTable", "band1Vert", "firstRow"]
    assert c.applicable(_style(), PRECEDENCE) == c.applicable(None, PRECEDENCE) == []


def test_later_conditions_override_earlier_ones() -> None:
    style = _style(
        _entry("firstRow", '<w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:color w:val="FF0000"/><w:sz w:val="20"/></w:rPr>'),
        _entry("firstCol", '<w:pPr><w:jc w:val="right"/></w:pPr><w:rPr><w:i/><w:color w:val="00FF00"/></w:rPr>'),
        _entry("nwCell", '<w:rPr><w:color w:val="0000FF"/></w:rPr>'),
        _entry("band1Horz", '<w:rPr><w:sz w:val="16"/><w:u w:val="single"/></w:rPr>'),
    )
    corner = c.applicable(style, {"firstCol", "firstRow", "nwCell"})
    r_pr = c.conditional_r_pr(corner)
    assert r_pr.b is not None and r_pr.i is not None and (colour(r_pr.color.val), r_pr.sz.val) == ("0000FF", 20)
    assert c.conditional_p_pr(corner).jc.val.value == "center"

    banded = c.applicable(style, {"band1Horz", "firstCol"})
    r_pr = c.conditional_r_pr(banded)
    assert (r_pr.sz.val, colour(r_pr.color.val), r_pr.b) == (16, "00FF00", None) and r_pr.i is not None
    assert c.conditional_p_pr(banded).jc.val.value == "right"
    assert c.conditional_tc_pr(banded) is c.conditional_tr_pr(banded) is None

    assert c.key({"nwCell", "firstRow", "firstCol"}) == "firstCol-firstRow-nwCell" and c.key(()) == ""


def test_row_and_cell_properties_merge_too() -> None:
    style = _style(
        _entry("firstRow", '<w:trPr><w:tblHeader/></w:trPr><w:tcPr><w:shd w:val="clear" w:fill="FF0000"/></w:tcPr>'),
        _entry("nwCell", '<w:tcPr><w:shd w:val="clear" w:fill="0000FF"/></w:tcPr>'),
    )
    corner = c.applicable(style, {"firstRow", "nwCell"})
    assert c.has_tbl_header(c.conditional_tr_pr(corner)) and colour(c.conditional_tc_pr(corner).shd.fill) == "0000FF"
    assert not any(c.formats_text(entry) for entry in corner), "neither gives text anything"
