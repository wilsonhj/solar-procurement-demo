"""Demo behavior and archive checks adapted from procurement-agent (Apache-2.0)."""

from pathlib import Path
from zipfile import ZipFile

import pytest
from openpyxl import load_workbook

from demo import export

SAMPLE = Path(__file__).parent / "examples" / "modules.csv"


def test_conflicts_stay_open_and_conditions_remain_separate(tmp_path):
    path = tmp_path / "report.xlsx"
    export(SAMPLE, path)
    book = load_workbook(path)
    sheet = book["Comparison"]
    assert list(sheet.values)[1:] == [
        ("Example A", "DEMO-410", "NOCT", 308, "Single source", "A-thermal"),
        ("Example A", "DEMO-410", "STC", None, "Needs review", "A-addendum, A-sheet"),
        ("Example B", "DEMO-425", "STC", 425, "Agreed", "B-addendum, B-sheet"),
    ]
    assert book["Evidence"].max_row == 6


def test_review_keeps_both_original_values(tmp_path):
    path = tmp_path / "reviewed.xlsx"
    export(SAMPLE, path, select="A-addendum")
    book = load_workbook(path)
    assert list(book["Comparison"].values)[2][3:] == (415, "Reviewed", "A-addendum")
    assert {row[3] for row in list(book["Evidence"].values)[1:]} == {308, 410, 415, 425}


@pytest.mark.parametrize("selection", ["unknown", "B-sheet", "A-thermal"])
def test_only_a_disputed_source_can_be_selected(tmp_path, selection):
    with pytest.raises(ValueError, match="disputed"):
        export(SAMPLE, tmp_path / "bad.xlsx", select=selection)


def test_archive_is_stable_across_input_order(tmp_path):
    lines = SAMPLE.read_text().splitlines()
    other = tmp_path / "reversed.csv"
    other.write_text("\n".join([lines[0], *reversed(lines[1:])]))
    first, second = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    export(SAMPLE, first)
    export(other, second)
    assert first.read_bytes() == second.read_bytes()
    with ZipFile(first) as archive:
        assert {info.date_time for info in archive.infolist()} == {
            (1980, 1, 1, 12, 0, 0)
        }
        assert b"1980-01-01T12:00:00Z" in archive.read("docProps/core.xml")


def test_formula_like_text_is_literal_on_both_sheets(tmp_path):
    source = tmp_path / "formula.csv"
    source.write_text(SAMPLE.read_text().replace("Example A", "=1+2"))
    path = tmp_path / "report.xlsx"
    export(source, path)
    for sheet in load_workbook(path):
        assert sheet["A2"].value == "'=1+2"
        assert sheet["A2"].data_type == "s"


@pytest.mark.parametrize("bad", ["NaN", "-1", "inf", "0"])
def test_invalid_power_is_rejected(tmp_path, bad):
    source = tmp_path / "invalid.csv"
    source.write_text(SAMPLE.read_text().replace(",410,", f",{bad},"))
    with pytest.raises(ValueError):
        export(source, tmp_path / "bad.xlsx")


def test_ambiguous_source_is_rejected(tmp_path):
    source = tmp_path / "duplicate.csv"
    source.write_text(SAMPLE.read_text().replace("A-sheet", "A-addendum"))
    with pytest.raises(ValueError, match="duplicate"):
        export(source, tmp_path / "bad.xlsx")
