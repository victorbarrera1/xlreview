import datetime as dt

import pytest

from xlreview.workbook import WorkbookError, display, load


def test_formulas_constants_and_saved_values(make):
    path = make(
        "a.xlsx",
        {"Sales": {"A1": "Product", "B2": 3, "C2": 2.5, "D2": "=B2*C2"}},
        values={("Sales", "D2"): 7.5},
    )
    book = load(path)
    sheet = book.sheet("Sales")
    assert sheet.get(2, 4).formula == "=B2*C2" and sheet.get(2, 4).value == 7.5
    assert sheet.get(2, 2).is_number and sheet.get(1, 1).is_text
    assert book.recalculated is True
    assert book.formula_count == 1
    assert (sheet.max_row, sheet.max_col) == (2, 4)


def test_a_file_written_by_a_script_is_not_recalculated(make):
    book = load(make("b.xlsx", {"S": {"A1": 1, "B1": "=A1*2"}}))
    assert book.recalculated is False
    assert book.sheet("S").get(1, 2).cached is False


def test_no_formulas_means_recalculation_does_not_apply(make):
    assert load(make("c.xlsx", {"S": {"A1": 1}})).recalculated is None


def test_error_values_and_hidden_sheets(make):
    sheets = {"S": {"A1": "=1/0"}, "H": {"A1": 1}}
    path = make("d.xlsx", sheets, values={("S", "A1"): "#DIV/0!"}, hidden=("H",))
    book = load(path)
    assert book.sheet("S").get(1, 1).is_error
    assert book.sheet("H").hidden


def test_labels_come_from_the_left_or_the_header(make):
    cells = {"A1": "Product", "B1": "Units", "A2": "Widget", "B2": 4, "B3": 5}
    sheet = load(make("e.xlsx", {"S": cells})).sheet("S")
    assert sheet.label(2, 2) == "Widget"
    assert sheet.label(3, 2) == "Units"


def test_old_xls_and_missing_files_give_clear_errors(tmp_path):
    with pytest.raises(WorkbookError, match="not found"):
        load(tmp_path / "missing.xlsx")
    old = tmp_path / "old.xls"
    old.write_bytes(b"x")
    with pytest.raises(WorkbookError, match=".xls format"):
        load(old)
    bad = tmp_path / "bad.xlsx"
    bad.write_text("not a zip")
    with pytest.raises(WorkbookError, match="could not read"):
        load(bad)


def test_display():
    assert display(3.0) == "3" and display(0.1 + 0.2) == "0.3" and display(True) == "TRUE"
    assert display(dt.datetime(2026, 12, 15)) == "2026-12-15"
    assert display(None) == ""
