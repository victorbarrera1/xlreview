import pytest

from xlreview import show
from xlreview.workbook import load

from .test_diff import ROWS, table


def book(make):
    sheets = {"Sales": table(ROWS), "Inputs": {"A1": "VAT", "B1": 0.19}}
    return load(make("book.xlsx", sheets, values={("Sales", "D7"): 300}))


def test_map_groups_formulas_and_constants(make):
    data = show.book_map(book(make))
    sales = data["sheets"][0]
    assert sales["header"] == {"row": 1, "labels": ["Product", "Units", "Price", "Revenue"]}
    assert sales["formula_blocks"][0] == {"range": "D2:D5", "formula": "=B2*C2", "cells": 4, "label": "Ant"}
    assert sales["formula_blocks"][1]["value"] == "300"
    assert sales["constants"]["numbers"] == ["B2:C5"]


def test_text_map(make):
    out = show.text(book(make))
    assert out.splitlines()[0] == "book.xlsx: 2 sheets, 5 formulas, recalculated: yes"
    assert "    D2:D5        =B2*C2  4 cells, same formula  [Ant]" in out
    assert "    D7           =SUM(D2:D5)  = 300  [Total]" in out
    assert "[Inputs] A1:B1, 2 cells, 0 formulas" in out


def test_cells_of_a_range(make):
    items = show.cells(book(make), "Sales!C2:D2")
    assert items == [
        {"cell": "Sales!C2", "value": "10"},
        {"cell": "Sales!D2", "formula": "=B2*C2", "value": None},
    ]
    assert show.cells_text(items) == "Sales!C2  10\nSales!D2  =B2*C2  = (not calculated)\n"


def test_cells_refuses_huge_ranges_and_unknown_sheets(make):
    with pytest.raises(ValueError, match="more than 500"):
        show.cells(book(make), "A1:Z100")
    with pytest.raises(ValueError, match="no sheet"):
        show.cells(book(make), "Nope!A1")


def test_textconv_has_one_line_per_row(make):
    out = show.textconv(book(make))
    assert "[Sales]" in out and "2: A2=Ant | B2=1 | C2=10 | D2==B2*C2" in out
