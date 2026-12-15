from xlreview.align import align_rows, align_sheets
from xlreview.workbook import load

BASE = {
    "A1": "Product",
    "B1": "Units",
    "C1": "Price",
    "D1": "Revenue",
    "A2": "Ant",
    "B2": 1,
    "C2": 10,
    "D2": "=B2*C2",
    "A3": "Bee",
    "B3": 2,
    "C3": 20,
    "D3": "=B3*C3",
    "A4": "Cat",
    "B4": 3,
    "C4": 30,
    "D4": "=B4*C4",
    "A6": "Total",
    "D6": "=SUM(D2:D4)",
}


def sheet(make, name, cells):
    return load(make(name, {"S": cells})).sheet("S")


def test_identical_rows_pair_one_to_one(make):
    a = sheet(make, "a.xlsx", BASE)
    result = align_rows(a, sheet(make, "b.xlsx", BASE))
    assert result.pairs == [(r, r) for r in range(1, 7)]
    assert not result.inserted and not result.deleted


def test_an_inserted_row_shifts_the_rest(make):
    cells = {k: v for k, v in BASE.items() if not k.endswith("6")}
    cells.update({"A3": "New", "B3": 9, "C3": 9, "D3": "=B3*C3"})
    for row, (name, units, price) in enumerate([("Bee", 2, 20), ("Cat", 3, 30)], start=4):
        cells.update({f"A{row}": name, f"B{row}": units, f"C{row}": price, f"D{row}": f"=B{row}*C{row}"})
    cells.update({"A7": "Total", "D7": "=SUM(D2:D5)"})
    result = align_rows(sheet(make, "a.xlsx", BASE), sheet(make, "b.xlsx", cells))
    assert result.inserted == [3]
    assert result.mapping == {1: 1, 2: 2, 3: 4, 4: 5, 5: 6, 6: 7}


def test_a_deleted_row_shifts_the_rest_up(make):
    cells = {k: v for k, v in BASE.items() if k[1:] in ("1", "2")}
    cells.update({"A3": "Cat", "B3": 3, "C3": 30, "D3": "=B3*C3", "A5": "Total", "D5": "=SUM(D2:D3)"})
    result = align_rows(sheet(make, "a.xlsx", BASE), sheet(make, "b.xlsx", cells))
    assert result.deleted == [3]
    assert result.mapping == {1: 1, 2: 2, 4: 3, 5: 4, 6: 5}


def test_every_formula_changed_and_a_row_inserted(make):
    new = {k: v for k, v in BASE.items() if not k.endswith("6")}
    new.update({"A2": "New", "B2": 5, "C2": 5})
    for row, (name, units, price) in enumerate([("Ant", 1, 10), ("Bee", 2, 20), ("Cat", 3, 30)], start=3):
        new.update({f"A{row}": name, f"B{row}": units, f"C{row}": price, f"D{row}": f"=B{row}*C{row}*1.19"})
    new["D2"] = "=B2*C2*1.19"
    new.update({"A7": "Total", "D7": "=SUM(D2:D5)"})
    result = align_rows(sheet(make, "a.xlsx", BASE), sheet(make, "b.xlsx", new))
    assert result.inserted == [2]
    assert result.mapping[2] == 3 and result.mapping[4] == 5 and result.mapping[6] == 7


def test_sheets_matched_by_name_and_renames_by_content(make):
    old = load(make("a.xlsx", {"Sales": BASE, "Notes": {"A1": "x"}, "Gone": {"A1": "only here"}}))
    new = load(make("b.xlsx", {"Revenue": BASE, "Notes": {"A1": "x"}, "Fresh": {"Z9": 1}}))
    result = align_sheets(old, new)
    assert ("Sales", "Revenue") in result.pairs and ("Notes", "Notes") in result.pairs
    assert result.renames == {"Sales": "Revenue"}
    assert result.removed == ["Gone"] and result.added == ["Fresh"]
