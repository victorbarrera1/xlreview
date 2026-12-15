from xlreview.diff import rectangles, span
from xlreview.review import review

HEAD = {"A1": "Product", "B1": "Units", "C1": "Price", "D1": "Revenue"}
ROWS = [("Ant", 1, 10), ("Bee", 2, 20), ("Cat", 3, 30), ("Dog", 4, 40)]


def table(rows, formula="=B{r}*C{r}", total=True, gap=1):
    cells = dict(HEAD)
    for r, (name, units, price) in enumerate(rows, start=2):
        cells.update({f"A{r}": name, f"B{r}": units, f"C{r}": price, f"D{r}": formula.format(r=r)})
    if total:
        last = len(rows) + 1
        cells.update({f"A{last + 1 + gap}": "Total", f"D{last + 1 + gap}": f"=SUM(D2:D{last})"})
    return cells


def kinds(result):
    return [(c.kind, c.where, c.count) for c in result.changes]


def test_identical_files_have_no_changes(make):
    a = make("a.xlsx", {"S": table(ROWS)})
    b = make("b.xlsx", {"S": table(ROWS)})
    assert review(a, b).changes == []


def test_a_formula_changed_down_a_column_is_one_change(make):
    a = make("a.xlsx", {"S": table(ROWS)})
    b = make("b.xlsx", {"S": table(ROWS, "=B{r}*C{r}*1.19")})
    result = review(a, b)
    assert kinds(result) == [("formula_changed", "D2:D5", 4)]
    change = result.changes[0]
    assert (change.old, change.new, change.label) == ("=B2*C2", "=B2*C2*1.19", "Ant")


def test_an_inserted_row_is_not_a_change_to_the_formulas_below(make):
    a = make("a.xlsx", {"S": table(ROWS)})
    b = make("b.xlsx", {"S": table(ROWS[:2] + [("Eel", 5, 50)] + ROWS[2:])})
    result = review(a, b)
    assert kinds(result) == [("rows_inserted", "4", 1)]
    assert result.changes[0].new == "Eel | 5 | 50 | =B4*C4"


def test_deleted_rows_are_listed_with_their_old_content(make):
    a = make("a.xlsx", {"S": table(ROWS)})
    b = make("b.xlsx", {"S": table(ROWS[:1] + ROWS[2:])})
    result = review(a, b)
    assert kinds(result) == [("rows_deleted", "3", 1)]
    assert result.changes[0].old == "Bee | 2 | 20 | =B3*C3"


def test_inputs_hardcoded_numbers_and_new_formulas(make):
    a = make("a.xlsx", {"S": table(ROWS) | {"F1": 5}})
    new = table(ROWS) | {"F1": "=B2+1"}
    new.update({"C2": 12, "D3": 40})
    b = make("b.xlsx", {"S": new})
    result = review(a, b)
    found = {c.kind: c for c in result.changes}
    assert found["input_changed"].where == "C2" and found["input_changed"].new == "12 (+20.0%)"
    assert found["hardcoded"].where == "D3" and found["hardcoded"].old == "=B3*C3"
    assert found["formula_added"].where == "F1"


def test_added_and_cleared_cells(make):
    a = make("a.xlsx", {"S": table(ROWS) | {"F2": "note"}})
    b = make("b.xlsx", {"S": table(ROWS) | {"G2": "=D2*2", "G3": "=D3*2"}})
    result = review(a, b)
    assert ("cell_cleared", "F2", 1) in kinds(result)
    assert ("cell_added", "G2:G3", 2) in kinds(result)


def test_saved_values_show_the_impact(make):
    a = make(
        "a.xlsx", {"S": {"A1": "Rate", "B1": 0.1, "A2": "Cost", "B2": "=B1*1000"}}, values={("S", "B2"): 100}
    )
    b = make(
        "b.xlsx", {"S": {"A1": "Rate", "B1": 0.2, "A2": "Cost", "B2": "=B1*1000"}}, values={("S", "B2"): 200}
    )
    result = review(a, b)
    value = next(c for c in result.changes if c.kind == "value_changed")
    assert (value.where, value.old, value.new, value.label) == ("B2", "100", "200 (+100.0%)", "Cost")
    assert result.recalculated == {"old": True, "new": True}


def test_sheets_added_removed_renamed_and_names(make):
    a = make("a.xlsx", {"Sales": table(ROWS), "Old": {"A1": "bye"}})
    b = make("b.xlsx", {"Revenue": table(ROWS), "Extra": {"A1": 1, "A2": "=A1"}})
    result = review(a, b)
    assert ("sheet_renamed", "Revenue", 1) in kinds(result)
    assert ("sheet_added", "Extra", 1) in kinds(result)
    assert ("sheet_removed", "Old", 1) in kinds(result)
    added = next(c for c in result.changes if c.kind == "sheet_added")
    assert added.new == "A1:A2, 2 cells, 1 formulas"


def test_references_to_a_renamed_sheet_are_not_changes(make):
    a = make("a.xlsx", {"Data": table(ROWS), "Sum": {"A1": "=SUM(Data!D2:D5)"}})
    b = make("b.xlsx", {"Sales": table(ROWS), "Sum": {"A1": "=SUM(Sales!D2:D5)"}})
    assert kinds(review(a, b)) == [("sheet_renamed", "Sales", 1)]


def test_a_new_file_compared_with_nothing(make):
    b = make("b.xlsx", {"S": table(ROWS)})
    result = review(None, b)
    assert kinds(result) == [("sheet_added", "S", 1)]


def test_to_dict_has_a_summary(make):
    a = make("a.xlsx", {"S": table(ROWS)})
    b = make("b.xlsx", {"S": table(ROWS, "=B{r}*C{r}*2")})
    data = review(a, b).to_dict()
    assert data["summary"]["changes"] == 1 and data["summary"]["cells_changed"] == 4
    assert data["changes"][0]["items"][0]["where"] == "D2"


def test_rectangles_merge_columns_with_the_same_rows():
    assert [span(r) for r in rectangles([(2, 2), (3, 2), (2, 3), (3, 3), (6, 2)])] == ["B2:C3", "B6"]
