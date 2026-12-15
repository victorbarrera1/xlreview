from xlreview.review import review

from .test_diff import ROWS, table


def rules(result):
    return [(r.rule, r.where) for r in result.risks]


def test_number_typed_over_a_formula(make):
    a = make("a.xlsx", {"S": table(ROWS)}, values={("S", "D3"): 40})
    b = make("b.xlsx", {"S": table(ROWS) | {"D3": 45}})
    risk = review(a, b).risks[0]
    assert (risk.rule, risk.severity, risk.where) == ("hardcoded-over-formula", "risk", "D3")
    assert risk.message == "45 typed over =B3*C3 = 40; it will not update anymore"


def test_a_formula_that_breaks_its_column(make):
    a = make("a.xlsx", {"S": table(ROWS)})
    b = make("b.xlsx", {"S": table(ROWS) | {"D3": "=B3*C2"}})
    assert ("inconsistent-formula", "D3") in rules(review(a, b))


def test_a_column_changed_as_a_whole_is_consistent(make):
    a = make("a.xlsx", {"S": table(ROWS)})
    b = make("b.xlsx", {"S": table(ROWS, "=B{r}*C{r}+B{r}")})
    assert "inconsistent-formula" not in [r.rule for r in review(a, b).risks]


def test_total_that_misses_an_inserted_row(make):
    a = make("a.xlsx", {"S": table(ROWS)})
    new = table(ROWS + [("Eel", 5, 50)], total=False)
    new.update({"A8": "Total", "D8": "=SUM(D2:D5)"})
    result = review(a, make("b.xlsx", {"S": new}))
    assert ("range-misses-inserted-row", "D8") in rules(result)
    message = next(r.message for r in result.risks if r.rule == "range-misses-inserted-row")
    assert message == "=SUM(D2:D5) stops at row 5, but row 6 was inserted right after it with data in D6"


def test_new_ref_errors_and_error_values(make):
    a = make("a.xlsx", {"S": {"A1": 1, "B1": "=A1*2", "C1": "=A1/1"}})
    b = make("b.xlsx", {"S": {"A1": 1, "B1": "=#REF!*2", "C1": "=A1/0"}}, values={("S", "C1"): "#DIV/0!"})
    found = rules(review(a, b))
    assert ("new-error", "B1:C1") in found


def test_number_in_formula_points_to_the_input_that_holds_it(make):
    sheets_a = {"S": table(ROWS), "Inputs": {"A1": "VAT", "B1": 0.19}}
    sheets_b = {"S": table(ROWS, "=B{r}*C{r}*1.19"), "Inputs": {"A1": "VAT", "B1": 0.19}}
    result = review(make("a.xlsx", sheets_a), make("b.xlsx", sheets_b))
    risk = next(r for r in result.risks if r.rule == "number-in-formula")
    assert risk.severity == "warning" and risk.where == "D2:D5"
    assert risk.message.endswith("has 1.19 typed in (4 cells); Inputs!B1 already holds 0.19")


def test_plain_numbers_in_formulas_are_fine(make):
    a = make("a.xlsx", {"S": table(ROWS)})
    b = make("b.xlsx", {"S": table(ROWS, "=B{r}*C{r}/100")})
    assert "number-in-formula" not in [r.rule for r in review(a, b).risks]


def test_cleared_formulas_external_links_and_hidden_sheets(make):
    a = make("a.xlsx", {"S": {"A1": 1, "B1": "=A1", "C1": "=A1"}})
    b = make("b.xlsx", {"S": {"A1": 1, "C1": "=[1]Other!A1"}, "H": {"A1": 1}}, hidden=("H",))
    found = rules(review(a, b))
    assert ("formula-cleared", "B1") in found
    assert ("new-external-link", "C1") in found
    assert ("hidden-sheet-added", None) in found


def test_a_file_written_by_a_script_is_flagged(make):
    a = make("a.xlsx", {"S": {"A1": 1, "B1": "=A1"}}, values={("S", "B1"): 1})
    b = make("b.xlsx", {"S": {"A1": 2, "B1": "=A1"}})
    result = review(a, b)
    assert ("not-recalculated", None) in rules(result)


def test_risks_come_before_warnings(make):
    a = make("a.xlsx", {"S": table(ROWS)})
    b = make("b.xlsx", {"S": table(ROWS, "=B{r}*C{r}*1.5") | {"D3": 1}})
    severities = [r.severity for r in review(a, b).risks]
    assert severities == sorted(severities, key=lambda s: s != "risk")
