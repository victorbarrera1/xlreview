import json

from xlreview import render
from xlreview.review import review

from .test_diff import ROWS, table


def sample(make):
    a = make("before.xlsx", {"S": table(ROWS)})
    new = table(ROWS[:2] + [("Eel", 5, 50)] + ROWS[2:], "=B{r}*C{r}*1.19")
    new["D3"] = 999
    b = make("after.xlsx", {"S": new})
    return review(a, b)


def test_text_report_is_plain_ascii_without_color(make):
    out = render.text(sample(make))
    assert out.isascii() and "\033[" not in out
    lines = out.splitlines()
    assert lines[0] == "xlreview  before.xlsx -> after.xlsx"
    assert lines[1] == "1 risk, 3 warnings | 4 changes (4 cells) | 1 row inserted"
    assert "  ! D3           number over formula  =B3*C3 -> 999  [Bee]" in lines
    assert "  + row 4        inserted  Eel | 5 | 50 | =B4*C4*1.19" in lines


def test_text_report_in_color(make):
    assert "\033[31m" in render.text(sample(make), color=True)


def test_limit_cuts_the_list_of_changes(make):
    out = render.text(sample(make), limit=1)
    assert "... and 3 more changes (use --limit)" in out


def test_identical_workbooks(make):
    a = make("a.xlsx", {"S": table(ROWS)})
    out = render.text(review(a, a))
    assert "no risks | 0 changes (0 cells)" in out
    assert "The workbooks have the same formulas and values." in out


def test_markdown_escapes_pipes_in_tables(make):
    out = render.markdown(sample(make))
    assert out.startswith("### xlreview: `before.xlsx` -> `after.xlsx`")
    assert "- **RISK** `S!D3`: 999 typed over =B3*C3; it will not update anymore" in out
    assert "| S | row 4 | inserted |  | `Eel \\| 5 \\| 50 \\| =B4*C4*1.19` |" in out


def test_json_report(make):
    data = json.loads(render.as_json(sample(make)))
    assert data["summary"]["risks"] == 1 and data["summary"]["rows_inserted"] == 1
    assert {r["rule"] for r in data["risks"]} >= {"hardcoded-over-formula", "number-in-formula"}


def test_impact_lists_final_results_first(make):
    cells = {"A1": "Rate", "B1": 0.1, "A2": "Cost", "B2": "=B1*1000", "A3": "Total", "B3": "=B2+5"}
    a = make("a.xlsx", {"S": cells}, values={("S", "B2"): 100, ("S", "B3"): 105})
    b = make("b.xlsx", {"S": cells | {"B1": 0.2}}, values={("S", "B2"): 200, ("S", "B3"): 205})
    out = render.text(review(a, b))
    impact = out.split("IMPACT")[1].splitlines()[1:]
    assert impact[0].startswith("  S!B3") and "[Total]" in impact[0]
    assert impact[1].startswith("  S!B2")
