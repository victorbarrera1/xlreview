"""The example in examples/budget must keep showing what its README promises."""

from pathlib import Path

from xlreview.cli import main
from xlreview.review import review

EXAMPLE = Path(__file__).resolve().parent.parent / "examples" / "budget"


def test_example_finds_the_three_problems():
    result = review(EXAMPLE / "budget_before.xlsx", EXAMPLE / "budget_after.xlsx")
    found = {(r.rule, r.where) for r in result.risks}
    assert ("hardcoded-over-formula", "D3") in found
    assert ("range-misses-inserted-row", "D8") in found
    assert ("range-misses-inserted-row", "E8") in found
    assert ("number-in-formula", "E7") in found
    assert result.inserted["Quote"] == [7]
    assert result.recalculated == {"old": True, "new": True}


def test_example_fails_the_command(capsys):
    assert main(["diff", str(EXAMPLE / "budget_before.xlsx"), str(EXAMPLE / "budget_after.xlsx")]) == 1
    assert "IMPACT" in capsys.readouterr().out
