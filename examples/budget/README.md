# Example: an agent edits a quote

`budget_before.xlsx` is a small quote. `budget_after.xlsx` is the same file after an AI
agent was asked to "add the Figs line and update the discount to 8%". It did both, and the
totals look reasonable. Three things went wrong on the way:

- it typed `45` over the `=B3*C3` formula in `Quote!D3`,
- the Figs VAT is `=D7*0.19` instead of reading the rate from `Inputs!B1`,
- the subtotals still say `=SUM(D2:D6)` and `=SUM(E2:E6)`, so the Figs line is not counted.

```sh
./demo.sh                 # or: xlreview diff budget_before.xlsx budget_after.xlsx
./demo.sh --format markdown
```

`xlreview` exits with 1 because it found risks, so the same command can stop a CI job.

`make_example.py` builds both files. Run it with `--recalc` and LibreOffice installed to
save the formula results, the way Excel does when it saves; that is what fills the IMPACT
section.
