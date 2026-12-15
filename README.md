# xlreview

**Review what changed in an Excel workbook the way you review code.**

[![ci](https://github.com/victorbarrera1/xlreview/actions/workflows/ci.yml/badge.svg)](https://github.com/victorbarrera1/xlreview/actions/workflows/ci.yml)
![python](https://img.shields.io/badge/python-3.10%2B-blue)
![license](https://img.shields.io/badge/license-MIT-green)

![xlreview reviewing a quote edited by an AI agent](docs/demo.gif)

AI agents now edit spreadsheets: they add rows, change rates, rewrite formulas. So do
colleagues. The edited file opens fine and the totals look plausible, and the mistakes are
the quiet kind: a number typed over a formula, a `SUM` that stops one row short, a rate
typed into a formula instead of read from the inputs sheet.

`xlreview` compares two versions of a workbook and answers the reviewer's questions:

- **What changed?** Changes are grouped the way a person thinks about them. Two hundred
  cells that got the same new formula are one line, not two hundred.
- **What moved?** Inserted and deleted rows are detected, so everything below them is not
  reported as changed.
- **What is risky?** Nine rules look at the edited cells only, and each finding names the
  cell, what is wrong and why.
- **What did it do to the numbers?** When both files were saved by Excel (or LibreOffice),
  the saved results that changed are listed, final results first.

It runs in a terminal, inside `git diff`, in CI, and as an MCP server so an agent can check
its own work before it hands the file back.

## Install

xlreview is not on PyPI yet. Install it from GitHub (Python 3.10 or newer):

```bash
pip install git+https://github.com/victorbarrera1/xlreview
xlreview --version
```

The only dependency is [openpyxl](https://openpyxl.readthedocs.io/). Nothing is uploaded
anywhere, macros are never run and formulas are never evaluated.

## Quick start

```bash
xlreview diff before.xlsx after.xlsx
```

```text
xlreview  budget_before.xlsx -> budget_after.xlsx
3 risks, 1 warning | 3 changes (2 cells) | 1 row inserted

RISKS
  RISK    Quote!D3  45 typed over =B3*C3 = 12.8; it will not update anymore
          hardcoded-over-formula
  RISK    Quote!D8  =SUM(D2:D6) stops at row 6, but row 7 was inserted right after it with data in D7
          range-misses-inserted-row
  RISK    Quote!E8  =SUM(E2:E6) stops at row 6, but row 7 was inserted right after it with data in E7
          range-misses-inserted-row
  WARNING Quote!E7  =D7*0.19 has 0.19 typed in; Inputs!B1 already holds 0.19
          number-in-formula

CHANGES
Inputs
  ~ B2           input changed  0.05 -> 0.08 (+60.0%)  [Discount]
Quote
  + row 7        inserted  Figs | 5 | 6.5 | =B7*C7 | =D7*0.19 | =D7+E7
  ! D3           number over formula  =B3*C3 (12.8) -> 45  [Bread]

IMPACT  saved values that changed
  Quote!F3         15.232 -> 53.55 (+251.6%)  [Bread]
  Quote!F10        93.8315 -> 126.12096 (+34.4%)  [To pay]
  ...
```

This is [`examples/budget`](examples/budget): an agent was asked to add a line and update
the discount, and did both. The review shows the three things it broke on the way.

The labels in brackets come from the sheet itself: the nearest text to the left of the
cell, or its column header.

## Commands

| Command | What it does |
|---|---|
| `xlreview diff OLD NEW` | Review the changes. `--format text\|markdown\|json`, `--limit N`, `--fail-on` (see below). Use `/dev/null` for a file that did not exist. |
| `xlreview show FILE` | A map of a workbook: sheets, header rows, blocks of cells that share a formula, inputs. `--cells Sales!B2:D9` prints a range. `--format json`. |
| `xlreview git-setup [--global]` | Make `git diff` use xlreview for `.xlsx` and `.xlsm` files. |
| `xlreview mcp` | Run the MCP server for AI agents (stdio). |
| `xlreview gitdiff ...`, `xlreview textconv FILE` | Called by git once `git-setup` ran. |

`xlreview diff` exits with **0** when the review is clean, **1** when it finds what
`--fail-on` names (`risk` by default; also `warning`, `change` or `never`) and **2** when a
file cannot be read. That makes it a one-line gate in CI.

## What it checks

Rules only look at cells that the edit touched, so an old workbook full of quirks does not
drown the review.

| Rule | Level | Finds |
|---|---|---|
| `hardcoded-over-formula` | risk | A number typed over a formula; it will not update anymore. |
| `inconsistent-formula` | risk | An edited formula that differs from the same formula above and below it (or left and right). |
| `range-misses-inserted-row` | risk | A `SUM` or other range that ends right above an inserted row with data, so it leaves the row out. |
| `new-error` | risk | A cell that now holds or shows `#REF!`, `#DIV/0!`, `#N/A`... |
| `formula-cleared` | warning | A formula that was deleted. |
| `number-in-formula` | warning | A new or changed formula with a number typed in. If an input cell already holds that number (or that rate), it says which. |
| `new-external-link` | warning | A formula that now reads another workbook. |
| `hidden-sheet-added` | warning | A hidden sheet that was not there before. |
| `not-recalculated` | warning | The new file has formulas but no saved results (common for files written by scripts), so values cannot be compared. |

## How it works

1. **Read both files** with openpyxl twice: once for formulas, once for the results Excel
   saved.
2. **Match sheets**, by name and then by content, so a renamed sheet is a rename.
3. **Align rows** with a diff of row signatures. A row's signature is its formulas written
   in relative (R1C1) form plus its labels, so a row keeps its signature when rows are
   inserted above it.
4. **Compare cells** in matched rows. A formula only counts as changed if it differs after
   adjusting for the inserted and deleted rows, so `=SUM(D2:D6)` becoming `=SUM(D2:D7)`
   because a row was inserted is not a change.
5. **Group changes** by kind and by the formula's R1C1 pattern, and run the rules.

## Use it with git

```bash
xlreview git-setup            # this repository
xlreview git-setup --global   # every repository
```

This sets `diff.xlreview.command` and `diff.xlreview.textconv` and adds
`*.xlsx diff=xlreview` to `.gitattributes`. After that, `git diff` (and `git show --ext-diff`)
prints xlreview's review for workbooks, and `git show` and `git log -p` print a line-by-line
diff of the cells, one line per row.

## Use it in CI

[`docs/github-actions.md`](docs/github-actions.md) has a GitHub Actions workflow that
reviews every workbook a pull request changes, writes the Markdown report to the job
summary and fails when it finds a risk.

## Use it with an AI agent (MCP)

`xlreview mcp` is a [Model Context Protocol](https://modelcontextprotocol.io) server over
stdio with three tools:

- `describe_workbook(path)`: the map from `xlreview show`, to plan an edit.
- `read_cells(path, range)`: formulas and values of a range.
- `diff_workbooks(old_path, new_path)`: the review, with risks to fix.

Its instructions tell the agent to save a copy before editing, review its edit, fix every
risk and mention the warnings it leaves. For Claude Desktop, Cursor and other MCP clients:

```json
{
  "mcpServers": {
    "xlreview": { "command": "xlreview", "args": ["mcp"] }
  }
}
```

## Limits

- `.xlsx` and `.xlsm` only. Old `.xls` files need to be saved as `.xlsx` first.
- Rows are aligned, columns are not: an inserted column shows up as changed cells.
- Values (the IMPACT section and value changes) need files saved by Excel or LibreOffice.
  Files written by scripts have no saved results; xlreview says so instead of guessing.
- Charts, formatting, comments, pivot tables and VBA code are not compared.

## Contributing

Bug reports with two small workbooks are the most useful contribution. See
[CONTRIBUTING.md](CONTRIBUTING.md) for setup, branches and commit style, and
[SECURITY.md](SECURITY.md) to report a vulnerability.

## License

[MIT](LICENSE)
