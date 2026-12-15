# Changelog

All notable changes to this project are documented here. The format is based on
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project follows
[Semantic Versioning](https://semver.org/).

## [Unreleased]

## [0.1.0] - 2026-12-15

### Added

- `xlreview diff`: reviews what changed between two versions of an `.xlsx` or `.xlsm` workbook, with changes grouped by kind and by formula pattern (R1C1), so many cells with the same new formula are one line.
- Row alignment: inserted and deleted rows are detected, and formulas are compared after adjusting for them.
- Sheet matching by name and content, so renamed sheets are reported as renames.
- Nine rules on the edited cells: `hardcoded-over-formula`, `inconsistent-formula`, `range-misses-inserted-row`, `new-error`, `formula-cleared`, `number-in-formula` (with the input cell that already holds the number), `new-external-link`, `hidden-sheet-added` and `not-recalculated`.
- Impact of the edit on saved values, final results first, with labels taken from the sheet.
- Text, Markdown and JSON reports; exit codes for CI (`--fail-on`).
- `xlreview show`: a map of a workbook (header rows, formula blocks, inputs) and `--cells` to print a range.
- `xlreview git-setup`: `git diff` shows the review for workbooks; `textconv` for `git log -p`.
- `xlreview mcp`: MCP server over stdio with `describe_workbook`, `read_cells` and `diff_workbooks`.
- Example in `examples/budget`, a GitHub Actions recipe in `docs/github-actions.md`, and CI on Linux, macOS and Windows with Python 3.10 to 3.14.

[Unreleased]: https://github.com/victorbarrera1/xlreview/compare/v0.1.0...HEAD
[0.1.0]: https://github.com/victorbarrera1/xlreview/releases/tag/v0.1.0
