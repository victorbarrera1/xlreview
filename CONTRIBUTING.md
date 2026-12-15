# Contributing to xlreview

Thanks for helping! xlreview is small on purpose: Python 3.10+, one runtime dependency
(openpyxl), no network, and every reported change or risk can be explained cell by cell.

## Setup

```bash
git clone https://github.com/victorbarrera1/xlreview && cd xlreview
python -m venv .venv && source .venv/bin/activate
pip install -e ".[dev]"
pytest
ruff check . && ruff format --check .
```

Test workbooks are built on the fly with openpyxl (see `tests/conftest.py`), including the
saved formula values Excel writes, so there are no binary fixtures except the example in
`examples/budget`, which `examples/budget/make_example.py --recalc` rebuilds.

## Branches (git flow)

- `main` holds released versions only, each one tagged (`v0.1.0`, ...).
- `develop` is where the next version comes together.
- Work on `feature/<short-name>` branches created from `develop`, and open your PR against `develop`.
- Releases go through `release/<version>` and are merged into `main` and back into `develop`.
- Urgent fixes for a release go through `hotfix/<version>` from `main`.

## Commits

Small commits, one topic each, in the form `type(scope): description`, for example
`fix(align): keep a renamed header row paired`. Types: `feat`, `fix`, `docs`, `test`,
`refactor`, `chore`.

## What makes a good PR

- A test for every behavior change, with the smallest workbook that shows it.
- A new risk rule needs a clear message that names the cell, what is wrong and what the
  user should check, and a test where it must *not* fire.
- No new runtime dependencies, and nothing that needs a network connection.
- Keep the output deterministic: same two files, same report.
- Update `CHANGELOG.md` under **Unreleased**.

## Reporting a wrong result

Missed risks, false alarms and changes reported in the wrong place are the most valuable
bug reports. Please include the output of `xlreview diff OLD NEW --format json`, what you
expected, and the two workbooks if you can share them (or a small copy that shows the
problem).
