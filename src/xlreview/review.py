"""The one call most callers need: load two files, compare them and check the risks."""

from __future__ import annotations

from pathlib import Path

from . import risks
from .diff import Review, compare
from .refs import a1, references
from .workbook import Workbook, empty, load


def _referenced(book: Workbook) -> set[tuple[str, str]]:
    """Cells that some formula reads. Whole columns and rows are left out."""
    seen: set[tuple[str, str]] = set()
    for sheet in book.sheets:
        for cell in sheet.cells.values():
            if not cell.is_formula:
                continue
            for ref in references(cell.formula):
                for row, col in ref.cells(limit=20_000):
                    seen.add((ref.sheet or sheet.name, a1(row, col)))
    return seen


def review_books(old: Workbook, new: Workbook) -> Review:
    result = compare(old, new)
    result.risks = risks.check(result, old, new)
    values = [c for c in result.changes if c.kind == "value_changed"]
    if values:
        read = _referenced(new)
        for change in values:
            for item in change.items:
                item.final = (change.sheet, item.where) not in read
    return result


def review(old: str | Path | None, new: str | Path | None) -> Review:
    """Compare two files. ``None`` stands for a file that does not exist (added or deleted)."""
    before = load(old) if old is not None else empty("/dev/null")
    after = load(new) if new is not None else empty("/dev/null")
    return review_books(before, after)
