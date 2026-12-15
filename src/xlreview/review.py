"""The one call most callers need: load two files, compare them and check the risks."""

from __future__ import annotations

from pathlib import Path

from . import risks
from .diff import Review, compare
from .workbook import Workbook, empty, load


def review_books(old: Workbook, new: Workbook) -> Review:
    result = compare(old, new)
    result.risks = risks.check(result, old, new)
    return result


def review(old: str | Path | None, new: str | Path | None) -> Review:
    """Compare two files. ``None`` stands for a file that does not exist (added or deleted)."""
    before = load(old) if old is not None else empty("/dev/null")
    after = load(new) if new is not None else empty("/dev/null")
    return review_books(before, after)
