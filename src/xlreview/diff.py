"""Compare two workbooks and group the differences the way a reviewer reads them.

The unit of a change is not a cell but a *pattern*: forty cells whose formula went from
``=B2*C2`` to ``=B2*C2*1.19`` are one change over ``D2:D41``. Rows are aligned first (see
:mod:`xlreview.align`), and old formulas are translated to the new row numbers before they
are compared, so a row inserted at the top does not make every formula below it "change".
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import asdict, dataclass, field
from typing import Any

from .align import align_rows, align_sheets
from .refs import a1, normalize, to_r1c1, translate
from .workbook import Cell, Sheet, Workbook, display

# Kinds of change, in the order a reviewer wants to see them.
KINDS = (
    "sheet_added",
    "sheet_removed",
    "sheet_renamed",
    "rows_inserted",
    "rows_deleted",
    "hardcoded",
    "formula_changed",
    "formula_added",
    "formula_cleared",
    "cell_added",
    "cell_cleared",
    "input_changed",
    "name_changed",
    "value_changed",
)


@dataclass
class Item:
    """One cell (or row) inside a change."""

    where: str
    old: str | None = None
    new: str | None = None
    label: str | None = None
    final: bool = False


@dataclass
class Change:
    kind: str
    sheet: str
    where: str
    count: int = 1
    old: str | None = None
    new: str | None = None
    label: str | None = None
    items: list[Item] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class Risk:
    rule: str
    severity: str  # "risk" or "warning"
    sheet: str | None
    where: str | None
    message: str

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class CellDiff:
    """A single differing cell, before grouping. Coordinates are in the new workbook."""

    kind: str
    sheet: str
    row: int
    col: int
    old: Cell | None
    new: Cell | None
    old_translated: str | None = None


@dataclass
class Review:
    old_path: str
    new_path: str
    changes: list[Change] = field(default_factory=list)
    risks: list[Risk] = field(default_factory=list)
    cells: list[CellDiff] = field(default_factory=list)
    inserted_cells: list[CellDiff] = field(default_factory=list)
    inserted: dict[str, list[int]] = field(default_factory=dict)
    deleted: dict[str, list[int]] = field(default_factory=dict)
    renames: dict[str, str] = field(default_factory=dict)
    recalculated: dict[str, bool | None] = field(default_factory=dict)

    def count(self, kind: str) -> int:
        return sum(c.count for c in self.changes if c.kind == kind)

    @property
    def risk_count(self) -> int:
        return sum(1 for r in self.risks if r.severity == "risk")

    @property
    def warning_count(self) -> int:
        return sum(1 for r in self.risks if r.severity == "warning")

    def to_dict(self) -> dict[str, Any]:
        return {
            "old": self.old_path,
            "new": self.new_path,
            "summary": {
                "changes": len([c for c in self.changes if c.kind != "value_changed"]),
                "cells_changed": sum(c.count for c in self.changes if c.kind not in ("value_changed",)),
                "values_changed": self.count("value_changed"),
                "rows_inserted": self.count("rows_inserted"),
                "rows_deleted": self.count("rows_deleted"),
                "risks": self.risk_count,
                "warnings": self.warning_count,
                "recalculated": self.recalculated,
            },
            "risks": [r.to_dict() for r in self.risks],
            "changes": [c.to_dict() for c in self.changes],
        }


def rectangles(coords: list[tuple[int, int]]) -> list[tuple[int, int, int, int]]:
    """Cover a set of (row, col) with rectangles: runs down each column, then merged across."""
    by_col: dict[int, list[int]] = defaultdict(list)
    for row, col in coords:
        by_col[col].append(row)
    runs: dict[tuple[int, int], list[int]] = defaultdict(list)
    for col, rows in by_col.items():
        rows = sorted(set(rows))
        start = prev = rows[0]
        for row in rows[1:]:
            if row != prev + 1:
                runs[(start, prev)].append(col)
                start = row
            prev = row
        runs[(start, prev)].append(col)
    out = []
    for (r1, r2), cols in runs.items():
        cols = sorted(cols)
        start = prev = cols[0]
        for col in cols[1:]:
            if col != prev + 1:
                out.append((r1, start, r2, prev))
                start = col
            prev = col
        out.append((r1, start, r2, prev))
    return sorted(out, key=lambda r: (r[0], r[1]))


def span(rect: tuple[int, int, int, int]) -> str:
    r1, c1, r2, c2 = rect
    first, last = a1(r1, c1), a1(r2, c2)
    return first if first == last else f"{first}:{last}"


def _rows_span(rows: list[int]) -> list[tuple[int, int]]:
    out, start, prev = [], None, None
    for row in sorted(rows):
        if start is None:
            start = prev = row
        elif row == prev + 1:
            prev = row
        else:
            out.append((start, prev))
            start = prev = row
    if start is not None:
        out.append((start, prev))
    return out


def _preview(sheet: Sheet, row: int, width: int = 8) -> str:
    cells = sheet.row(row)
    parts = [c.content() for c in cells[:width]]
    if len(cells) > width:
        parts.append("...")
    return " | ".join(parts)


def _same_value(a: Any, b: Any) -> bool:
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool):
        if isinstance(b, bool):
            return False
        return abs(a - b) <= 1e-9 * max(1.0, abs(a), abs(b))
    return display(a) == display(b)


def _compare_cell(sheet: str, row: int, col: int, old: Cell | None, new: Cell | None, translated) -> list:
    out: list[CellDiff] = []
    if old is None and new is None:
        return out
    if old is None:
        kind = "cell_added"
        return [CellDiff(kind, sheet, row, col, None, new)]
    if new is None:
        kind = "formula_cleared" if old.is_formula else "cell_cleared"
        return [CellDiff(kind, sheet, row, col, old, None)]
    if old.is_formula and new.is_formula:
        moved = translated(old)
        if moved is None or normalize(moved) != normalize(new.formula):
            out.append(CellDiff("formula_changed", sheet, row, col, old, new, moved))
        if old.cached and new.cached and not _same_value(old.value, new.value):
            out.append(CellDiff("value_changed", sheet, row, col, old, new, moved))
        return out
    if old.is_formula:
        return [CellDiff("hardcoded", sheet, row, col, old, new, translated(old))]
    if new.is_formula:
        return [CellDiff("formula_added", sheet, row, col, old, new)]
    if not _same_value(old.value, new.value):
        return [CellDiff("input_changed", sheet, row, col, old, new)]
    return out


def _signature(diff: CellDiff) -> tuple:
    new, old = diff.new, diff.old
    if diff.kind == "formula_changed":
        before = to_r1c1(diff.old_translated, diff.row, diff.col) if diff.old_translated else "#REF!"
        return (before, to_r1c1(new.formula, diff.row, diff.col))
    if diff.kind == "hardcoded":
        return (to_r1c1(old.formula, old.row, old.col),)
    if diff.kind in ("formula_added",):
        return (to_r1c1(new.formula, diff.row, diff.col),)
    if diff.kind == "cell_added":
        return ("f", to_r1c1(new.formula, diff.row, diff.col)) if new.is_formula else ("v",)
    if diff.kind == "formula_cleared":
        return (to_r1c1(old.formula, old.row, old.col),)
    return ()


def _percent(old: Any, new: Any) -> str:
    if isinstance(old, (int, float)) and isinstance(new, (int, float)) and not isinstance(old, bool):
        if old:
            return f" ({(new - old) / abs(old) * 100:+.1f}%)"
    return ""


def _item(diff: CellDiff, sheet: Sheet) -> Item:
    where = a1(diff.row, diff.col)
    label = sheet.label(diff.row, diff.col)
    old, new = diff.old, diff.new
    if diff.kind in ("input_changed", "value_changed"):
        return Item(where, display(old.value), display(new.value) + _percent(old.value, new.value), label)
    if diff.kind == "hardcoded":
        before = diff.old_translated or old.formula
        if old.cached:
            before += f" ({display(old.value)})"
        return Item(where, before, display(new.value), label)
    if diff.kind == "formula_changed":
        return Item(where, diff.old_translated or old.formula, new.formula, label)
    return Item(where, old.content() if old else None, new.content() if new else None, label)


def _group(diffs: list[CellDiff], sheets: dict[str, Sheet]) -> list[Change]:
    groups: dict[tuple, list[CellDiff]] = defaultdict(list)
    for diff in diffs:
        groups[(diff.sheet, diff.kind, _signature(diff))].append(diff)
    changes = []
    for (sheet_name, kind, _sig), members in groups.items():
        sheet = sheets[sheet_name]
        at = {(d.row, d.col): d for d in members}
        for rect in rectangles(list(at)):
            r1, c1, r2, c2 = rect
            inside = [at[(r, c)] for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (r, c) in at]
            items = [_item(d, sheet) for d in inside]
            first = items[0]
            change = Change(
                kind, sheet_name, span(rect), len(inside), first.old, first.new, first.label, items
            )
            changes.append(change)
    return changes


def _sheet_summary(sheet: Sheet) -> str:
    formulas = sum(1 for c in sheet.cells.values() if c.is_formula)
    used = span((1, 1, sheet.max_row, sheet.max_col)) if sheet.cells else "empty"
    hidden = ", hidden" if sheet.hidden else ""
    cells = "1 cell" if len(sheet.cells) == 1 else f"{len(sheet.cells)} cells"
    count = "1 formula" if formulas == 1 else f"{formulas} formulas"
    return f"{used}, {cells}, {count}{hidden}"


def compare(old: Workbook, new: Workbook) -> Review:
    review = Review(old.path, new.path)
    review.recalculated = {"old": old.recalculated, "new": new.recalculated}
    sheets = align_sheets(old, new)
    review.renames = sheets.renames
    new_sheets = {s.name: s for s in new.sheets}

    for name in sheets.added:
        sheet = new.sheet(name)
        review.changes.append(Change("sheet_added", name, name, 1, None, _sheet_summary(sheet)))
    for name in sheets.removed:
        sheet = old.sheet(name)
        review.changes.append(Change("sheet_removed", name, name, 1, _sheet_summary(sheet), None))
    for old_name, new_name in sheets.pairs:
        if old_name != new_name:
            review.changes.append(Change("sheet_renamed", new_name, new_name, 1, old_name, new_name))

    alignments = {}
    rows_map: dict[str, dict[int, int]] = {}
    for old_name, new_name in sheets.pairs:
        alignment = align_rows(old.sheet(old_name), new.sheet(new_name))
        alignments[(old_name, new_name)] = alignment
        rows_map[old_name] = alignment.mapping

    diffs: list[CellDiff] = []
    for (old_name, new_name), alignment in alignments.items():
        before, after = old.sheet(old_name), new.sheet(new_name)
        review.inserted[new_name] = list(alignment.inserted)
        review.deleted[new_name] = list(alignment.deleted)

        def translated(cell: Cell, home: str = old_name) -> str | None:
            return translate(cell.formula, home, rows_map, sheets.renames)

        cols = range(1, max(before.max_col, after.max_col) + 1)
        for old_row, new_row in alignment.pairs:
            for col in cols:
                diffs.extend(
                    _compare_cell(
                        new_name, new_row, col, before.get(old_row, col), after.get(new_row, col), translated
                    )
                )
        for row in alignment.inserted:
            for cell in after.row(row):
                review.inserted_cells.append(CellDiff("inserted", new_name, row, cell.col, None, cell))
        for start, end in _rows_span(alignment.inserted):
            rows = list(range(start, end + 1))
            where = f"{start}" if start == end else f"{start}:{end}"
            items = [Item(f"row {r}", None, _preview(after, r)) for r in rows]
            review.changes.append(
                Change("rows_inserted", new_name, where, len(rows), None, items[0].new, None, items)
            )
        for start, end in _rows_span(alignment.deleted):
            rows = list(range(start, end + 1))
            where = f"{start}" if start == end else f"{start}:{end}"
            items = [Item(f"old row {r}", _preview(before, r), None) for r in rows]
            review.changes.append(
                Change("rows_deleted", new_name, where, len(rows), items[0].old, None, None, items)
            )

    review.cells = diffs
    review.changes.extend(_group(diffs, new_sheets))

    for name in sorted(set(old.names) | set(new.names)):
        before, after = old.names.get(name), new.names.get(name)
        if before != after:
            review.changes.append(Change("name_changed", "", name, 1, before, after))

    order = {kind: i for i, kind in enumerate(KINDS)}
    sheet_order = {s.name: i for i, s in enumerate(new.sheets)}
    review.changes.sort(key=lambda c: (sheet_order.get(c.sheet, len(sheet_order)), order[c.kind]))
    return review
