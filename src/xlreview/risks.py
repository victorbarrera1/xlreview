"""Edits that deserve a second look before you accept them.

Each rule looks only at what changed, so an old workbook full of quirks does not drown the
one problem the last edit introduced. Rules with severity ``risk`` usually mean a wrong
number; ``warning`` means something a reviewer should know.
"""

from __future__ import annotations

from collections import defaultdict
from collections.abc import Iterator

from openpyxl.utils import column_index_from_string
from openpyxl.utils.cell import coordinate_from_string

from .diff import CellDiff, Change, Review, Risk, rectangles, span
from .refs import has_external, number_literals, quote, references, to_r1c1
from .workbook import ERRORS, Sheet, Workbook, display

RULES = {
    "hardcoded-over-formula": ("risk", "A number was typed over a formula; it will not update anymore."),
    "inconsistent-formula": (
        "risk",
        "A formula differs from the same formula above and below it (or left and right).",
    ),
    "range-misses-inserted-row": (
        "risk",
        "A range ends right above an inserted row that has data, so it leaves it out.",
    ),
    "new-error": ("risk", "A cell now shows or contains an error such as #REF! or #DIV/0!."),
    "formula-cleared": ("warning", "A formula was deleted."),
    "number-in-formula": (
        "warning",
        "A changed formula has a number typed into it instead of a cell reference.",
    ),
    "new-external-link": ("warning", "A formula now depends on another workbook."),
    "hidden-sheet-added": ("warning", "A hidden sheet was added."),
    "not-recalculated": (
        "warning",
        "The new file has formulas but no saved results; values are unknown until recalculated.",
    ),
}

PLAIN_NUMBERS = {0.0, 1.0, 2.0, 10.0, 100.0, 1000.0, 12.0, 24.0, 60.0, 365.0}


def _risk(rule: str, sheet: str | None, where: str | None, message: str) -> Risk:
    return Risk(rule, RULES[rule][0], sheet, where, message)


def _grouped(diffs: list[CellDiff]) -> Iterator[tuple[str, list[CellDiff], str]]:
    by_sheet: dict[str, dict[tuple[int, int], CellDiff]] = defaultdict(dict)
    for diff in diffs:
        by_sheet[diff.sheet][(diff.row, diff.col)] = diff
    for sheet, cells in by_sheet.items():
        for rect in rectangles(list(cells)):
            r1, c1, r2, c2 = rect
            inside = [cells[(r, c)] for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (r, c) in cells]
            yield sheet, inside, span(rect)


def _cells(n: int) -> str:
    return "1 cell" if n == 1 else f"{n} cells"


def hardcoded(review: Review) -> Iterator[Risk]:
    found = [d for d in review.cells if d.kind == "hardcoded"]
    for sheet, group, where in _grouped(found):
        first = group[0]
        was = first.old_translated or first.old.formula
        if first.old.cached:
            was += f" = {display(first.old.value)}"
        more = f" ({_cells(len(group))})" if len(group) > 1 else ""
        yield _risk(
            "hardcoded-over-formula",
            sheet,
            where,
            f"{display(first.new.value)} typed over {was}{more}; it will not update anymore",
        )


def _neighbors_disagree(sheet: Sheet, row: int, col: int, mine: str) -> str | None:
    for (r1, c1), (r2, c2), axis in (
        ((row - 1, col), (row + 1, col), "above and below"),
        ((row, col - 1), (row, col + 1), "left and right"),
    ):
        a, b = sheet.get(r1, c1), sheet.get(r2, c2)
        if a is None or b is None or not a.is_formula or not b.is_formula:
            continue
        pa, pb = to_r1c1(a.formula, r1, c1), to_r1c1(b.formula, r2, c2)
        if pa == pb and pa != mine:
            return f"{a.coordinate} {axis} have {a.formula}"
    return None


EDITED = ("formula_changed", "formula_added", "cell_added", "inserted")


def _edited_formulas(review: Review) -> Iterator[CellDiff]:
    for diff in review.cells + review.inserted_cells:
        if diff.kind in EDITED and diff.new.is_formula:
            yield diff


def inconsistent(review: Review, new: Workbook) -> Iterator[Risk]:
    found = []
    reasons = {}
    for diff in _edited_formulas(review):
        sheet = new.sheet(diff.sheet)
        mine = to_r1c1(diff.new.formula, diff.row, diff.col)
        reason = _neighbors_disagree(sheet, diff.row, diff.col, mine)
        if reason:
            found.append(diff)
            reasons[(diff.sheet, diff.row, diff.col)] = reason
    for sheet, group, where in _grouped(found):
        first = group[0]
        reason = reasons[(sheet, first.row, first.col)]
        yield _risk("inconsistent-formula", sheet, where, f"{first.new.formula} breaks the pattern: {reason}")


def range_misses_inserted_row(review: Review, new: Workbook) -> Iterator[Risk]:
    seen = set()
    for sheet in new.sheets:
        for cell in sheet.cells.values():
            if not cell.is_formula:
                continue
            for ref in references(cell.formula):
                target_name = ref.sheet or sheet.name
                inserted = set(review.inserted.get(target_name, ()))
                rows, cols = ref.rows(), ref.cols()
                if not inserted or rows is None or cols is None or rows[0] == rows[1]:
                    continue
                target = new.sheet(target_name)
                below = rows[1] + 1
                if target is None or below not in inserted or below == cell.row and target is sheet:
                    continue
                data = [
                    target.get(below, c)
                    for c in range(cols[0], cols[1] + 1)
                    if target.get(below, c) is not None
                    and (target.get(below, c).is_number or target.get(below, c).is_formula)
                ]
                if not data:
                    continue
                key = (sheet.name, cell.row, cell.col)
                if key in seen:
                    continue
                seen.add(key)
                prefix = "" if target is sheet else f"{quote(target_name)}!"
                yield _risk(
                    "range-misses-inserted-row",
                    sheet.name,
                    cell.coordinate,
                    f"{cell.formula} stops at row {rows[1]}, but row {below} was inserted right after it "
                    f"with data in {prefix}{data[0].coordinate}",
                )


def _is_error(cell) -> bool:
    if cell is None:
        return False
    if cell.is_formula and "#REF!" in cell.formula.upper():
        return True
    return cell.cached and isinstance(cell.value, str) and cell.value in ERRORS


def new_errors(review: Review, new: Workbook) -> Iterator[Risk]:
    found = []
    for diff in review.cells + review.inserted_cells:
        if diff.new is not None and _is_error(diff.new) and not _is_error(diff.old):
            found.append(diff)
    for sheet, group, where in _grouped(found):
        first = group[0].new
        shown = first.value if first.cached and first.value in ERRORS else "#REF!"
        what = f"{first.formula} = {shown}" if first.is_formula else str(first.value)
        yield _risk("new-error", sheet, where, f"{what}")


def formula_cleared(review: Review) -> Iterator[Risk]:
    found = [d for d in review.cells if d.kind == "formula_cleared"]
    for sheet, group, where in _grouped(found):
        more = f" ({_cells(len(group))})" if len(group) > 1 else ""
        yield _risk("formula-cleared", sheet, where, f"{group[0].old.formula} was deleted{more}")


def _numbers(book: Workbook) -> dict[float, list[str]]:
    index: dict[float, list[str]] = defaultdict(list)
    for sheet in book.sheets:
        for cell in sheet.cells.values():
            if not cell.is_formula and cell.is_number:
                index[round(float(cell.value), 9)].append(f"{quote(sheet.name)}!{cell.coordinate}")
    return index


def number_in_formula(review: Review, new: Workbook) -> Iterator[Risk]:
    index = None
    found: list[CellDiff] = []
    literal_of: dict[tuple[str, int, int], float] = {}
    for diff in _edited_formulas(review):
        before = set(number_literals(diff.old_translated or (diff.old.formula if diff.old else "") or ""))
        fresh = [n for n in number_literals(diff.new.formula) if n not in before and n not in PLAIN_NUMBERS]
        if fresh:
            found.append(diff)
            literal_of[(diff.sheet, diff.row, diff.col)] = fresh[0]
    for sheet, group, where in _grouped(found):
        first = group[0]
        number = literal_of[(sheet, first.row, first.col)]
        if index is None:
            index = _numbers(new)
        homes = []
        for candidate in (number, number - 1, number / 100):
            homes.extend(index.get(round(candidate, 9), []))
        hint = f"; {homes[0]} already holds {display(_value_at(new, homes[0]))}" if homes else ""
        more = f" ({_cells(len(group))})" if len(group) > 1 else ""
        yield _risk(
            "number-in-formula",
            sheet,
            where,
            f"{first.new.formula} has {display(number)} typed in{more}{hint}",
        )


def _value_at(book: Workbook, ref: str):
    sheet_text, coordinate = ref.rsplit("!", 1)
    name = sheet_text[1:-1].replace("''", "'") if sheet_text.startswith("'") else sheet_text
    column, row = coordinate_from_string(coordinate)
    cell = book.sheet(name).get(row, column_index_from_string(column))
    return cell.value if cell else None


def external_links(review: Review) -> Iterator[Risk]:
    found = [
        d
        for d in review.cells + review.inserted_cells
        if d.new is not None
        and d.new.is_formula
        and has_external(d.new.formula)
        and not (d.old is not None and d.old.is_formula and has_external(d.old.formula))
    ]
    for sheet, group, where in _grouped(found):
        yield _risk("new-external-link", sheet, where, f"{group[0].new.formula} reads another workbook")


def hidden_sheets(changes: list[Change], new: Workbook) -> Iterator[Risk]:
    for change in changes:
        if change.kind == "sheet_added" and new.sheet(change.sheet).hidden:
            yield _risk("hidden-sheet-added", change.sheet, None, f"sheet {change.sheet!r} was added hidden")


def not_recalculated(review: Review, new: Workbook) -> Iterator[Risk]:
    if new.recalculated is False and review.changes:
        yield _risk(
            "not-recalculated",
            None,
            None,
            f"{new.formula_count} formulas have no saved results (the file was written by a script, "
            "not saved by Excel); open and save it in Excel or LibreOffice to see the new values",
        )


def check(review: Review, old: Workbook, new: Workbook) -> list[Risk]:
    risks: list[Risk] = []
    risks.extend(hardcoded(review))
    risks.extend(inconsistent(review, new))
    risks.extend(range_misses_inserted_row(review, new))
    risks.extend(new_errors(review, new))
    risks.extend(formula_cleared(review))
    risks.extend(number_in_formula(review, new))
    risks.extend(external_links(review))
    risks.extend(hidden_sheets(review.changes, new))
    risks.extend(not_recalculated(review, new))
    order = {"risk": 0, "warning": 1}
    return sorted(risks, key=lambda r: order[r.severity])
