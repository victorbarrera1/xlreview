"""Match sheets and rows between two versions of a workbook.

A row inserted near the top shifts every row below it. Comparing cell by cell would report
all of them as changed, so rows are aligned first, like lines in a text diff. Each row is
summarized by its content with formulas in R1C1 form, which does not change when the row
moves. Blocks that still differ are aligned again on their labels and inputs only, so a
formula edited on every row plus one inserted row is still understood as exactly that.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from difflib import SequenceMatcher

from .refs import to_r1c1
from .workbook import Sheet, Workbook, display

Signature = tuple


@dataclass
class RowAlignment:
    pairs: list[tuple[int, int]] = field(default_factory=list)
    inserted: list[int] = field(default_factory=list)
    deleted: list[int] = field(default_factory=list)

    @property
    def mapping(self) -> dict[int, int]:
        return dict(self.pairs)


@dataclass
class SheetAlignment:
    pairs: list[tuple[str, str]] = field(default_factory=list)
    added: list[str] = field(default_factory=list)
    removed: list[str] = field(default_factory=list)

    @property
    def renames(self) -> dict[str, str]:
        return {old: new for old, new in self.pairs if old != new}


def strong(sheet: Sheet, row: int) -> Signature:
    out = []
    for cell in sheet.row(row):
        if cell.formula is not None:
            out.append((cell.col, "f", to_r1c1(cell.formula, cell.row, cell.col)))
        else:
            out.append((cell.col, "v", display(cell.value)))
    return tuple(out)


def weak(sheet: Sheet, row: int) -> Signature:
    out = []
    for cell in sheet.row(row):
        if cell.formula is not None:
            out.append((cell.col, "f"))
        elif cell.is_text:
            out.append((cell.col, "t", cell.value.strip().lower()))
        else:
            out.append((cell.col, "v"))
    return tuple(out)


def _pair(result: RowAlignment, old: list[int], new: list[int]) -> None:
    n = min(len(old), len(new))
    result.pairs.extend(zip(old[:n], new[:n], strict=True))
    result.deleted.extend(old[n:])
    result.inserted.extend(new[n:])


def _match(result: RowAlignment, old_rows, new_rows, old_sig, new_sig, refine) -> None:
    matcher = SequenceMatcher(None, old_sig, new_sig, autojunk=False)
    for op, i1, i2, j1, j2 in matcher.get_opcodes():
        olds, news = old_rows[i1:i2], new_rows[j1:j2]
        if op == "equal":
            result.pairs.extend(zip(olds, news, strict=True))
        elif op == "delete":
            result.deleted.extend(olds)
        elif op == "insert":
            result.inserted.extend(news)
        elif refine is not None and len(olds) != len(news):
            refine(result, olds, news)
        else:
            _pair(result, olds, news)


def align_rows(old: Sheet, new: Sheet) -> RowAlignment:
    result = RowAlignment()
    old_rows = list(range(1, old.max_row + 1))
    new_rows = list(range(1, new.max_row + 1))

    def by_labels(res: RowAlignment, olds: list[int], news: list[int]) -> None:
        _match(res, olds, news, [weak(old, r) for r in olds], [weak(new, r) for r in news], None)

    _match(
        result,
        old_rows,
        new_rows,
        [strong(old, r) for r in old_rows],
        [strong(new, r) for r in new_rows],
        by_labels,
    )
    result.pairs.sort()
    result.inserted.sort()
    result.deleted.sort()
    return result


def _similarity(a: Sheet, b: Sheet) -> float:
    sa = [weak(a, r) for r in range(1, a.max_row + 1)]
    sb = [weak(b, r) for r in range(1, b.max_row + 1)]
    if not sa and not sb:
        return 1.0
    return SequenceMatcher(None, sa, sb, autojunk=False).ratio()


def align_sheets(old: Workbook, new: Workbook, threshold: float = 0.6) -> SheetAlignment:
    result = SheetAlignment()
    new_names = {s.name for s in new.sheets}
    old_left = [s for s in old.sheets if s.name not in new_names]
    new_left = [s for s in new.sheets if old.sheet(s.name) is None]
    result.pairs = [(s.name, s.name) for s in old.sheets if s.name in new_names]
    for sheet in old_left:
        scored = sorted(((_similarity(sheet, cand), cand) for cand in new_left), key=lambda x: -x[0])
        if scored and scored[0][0] >= threshold:
            best = scored[0][1]
            result.pairs.append((sheet.name, best.name))
            new_left.remove(best)
        else:
            result.removed.append(sheet.name)
    result.added = [s.name for s in new_left]
    order = {s.name: i for i, s in enumerate(new.sheets)}
    result.pairs.sort(key=lambda p: order[p[1]])
    return result
