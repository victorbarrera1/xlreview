"""A short, faithful map of one workbook, for people and for AI agents.

An agent that opens a spreadsheet cell by cell burns its context and still misses the
structure. This map says the same thing in a few lines: the headers, each block of cells
that share one formula, where the inputs are and what the results are.
"""

from __future__ import annotations

from collections import defaultdict
from pathlib import Path
from typing import Any

from .diff import rectangles, span
from .refs import a1, parse_range, quote, to_r1c1
from .workbook import Sheet, Workbook, display

MAX_CELLS = 500


def _header(sheet: Sheet) -> tuple[int, list[str]] | None:
    for row in range(1, min(sheet.max_row, 10) + 1):
        cells = sheet.row(row)
        if len(cells) >= 2 and all(c.is_text for c in cells):
            return row, [c.value for c in cells]
    return None


def sheet_map(sheet: Sheet) -> dict[str, Any]:
    formulas: dict[str, list[tuple[int, int]]] = defaultdict(list)
    kinds: dict[str, list[tuple[int, int]]] = defaultdict(list)
    for (row, col), cell in sheet.cells.items():
        if cell.is_formula:
            formulas[to_r1c1(cell.formula, row, col)].append((row, col))
        elif cell.is_number:
            kinds["numbers"].append((row, col))
        elif cell.is_text:
            kinds["text"].append((row, col))
        else:
            kinds["other"].append((row, col))
    blocks = []
    for coords in formulas.values():
        for rect in rectangles(coords):
            first = sheet.get(rect[0], rect[1])
            count = (rect[2] - rect[0] + 1) * (rect[3] - rect[1] + 1)
            block = {"range": span(rect), "formula": first.formula, "cells": count}
            if count == 1 and first.cached:
                block["value"] = display(first.value)
            label = sheet.label(rect[0], rect[1])
            if label:
                block["label"] = label
            blocks.append((rect, block))
    blocks.sort(key=lambda b: (b[0][1], b[0][0]))
    data: dict[str, Any] = {
        "name": sheet.name,
        "used_range": span((1, 1, sheet.max_row, sheet.max_col)) if sheet.cells else None,
        "cells": len(sheet.cells),
        "formulas": sum(len(c) for c in formulas.values()),
        "hidden": sheet.hidden,
    }
    header = _header(sheet)
    if header:
        data["header"] = {"row": header[0], "labels": header[1]}
    data["formula_blocks"] = [b for _, b in blocks]
    data["constants"] = {kind: [span(r) for r in rectangles(coords)] for kind, coords in kinds.items()}
    return data


def book_map(book: Workbook) -> dict[str, Any]:
    return {
        "file": Path(book.path).name,
        "sheets": [sheet_map(s) for s in book.sheets],
        "formulas": book.formula_count,
        "recalculated": book.recalculated,
        "names": book.names,
    }


def _short(ranges: list[str], limit: int = 6) -> str:
    text = ", ".join(ranges[:limit])
    return text + (f" and {len(ranges) - limit} more" if len(ranges) > limit else "")


def _count(n: int, word: str) -> str:
    return f"1 {word}" if n == 1 else f"{n} {word}s"


def text(book: Workbook, limit: int = 40) -> str:
    data = book_map(book)
    recalc = {True: "yes", False: "no (values unknown)", None: "n/a"}[data["recalculated"]]
    lines = [
        f"{data['file']}: {len(data['sheets'])} sheets, {data['formulas']} formulas, recalculated: {recalc}"
    ]
    for sheet in data["sheets"]:
        hidden = ", hidden" if sheet["hidden"] else ""
        used = sheet["used_range"] or "empty"
        lines += [
            "",
            f"[{sheet['name']}] {used}, {sheet['cells']} cells, {sheet['formulas']} formulas{hidden}",
        ]
        if "header" in sheet:
            lines.append(f"  header row {sheet['header']['row']}: " + " | ".join(sheet["header"]["labels"]))
        blocks = sheet["formula_blocks"]
        if blocks:
            lines.append("  formulas:")
            for block in blocks[:limit]:
                note = f"{block['cells']} cells, same formula" if block["cells"] > 1 else ""
                if "value" in block:
                    note = f"= {block['value']}"
                label = f"  [{block['label']}]" if block.get("label") else ""
                lines.append(f"    {block['range']:<12} {block['formula']}  {note}".rstrip() + label)
            if len(blocks) > limit:
                lines.append(f"    ... and {len(blocks) - limit} more blocks")
        for kind in ("numbers", "text", "other"):
            ranges = sheet["constants"].get(kind)
            if ranges:
                lines.append(f"  {kind}: {_short(ranges)}")
    if data["names"]:
        lines += ["", "defined names:"] + [f"  {k} = {v}" for k, v in data["names"].items()]
    return "\n".join(lines) + "\n"


def cells(book: Workbook, where: str) -> list[dict[str, Any]]:
    """The cells of a range like ``Sales!B2:D9`` (the first sheet if none is named)."""
    sheet_name, (r1, c1, r2, c2) = parse_range(where)
    sheet = book.sheet(sheet_name) if sheet_name else (book.sheets[0] if book.sheets else None)
    if sheet is None:
        raise ValueError(f"no sheet named {sheet_name!r}")
    if (r2 - r1 + 1) * (c2 - c1 + 1) > MAX_CELLS:
        raise ValueError(f"{where} has more than {MAX_CELLS} cells; ask for a smaller range")
    out = []
    for row in range(r1, r2 + 1):
        for col in range(c1, c2 + 1):
            cell = sheet.get(row, col)
            if cell is None:
                continue
            item: dict[str, Any] = {"cell": f"{quote(sheet.name)}!{a1(row, col)}"}
            if cell.is_formula:
                item["formula"] = cell.formula
                item["value"] = display(cell.value) if cell.cached else None
            else:
                item["value"] = display(cell.value)
            out.append(item)
    return out


def cells_text(items: list[dict[str, Any]]) -> str:
    lines = []
    for item in items:
        if "formula" in item:
            value = item["value"] if item["value"] is not None else "(not calculated)"
            lines.append(f"{item['cell']}  {item['formula']}  = {value}")
        else:
            lines.append(f"{item['cell']}  {item['value']}")
    return "\n".join(lines) + "\n" if lines else "(no cells with content)\n"


def textconv(book: Workbook) -> str:
    """One line per row, for ``git diff`` through a textconv driver."""
    lines = []
    for sheet in book.sheets:
        lines.append(f"[{sheet.name}]" + (" (hidden)" if sheet.hidden else ""))
        for row in range(1, sheet.max_row + 1):
            row_cells = sheet.row(row)
            if row_cells:
                lines.append(f"{row}: " + " | ".join(f"{c.coordinate}={c.content()}" for c in row_cells))
    for name, value in book.names.items():
        lines.append(f"name {name} = {value}")
    return "\n".join(lines) + "\n"
