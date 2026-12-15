"""Read an .xlsx or .xlsm file into plain data: formulas, constants and cached values."""

from __future__ import annotations

import datetime as dt
import warnings
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from .refs import a1

ERRORS = ("#REF!", "#DIV/0!", "#N/A", "#VALUE!", "#NAME?", "#NUM!", "#NULL!", "#SPILL!", "#CALC!")


class WorkbookError(Exception):
    """The file could not be read as a workbook."""


@dataclass
class Cell:
    row: int
    col: int
    formula: str | None = None
    value: Any = None
    cached: bool = False

    @property
    def coordinate(self) -> str:
        return a1(self.row, self.col)

    @property
    def is_formula(self) -> bool:
        return self.formula is not None

    @property
    def is_number(self) -> bool:
        return isinstance(self.value, (int, float)) and not isinstance(self.value, bool)

    @property
    def is_text(self) -> bool:
        return self.formula is None and isinstance(self.value, str)

    @property
    def is_error(self) -> bool:
        return isinstance(self.value, str) and self.value in ERRORS

    def content(self) -> str:
        """The formula, or the constant as Excel would show it."""
        return self.formula if self.formula is not None else display(self.value)


@dataclass
class Sheet:
    name: str
    cells: dict[tuple[int, int], Cell] = field(default_factory=dict)
    hidden: bool = False
    max_row: int = 0
    max_col: int = 0

    def get(self, row: int, col: int) -> Cell | None:
        return self.cells.get((row, col))

    def row(self, row: int) -> list[Cell]:
        return [self.cells[(row, c)] for c in range(1, self.max_col + 1) if (row, c) in self.cells]

    def label(self, row: int, col: int) -> str | None:
        """A human name for a cell: the nearest text to its left, else its column header."""
        for c in range(col - 1, 0, -1):
            cell = self.cells.get((row, c))
            if cell is not None and cell.is_text and cell.value.strip():
                return cell.value.strip()
        for r in range(row - 1, 0, -1):
            cell = self.cells.get((r, col))
            if cell is not None and cell.is_text and cell.value.strip():
                return cell.value.strip()
        return None


@dataclass
class Workbook:
    path: str
    sheets: list[Sheet] = field(default_factory=list)
    names: dict[str, str] = field(default_factory=dict)

    def sheet(self, name: str) -> Sheet | None:
        return next((s for s in self.sheets if s.name == name), None)

    @property
    def formula_count(self) -> int:
        return sum(1 for s in self.sheets for c in s.cells.values() if c.is_formula)

    @property
    def recalculated(self) -> bool | None:
        """False when there are formulas but none has a saved value (a script wrote the file)."""
        formulas = [c for s in self.sheets for c in s.cells.values() if c.is_formula]
        if not formulas:
            return None
        return any(c.cached for c in formulas)


def display(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        if value.is_integer() and abs(value) < 1e15:
            return str(int(value))
        return f"{value:.10g}"
    if isinstance(value, dt.datetime):
        if value.time() == dt.time(0):
            return value.date().isoformat()
        return value.isoformat(sep=" ")
    if isinstance(value, (dt.date, dt.time)):
        return value.isoformat()
    return str(value)


def _formula_text(value: Any) -> str | None:
    if isinstance(value, str) and value.startswith("=") and len(value) > 1:
        return value
    text = getattr(value, "text", None)  # ArrayFormula
    if isinstance(text, str):
        return text if text.startswith("=") else "=" + text
    if value is not None and type(value).__name__ == "DataTableFormula":
        return "=TABLE()"
    return None


def empty(path: str = "") -> Workbook:
    return Workbook(path=path)


def load(path: str | Path) -> Workbook:
    """Load formulas and the values Excel saved for them (if it did)."""
    import openpyxl

    file = Path(path)
    if not file.is_file():
        raise WorkbookError(f"file not found: {path}")
    if file.suffix.lower() == ".xls":
        raise WorkbookError(f"{file.name}: the old .xls format is not supported; save it as .xlsx")
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            formulas = openpyxl.load_workbook(file, data_only=False)
            values = openpyxl.load_workbook(file, data_only=True)
    except Exception as exc:
        raise WorkbookError(f"could not read {file.name}: {exc}") from exc

    book = Workbook(path=str(path))
    for ws in formulas.worksheets:
        cached = values[ws.title]
        sheet = Sheet(name=ws.title, hidden=ws.sheet_state != "visible")
        for row in ws.iter_rows():
            for cell in row:
                raw = cell.value
                if raw is None:
                    continue
                formula = _formula_text(raw)
                if formula is not None:
                    saved = cached.cell(row=cell.row, column=cell.column).value
                    item = Cell(cell.row, cell.column, formula, saved, saved is not None)
                else:
                    if isinstance(raw, str) and raw == "":
                        continue
                    item = Cell(cell.row, cell.column, None, raw, False)
                sheet.cells[(cell.row, cell.column)] = item
                sheet.max_row = max(sheet.max_row, cell.row)
                sheet.max_col = max(sheet.max_col, cell.column)
        book.sheets.append(sheet)
    try:
        for name, defined in formulas.defined_names.items():
            book.names[name] = str(defined.attr_text)
    except Exception:  # pragma: no cover - older openpyxl layouts
        pass
    return book
