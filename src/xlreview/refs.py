"""Cell references inside formulas.

Everything here works on the formula text with openpyxl's tokenizer, so it never needs
Excel. Three operations matter for reviewing a workbook:

* :func:`to_r1c1` writes a formula relative to its own cell (``=B2*C2`` in ``D2`` becomes
  ``=RC[-2]*RC[-1]``), so a column of "the same" formula has one text.
* :func:`translate` moves the references of an old formula to where those rows are in the
  new workbook, so inserting a row does not look like a change to every formula below it.
* :func:`references` lists what a formula points at, for the risk checks.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Iterator
from dataclasses import dataclass, replace

from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.utils import column_index_from_string, get_column_letter

_CELL = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")
_COL = re.compile(r"^(\$?)([A-Za-z]{1,3})$")
_ROW = re.compile(r"^(\$?)(\d+)$")
_EXTERNAL = re.compile(r"^'?\[[^\]]+\]")
MAX_ROW = 1_048_576
MAX_COL = 16_384


@dataclass(frozen=True)
class Point:
    """One end of a reference. ``row`` or ``col`` is None for whole columns or rows."""

    row: int | None
    col: int | None
    row_abs: bool = False
    col_abs: bool = False


@dataclass(frozen=True)
class Ref:
    """A reference to a cell or a range, as written in a formula."""

    sheet: str | None
    start: Point
    end: Point | None = None
    external: bool = False

    @property
    def last(self) -> Point:
        return self.end or self.start

    def rows(self) -> tuple[int, int] | None:
        first, last = self.start.row, self.last.row
        if first is None or last is None:
            return None
        return min(first, last), max(first, last)

    def cols(self) -> tuple[int, int] | None:
        first, last = self.start.col, self.last.col
        if first is None or last is None:
            return None
        return min(first, last), max(first, last)

    def cells(self, limit: int = 100_000) -> Iterator[tuple[int, int]]:
        """Every (row, col) inside the reference, up to ``limit`` cells."""
        rows, cols = self.rows(), self.cols()
        if rows is None or cols is None:
            return
        count = 0
        for row in range(rows[0], rows[1] + 1):
            for col in range(cols[0], cols[1] + 1):
                yield row, col
                count += 1
                if count >= limit:
                    return


def unquote(sheet: str) -> str:
    if len(sheet) >= 2 and sheet[0] == sheet[-1] == "'":
        return sheet[1:-1].replace("''", "'")
    return sheet


def quote(sheet: str) -> str:
    if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]*", sheet) and not _CELL.match(sheet):
        return sheet
    return "'" + sheet.replace("'", "''") + "'"


def _point(text: str) -> tuple[Point, str] | None:
    if m := _CELL.match(text):
        col = column_index_from_string(m.group(2).upper())
        row = int(m.group(4))
        if col > MAX_COL or row > MAX_ROW or row < 1:
            return None
        return Point(row, col, row_abs=bool(m.group(3)), col_abs=bool(m.group(1))), "cell"
    if m := _COL.match(text):
        col = column_index_from_string(m.group(2).upper())
        if col > MAX_COL:
            return None
        return Point(None, col, col_abs=bool(m.group(1))), "col"
    if m := _ROW.match(text):
        row = int(m.group(2))
        if row < 1 or row > MAX_ROW:
            return None
        return Point(row, None, row_abs=bool(m.group(1))), "row"
    return None


def parse_ref(text: str) -> Ref | None:
    """Parse ``Sheet1!$A$1:B5``, ``'My sheet'!A1``, ``A:A`` or ``3:5``. Names give None."""
    sheet: str | None = None
    external = bool(_EXTERNAL.match(text))
    body = text
    if "!" in text:
        sheet_part, body = text.rsplit("!", 1)
        sheet_part = unquote(sheet_part)
        sheet = re.sub(r"^\[[^\]]+\]", "", sheet_part)
    parts = body.split(":")
    if len(parts) > 2:
        return None
    first = _point(parts[0])
    if first is None:
        return None
    if len(parts) == 1:
        if first[1] != "cell":
            return None
        return Ref(sheet, first[0], None, external)
    second = _point(parts[1])
    if second is None or second[1] != first[1]:
        return None
    return Ref(sheet, first[0], second[0], external)


def _point_a1(point: Point) -> str:
    col = "" if point.col is None else ("$" if point.col_abs else "") + get_column_letter(point.col)
    row = "" if point.row is None else ("$" if point.row_abs else "") + str(point.row)
    return col + row


def ref_a1(ref: Ref, sheet_text: str | None = None) -> str:
    """Write a reference back in A1 style. ``sheet_text`` keeps the original sheet prefix."""
    body = _point_a1(ref.start)
    if ref.end is not None:
        body += ":" + _point_a1(ref.end)
    if sheet_text is not None:
        return f"{sheet_text}!{body}"
    if ref.sheet is not None:
        return f"{quote(ref.sheet)}!{body}"
    return body


def _rel(value: int, base: int, absolute: bool, axis: str) -> str:
    if absolute:
        return f"{axis}{value}"
    delta = value - base
    return axis if delta == 0 else f"{axis}[{delta}]"


def _point_r1c1(point: Point, row: int, col: int) -> str:
    out = ""
    if point.row is not None:
        out += _rel(point.row, row, point.row_abs, "R")
    if point.col is not None:
        out += _rel(point.col, col, point.col_abs, "C")
    return out


def _operands(formula: str) -> tuple[Tokenizer, list[Token]] | None:
    if not isinstance(formula, str) or not formula.startswith("="):
        return None
    try:
        tok = Tokenizer(formula)
    except Exception:
        return None
    return tok, [t for t in tok.items if t.type == Token.OPERAND and t.subtype == Token.RANGE]


def _sheet_prefix(text: str) -> str | None:
    return text.rsplit("!", 1)[0] if "!" in text else None


def _rewrite(formula: str, change: Callable[[Ref, Token], str | None]) -> str:
    parsed = _operands(formula)
    if parsed is None:
        return formula
    tok, operands = parsed
    for token in operands:
        ref = parse_ref(token.value)
        if ref is None:
            continue
        new = change(ref, token)
        if new is not None:
            token.value = new
    return tok.render()


def to_r1c1(formula: str, row: int, col: int) -> str:
    """The formula with every reference written relative to (row, col)."""

    def change(ref: Ref, token: Token) -> str:
        body = _point_r1c1(ref.start, row, col)
        if ref.end is not None:
            body += ":" + _point_r1c1(ref.end, row, col)
        prefix = _sheet_prefix(token.value)
        return f"{prefix}!{body}" if prefix is not None else body

    return normalize(_rewrite(formula, change))


def normalize(formula: str) -> str:
    """Drop spaces outside strings and uppercase everything outside strings."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula
    out, in_string, in_sheet = [], False, False
    for ch in formula:
        if ch == '"' and not in_sheet:
            in_string = not in_string
            out.append(ch)
        elif ch == "'" and not in_string:
            in_sheet = not in_sheet
            out.append(ch)
        elif in_string or in_sheet:
            out.append(ch)
        elif ch in " \n\r\t":
            continue
        else:
            out.append(ch.upper())
    return "".join(out)


RowMap = dict[str, dict[int, int]]


def _map_row(value: int, mapping: dict[int, int], toward: int) -> int | None:
    """Where ``value`` went. A deleted row moves toward the inside of its range, as Excel does."""
    if value in mapping:
        return mapping[value]
    if toward == 0:
        return None
    probe = value
    for _ in range(10_000):
        probe += toward
        if probe in mapping:
            return mapping[probe]
        if probe < 1:
            break
    return None


def translate(formula: str, home: str, rows: RowMap, sheets: dict[str, str] | None = None) -> str | None:
    """Move an old formula's references to the new workbook's rows.

    ``rows`` maps each old sheet name to ``{old_row: new_row}`` for the rows that survived.
    ``sheets`` maps old sheet names to new ones (renames). Returns None when a single cell the
    formula points at was deleted, since Excel would write ``#REF!`` there.
    """
    sheets = sheets or {}
    broken = False

    def change(ref: Ref, token: Token) -> str | None:
        nonlocal broken
        if ref.external:
            return None
        old_sheet = ref.sheet if ref.sheet is not None else home
        mapping = rows.get(old_sheet)
        new_ref = ref
        if mapping is not None and ref.start.row is not None:
            if ref.end is None:
                new_row = _map_row(ref.start.row, mapping, 0)
                if new_row is None:
                    broken = True
                    return None
                new_ref = replace(ref, start=replace(ref.start, row=new_row))
            else:
                low, high = sorted((ref.start.row, ref.last.row))
                first = _map_row(low, mapping, 1)
                last = _map_row(high, mapping, -1)
                if first is None or last is None or first > last:
                    broken = True
                    return None
                start_row, end_row = (first, last) if ref.start.row <= ref.last.row else (last, first)
                new_ref = replace(
                    ref,
                    start=replace(ref.start, row=start_row),
                    end=replace(ref.last, row=end_row),
                )
        prefix = _sheet_prefix(token.value)
        if ref.sheet is not None and ref.sheet in sheets and sheets[ref.sheet] != ref.sheet:
            prefix = quote(sheets[ref.sheet])
        return ref_a1(new_ref, prefix)

    out = _rewrite(formula, change)
    return None if broken else out


def references(formula: str) -> list[Ref]:
    """Every cell or range reference in a formula (names, tables and errors are skipped)."""
    parsed = _operands(formula)
    if parsed is None:
        return []
    return [ref for token in parsed[1] if (ref := parse_ref(token.value)) is not None]


def number_literals(formula: str) -> list[float]:
    """Numbers typed inside a formula, like the 1.19 in ``=C2*1.19``."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return []
    try:
        tok = Tokenizer(formula)
    except Exception:
        return []
    out: list[float] = []
    for token in tok.items:
        if token.type == Token.OPERAND and token.subtype == Token.NUMBER:
            try:
                out.append(float(token.value))
            except ValueError:
                continue
    return out


def has_external(formula: str) -> bool:
    parsed = _operands(formula)
    return bool(parsed and any(_EXTERNAL.match(t.value) for t in parsed[1]))


def a1(row: int, col: int) -> str:
    return f"{get_column_letter(col)}{row}"


def parse_range(text: str) -> tuple[str | None, tuple[int, int, int, int]]:
    """``Sheet1!B2:D9`` -> (sheet, (min_row, min_col, max_row, max_col))."""
    ref = parse_ref(text.strip())
    if ref is None or ref.rows() is None or ref.cols() is None:
        raise ValueError(f"not a cell range: {text}")
    rows, cols = ref.rows(), ref.cols()
    assert rows is not None and cols is not None
    return ref.sheet, (rows[0], cols[0], rows[1], cols[1])
