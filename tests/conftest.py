"""Workbooks for the tests are built on the fly with openpyxl.

openpyxl does not save values for formulas, the way Excel does. ``cache`` writes them into
the file afterwards, so tests can cover both kinds of file: recalculated by Excel or not.
"""

from __future__ import annotations

import re
import shutil
import zipfile
from pathlib import Path

import openpyxl
import pytest


def build(path: Path, sheets: dict[str, dict[str, object]], hidden: tuple[str, ...] = ()) -> Path:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, cells in sheets.items():
        ws = wb.create_sheet(name)
        for coordinate, value in cells.items():
            ws[coordinate] = value
        if name in hidden:
            ws.sheet_state = "hidden"
    wb.save(path)
    return path


def cache(path: Path, values: dict[tuple[str, str], object]) -> Path:
    """Write saved values for formula cells, as Excel would on save."""
    wb = openpyxl.load_workbook(path)
    index = {ws.title: i + 1 for i, ws in enumerate(wb.worksheets)}
    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            match = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", item.filename)
            if match:
                text = data.decode()
                for (sheet, coordinate), value in values.items():
                    if index[sheet] != int(match.group(1)):
                        continue
                    pattern = re.compile(rf'(<c r="{coordinate}"[^>]*>)(<f>.*?</f>)<v\s*(?:/>|></v>)')
                    if isinstance(value, str):
                        text, n = pattern.subn(
                            lambda m, v=value: (
                                m.group(1).replace("<c ", '<c t="str" ', 1) + m.group(2) + f"<v>{v}</v>"
                            ),
                            text,
                        )
                    else:
                        text, n = pattern.subn(
                            lambda m, v=value: m.group(1) + m.group(2) + f"<v>{v}</v>", text
                        )
                    assert n == 1, f"no formula cell {sheet}!{coordinate}"
                data = text.encode()
            dst.writestr(item, data)
    shutil.move(tmp, path)
    return path


@pytest.fixture
def make(tmp_path):
    def _make(name: str, sheets: dict[str, dict[str, object]], values=None, hidden=()) -> Path:
        path = build(tmp_path / name, sheets, hidden)
        if values:
            cache(path, values)
        return path

    return _make
