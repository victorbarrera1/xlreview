"""Build the two workbooks of the budget example.

budget_before.xlsx is a small quote. budget_after.xlsx is the same file after an AI agent
was asked to "add the Fig line and update the discount". The agent did that, and also:

* typed 45 over the =B3*C3 formula in D3,
* wrote the new line's VAT as =D7*0.19 instead of using the Inputs sheet,
* left the subtotal as =SUM(D2:D6), so the new line is not counted.

Run it with ``python make_example.py``. With LibreOffice installed, ``--recalc`` saves the
formula results into the files the way Excel does, so xlreview can also show values.
"""

from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl
from openpyxl.styles import Font

HERE = Path(__file__).resolve().parent
PRODUCTS = [("Apples", 12, 1.5), ("Bread", 4, 3.2), ("Coffee", 2, 9.9), ("Dates", 6, 4.0), ("Eggs", 3, 2.8)]


def budget(path: Path, after: bool) -> None:
    wb = openpyxl.Workbook()
    inputs = wb.active
    inputs.title = "Inputs"
    inputs["A1"], inputs["B1"] = "VAT", 0.19
    inputs["A2"], inputs["B2"] = "Discount", 0.08 if after else 0.05

    ws = wb.create_sheet("Quote")
    ws.append(["Product", "Qty", "Price", "Net", "VAT", "Total"])
    products = PRODUCTS + ([("Figs", 5, 6.5)] if after else [])
    for row, (name, qty, price) in enumerate(products, start=2):
        ws.append([name, qty, price, f"=B{row}*C{row}", f"=D{row}*Inputs!$B$1", f"=D{row}+E{row}"])
    if after:
        ws["D3"] = 45  # typed over the formula
        ws["E7"] = "=D7*0.19"  # VAT typed in instead of read from Inputs
    total = len(products) + 2
    ws[f"A{total}"] = "Subtotal"
    ws[f"D{total}"] = "=SUM(D2:D6)"  # the agent did not widen it
    ws[f"E{total}"] = "=SUM(E2:E6)"
    ws[f"F{total}"] = f"=D{total}+E{total}"
    ws[f"A{total + 1}"] = "Discount"
    ws[f"F{total + 1}"] = f"=-F{total}*Inputs!$B$2"
    ws[f"A{total + 2}"] = "To pay"
    ws[f"F{total + 2}"] = f"=F{total}+F{total + 1}"
    for cell in ws[1]:
        cell.font = Font(bold=True)
    wb.save(path)


def recalc(paths: list[Path]) -> None:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice is None:
        sys.exit("LibreOffice (soffice) is needed for --recalc")
    with tempfile.TemporaryDirectory() as out:
        for path in paths:
            subprocess.run(
                [soffice, "--headless", "--calc", "--convert-to", "xlsx", "--outdir", out, str(path)],
                check=True,
                capture_output=True,
            )
            shutil.copy(Path(out) / path.name, path)


def main() -> None:
    paths = [HERE / "budget_before.xlsx", HERE / "budget_after.xlsx"]
    budget(paths[0], after=False)
    budget(paths[1], after=True)
    if "--recalc" in sys.argv:
        recalc(paths)
    for path in paths:
        print(f"wrote {path.name}")


if __name__ == "__main__":
    main()
