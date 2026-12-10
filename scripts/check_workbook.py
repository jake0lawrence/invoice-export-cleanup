"""Recalculate the workbook in LibreOffice and check every Summary formula
against totals computed straight from clean.csv.

Run: python3 scripts/check_workbook.py   (needs LibreOffice's soffice on PATH)
"""

import csv
import subprocess
import sys
import tempfile
from collections import defaultdict
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
BOOK = ROOT / "output" / "Invoice_Cleanup_Demo.xlsx"


def main():
    with (ROOT / "output" / "clean.csv").open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    want = defaultdict(lambda: defaultdict(Decimal))
    for r in rows:
        m = date.fromisoformat(r["InvoiceDate"]).replace(day=1)
        amt = Decimal(r["Amount"])
        want[m]["Invoices"] += 1
        want[m]["Billed"] += amt
        want[m][r["Status"]] += amt

    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx",
                        "--outdir", tmp, str(BOOK)], check=True, capture_output=True)
        ws = load_workbook(Path(tmp) / BOOK.name, data_only=True)["Summary"]

    bad = 0
    row = 5
    for m in sorted(want):
        got = {h: ws.cell(row=row, column=c).value for c, h in
               enumerate(["Month", "Invoices", "Billed", "Paid", "Unpaid", "Partial"], start=1)}
        for key in ("Invoices", "Billed", "Paid", "Unpaid", "Partial"):
            expected = want[m][key]
            if abs(Decimal(str(got[key] or 0)) - expected) > Decimal("0.005"):
                bad += 1
                print(f"{m:%b %Y} {key}: workbook {got[key]} expected {expected}")
        print(f"{m:%b %Y}: {got['Invoices']} invoices, billed {got['Billed']:.2f}")
        row += 1
    checks = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=2).value
              for r in range(row, row + 8)}
    print(f"Every row counted? {checks.get('Every row counted?')}; "
          f"rows needing a person: {checks.get('Rows needing a person')}")
    if checks.get("Every row counted?") != "Yes":
        bad += 1
    print("all Summary formulas match" if bad == 0 else f"{bad} mismatches")
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
