"""Test output/PowerQuery_Check.xlsx without Excel.

Fills copies of the workbook the way Excel does when the two queries load
(tables named Invoices_Clean and Invoices_Exceptions on their own sheets),
recalculates them in LibreOffice and reads the verdicts back:

  1. nothing loaded          -> every check WAITING
  2. the right answer loaded -> every check PASS
  3. a wrong answer loaded   -> the checks that should catch it FAIL

The right answer here is the PowerShell output (output/clean.csv and
exceptions.csv), which verify.py holds equal to the known answer.

Run: python3 scripts/check_check_workbook.py   (needs LibreOffice's soffice on PATH)
"""

import csv
import subprocess
import sys
import tempfile
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.worksheet.table import Table

ROOT = Path(__file__).resolve().parent.parent
BOOK = ROOT / "output" / "PowerQuery_Check.xlsx"


def read(name):
    with (ROOT / "output" / name).open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def load_table(wb, name, cols, rows):
    ws = wb.create_sheet(name)
    ws.append(cols)
    for r in rows:
        ws.append(r)
    ws.add_table(Table(displayName=name, ref=f"A1:{chr(64 + len(cols))}{len(rows) + 1}"))


def clean_rows(rows):
    return [[r["InvoiceNumber"], date.fromisoformat(r["InvoiceDate"]), r["Customer"],
             float(Decimal(r["Amount"])), r["Status"], r["SourceFile"]] for r in rows]


def exception_rows(rows):
    return [[r["SourceFile"], int(r["RowNumber"]), r["InvoiceNumber"], r["Reason"]] for r in rows]


def verdicts(tmp, label, clean=None, exceptions=None):
    wb = load_workbook(BOOK)
    if clean is not None:
        load_table(wb, "Invoices_Clean",
                   ["InvoiceNumber", "InvoiceDate", "Customer", "Amount", "Status", "SourceFile"], clean)
    if exceptions is not None:
        load_table(wb, "Invoices_Exceptions", ["SourceFile", "RowNumber", "InvoiceNumber", "Reason"], exceptions)
    src = Path(tmp) / f"{label}.xlsx"
    wb.save(src)
    out = Path(tmp) / "calc"
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", str(out), str(src)],
                   check=True, capture_output=True)
    ws = load_workbook(out / src.name, data_only=True)["Check"]
    results = {}
    row = 5
    while ws.cell(row=row, column=1).value:
        results[ws.cell(row=row, column=1).value] = ws.cell(row=row, column=4).value
        row += 1
    return ws["A2"].value, results


def main():
    clean, exceptions = read("clean.csv"), read("exceptions.csv")
    bad = 0

    def expect(label, ok, detail):
        nonlocal bad
        print(f"{'ok  ' if ok else 'FAIL'}  {label}: {detail}")
        bad += 0 if ok else 1

    with tempfile.TemporaryDirectory() as tmp:
        headline, res = verdicts(tmp, "empty")
        expect("nothing loaded", set(res.values()) == {"WAITING"} and headline.startswith("WAITING"),
               headline)

        headline, res = verdicts(tmp, "right", clean_rows(clean), exception_rows(exceptions))
        failing = [k for k, v in res.items() if v != "PASS"]
        expect("right answer", not failing and headline == f"ALL {len(res)} CHECKS PASS",
               headline if not failing else f"{headline}; not passing: {failing}")

        # A wrong answer: INV-1002 keeps September's Unpaid row, one amount is off by a cent,
        # a duplicate invoice slips through, and one exception goes missing.
        wrong = clean_rows(clean)
        for r in wrong:
            if r[0] == "INV-1002":
                r[4], r[5] = "Unpaid", "invoices_2026-09.csv"
            if r[0] == "INV-1030":
                r[3] = round(r[3] + 0.01, 2)
        wrong.append(list(wrong[5]))
        headline, res = verdicts(tmp, "wrong", wrong, exception_rows(exceptions[:-1]))
        must_fail = {
            "Invoices_Clean rows", "Invoices_Exceptions rows", "Total of Amount", "Paid", "Unpaid",
            "Invoice numbers listed more than once",
            "INV-1002 reads Paid from the later export (invoices_2026-10.csv)",
            "Expected invoices found exactly (date, customer, amount, status)",
            "Expected exceptions found exactly (file, row, reason)",
        }
        missed = sorted(k for k in must_fail if res.get(k) != "FAIL")
        expect("wrong answer", not missed and "FAIL" in headline,
               headline if not missed else f"{headline}; should have failed: {missed}")

    print("the check workbook works" if bad == 0 else f"{bad} problems")
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
