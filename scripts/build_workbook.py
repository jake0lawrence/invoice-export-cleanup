"""Build the demo workbook from the cleaned output.

Sheets: Summary (live formulas), Clean, Exceptions, How it works.
The Summary formulas read whole columns of the Clean sheet, so they keep
working when the Power Query version reloads more rows into it.

Run after the PowerShell script: python3 scripts/build_workbook.py
"""

import csv
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "output"
HEAD = Font(bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor="1F4E78")
MONEY = '"$"#,##0.00;[Red]-"$"#,##0.00'


def read(name):
    with (OUT / name).open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def add_table(ws, name, rows, cols):
    ws.append(cols)
    for r in rows:
        ws.append(r)
    ref = f"A1:{chr(64 + len(cols))}{len(rows) + 1}"
    table = Table(displayName=name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    ws.freeze_panes = "A2"


def main():
    clean = read("clean.csv")
    exceptions = read("exceptions.csv")
    wb = Workbook()

    # Summary first so it opens on top.
    summary = wb.active
    summary.title = "Summary"

    ws = wb.create_sheet("Clean")
    add_table(ws, "tblClean",
              [[r["InvoiceNumber"], date.fromisoformat(r["InvoiceDate"]), r["Customer"],
                float(Decimal(r["Amount"])), r["Status"], r["SourceFile"]] for r in clean],
              ["InvoiceNumber", "InvoiceDate", "Customer", "Amount", "Status", "SourceFile"])
    for row in ws.iter_rows(min_row=2, min_col=2, max_col=2):
        row[0].number_format = "yyyy-mm-dd"
    for row in ws.iter_rows(min_row=2, min_col=4, max_col=4):
        row[0].number_format = MONEY
    for col, width in zip("ABCDEF", (14, 13, 30, 13, 10, 22)):
        ws.column_dimensions[col].width = width

    ws = wb.create_sheet("Exceptions")
    add_table(ws, "tblExceptions",
              [[r["SourceFile"], int(r["RowNumber"]), r["InvoiceNumber"], r["Reason"]] for r in exceptions],
              ["SourceFile", "RowNumber", "InvoiceNumber", "Reason"])
    for col, width in zip("ABCD", (22, 11, 15, 34)):
        ws.column_dimensions[col].width = width

    # Summary: one row per month, every number a formula over the Clean sheet.
    months = sorted({date.fromisoformat(r["InvoiceDate"]).replace(day=1) for r in clean})
    s = summary
    s["A1"] = "Invoice summary"
    s["A1"].font = Font(bold=True, size=14)
    s["A2"] = "Every number below is a formula over the Clean sheet. Refresh the data and it updates."
    headers = ["Month", "Invoices", "Billed", "Paid", "Unpaid", "Partial", "Collected"]
    s.append([])
    s.append(headers)
    hdr = 4
    for c in range(1, len(headers) + 1):
        cell = s.cell(row=hdr, column=c)
        cell.font, cell.fill = HEAD, HEAD_FILL
        cell.alignment = Alignment(horizontal="center")

    rng_date, rng_amt, rng_status = "Clean!$B:$B", "Clean!$D:$D", "Clean!$E:$E"
    first = hdr + 1
    for i, m in enumerate(months):
        r = first + i
        in_month = f'{rng_date},">="&$A{r},{rng_date},"<"&EDATE($A{r},1)'
        s.cell(row=r, column=1, value=m).number_format = "mmm yyyy"
        s.cell(row=r, column=2, value=f"=COUNTIFS({in_month})")
        s.cell(row=r, column=3, value=f"=SUMIFS({rng_amt},{in_month})")
        for c, status in ((4, "Paid"), (5, "Unpaid"), (6, "Partial")):
            s.cell(row=r, column=c, value=f'=SUMIFS({rng_amt},{in_month},{rng_status},"{status}")')
        s.cell(row=r, column=7, value=f'=IF(C{r}=0,"",D{r}/C{r})').number_format = "0.0%"
    last = first + len(months) - 1
    total = last + 1
    s.cell(row=total, column=1, value="Total").font = Font(bold=True)
    for c, letter in ((2, "B"), (3, "C"), (4, "D"), (5, "E"), (6, "F")):
        s.cell(row=total, column=c, value=f"=SUM({letter}{first}:{letter}{last})").font = Font(bold=True)
    s.cell(row=total, column=7, value=f'=IF(C{total}=0,"",D{total}/C{total})').number_format = "0.0%"
    for r in range(first, total + 1):
        for c in range(3, 7):
            s.cell(row=r, column=c).number_format = MONEY

    chk = total + 2
    s.cell(row=chk, column=1, value="Checks").font = Font(bold=True)
    s.cell(row=chk + 1, column=1, value="Rows on Clean sheet")
    s.cell(row=chk + 1, column=2, value="=COUNTA(Clean!$A:$A)-1")
    s.cell(row=chk + 2, column=1, value="Counted in summary")
    s.cell(row=chk + 2, column=2, value=f"=B{total}")
    s.cell(row=chk + 3, column=1, value="Every row counted?")
    s.cell(row=chk + 3, column=2, value=f'=IF(B{chk + 1}=B{chk + 2},"Yes","NO: a date is outside the months above")')
    s.cell(row=chk + 4, column=1, value="Rows needing a person")
    s.cell(row=chk + 4, column=2, value="=COUNTA(Exceptions!$A:$A)-1")
    s.page_setup.orientation = "landscape"
    s.page_setup.fitToWidth = 1
    s.page_setup.fitToHeight = 1
    s.sheet_properties.pageSetUpPr.fitToPage = True
    s.cell(row=chk + 3, column=2).alignment = Alignment(horizontal="right")
    s.column_dimensions["A"].width = 24
    for col in "BCDEFG":
        s.column_dimensions[col].width = 14

    notes = wb.create_sheet("How it works")
    lines = [
        "Invoice export cleanup demo (all data invented)",
        "",
        "Three monthly CSV exports, each with its own column names, date formats and mess,",
        "become one clean table plus a short list of rows a person has to look at.",
        "",
        "Two ways to run the same rules:",
        "  PowerShell: powershell/Clean-InvoiceExports.ps1 (a scheduled task can run it nightly)",
        "  Power Query: the four files in powerquery/ (refresh inside Excel, no scripts)",
        "",
        "Rules: invoice numbers to INV-####; three date formats; $ and commas removed,",
        "(45.00) is a credit; status spellings folded to Paid, Unpaid, Partial;",
        "extra spaces removed from names; blank and Total rows skipped;",
        "the same invoice in several files keeps the latest file's version.",
        "Anything else goes to the Exceptions sheet with the reason, never silently dropped.",
    ]
    for line in lines:
        notes.append([line])
    notes["A1"].font = Font(bold=True, size=14)
    notes.column_dimensions["A"].width = 95

    path = OUT / "Invoice_Cleanup_Demo.xlsx"
    wb.save(path)
    print(f"wrote {path} ({len(clean)} clean rows, {len(exceptions)} exceptions, {len(months)} months)")


if __name__ == "__main__":
    main()
