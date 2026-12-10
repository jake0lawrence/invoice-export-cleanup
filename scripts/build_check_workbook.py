"""Build output/PowerQuery_Check.xlsx: a workbook that tests the Power Query
version inside Excel and says PASS or FAIL for each check.

You paste the four queries into it, load two of them, and press Refresh All.
Every check reads the loaded tables by name (Invoices_Clean and
Invoices_Exceptions, the names Excel gives a query's table), so it works
however Excel places them. Until both are loaded, the checks say WAITING.

The expected values come from the known right answer (data/expected_clean.csv)
and the agreed exceptions list (output/exceptions.csv, which verify.py holds
equal between the PowerShell and Python versions).

Run: python3 scripts/build_check_workbook.py
Test it without Excel: python3 scripts/check_check_workbook.py
"""

import csv
from collections import defaultdict
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "output" / "PowerQuery_Check.xlsx"
HEAD = Font(bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor="1F4E78")
MONEY = '"$"#,##0.00;[Red]-"$"#,##0.00'
PASS_FILL = PatternFill("solid", fgColor="C6EFCE")
FAIL_FILL = PatternFill("solid", fgColor="FFC7CE")
WAIT_FILL = PatternFill("solid", fgColor="FFEB9C")
NOT_LOADED = "not loaded"


def read(path):
    with path.open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def cl(col):
    return f'INDIRECT("Invoices_Clean[{col}]")'


def ex(col):
    return f'INDIRECT("Invoices_Exceptions[{col}]")'


def header(ws, row, labels):
    for c, label in enumerate(labels, start=1):
        cell = ws.cell(row=row, column=c, value=label)
        cell.font, cell.fill = HEAD, HEAD_FILL


def main():
    expected = read(ROOT / "data" / "expected_clean.csv")
    exceptions = read(ROOT / "output" / "exceptions.csv")
    by_inv = {r["InvoiceNumber"]: r for r in expected}
    totals = defaultdict(Decimal)
    for r in expected:
        totals["All"] += Decimal(r["Amount"])
        totals[r["Status"]] += Decimal(r["Amount"])
    order = sorted(expected, key=lambda r: (r["InvoiceDate"], int(r["InvoiceNumber"].split("-")[1])))
    first, last = order[0], order[-1]

    wb = Workbook()
    start = wb.active
    start.title = "Start here"
    check = wb.create_sheet("Check")
    exp = wb.create_sheet("Expected")

    # Expected: the known right answer, one row per invoice, each with a live Found test.
    header(exp, 1, ["InvoiceNumber", "InvoiceDate", "Customer", "Amount", "Status", "Found exactly"])
    for i, r in enumerate(expected, start=2):
        exp.append([r["InvoiceNumber"], date.fromisoformat(r["InvoiceDate"]), r["Customer"],
                    float(Decimal(r["Amount"])), r["Status"]])
        exp.cell(row=i, column=2).number_format = "yyyy-mm-dd"
        exp.cell(row=i, column=4).number_format = MONEY
        exp.cell(row=i, column=6, value=(
            f"=IFERROR(AND("
            f"COUNTIFS({cl('InvoiceNumber')},A{i},{cl('InvoiceDate')},B{i},{cl('Status')},E{i})=1,"
            f"COUNTIFS({cl('InvoiceNumber')},A{i},{cl('Customer')},C{i})=1,"
            f"ABS(SUMIFS({cl('Amount')},{cl('InvoiceNumber')},A{i})-D{i})<0.005),FALSE)"))
    inv_last = len(expected) + 1
    exp.add_table(Table(displayName="tblExpectedClean", ref=f"A1:F{inv_last}",
                        tableStyleInfo=TableStyleInfo(name="TableStyleLight9", showRowStripes=True)))

    ex_top = inv_last + 3
    exp.cell(row=ex_top - 1, column=1, value="Expected exceptions").font = Font(bold=True)
    header(exp, ex_top, ["SourceFile", "RowNumber", "InvoiceNumber", "Reason", "", "Found exactly"])
    for i, r in enumerate(exceptions, start=ex_top + 1):
        exp.cell(row=i, column=1, value=r["SourceFile"])
        exp.cell(row=i, column=2, value=int(r["RowNumber"]))
        exp.cell(row=i, column=3, value=r["InvoiceNumber"])
        exp.cell(row=i, column=4, value=r["Reason"])
        exp.cell(row=i, column=6, value=(
            f"=IFERROR(SUMPRODUCT(({ex('SourceFile')}=A{i})*({ex('RowNumber')}=B{i})"
            f"*(EXACT({ex('Reason')},D{i})))=1,FALSE)"))
    ex_last = ex_top + len(exceptions)
    for col, width in zip("ABCDEF", (22, 13, 30, 34, 10, 14)):
        exp.column_dimensions[col].width = width
    exp.freeze_panes = "A2"

    # Check: each test has an expected value, what the workbook got, and PASS / FAIL / WAITING.
    rows_clean = f"ROWS({cl('InvoiceNumber')})"
    checks = [
        ("Invoices_Clean rows", len(expected), f"={rows_clean}", "num", None),
        ("Invoices_Exceptions rows", len(exceptions), f"=ROWS({ex('Reason')})", "num", None),
        ("Total of Amount", float(totals["All"]), f"=SUM({cl('Amount')})", "num", MONEY),
        ("Paid", float(totals["Paid"]), f'=SUMIFS({cl("Amount")},{cl("Status")},"Paid")', "num", MONEY),
        ("Unpaid", float(totals["Unpaid"]), f'=SUMIFS({cl("Amount")},{cl("Status")},"Unpaid")', "num", MONEY),
        ("Partial", float(totals["Partial"]), f'=SUMIFS({cl("Amount")},{cl("Status")},"Partial")', "num", MONEY),
        ("Rows with any other status", 0,
         f'={rows_clean}-COUNTIFS({cl("Status")},"Paid")-COUNTIFS({cl("Status")},"Unpaid")'
         f'-COUNTIFS({cl("Status")},"Partial")', "num", None),
        ("Dates that are real dates (not text)", len(expected),
         f"=SUMPRODUCT(--ISNUMBER({cl('InvoiceDate')}))", "num", None),
        ("Amounts that are numbers (not text)", len(expected),
         f"=SUMPRODUCT(--ISNUMBER({cl('Amount')}))", "num", None),
        ("Invoice numbers listed more than once", 0,
         f"=SUMPRODUCT(--(COUNTIF({cl('InvoiceNumber')},{cl('InvoiceNumber')})>1))", "num", None),
        ("First row: invoice", first["InvoiceNumber"], f"=INDEX({cl('InvoiceNumber')},1)", "text", None),
        ("First row: date", date.fromisoformat(first["InvoiceDate"]),
         f"=INDEX({cl('InvoiceDate')},1)", "num", "yyyy-mm-dd"),
        ("Last row: invoice", last["InvoiceNumber"],
         f"=INDEX({cl('InvoiceNumber')},{rows_clean})", "text", None),
        ("Last row: date", date.fromisoformat(last["InvoiceDate"]),
         f"=INDEX({cl('InvoiceDate')},{rows_clean})", "num", "yyyy-mm-dd"),
    ]
    for inv, src in (("INV-1002", "invoices_2026-10.csv"), ("INV-1016", "invoices_2026-11.csv")):
        checks.append((f"{inv} reads {by_inv[inv]['Status']} from the later export ({src})", 1,
                       f'=COUNTIFS({cl("InvoiceNumber")},"{inv}",{cl("Status")},"{by_inv[inv]["Status"]}",'
                       f'{cl("SourceFile")},"{src}")', "num", None))
    checks += [
        ("Expected invoices found exactly (date, customer, amount, status)", len(expected),
         f"=COUNTIF(Expected!$F$2:$F${inv_last},TRUE)", "num", None),
        ("Expected exceptions found exactly (file, row, reason)", len(exceptions),
         f"=COUNTIF(Expected!$F${ex_top + 1}:$F${ex_last},TRUE)", "num", None),
    ]

    check["A1"] = "Power Query check"
    check["A1"].font = Font(bold=True, size=14)
    top = 5
    bottom = top + len(checks) - 1
    n = len(checks)
    result_rng = f"$D${top}:$D${bottom}"
    check["A2"] = (
        f'=IF(COUNTIF({result_rng},"WAITING")>0,"WAITING: load Invoices_Clean and Invoices_Exceptions '
        f'(see Start here)",IF(COUNTIF({result_rng},"FAIL")=0,"ALL {n} CHECKS PASS",'
        f'COUNTIF({result_rng},"FAIL")&" OF {n} CHECKS FAIL: see the red rows"))')
    check["A2"].font = Font(bold=True, size=13)
    header(check, 4, ["Check", "Expected", "Got", "Result"])
    for i, (label, want, got, kind, fmt) in enumerate(checks, start=top):
        check.cell(row=i, column=1, value=label)
        check.cell(row=i, column=2, value=want)
        # WAITING only while a table is missing; an error once both are loaded is a FAIL.
        check.cell(row=i, column=3, value=(
            f'=IF(OR(ISERROR({rows_clean}),ISERROR(ROWS({ex("Reason")}))),"{NOT_LOADED}",'
            f'IFERROR({got[1:]},"error"))'))
        if kind == "num":
            ok = f"AND(ISNUMBER(C{i}),ABS(C{i}-B{i})<0.005)"
        else:
            ok = f"EXACT(C{i},B{i})"
        check.cell(row=i, column=4, value=f'=IF(C{i}="{NOT_LOADED}","WAITING",IF({ok},"PASS","FAIL"))')
        check.cell(row=i, column=4).alignment = Alignment(horizontal="center")
        if fmt:
            check.cell(row=i, column=2).number_format = fmt
            check.cell(row=i, column=3).number_format = fmt
    for value, fill in (("PASS", PASS_FILL), ("FAIL", FAIL_FILL), ("WAITING", WAIT_FILL)):
        check.conditional_formatting.add(f"D{top}:D{bottom}",
                                         CellIsRule(operator="equal", formula=[f'"{value}"'], fill=fill))
    check.column_dimensions["A"].width = 62
    for col in "BC":
        check.column_dimensions[col].width = 16
    check.column_dimensions["D"].width = 11
    check.freeze_panes = "A5"
    check.page_setup.orientation = "landscape"
    check.page_setup.fitToWidth = 1
    check.page_setup.fitToHeight = 1
    check.sheet_properties.pageSetUpPr.fitToPage = True

    lines = [
        ("Test the Power Query version in Excel", Font(bold=True, size=14)),
        ("About 10 minutes. Excel 2016 or later, Windows or Mac.", None),
        ("", None),
        ("1. Copy the data/raw folder somewhere simple, such as C:\\InvoiceDemo\\raw.", None),
        ("2. Data > Get Data > From Other Sources > Blank Query. In the Power Query editor,", None),
        ("   open the Advanced Editor and paste powerquery/FolderPath.pq. Rename the query", None),
        ("   FolderPath and change the path in it to the folder from step 1.", None),
        ("3. Add three more blank queries the same way, named exactly Invoices_Staged,", None),
        ("   Invoices_Clean and Invoices_Exceptions, each pasted from its .pq file.", None),
        ("4. Close & Load To... Load Invoices_Clean and Invoices_Exceptions as tables on new", None),
        ("   sheets. Set FolderPath and Invoices_Staged to Only Create Connection.", None),
        ("5. Open the Check sheet. The line at the top should read ALL CHECKS PASS.", None),
        ("   If not, the red rows say which rule differs; the Expected sheet shows each row.", None),
        ("", None),
        ("Optional: copy invoices_2026-11.csv into the folder under a new name and press", None),
        ("Refresh All. Everything should still pass (the copy is removed as a duplicate).", None),
        ("Delete the copy and refresh again.", None),
        ("", None),
        ("The checks find the two tables by name, so keep the query names as written.", None),
        ("WAITING means a table is not loaded yet or has a different name.", None),
        ("All data is invented.", None),
    ]
    for text, font in lines:
        start.append([text])
        if font:
            start.cell(row=start.max_row, column=1).font = font
    start.column_dimensions["A"].width = 92

    wb.save(OUT)
    print(f"wrote {OUT} ({n} checks, {len(expected)} expected invoices, {len(exceptions)} expected exceptions)")


if __name__ == "__main__":
    main()
