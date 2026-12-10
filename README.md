# Invoice export cleanup: PowerShell and Power Query

Three months of invoice exports from a small service business arrive as CSV
files that don't agree with each other. This turns them into **one clean table
and a short list of rows a person actually has to look at**, the same way every
time, with nothing silently dropped.

All data here is invented.

![Summary sheet](output/summary-preview.png)

## Before and after

Before (two exports, different column names, formats and spelling):

```
Invoice #,Date,Customer,Amount,Status
 INV-1002 ,14-Sep-2026,Greenleaf Florist,"$1,098.60",Open
inv-1005,9/28/2026,  Summit Fitness Studio,(62.85),paid

invoice_no,inv_date,cust,amt,Pay Status
 INV-1016 ,12-Oct-2026,  Cedar Park Library Friends,$1098.20,Unpaid
```

After (`output/clean.csv`):

```
InvoiceNumber,InvoiceDate,Customer,Amount,Status,SourceFile
INV-1002,2026-09-14,Greenleaf Florist,1098.60,Paid,invoices_2026-10.csv
INV-1005,2026-09-28,Summit Fitness Studio,-62.85,Paid,invoices_2026-09.csv
INV-1016,2026-10-12,Cedar Park Library Friends,1098.20,Paid,invoices_2026-11.csv
```

INV-1002 was open in September's export and paid by October's, so the clean
table keeps October's version (and says where it came from). INV-1016 is the
same story a month later.

And the rows that need a person (`output/exceptions.csv`):

```
SourceFile,RowNumber,InvoiceNumber,Reason
invoices_2026-09.csv,16,,Missing invoice number
invoices_2026-09.csv,17,INV-1999,Bad date '31/09/2026'
invoices_2026-10.csv,19,INV-2001,Missing amount
invoices_2026-10.csv,20,INV-2002,Unknown status 'Disputed'
invoices_2026-11.csv,19,INV-2003,Bad amount '12O.00'
```

(That last one is the letter O typed for a zero.)

## What's in the mess

| Problem | Example | What happens |
|---|---|---|
| Column names change month to month | `Invoice #`, `invoice_no`, `Invoice Number` | Mapped to one name. An unknown column stops the run with a clear message. |
| Columns in a different order | November puts Customer first | Handled by name, not position |
| Three date formats | `2026-09-27`, `9/23/2026`, `14-Sep-2026` | All become `yyyy-mm-dd` |
| Money as text | `$1,098.60`, `(62.85)` | Numbers; parentheses are credits |
| Invoice numbers typed four ways | `inv-1001`, `1003`, ` INV-1002 ` | All become `INV-####` |
| Status spelled many ways | `PAID `, `paid`, `Open`, `unpaid` | Paid, Unpaid or Partial |
| Stray spaces in names | `Oak  Hollow HOA` | `Oak Hollow HOA` |
| Blank rows and a Total footer | `Total,,,see report,` | Skipped |
| Same invoice exported twice | Unpaid in September, Paid in October | The latest export wins |
| Something nobody planned for | status `Disputed` | Goes to the exceptions list with the reason |

## Two ways to run it

**PowerShell** (good for a nightly scheduled task, or a folder that fills up on
its own). Needs PowerShell 7 or later:

```powershell
./powershell/Clean-InvoiceExports.ps1 -InputFolder ./data/raw -OutputFolder ./output
```

It returns a one-line summary (files, rows read, skipped, exceptions, duplicates,
clean rows), so a scheduled task can append it to a run log.

**Power Query** (good when the person who owns the spreadsheet should be able to
press Refresh without running a script):

1. In Excel: Data > Get Data > From Other Sources > Blank Query. Open the
   Advanced Editor.
2. Create the parameter `FolderPath` from `powerquery/FolderPath.pq` and point it
   at the folder of exports.
3. Create three blank queries named `Invoices_Staged`, `Invoices_Clean` and
   `Invoices_Exceptions`, and paste each file's contents into its Advanced Editor.
4. Load `Invoices_Clean` and `Invoices_Exceptions` to sheets. Set
   `Invoices_Staged` to Connection Only.
5. Next month, drop the new export in the folder and press Refresh All.

The workbook `output/Invoice_Cleanup_Demo.xlsx` shows the result: a Summary
sheet where every number is a formula over the Clean sheet (billed, paid,
unpaid, partial and collection rate by month), plus checks that every row was
counted.

## How it was checked

- `scripts/make_sample_data.py` writes the messy exports **and the known right
  answer** (`data/expected_clean.csv`) from the same seed.
- `scripts/reference_clean.py` is a second, independent version of the rules in
  Python.
- `scripts/verify.py` runs the PowerShell script and the Python version and
  checks that the two agree row by row, and that both match the known answer:

```
clean.csv: identical (42 rows)
exceptions.csv: identical (5 rows)
clean.csv matches the known answer (42 invoices)
```

- `scripts/check_workbook.py` recalculates the workbook in LibreOffice and checks
  every Summary formula against totals computed straight from the clean data.

The Power Query version was written to the same rules and reviewed line by
line, but it has not yet been run inside Excel. The checklist below is that
test.

## Test it in Excel (10 steps)

Excel for Windows or Mac with Power Query (Excel 2016 or later). About 15
minutes. Every expected number below comes from the PowerShell output.

1. Copy the `data/raw` folder somewhere simple, such as `C:\InvoiceDemo\data\raw`.
2. Open a new blank workbook. Create the `FolderPath` parameter from
   `powerquery/FolderPath.pq` and set its value to that folder.
3. Create `Invoices_Staged` from its `.pq` file. The preview should show 53
   rows (59 read, minus 3 blank rows and 3 footer rows) and no error banner.
   Five of them have a Reason; the other 48 include 6 repeats across months.
4. Create `Invoices_Clean` and `Invoices_Exceptions` the same way. Neither
   should show an error.
5. Close and Load `Invoices_Clean` to a new sheet. Expect **42 rows**, the first
   INV-1013 dated 2026-09-02 and the last INV-1035 dated 2026-11-28.
6. Load `Invoices_Exceptions` to a sheet. Expect **5 rows**: missing invoice
   number, bad date `31/09/2026`, missing amount, unknown status `Disputed`,
   bad amount `12O.00`.
7. Check the Amount column is formatted as currency and the column total is
   **$45,275.80**.
8. Filter Status. Expect Paid **$35,000.00**, Unpaid **$9,940.65**, Partial
   **$335.15** (collected 77.3 percent).
9. Find INV-1002 and INV-1016. Both should read **Paid** with a later
   `SourceFile`, because the latest export wins.
10. Add a copy of `invoices_2026-11.csv` to the folder under a new name and
    press Refresh All. The clean count should stay at 42 (duplicates removed).
    Delete the copy and refresh again.

If any step differs, note the step number and the message. The usual causes
are a folder path typo (step 2) or a regional date setting, which the
`Culture = "en-US"` in `ParseDate` is there to prevent.

## Reusing it for your files

The rules live in one place at the top of each version: the column-name map,
the date formats and the status spellings. A new export layout is usually one
line in the column map. If your exports have more columns (tax, job number,
technician), they get the same treatment.

## Files

```
data/raw/                  three messy monthly exports (invented)
data/expected_clean.csv    the known right answer
powershell/                Clean-InvoiceExports.ps1
powerquery/                FolderPath, Invoices_Staged, Invoices_Clean, Invoices_Exceptions
scripts/                   sample data, reference version, checks, workbook builder
output/                    clean.csv, exceptions.csv, the workbook, the preview image
```

## License

MIT. All data in this repository is invented by `scripts/make_sample_data.py`.
