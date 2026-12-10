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
- `tools/pq-parse` parses the four Power Query files with Microsoft's own parser
  for the language, so a missing comma or bracket is caught before Excel sees it.
- `output/PowerQuery_Check.xlsx` runs the Power Query version inside Excel and
  grades it (next section). `scripts/check_check_workbook.py` tests that workbook
  itself: with nothing loaded every check says WAITING, with the right answer
  every check says PASS, and with a planted wrong answer (a stale duplicate, a
  one-cent error, a missing exception) the checks that should catch it say FAIL.

All of the above runs on every push in GitHub Actions
(`.github/workflows/checks.yml`). Excel is the one thing that can't run there,
which is what the check workbook is for.

## Test it in Excel

Excel 2016 or later, Windows or Mac. About 10 minutes. The workbook does the
checking; you only load the queries.

1. Copy the `data/raw` folder somewhere simple, such as `C:\InvoiceDemo\raw`.
2. Open `output/PowerQuery_Check.xlsx`. The Check sheet says WAITING.
3. Data > Get Data > From Other Sources > Blank Query. In the Advanced Editor,
   paste `powerquery/FolderPath.pq`, name the query `FolderPath` and set the
   path to the folder from step 1.
4. Add three more blank queries, named exactly `Invoices_Staged`,
   `Invoices_Clean` and `Invoices_Exceptions`, each pasted from its `.pq` file.
5. Close & Load To: load `Invoices_Clean` and `Invoices_Exceptions` as tables on
   new sheets; set the other two to Only Create Connection.
6. Open the Check sheet. The top line should read **ALL 18 CHECKS PASS**.

The 18 checks cover the row counts (42 clean, 5 exceptions), the totals ($45,275.80
billed; $35,000.00 paid, $9,940.65 unpaid, $335.15 partial), that dates and amounts
loaded as real dates and numbers, no duplicate invoices, the sort order, the
latest-export-wins rule for INV-1002 and INV-1016, and every one of the 42 invoices
and 5 exceptions matched field by field against the known answer (the Expected
sheet shows which row failed, if any).

### No Excel? Use Power BI Desktop (free)

Power BI Desktop runs the same Power Query engine as Excel, and
`powerquery/Invoices_Check.pq` does the same 18 checks inside Power Query, so no
workbook formulas are needed.

1. Install Power BI Desktop from the Microsoft Store and copy `data/raw` somewhere
   simple, as above.
2. Home > Transform data opens the Power Query editor. Home > New Source > Blank
   Query, then Advanced Editor, and paste `powerquery/FolderPath.pq`. Name it
   `FolderPath` and set the path.
3. Add four more blank queries the same way: `Invoices_Staged`, `Invoices_Clean`,
   `Invoices_Exceptions` and `Invoices_Check`, each pasted from its `.pq` file.
4. Select `Invoices_Check`. The first row, Overall, should read **18 of 18 pass**
   and PASS; any failing check says FAIL with what it got.

`Invoices_Check` works in Excel too: add it as a fifth query and load it to a
sheet. It is generated from the known answer by `scripts/build_check_query.py`,
and CI fails if it falls out of date.

Optional: copy `invoices_2026-11.csv` into the folder under a new name and press
Refresh All. Everything should still pass, because the copy is removed as a
duplicate. Delete the copy and refresh again.

If a check fails, the red row and the Expected sheet say where. The usual causes
are a folder path typo or a query named differently from the list above (the
checks find the tables by name). Regional date settings should not matter:
`ParseDate` fixes `Culture = "en-US"`.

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
powerquery/                FolderPath, Invoices_Staged, Invoices_Clean, Invoices_Exceptions,
                           Invoices_Check (the self-test)
scripts/                   sample data, reference version, checks, workbook builders
tools/pq-parse/            Power Query syntax check (Microsoft's parser)
output/                    clean.csv, exceptions.csv, the summary workbook, the Excel check
                           workbook, the preview image
```

## License

MIT. All data in this repository is invented by `scripts/make_sample_data.py`.
