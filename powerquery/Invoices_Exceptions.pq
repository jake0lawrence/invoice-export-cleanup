// Invoices_Exceptions: every row that could not be cleaned, with the reason.
// RowNumber counts data rows in the source file (spreadsheet row = RowNumber + 1).
let
    Source = Invoices_Staged,
    Bad = Table.SelectRows(Source, each [Reason] <> null),
    Selected = Table.SelectColumns(Bad, {"SourceFile", "RowNumber", "InvoiceNumber", "Reason"}),
    Sorted = Table.Sort(Selected, {{"SourceFile", Order.Ascending}, {"RowNumber", Order.Ascending}})
in
    Sorted
