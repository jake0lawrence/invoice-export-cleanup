// Invoices_Clean: one row per invoice. Load this one to a sheet as a table.
// The same invoice in several exports: the latest file wins.
let
    Source = Invoices_Staged,
    Good = Table.SelectRows(Source, each [Reason] = null),
    // Buffer so the sort order holds when Table.Distinct keeps the first row.
    Newest = Table.Buffer(Table.Sort(Good, {{"SourceFile", Order.Descending}, {"RowNumber", Order.Ascending}})),
    OnePerInvoice = Table.Distinct(Newest, {"CleanInvoice"}),
    Selected = Table.SelectColumns(OnePerInvoice,
        {"CleanInvoice", "CleanDate", "CleanCustomer", "CleanAmount", "CleanStatus", "SourceFile"}),
    Renamed = Table.RenameColumns(Selected, {
        {"CleanInvoice", "InvoiceNumber"}, {"CleanDate", "InvoiceDate"}, {"CleanCustomer", "Customer"},
        {"CleanAmount", "Amount"}, {"CleanStatus", "Status"}}),
    Typed = Table.TransformColumnTypes(Renamed, {
        {"InvoiceNumber", type text}, {"InvoiceDate", type date}, {"Customer", type text},
        {"Amount", Currency.Type}, {"Status", type text}, {"SourceFile", type text}}),
    WithKey = Table.AddColumn(Typed, "_n", each Number.From(Text.AfterDelimiter([InvoiceNumber], "-")), Int64.Type),
    Sorted = Table.Sort(WithKey, {{"InvoiceDate", Order.Ascending}, {"_n", Order.Ascending}}),
    Result = Table.RemoveColumns(Sorted, {"_n"})
in
    Result
