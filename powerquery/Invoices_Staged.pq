// Invoices_Staged: every row from every export in FolderPath, mapped to the
// standard columns, with each value parsed and a Reason for any row that
// could not be cleaned. Invoices_Clean and Invoices_Exceptions read this one.
// Set this query to "Connection only" (it does not need its own sheet).
let
    // Every column name seen in the wild, mapped to the standard one.
    // Add a field here when a new export format shows up.
    ColumnMap = [
        #"invoice #" = "InvoiceNumber", invoice_no = "InvoiceNumber", #"invoice number" = "InvoiceNumber",
        date = "InvoiceDate", inv_date = "InvoiceDate", #"invoice date" = "InvoiceDate",
        customer = "Customer", cust = "Customer", #"customer name" = "Customer",
        amount = "Amount", amt = "Amount", #"total due" = "Amount",
        status = "Status", #"pay status" = "Status"
    ],
    Standard = {"InvoiceNumber", "InvoiceDate", "Customer", "Amount", "Status"},
    StatusMap = [paid = "Paid", unpaid = "Unpaid", open = "Unpaid", partial = "Partial"],

    // A short row (fewer commas than the header) comes back as null, not "".
    // Treat null as empty text so Text.Trim never errors on it.
    CleanCell = (v as any) as text => if v = null then "" else Text.Trim(Text.From(v)),

    // One export file -> the standard columns, a row number and the file name.
    ReadFile = (content as binary, fileName as text) as table =>
        let
            Csv = Csv.Document(content, [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
            Promoted = Table.PromoteHeaders(Csv, [PromoteAllScalars = true]),
            FirstName = Table.ColumnNames(Promoted){0},
            WithFirst = Table.AddColumn(Promoted, "FirstCell", each CleanCell(Record.Field(_, FirstName)), type text),
            Renamed = Table.TransformColumnNames(WithFirst, each
                let key = Text.Lower(Text.Trim(Text.Remove(_, {Character.FromNumber(65279)})))
                in Record.FieldOrDefault(ColumnMap, key, _)),
            // An unknown layout stops here with a clear error instead of a wrong guess.
            Selected = Table.SelectColumns(Renamed, Standard & {"FirstCell"}, MissingField.Error),
            Numbered = Table.AddIndexColumn(Selected, "RowNumber", 1, 1, Int64.Type),
            Named = Table.AddColumn(Numbered, "SourceFile", each fileName, type text)
        in
            Named,

    ParseInvoice = (t as text) as nullable text =>
        let
            lower = Text.Lower(t),
            rest = if Text.StartsWith(lower, "inv-") then Text.Middle(t, 4)
                   else if Text.StartsWith(lower, "inv") then Text.Middle(t, 3)
                   else t,
            digits = Text.Trim(rest)
        in
            if digits <> "" and Text.Select(digits, {"0".."9"}) = digits
            then "INV-" & Number.ToText(Number.From(digits), "0")
            else null,

    ParseDate = (t as text) as nullable date =>
        let
            attempts = {
                try Date.FromText(t, [Format = "yyyy-MM-dd", Culture = "en-US"]),
                try Date.FromText(t, [Format = "M/d/yyyy", Culture = "en-US"]),
                try Date.FromText(t, [Format = "d-MMM-yyyy", Culture = "en-US"])
            },
            worked = List.Select(attempts, each not [HasError])
        in
            if List.IsEmpty(worked) then null else worked{0}[Value],

    ParseAmount = (t as text) as nullable number =>
        let
            negative = (Text.StartsWith(t, "(") and Text.EndsWith(t, ")")) or Text.StartsWith(t, "-"),
            digits = Text.Remove(t, {"$", ",", "(", ")", " ", "-"}),
            parts = Text.Split(digits, "."),
            looksNumeric = digits <> ""
                and Text.Select(digits, {"0".."9", "."}) = digits
                and List.Count(parts) <= 2
                and List.MatchesAll(parts, each _ <> ""),
            value = if looksNumeric then Number.FromText(digits, "en-US") else null
        in
            if value = null then null else if negative then -value else value,

    CleanCustomer = (t as text) as text =>
        Text.Combine(List.Select(Text.SplitAny(t, " #(tab)"), each _ <> ""), " "),

    Files = Table.SelectRows(Folder.Files(FolderPath), each Text.Lower([Extension]) = ".csv"),
    SortedFiles = Table.Sort(Files, {{"Name", Order.Ascending}}),
    Combined = Table.Combine(List.Transform(Table.ToRecords(SortedFiles), each ReadFile([Content], [Name]))),
    Trimmed = Table.TransformColumns(Combined, List.Transform(Standard, each {_, CleanCell, type text})),

    // Skip blank rows and footer rows ("Total" in the first or invoice column,
    // any capitalization, as PowerShell's -eq compares).
    Kept = Table.SelectRows(Trimmed, each
        not List.MatchesAll({[InvoiceNumber], [InvoiceDate], [Customer], [Amount], [Status], [FirstCell]}, each _ = "")
        and Text.Lower([FirstCell]) <> "total"
        and Text.Lower([InvoiceNumber]) <> "total"),

    Parsed = Table.AddColumn(Kept, "Parsed", each [
        Inv = ParseInvoice([InvoiceNumber]),
        Dt = ParseDate([InvoiceDate]),
        Amt = ParseAmount([Amount]),
        St = Record.FieldOrDefault(StatusMap, Text.Lower([Status]), null),
        Cust = CleanCustomer([Customer])
    ]),

    // The first rule a row breaks, in the same order as the PowerShell script.
    WithReason = Table.AddColumn(Parsed, "Reason", each
        let p = [Parsed] in
        if [InvoiceNumber] = "" then "Missing invoice number"
        else if p[Inv] = null then "Bad invoice number '" & [InvoiceNumber] & "'"
        else if p[Dt] = null then "Bad date '" & [InvoiceDate] & "'"
        else if [Amount] = "" then "Missing amount"
        else if p[Amt] = null then "Bad amount '" & [Amount] & "'"
        else if p[St] = null then "Unknown status '" & [Status] & "'"
        else if p[Cust] = "" then "Missing customer"
        else null, type nullable text),

    Expanded = Table.ExpandRecordColumn(WithReason, "Parsed",
        {"Inv", "Dt", "Amt", "St", "Cust"},
        {"CleanInvoice", "CleanDate", "CleanAmount", "CleanStatus", "CleanCustomer"}),
    Result = Table.SelectColumns(Expanded, {"SourceFile", "RowNumber", "InvoiceNumber",
        "CleanInvoice", "CleanDate", "CleanCustomer", "CleanAmount", "CleanStatus", "Reason"})
in
    Result
