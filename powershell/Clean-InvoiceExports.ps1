<#
.SYNOPSIS
    Combines a folder of messy invoice CSV exports into one clean file plus an
    exceptions report.

.DESCRIPTION
    Reads every CSV in -InputFolder (oldest name first), maps each file's own
    column names onto five standard columns, cleans every row, and writes:

      clean.csv        one row per invoice, standard formats
      exceptions.csv   every row that could not be cleaned, with the reason

    Rules (the Power Query version in ../powerquery applies the same ones):

      Invoice number   "INV-1042", "inv-1042", "1042" and " INV-1042 " all
                       become INV-1042. Anything else is an exception.
      Date             yyyy-MM-dd, M/d/yyyy or d-MMM-yyyy. Written as yyyy-MM-dd.
      Amount           $ signs and thousands commas removed; (45.00) and -45.00
                       are credits. Anything left that is not a number is an
                       exception.
      Status           paid -> Paid; unpaid or open -> Unpaid; partial ->
                       Partial. Anything else is an exception.
      Customer         extra spaces removed. Empty is an exception.
      Skipped          blank rows, and footer rows (the first column or the
                       invoice number column says "Total").
      Duplicates       the same invoice in several files: the latest file wins,
                       because a later export carries the newer status.

    Nothing is changed in the input folder.

.PARAMETER InputFolder
    Folder holding the CSV exports.

.PARAMETER OutputFolder
    Folder for clean.csv and exceptions.csv. Created if missing.

.PARAMETER Filter
    Which files to read. Default *.csv.

.EXAMPLE
    ./Clean-InvoiceExports.ps1 -InputFolder ../data/raw -OutputFolder ../output

.EXAMPLE
    # Keep a log of every run (for example, from a nightly scheduled task).
    ./Clean-InvoiceExports.ps1 -InputFolder D:/exports -OutputFolder D:/clean |
        Export-Csv D:/clean/run-log.csv -Append -NoTypeInformation

.OUTPUTS
    One object: Files, RowsRead, Skipped, Exceptions, Duplicates, Clean.

.NOTES
    Needs PowerShell 7 or later (Windows, macOS or Linux). Sample data is invented.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string] $InputFolder,
    [Parameter(Mandatory)] [string] $OutputFolder,
    [string] $Filter = '*.csv'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$inv = [System.Globalization.CultureInfo]::InvariantCulture

# Every column name seen in the wild, mapped to the standard one.
# Add a line here when a new export format shows up.
$ColumnMap = @{
    'invoice #'      = 'InvoiceNumber'
    'invoice_no'     = 'InvoiceNumber'
    'invoice number' = 'InvoiceNumber'
    'date'           = 'InvoiceDate'
    'inv_date'       = 'InvoiceDate'
    'invoice date'   = 'InvoiceDate'
    'customer'       = 'Customer'
    'cust'           = 'Customer'
    'customer name'  = 'Customer'
    'amount'         = 'Amount'
    'amt'            = 'Amount'
    'total due'      = 'Amount'
    'status'         = 'Status'
    'pay status'     = 'Status'
}
$Standard = 'InvoiceNumber', 'InvoiceDate', 'Customer', 'Amount', 'Status'
$DateFormats = [string[]]@('yyyy-MM-dd', 'M/d/yyyy', 'd-MMM-yyyy')
$StatusMap = @{ 'paid' = 'Paid'; 'unpaid' = 'Unpaid'; 'open' = 'Unpaid'; 'partial' = 'Partial' }

function Get-Text($value) {
    if ($null -eq $value) { return '' }
    return ([string]$value).Trim()
}

function ConvertTo-InvoiceNumber([string] $text) {
    if ($text -match '^(?i)(inv-?)?\s*(\d+)$') { return 'INV-' + [int64]$Matches[2] }
    return $null
}

function ConvertTo-InvoiceDate([string] $text) {
    $parsed = [datetime]::MinValue
    if ([datetime]::TryParseExact($text, $DateFormats, $inv,
            [System.Globalization.DateTimeStyles]::None, [ref]$parsed)) {
        return $parsed
    }
    return $null
}

function ConvertTo-Amount([string] $text) {
    $negative = ($text -match '^\(.*\)$') -or $text.StartsWith('-')
    $digits = $text -replace '[\$,()\s-]', ''
    if ($digits -notmatch '^\d+(\.\d+)?$') { return $null }
    $value = [decimal]::Parse($digits, $inv)
    if ($negative) { $value = -$value }
    return $value
}

if (-not (Test-Path -LiteralPath $InputFolder -PathType Container)) {
    throw "Input folder not found: $InputFolder"
}
New-Item -ItemType Directory -Force -Path $OutputFolder | Out-Null

$files = Get-ChildItem -LiteralPath $InputFolder -Filter $Filter -File | Sort-Object Name
if (-not $files) { throw "No files matching $Filter in $InputFolder" }

$good = [System.Collections.Generic.List[object]]::new()
$bad = [System.Collections.Generic.List[object]]::new()
$stats = [ordered]@{ Files = 0; RowsRead = 0; Skipped = 0; Exceptions = 0; Duplicates = 0; Clean = 0 }

foreach ($file in $files) {
    $stats.Files++
    $rows = @(Import-Csv -LiteralPath $file.FullName -Encoding utf8)
    if ($rows.Count -eq 0) { continue }

    # Map this file's headers. An unknown header is reported, not guessed.
    $map = @{}
    foreach ($name in $rows[0].PSObject.Properties.Name) {
        $key = $name.Trim().ToLowerInvariant()
        if ($ColumnMap.ContainsKey($key)) { $map[$ColumnMap[$key]] = $name }
        else { Write-Warning "$($file.Name): column '$name' is not in the column map and was ignored" }
    }
    $missing = $Standard | Where-Object { -not $map.ContainsKey($_) }
    if ($missing) { throw "$($file.Name): no column for $($missing -join ', '). Add it to `$ColumnMap." }

    $rowNumber = 0
    foreach ($row in $rows) {
        $rowNumber++
        $stats.RowsRead++
        $raw = @{}
        foreach ($col in $Standard) { $raw[$col] = Get-Text $row.($map[$col]) }

        $cells = @($row.PSObject.Properties.Value | ForEach-Object { Get-Text $_ })
        $allBlank = -not ($cells | Where-Object { $_ -ne '' })
        $isFooter = ($cells[0] -eq 'Total') -or ($raw.InvoiceNumber -eq 'Total')
        if ($allBlank -or $isFooter) { $stats.Skipped++; continue }

        $reason = $null
        $number = ConvertTo-InvoiceNumber $raw.InvoiceNumber
        $date = ConvertTo-InvoiceDate $raw.InvoiceDate
        $amount = ConvertTo-Amount $raw.Amount
        $status = $StatusMap[$raw.Status.ToLowerInvariant()]
        $customer = ($raw.Customer -replace '\s+', ' ').Trim()

        if ($raw.InvoiceNumber -eq '') { $reason = 'Missing invoice number' }
        elseif ($null -eq $number) { $reason = "Bad invoice number '$($raw.InvoiceNumber)'" }
        elseif ($null -eq $date) { $reason = "Bad date '$($raw.InvoiceDate)'" }
        elseif ($raw.Amount -eq '') { $reason = 'Missing amount' }
        elseif ($null -eq $amount) { $reason = "Bad amount '$($raw.Amount)'" }
        elseif ($null -eq $status) { $reason = "Unknown status '$($raw.Status)'" }
        elseif ($customer -eq '') { $reason = 'Missing customer' }

        if ($reason) {
            $stats.Exceptions++
            $bad.Add([pscustomobject]@{
                SourceFile    = $file.Name
                RowNumber     = $rowNumber
                InvoiceNumber = $raw.InvoiceNumber
                Reason        = $reason
            })
            continue
        }

        $good.Add([pscustomobject]@{
            InvoiceNumber = $number
            InvoiceDate   = $date
            Customer      = $customer
            Amount        = $amount
            Status        = $status
            SourceFile    = $file.Name
            RowNumber     = $rowNumber
        })
    }
}

# Latest file wins; within one file, the first row wins.
$byInvoice = [ordered]@{}
foreach ($rec in ($good | Sort-Object @{ Expression = 'SourceFile'; Descending = $true }, RowNumber)) {
    if ($byInvoice.Contains($rec.InvoiceNumber)) { $stats.Duplicates++ } else { $byInvoice[$rec.InvoiceNumber] = $rec }
}

$clean = $byInvoice.Values |
    Sort-Object InvoiceDate, @{ Expression = { [int64]($_.InvoiceNumber -replace '\D', '') } } |
    ForEach-Object {
        [pscustomobject]@{
            InvoiceNumber = $_.InvoiceNumber
            InvoiceDate   = $_.InvoiceDate.ToString('yyyy-MM-dd', $inv)
            Customer      = $_.Customer
            Amount        = $_.Amount.ToString('0.00', $inv)
            Status        = $_.Status
            SourceFile    = $_.SourceFile
        }
    }
$stats.Clean = @($clean).Count

# utf8BOM so Excel opens accented names correctly when the file is double-clicked.
$clean | Export-Csv -LiteralPath (Join-Path $OutputFolder 'clean.csv') -NoTypeInformation -Encoding utf8BOM -UseQuotes AsNeeded
$bad | Sort-Object SourceFile, RowNumber |
    Export-Csv -LiteralPath (Join-Path $OutputFolder 'exceptions.csv') -NoTypeInformation -Encoding utf8BOM -UseQuotes AsNeeded

# The run summary is the script's output, so a caller or scheduled task can log it.
[pscustomobject]$stats
