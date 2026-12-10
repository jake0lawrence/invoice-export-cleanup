// Parameter. In Power Query: Home > Manage Parameters > New Parameter,
// name it FolderPath, type Text, and paste the folder that holds the exports.
// (Or create a blank query, open the Advanced Editor and paste this line.)
"C:\InvoiceDemo\data\raw" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]
