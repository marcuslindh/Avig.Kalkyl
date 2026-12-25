param(
    [string]$Directory = (Join-Path ([IO.Path]::GetTempPath()) "kalkyl-excel-formulas"),
    [int]$Count = 2000,
    [int]$Seed = 1
)

# Random formulas calculated by the engine and by Excel, and where they differ (see ExcelFormulas.cs).
# Needs Excel. Exit code 0 when all are the same, 1 when some differ.

$ErrorActionPreference = "Stop"
$project = Join-Path $PSScriptRoot "Avig.Kalkyl.Fuzz.csproj"
dotnet run --project $project -c Release -- all --excel-formulas $Directory --iter $Count --seed $Seed
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

$errorCodes = @{
    -2146826288 = "#NULL!"; -2146826281 = "#DIV/0!"; -2146826273 = "#VALUE!"; -2146826265 = "#REF!"
    -2146826259 = "#NAME?"; -2146826252 = "#NUM!"; -2146826246 = "#N/A"; -2146826243 = "#SPILL!"; -2146826238 = "#CALC!"
}
$invariant = [Globalization.CultureInfo]::InvariantCulture

function Format-Item($Value) {
    if ($null -eq $Value) { return "n0" }
    if ($Value -is [string]) { return "t" + [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($Value)) }
    if ($Value -is [bool]) { return "b$Value" }
    if ($Value -is [int]) { if ($errorCodes.ContainsKey($Value)) { return "e" + $errorCodes[$Value] } else { return "e$Value" } }
    return "n" + ([double]$Value).ToString("R", $invariant)
}

$excel = New-Object -ComObject Excel.Application
try {
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    $book = $excel.Workbooks.Open((Join-Path $Directory "data.xlsx"))
    $sheet = $book.Worksheets.Item(1)
    $cell = $sheet.Range("J1")
    $lines = foreach ($formula in [IO.File]::ReadAllLines((Join-Path $Directory "formulas.txt"))) {
        try { $cell.Formula2 = "=" + $formula } catch { "refused"; continue }

        if ($cell.HasSpill) {
            $range = $cell.SpillingToRange
            $rows = $range.Rows.Count
            $columns = $range.Columns.Count
            $values = $range.Value2
            $items = for ($row = 1; $row -le [Math]::Min($rows, 40); $row++) {
                for ($column = 1; $column -le [Math]::Min($columns, 40); $column++) { Format-Item $values[$row, $column] }
            }
            "${rows}x${columns}|" + ($items -join "|")
        }
        else {
            "1x1|" + (Format-Item $cell.Value2)
        }

        $null = $cell.ClearContents()
    }
    [IO.File]::WriteAllLines((Join-Path $Directory "excel.txt"), [string[]]$lines)
    $book.Close($false)
}
finally {
    $excel.Quit()
    $null = [Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}

dotnet run --project $project -c Release --no-build -- all --excel-compare $Directory
exit $LASTEXITCODE
