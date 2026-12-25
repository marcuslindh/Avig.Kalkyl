param(
    [string]$Directory = (Join-Path ([IO.Path]::GetTempPath()) "kalkyl-excel-files"),
    [int]$Count = 300,
    [int]$Seed = 1
)

# Opens what xlsx-edit and xlsx-variant save in Excel (see ExcelFiles.cs) and says which files Excel
# refuses or repairs. A file whose original Excel does not open either is no finding.
# Needs Excel. Exit code 0 when all are opened, 1 when some are not.

$ErrorActionPreference = "Stop"
$project = Join-Path $PSScriptRoot "Avig.Kalkyl.Fuzz.csproj"
$open = Join-Path $PSScriptRoot "../Avig.Kalkyl.ExcelCheck/open-in-excel.ps1"
dotnet run --project $project -c Release -- all --excel-files $Directory --iter $Count --seed $Seed
$found = $LASTEXITCODE -ne 0

$lines = @(& $open $Directory)
$bad = @($lines | Where-Object { $_ -match "^(FAIL|REPAIRED)\s+(\S+\.xlsx)" })
$opened = @($lines | Where-Object { $_ -like "OK *" }).Count
$originals = 0

foreach ($line in $bad) {
    $name = [regex]::Match($line, "\d{4}-(edit|variant)\.xlsx").Value
    $original = @(& $open (Join-Path $Directory "input/$name"))

    if ($original[0] -like "OK *") {
        $found = $true
        $line
    }
    else {
        $originals++
    }
}

"$opened opened, $($bad.Count - $originals) refused or repaired, $originals that Excel does not open the original of either."
if ($found) { exit 1 }
exit 0
