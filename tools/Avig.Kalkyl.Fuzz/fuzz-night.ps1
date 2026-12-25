param(
    [double]$TotalHours = 8,
    [int]$Workers = 1
)

# A night of coverage-guided fuzzing: every target in turn through fuzz.ps1, with the time split
# by weight (the targets that read whole packages get the most), then corpus-check.ps1 over what
# was found, each input in its own process, and last what was saved and calculated is given to
# Excel (check-in-excel.ps1 and compare-with-excel.ps1). A log goes to findings/night-<date>.log.
# Needs libfuzzer-dotnet.exe in ~\bin or on PATH, and the sharpfuzz tool (see README.md).
# attribute-sweep is left out: under libFuzzer it runs the same harness as xlsx-part.

$ErrorActionPreference = "Stop"
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
$env:PATH = "$HOME\bin;$HOME\.dotnet\tools;$env:PATH"

# Keep the computer from going to sleep until the night is done: a scheduled task wakes it, but
# Windows would otherwise let it sleep again after the idle time. ES_CONTINUOUS together with
# ES_SYSTEM_REQUIRED holds for as long as this process lives.
Add-Type -Namespace Avig -Name Power -MemberDefinition @"
[System.Runtime.InteropServices.DllImport("kernel32.dll")]
public static extern uint SetThreadExecutionState(uint flags);
"@
[Avig.Power]::SetThreadExecutionState([uint32]2147483649) | Out-Null

$weights = [ordered]@{
    "xlsx-part"     = 3
    "xlsx-corrupt"  = 2
    "xlsx-decay"    = 1
    "xlsx-edit"     = 3
    "xlsx-variant"  = 1.5
    "xlsx-broken"   = 0.5
    "xlsx-cost"     = 1
    "recalc"        = 2
    "writers"       = 0.5
    "encrypted"     = 0.5
    "zip-raw"       = 2
    "formula"       = 2
    "formula-shift" = 1
    "formula-sweep" = 1
    "roundtrip"     = 1
    "cell-text"     = 0.5
    "excel-date"    = 0.5
    "cell-address"  = 0.5
}

$total = ($weights.Values | Measure-Object -Sum).Sum
$findings = Join-Path $scriptDir "findings"
if (-not (Test-Path $findings)) { New-Item -ItemType Directory $findings | Out-Null }
$log = Join-Path $findings ("night-{0:yyyy-MM-dd-HHmm}.log" -f (Get-Date))
$failed = @()

foreach ($target in $weights.Keys) {
    $seconds = [int]($TotalHours * 3600 * $weights[$target] / $total)
    "{0:HH:mm} {1}: {2} s" -f (Get-Date), $target, $seconds | Tee-Object -FilePath $log -Append

    & (Join-Path $scriptDir "fuzz.ps1") -Target $target -RuntimeSeconds $seconds -Workers $Workers *>&1 |
        Select-String -NotMatch "^#\d+\s+(NEW|REDUCE|pulse)" | Out-File -FilePath $log -Append

    if ($LASTEXITCODE -ne 0) {
        $failed += $target
        "{0:HH:mm} {1}: FINDING" -f (Get-Date), $target | Tee-Object -FilePath $log -Append
    }
}

"{0:HH:mm} corpus-check over findings/" -f (Get-Date) | Tee-Object -FilePath $log -Append
& (Join-Path $scriptDir "corpus-check.ps1") *>&1 | Out-File -FilePath $log -Append
$checkFailed = $LASTEXITCODE -ne 0

# Excel is the judge of what was saved and calculated. The seed is the date, so each night has other files and formulas.
$seed = [int](Get-Date -Format "yyyyMMdd")
$excelFailed = $false
if (Test-Path "Registry::HKEY_CLASSES_ROOT\Excel.Application") {
    "{0:HH:mm} saved files in Excel, seed {1}" -f (Get-Date), $seed | Tee-Object -FilePath $log -Append
    & (Join-Path $scriptDir "check-in-excel.ps1") -Count 300 -Seed $seed *>&1 | Out-File -FilePath $log -Append
    $excelFailed = $LASTEXITCODE -ne 0

    # A few formulas in a hundred differ in ways that are known (README.md), so this is for reading and fails nothing.
    "{0:HH:mm} formulas compared with Excel, seed {1}" -f (Get-Date), $seed | Tee-Object -FilePath $log -Append
    & (Join-Path $scriptDir "compare-with-excel.ps1") -Count 2000 -Seed $seed *>&1 | Out-File -FilePath $log -Append
}
else {
    "Excel is not installed: the saved files and the formulas are not checked with it." | Tee-Object -FilePath $log -Append
}

Write-Host ""
if ($failed.Count -eq 0 -and -not $checkFailed -and -not $excelFailed) {
    Write-Host "Night done, nothing found. Log: $log" -ForegroundColor Green
    exit 0
}

Write-Host "Findings in: $($failed -join ', '). corpus-check failed: $checkFailed. Excel failed: $excelFailed. Log: $log" -ForegroundColor Red
Write-Host "Reproduce one with: dotnet run -c Release -- <target> --repro findings/<target>/<file>" -ForegroundColor Yellow
exit 1
