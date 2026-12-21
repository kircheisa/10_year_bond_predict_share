# Daily 10:00 launcher for forecast_track/daily_track.py
# Picks a usable Python (project-standard anaconda3 first, then D:\Anaconda),
# runs the tracker with UTF-8 output, and writes a log under data_new\run_logs.

$ErrorActionPreference = 'Stop'
$Proj = 'D:\Python\10_year_bond_show-main\10_year_bond_show-main'
$LogDir = Join-Path $Proj 'data_new\run_logs'
New-Item -ItemType Directory -Path $LogDir -Force | Out-Null
$Log = Join-Path $LogDir ('daily_track_{0}.log' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))

[Console]::OutputEncoding = [Text.Encoding]::UTF8
$env:PYTHONIOENCODING = 'utf-8'
$env:PYTHONUTF8 = '1'

function Write-Log([string]$msg) {
    $msg | Tee-Object -FilePath $Log -Append
}

$candidates = @(
    'C:\Users\wfzha\anaconda3\python.exe',
    'D:\Anaconda\python.exe'
)
$py = $null
foreach ($c in $candidates) {
    if (-not (Test-Path -LiteralPath $c)) { continue }
    $ErrorActionPreference = 'SilentlyContinue'
    & $c -c "import pandas, openpyxl" *> $null
    $ok = ($LASTEXITCODE -eq 0)
    $ErrorActionPreference = 'Stop'
    if ($ok) { $py = $c; break }
}
if (-not $py) {
    Write-Log '[ERROR] No usable Python found (need pandas + openpyxl).'
    exit 2
}
Write-Log ("[INFO] Python: " + $py)

$script = Join-Path $Proj 'forecast_track\daily_track.py'
& $py -X utf8 $script *>&1 | Tee-Object -FilePath $Log -Append
$rc = $LASTEXITCODE
Write-Log ("[INFO] daily_track exit code: " + $rc)
exit $rc
