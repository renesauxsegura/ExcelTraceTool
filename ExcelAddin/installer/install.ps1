# ExcelTracingTool - installer (run via "Install ExcelTracingTool.cmd").
# Copies ExcelTracingTool.xlam into your personal Excel add-ins folder, clears the
# "downloaded from the internet" block on it, and tells Excel to load it at start-up.
# Also removes an older version installed under the previous name (TraceTool.xlam).
# Only touches your own user account - no admin rights needed.

# -OfficeKey / -AddInsDir exist only so the installer can be tested without touching your real settings.
param(
    [string]$OfficeKey = 'HKCU:\Software\Microsoft\Office',
    [string]$AddInsDir = (Join-Path $env:APPDATA 'Microsoft\AddIns'),
    [switch]$SkipExcelCheck
)
$ErrorActionPreference = 'Stop'
$fileName = 'ExcelTracingTool.xlam'
$oldNames = @('TraceTool.xlam')                      # earlier file names of this add-in
$ours     = '\\(ExcelTracingTool|TraceTool)\.xlam'   # matches any start-up entry of ours, old or new
$src      = Join-Path $PSScriptRoot $fileName
$dest     = Join-Path $AddInsDir $fileName

Write-Host ''
Write-Host '  ExcelTracingTool - installer' -ForegroundColor Cyan
Write-Host '  ----------------------------'
if (-not (Test-Path $src)) {
    throw "$fileName was not found next to this installer. Unzip the whole folder first, then run the installer from there."
}

function Wait-ForExcel([scriptblock]$action, [string]$what) {
    while ($true) {
        try { & $action; return }
        catch {
            Write-Host ''
            Write-Host "  Excel is using $what. Save your work, close Excel," -ForegroundColor Yellow
            Write-Host '  then press Enter to try again.' -ForegroundColor Yellow
            [void](Read-Host)
        }
    }
}

# 0. Excel must be closed: it rewrites its list of start-up add-ins when it exits, which would
#    undo the registration below.
while (-not $SkipExcelCheck -and (Get-Process EXCEL -ErrorAction SilentlyContinue)) {
    Write-Host ''
    Write-Host '  Please save your work and close Excel (all windows), then press Enter.' -ForegroundColor Yellow
    [void](Read-Host)
}

# 1. Copy the add-in (retry if an old copy is still in use)
New-Item -ItemType Directory -Force $AddInsDir | Out-Null
Wait-ForExcel { Copy-Item $src $dest -Force } 'the old copy of the add-in'
Unblock-File $dest
Write-Host "  [ok] Copied to $dest"

# 2. Remove an older version installed under a previous name
foreach ($old in $oldNames) {
    $oldPath = Join-Path $AddInsDir $old
    if (Test-Path $oldPath) {
        Wait-ForExcel { Remove-Item $oldPath -Force } "the older version ($old)"
        Write-Host "  [ok] Removed the older version ($old)"
    }
}

# 3. Register it to load at start-up, for every Excel version on this account.
#    Excel reads OPEN, OPEN1, OPEN2, ... and stops at the first gap, so the entries are rewritten
#    in order: everything that isn't ours, then one entry for this add-in.
$optionKeys = @(Get-ChildItem $OfficeKey -ErrorAction SilentlyContinue |
    Where-Object { $_.PSChildName -match '^\d+\.\d$' -and (Test-Path (Join-Path $_.PSPath 'Excel')) } |
    ForEach-Object { Join-Path $_.PSPath 'Excel\Options' })
if ($optionKeys.Count -eq 0) { $optionKeys = @("$OfficeKey\16.0\Excel\Options") }

foreach ($k in $optionKeys) {
    if (-not (Test-Path $k)) { New-Item -Path $k -Force | Out-Null }
    $props = @((Get-ItemProperty $k).PSObject.Properties | Where-Object { $_.Name -match '^OPEN\d*$' } |
        Sort-Object { if ($_.Name -eq 'OPEN') { 0 } else { [int]$_.Name.Substring(4) + 1 } })
    $keep = @($props | Where-Object { "$($_.Value)" -notmatch $ours } | ForEach-Object { "$($_.Value)" })
    $keep += "/R `"$dest`""
    foreach ($p in $props) { Remove-ItemProperty -Path $k -Name $p.Name }
    for ($i = 0; $i -lt $keep.Count; $i++) {
        $name = if ($i -eq 0) { 'OPEN' } else { "OPEN$i" }
        New-ItemProperty -Path $k -Name $name -Value $keep[$i] -PropertyType String -Force | Out-Null
    }
}
Write-Host '  [ok] Excel will load ExcelTracingTool every time it starts'

Write-Host ''
Write-Host '  Done. Open Excel and look for the "Trace Tool" tab.' -ForegroundColor Green
Write-Host '  Ctrl+Shift+[  trace precedents      Ctrl+Shift+]  trace dependents'
Write-Host ''
