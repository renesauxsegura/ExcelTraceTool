# Trace Tool for Excel - installer (run via "Install Trace Tool.cmd").
# Copies TraceTool.xlam into your personal Excel add-ins folder, clears the
# "downloaded from the internet" block on it, and tells Excel to load it at start-up.
# Only touches your own user account - no admin rights needed.

# -OfficeKey / -AddInsDir exist only so the installer can be tested without touching your real settings.
param(
    [string]$OfficeKey = 'HKCU:\Software\Microsoft\Office',
    [string]$AddInsDir = (Join-Path $env:APPDATA 'Microsoft\AddIns')
)
$ErrorActionPreference = 'Stop'
$src     = Join-Path $PSScriptRoot 'TraceTool.xlam'
$destDir = $AddInsDir
$dest    = Join-Path $destDir 'TraceTool.xlam'

Write-Host ''
Write-Host '  Trace Tool for Excel - installer' -ForegroundColor Cyan
Write-Host '  --------------------------------'
if (-not (Test-Path $src)) {
    throw "TraceTool.xlam was not found next to this installer. Unzip the whole folder first, then run the installer from there."
}

# 1. Copy the add-in (retry if an old copy is in use by an open Excel)
New-Item -ItemType Directory -Force $destDir | Out-Null
while ($true) {
    try { Copy-Item $src $dest -Force; break }
    catch {
        Write-Host ''
        Write-Host '  Excel is using the old copy of Trace Tool. Save your work, close Excel,' -ForegroundColor Yellow
        Write-Host '  then press Enter to try again.' -ForegroundColor Yellow
        [void](Read-Host)
    }
}
Unblock-File $dest
Write-Host "  [ok] Copied to $dest"

# 2. Register it to load at start-up, for every Excel version on this account
$officeKey = $OfficeKey
$optionKeys = @(Get-ChildItem $officeKey -ErrorAction SilentlyContinue |
    Where-Object { $_.PSChildName -match '^\d+\.\d$' -and (Test-Path (Join-Path $_.PSPath 'Excel')) } |
    ForEach-Object { Join-Path $_.PSPath 'Excel\Options' })
if ($optionKeys.Count -eq 0) { $optionKeys = @("$officeKey\16.0\Excel\Options") }

foreach ($k in $optionKeys) {
    if (-not (Test-Path $k)) { New-Item -Path $k -Force | Out-Null }
    $props = (Get-ItemProperty $k).PSObject.Properties | Where-Object { $_.Name -match '^OPEN\d*$' }
    if ($props | Where-Object { "$($_.Value)" -like '*TraceTool.xlam*' }) { continue }
    # Excel reads OPEN, OPEN1, OPEN2, ... and stops at the first gap, so take the first free slot.
    $i = 0
    do { $name = if ($i -eq 0) { 'OPEN' } else { "OPEN$i" }; $i++ } while ($props.Name -contains $name)
    New-ItemProperty -Path $k -Name $name -Value "/R `"$dest`"" -PropertyType String -Force | Out-Null
}
Write-Host '  [ok] Excel will load Trace Tool every time it starts'

Write-Host ''
if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
    Write-Host '  Done. Close and reopen Excel to start using it.' -ForegroundColor Green
} else {
    Write-Host '  Done. Open Excel and look for the "Trace Tool" tab.' -ForegroundColor Green
}
Write-Host '  Ctrl+Shift+[  trace precedents      Ctrl+Shift+]  trace dependents'
Write-Host ''
