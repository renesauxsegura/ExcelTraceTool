# ExcelTracingTool - uninstaller (run via "Uninstall ExcelTracingTool.cmd").
# Stops Excel loading the add-in and deletes the installed copy, including an older
# version installed under the previous name (TraceTool.xlam).

# -OfficeKey / -AddInsDir exist only so the uninstaller can be tested without touching your real settings.
param(
    [string]$OfficeKey = 'HKCU:\Software\Microsoft\Office',
    [string]$AddInsDir = (Join-Path $env:APPDATA 'Microsoft\AddIns')
)
$ErrorActionPreference = 'Stop'
$files = @('ExcelTracingTool.xlam', 'TraceTool.xlam')
$ours  = '\\(ExcelTracingTool|TraceTool)\.xlam'

Write-Host ''
Write-Host '  ExcelTracingTool - uninstaller' -ForegroundColor Cyan
Write-Host '  ------------------------------'

# 1. Remove the start-up entries, renumbering the rest (Excel stops reading at the first gap)
$keys = @(Get-ChildItem $OfficeKey -ErrorAction SilentlyContinue |
    Where-Object { $_.PSChildName -match '^\d+\.\d$' } |
    ForEach-Object { Join-Path $_.PSPath 'Excel\Options' } | Where-Object { Test-Path $_ })
foreach ($k in $keys) {
    $props = @((Get-ItemProperty $k).PSObject.Properties | Where-Object { $_.Name -match '^OPEN\d*$' } |
        Sort-Object { if ($_.Name -eq 'OPEN') { 0 } else { [int]$_.Name.Substring(4) + 1 } })
    if (-not ($props | Where-Object { "$($_.Value)" -match $ours })) { continue }
    $keep = @($props | Where-Object { "$($_.Value)" -notmatch $ours } | ForEach-Object { "$($_.Value)" })
    foreach ($p in $props) { Remove-ItemProperty -Path $k -Name $p.Name }
    for ($i = 0; $i -lt $keep.Count; $i++) {
        $name = if ($i -eq 0) { 'OPEN' } else { "OPEN$i" }
        New-ItemProperty -Path $k -Name $name -Value $keep[$i] -PropertyType String -Force | Out-Null
    }
}
Write-Host '  [ok] Excel will no longer load ExcelTracingTool'

# 2. Delete the installed file(s) (needs Excel closed)
foreach ($f in $files) {
    $dest = Join-Path $AddInsDir $f
    if (-not (Test-Path $dest)) { continue }
    while ($true) {
        try { Remove-Item $dest -Force; break }
        catch {
            Write-Host '  Excel still has the add-in open. Close Excel, then press Enter.' -ForegroundColor Yellow
            [void](Read-Host)
        }
    }
}
Write-Host '  [ok] Removed the add-in file'
Write-Host ''
Write-Host '  Done. ExcelTracingTool is uninstalled.' -ForegroundColor Green
Write-Host ''
