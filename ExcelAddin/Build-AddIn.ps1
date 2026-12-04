# Builds dist\ExcelTracingTool.xlam (+ the installer zip ExcelTracingTool.zip) from the VBA source files.
#   - Tool code comes from the main folder (modTrace, clsRefToken, frmTrace, modBorders, modFill, Module1),
#     so the add-in and the PERSONAL.XLSB version always share one copy of the code.
#   - src\modAddin.bas + src\ThisWorkbook.vba add the add-in-only bits; src\customUI14.xml is the ribbon.
# Needs: Excel for Windows, and "Trust access to the VBA project object model" switched on
# (File > Options > Trust Center > Trust Center Settings > Macro Settings).
# Run:  powershell -ExecutionPolicy Bypass -File .\Build-AddIn.ps1

$ErrorActionPreference = 'Stop'
$here = $PSScriptRoot
$root = Split-Path $here -Parent
$dist = Join-Path $here 'dist'
$xlam = Join-Path $dist 'ExcelTracingTool.xlam'
$tmp  = Join-Path $env:TEMP ('TraceToolBuild_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force $dist, $tmp | Out-Null
if (Test-Path $xlam) { Remove-Item $xlam -Force }

# VBA's Import needs CRLF line endings - normalise copies of every source file first.
function Copy-Crlf($src, $dstDir) {
    $dst = Join-Path $dstDir (Split-Path $src -Leaf)
    if ($src -like '*.frx') { Copy-Item $src $dst; return $dst }
    $text = [IO.File]::ReadAllText($src) -replace "`r?`n", "`r`n"
    [IO.File]::WriteAllText($dst, $text, [Text.Encoding]::Default)
    return $dst
}
$modules = 'modTrace.bas', 'clsRefToken.cls', 'frmTrace.frm', 'modBorders.bas', 'modFill.bas', 'Module1.bas' |
    ForEach-Object { Join-Path $root $_ }
$modules += Join-Path $here 'src\modAddin.bas'
Copy-Crlf (Join-Path $root 'frmTrace.frx') $tmp | Out-Null
$imports = $modules | ForEach-Object { Copy-Crlf $_ $tmp }

$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
$xl = New-Object -ComObject Excel.Application
$xlPid = Get-Process EXCEL | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1 -ExpandProperty Id
try {
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.EnableEvents = $false
    $wb = $xl.Workbooks.Add()
    $vbp = $wb.VBProject
    $vbp.Name = 'ExcelTracingTool'   # unique project name (never the ambiguous default "VBAProject")
    foreach ($f in $imports) { [void]$vbp.VBComponents.Import($f) }
    $thisWb = $vbp.VBComponents.Item($wb.CodeName)
    $thisWb.CodeModule.AddFromString([IO.File]::ReadAllText((Join-Path $here 'src\ThisWorkbook.vba')))

    $names = $vbp.VBComponents | ForEach-Object { $_.Name }
    Write-Host ('Components: ' + ($names -join ', '))

    $wb.Title = 'ExcelTracingTool'
    $wb.Comments = 'Trace precedents/dependents (Ctrl+Shift+[ / ]), colour coding, number formats and border cycles.'
    $wb.SaveAs($xlam, 55)   # 55 = xlOpenXMLAddIn
    $wb.Close($false)
    Write-Host "Saved $xlam"
}
finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Start-Sleep -Milliseconds 500
    if ($xlPid) { Stop-Process -Id $xlPid -Force -ErrorAction SilentlyContinue }
    Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
}

# --- Inject the ribbon (customUI14.xml) into the saved .xlam package ---
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::Open($xlam, 'Update')
try {
    $e = $zip.CreateEntry('customUI/customUI14.xml')
    $w = New-Object IO.StreamWriter($e.Open(), (New-Object Text.UTF8Encoding($false)))
    $w.Write([IO.File]::ReadAllText((Join-Path $here 'src\customUI14.xml'))); $w.Close()

    $relsEntry = $zip.GetEntry('_rels/.rels')
    $r = New-Object IO.StreamReader($relsEntry.Open()); $rels = $r.ReadToEnd(); $r.Close()
    if ($rels -notmatch 'customUI14') {
        $rel = '<Relationship Id="rIdTraceToolUI" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
        $rels = $rels -replace '</Relationships>', ($rel + '</Relationships>')
        $relsEntry.Delete()
        $n = $zip.CreateEntry('_rels/.rels')
        $w = New-Object IO.StreamWriter($n.Open(), (New-Object Text.UTF8Encoding($false))); $w.Write($rels); $w.Close()
    }

    $ctEntry = $zip.GetEntry('[Content_Types].xml')
    $r = New-Object IO.StreamReader($ctEntry.Open()); $ct = $r.ReadToEnd(); $r.Close()
    if ($ct -notmatch 'Extension="xml"') {
        $ct = $ct -replace '(<Types[^>]*>)', '$1<Default Extension="xml" ContentType="application/xml"/>'
        $ctEntry.Delete()
        $n = $zip.CreateEntry('[Content_Types].xml')
        $w = New-Object IO.StreamWriter($n.Open(), (New-Object Text.UTF8Encoding($false))); $w.Write($ct); $w.Close()
    }
}
finally { $zip.Dispose() }
Write-Host 'Ribbon added.'

# --- Package the installer zip people download ---
# Entries are added one by one with "/" separators (CreateFromDirectory on Windows PowerShell
# writes "\" paths, which some unzip tools turn into odd file names).
$zipOut = Join-Path $dist 'ExcelTracingTool.zip'
if (Test-Path $zipOut) { Remove-Item $zipOut -Force }
# The same add-in under a second name: opening it in Excel installs it (no scripts needed).
$setup = Join-Path $dist 'ExcelTracingTool-Setup.xlam'
Copy-Item $xlam $setup -Force
$files = @(Get-Item $xlam) + @(Get-Item $setup) + @(Get-ChildItem (Join-Path $here 'installer') -File)
$zip = [IO.Compression.ZipFile]::Open($zipOut, 'Create')
try {
    foreach ($f in $files) {
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $f.FullName, 'ExcelTracingTool/' + $f.Name, 'Optimal')
    }
}
finally { $zip.Dispose() }
Write-Host "Packaged $zipOut"
