$ErrorActionPreference = "Stop"
$excel = [Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")

$folder = "$env:USERPROFILE\Downloads\ExcelTraceTool"

# ---------- external workbook (used for the external-link test case) ----------
$wbExt = $excel.Workbooks.Add()
$wbExt.Worksheets.Item(1).Name = "Sheet1"
$wbExt.Worksheets.Item(1).Range("A1").Value2 = 42
$extPath = "$folder\ExternalBook.xlsx"
if (Test-Path $extPath) { Remove-Item $extPath -Force }
$wbExt.SaveAs($extPath, 51) # xlOpenXMLWorkbook
$wbExt.Close($false)

# ---------- main test workbook ----------
$wb = $excel.Workbooks.Add()
while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
$wb.Worksheets.Item(1).Name = "Main"
$sh1 = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count)); $sh1.Name = "Sheet1"
$sh2 = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count)); $sh2.Name = "Sheet2"
$sh3 = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count)); $sh3.Name = "Sheet3"
$shInc = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count)); $shInc.Name = "Income Statement"
$shHid = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count)); $shHid.Name = "HiddenSheet"

$main = $wb.Worksheets.Item("Main")

# A1: used as the dependents-test target. Also give it a plain precedents case: none (constant).
$main.Range("A1").Value2 = 10

# A2: mixed refs - same sheet + abs ref + other sheet
$main.Range("B2").Value2 = 20
$sh2.Range("C3").Value2 = 7
$main.Range("A2").Formula = '=A1+$B$2*Sheet2!C3'

# A3: quoted sheet name
$shInc.Range("B4").Value2 = 123
$main.Range("C5").Value2 = 5
$main.Range("A3").Formula = "='Income Statement'!B4+C5"

# A4: range in SUM
for ($r = 4; $r -le 20; $r++) { $main.Range("B$r").Value2 = 1 }
$main.Range("A4").Formula = "=SUM(B4:B20)"

# A5: named range
$main.Range("D1").Value2 = 1000
$wb.Names.Add("Revenue", "=Main!`$D`$1")
$main.Range("A5").Formula = "=Revenue*1.1"

# A6: 3D sum
$sh1.Range("A1").Value2 = 1
$sh2.Range("A1").Value2 = 2
$sh3.Range("A1").Value2 = 3
$main.Range("A6").Formula = "=SUM(Sheet1:Sheet3!A1)"

# A7: spill reference
$main.Range("E1").Formula2 = "=SEQUENCE(3)"  # Formula2, not Formula - .Formula silently adds "@" and blocks the spill
$main.Range("A7").Formula = "=E1#+1"

# A8: string containing "A1" text, must be ignored by the tokenizer
$main.Range("B8").Value2 = 99
$main.Range("A8").Formula = '="A1 is not a ref"&B8'

# A9: INDIRECT
$main.Range("A9").Formula = '=INDIRECT("Main!A1")'

# A10: OFFSET (dynamic, with a real base precedent)
$main.Range("A10").Formula = "=OFFSET(A1,1,1)"

# A11: external link (workbook will be closed for one test, opened for another)
$main.Range("A11").Formula = "='[ExternalBook.xlsx]Sheet1'!A1"

# A12: cell with NO precedents (constant)
$main.Range("A12").Value2 = 555

# A13: structured table reference
$tblSheet = $sh3
$tblSheet.Range("F1").Value2 = "Col1"
$tblSheet.Range("G1").Value2 = "Col2"
$tblSheet.Range("F2").Value2 = 1; $tblSheet.Range("G2").Value2 = 10
$tblSheet.Range("F3").Value2 = 2; $tblSheet.Range("G3").Value2 = 20
$tblSheet.Range("F4").Value2 = 3; $tblSheet.Range("G4").Value2 = 30
$lo = $tblSheet.ListObjects.Add(1, $tblSheet.Range("F1:G4"), [System.Reflection.Missing]::Value, 1) # xlSrcRange=1, xlYes=1
$lo.Name = "Table1"
$main.Range("A13").Formula = "=SUM(Table1[Col1])"

# ---- dependents of Main!A1: formulas on three different sheets + same sheet + a hidden sheet ----
$sh1.Range("D1").Formula = "=Main!A1+1"
$sh2.Range("D1").Formula = "=Main!A1*2"
$shInc.Range("D1").Formula = "=Main!A1-1"
$shHid.Range("D1").Formula = "=Main!A1"
$shHid.Visible = 0 # xlSheetHidden

$wb.Application.Calculate()

$testPath = "$folder\TraceTestBook.xlsx"
if (Test-Path $testPath) { Remove-Item $testPath -Force }
$wb.SaveAs($testPath, 51)
$main.Activate()
$main.Range("A1").Select()

"Built TraceTestBook.xlsx and ExternalBook.xlsx (closed). Main sheet active, A1 selected."
