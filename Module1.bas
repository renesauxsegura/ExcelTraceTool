Attribute VB_Name = "Module1"
Option Explicit

' Number formats. Each positive format reserves one "%" width right of the units digit,
' so % sits flush to the border and units digits of numbers, % and multiples line up.
' Pads tuned on screen: "_0" ~ width of % minus ")", "_)" ~ width of % minus "x".
' Third section = zero: shown as "-" (standard finance convention), padded to line up with
' the positive section's trailing space so a column of mixed values stays right-aligned.
Private Const FMT_NUM As String = "#,##0_%;(#,##0)_0;""-""_%"
Private Const FMT_PCT As String = "0%;(0%);""- ""%"
Private Const FMT_MULT As String = "0.0""x""_);(0.0""x"");""-""_)"

' Undo support: VBA changes don't join Excel's native Undo stack on their own, so each
' format-changing macro captures the selection's prior NumberFormat here, then registers
' UndoFormatChange with Application.OnUndo as its last step - that's what makes Ctrl+Z
' right after pressing one of these shortcuts put the format back.
Private m_UndoRange As Range
Private m_UndoFormats As Variant

Public Sub Auto_Open()
    ' The add-in's setup copy (ExcelTracingTool-Setup.xlam) only installs; it binds no keys.
    If LCase$(ThisWorkbook.Name) Like "*setup*" Then Exit Sub
    Dim p As String: p = "'" & ThisWorkbook.Name & "'!"
    Application.OnKey "^%a", p & "ColorCodeCells"
    Application.OnKey "^+1", p & "FormatNumber"
    Application.OnKey "^+5", p & "FormatPercent"
    Application.OnKey "^+8", p & "FormatMultiple"
    Application.OnKey "^,", p & "IncreaseDecimal"
    Application.OnKey "^.", p & "DecreaseDecimal"
    ' Ctrl+Shift+[ / Ctrl+Shift+] - on a US keyboard, holding Shift turns [ and ] into { and },
    ' so that's the character OnKey actually needs (confirmed empirically; "^+[" / "^+]" raise
    ' a runtime error). "{" and "}" are themselves special in OnKey strings, hence "{{}"/"{}}" .
    Application.OnKey "^{{}", p & "TracePrecedentsHotkey"
    Application.OnKey "^{}}", p & "TraceDependentsHotkey"
    ' Border cycles (modBorders). "7" and "-" turned out NOT to need the shifted-character
    ' workaround the bracket keys above do (confirmed empirically): "^%+7" / "^%+-" fire
    ' as-is, same as "^+1" already does. Top/Bottom/Left/Right/Outside all cycle through the
    ' same None -> Dotted -> Thin -> Thick -> Double -> None sequence.
    Application.OnKey "^%+7", p & "OutsideBorderCycle"
    Application.OnKey "^%+{UP}", p & "TopBorderCycle"
    Application.OnKey "^%+{DOWN}", p & "BottomBorderCycle"
    Application.OnKey "^%+{LEFT}", p & "LeftBorderCycle"
    Application.OnKey "^%+{RIGHT}", p & "RightBorderCycle"
    Application.OnKey "^%+-", p & "ClearAllBorders"
    ' Fill right / down to match the neighbouring row / column (modFill)
    Application.OnKey "^+r", p & "FillRightSmart"
    Application.OnKey "^+d", p & "FillDownSmart"
End Sub

Public Sub FormatNumber():   ApplyFmt FMT_NUM:  End Sub
Public Sub FormatPercent():  ApplyFmt FMT_PCT:  End Sub
Public Sub FormatMultiple(): ApplyFmt FMT_MULT: End Sub
Public Sub IncreaseDecimal(): ShiftDecimals 1:  End Sub
Public Sub DecreaseDecimal(): ShiftDecimals -1: End Sub

Private Sub ApplyFmt(ByVal fmt As String)
    If TypeName(Selection) <> "Range" Then Exit Sub
    CaptureForUndo Selection
    Selection.NumberFormat = fmt
    Application.OnUndo "Number Format", "'" & ThisWorkbook.Name & "'!UndoFormatChange"
End Sub

' Adds/removes one decimal place based on the active cell's format, applied to the selection
Private Sub ShiftDecimals(ByVal delta As Integer)
    Dim fmt As String, parts() As String, i As Long
    If TypeName(Selection) <> "Range" Then Exit Sub
    fmt = ActiveCell.NumberFormat
    If fmt = "General" Or fmt = "" Then fmt = FMT_NUM
    parts = Split(fmt, ";")
    For i = LBound(parts) To UBound(parts)
        parts(i) = AdjustSection(parts(i), delta)
    Next i
    CaptureForUndo Selection
    On Error Resume Next
    Selection.NumberFormat = Join(parts, ";")
    On Error GoTo 0
    Application.OnUndo "Decimal Places", "'" & ThisWorkbook.Name & "'!UndoFormatChange"
End Sub

' Captures the selection's current NumberFormat (a single string if uniform, a 2D array if
' the selection has mixed formats - either way Range.NumberFormat round-trips it correctly)
' so a later Ctrl+Z can restore exactly what was there before.
Private Sub CaptureForUndo(ByVal rng As Range)
    Set m_UndoRange = rng
    m_UndoFormats = rng.NumberFormat
End Sub

' Registered via Application.OnUndo - this is what Ctrl+Z actually calls.
Public Sub UndoFormatChange()
    If m_UndoRange Is Nothing Then Exit Sub
    On Error Resume Next
    m_UndoRange.NumberFormat = m_UndoFormats
    On Error GoTo 0
    Set m_UndoRange = Nothing
End Sub

Private Function AdjustSection(ByVal s As String, ByVal delta As Integer) As String
    Dim i As Long, ch As String, inQ As Boolean, lastPos As Long, dotPos As Long
    i = 1
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If inQ Then
            If ch = """" Then inQ = False
        ElseIf ch = """" Then
            inQ = True
        ElseIf ch = "_" Or ch = "\" Or ch = "*" Then
            i = i + 1
        ElseIf ch = "[" Then
            i = InStr(i, s, "]"): If i = 0 Then Exit Do
        ElseIf ch = "0" Or ch = "#" Or ch = "?" Then
            lastPos = i
        ElseIf ch = "." Then
            dotPos = i
        End If
        i = i + 1
    Loop
    AdjustSection = s
    If lastPos = 0 Then Exit Function
    Dim hasDec As Boolean: hasDec = (dotPos > 0 And dotPos < lastPos)
    If delta > 0 Then
        If hasDec Then
            AdjustSection = Left$(s, lastPos) & "0" & Mid$(s, lastPos + 1)
        Else
            AdjustSection = Left$(s, lastPos) & ".0" & Mid$(s, lastPos + 1)
        End If
    ElseIf hasDec Then
        If lastPos - dotPos = 1 Then
            AdjustSection = Left$(s, dotPos - 1) & Mid$(s, lastPos + 1)
        Else
            AdjustSection = Left$(s, lastPos - 1) & Mid$(s, lastPos + 1)
        End If
    End If
End Function
' Ctrl+Alt+A: Wall Street font color coding for the selected cells
'   Blue  (0,0,255)   hard-coded numbers, and formulas with no cell references (e.g. =1000*1.05)
'   Green (0,128,0)   formulas that pull from another sheet in this workbook
'   Red   (255,0,0)   formulas that link to another workbook
'   Black (0,0,0)     formulas that only reference the same sheet
' Text labels and empty cells are left untouched.

Public Sub ColorCodeCells()
    Dim rng As Range, c As Range, f As String
    If TypeName(Selection) <> "Range" Then Exit Sub
    On Error Resume Next
    Set rng = Intersect(Selection, Selection.Parent.UsedRange)
    On Error GoTo 0
    If rng Is Nothing Then Exit Sub

    Dim reStr As Object, reExt As Object, reRef As Object
    Set reStr = CreateObject("VBScript.RegExp"): reStr.Global = True: reStr.Pattern = """[^""]*"""
    Set reExt = CreateObject("VBScript.RegExp"): reExt.Pattern = "\[[^\[\]]+\][\w .'-]*!"
    Set reRef = CreateObject("VBScript.RegExp"): reRef.Global = True
    reRef.Pattern = "(^|[^A-Za-z0-9_.])([A-Za-z_][A-Za-z0-9_.]*)(?![A-Za-z0-9_.(])"

    Application.ScreenUpdating = False
    For Each c In rng.Cells
        If c.HasFormula Then
            f = reStr.Replace(c.Formula, "")
            ' a reference to the cell's own sheet (e.g. =Sheet1!C5 on Sheet1) counts as same-sheet
            f = Replace(f, "'" & Replace(c.Parent.Name, "'", "''") & "'!", "", , , vbTextCompare)
            f = Replace(f, c.Parent.Name & "!", "", , , vbTextCompare)
            If reExt.Test(f) Then
                c.Font.Color = RGB(255, 0, 0)
            ElseIf InStr(f, "!") > 0 Then
                c.Font.Color = RGB(0, 128, 0)
            ElseIf HasReference(reRef, f) Then
                c.Font.Color = RGB(0, 0, 0)
            Else
                c.Font.Color = RGB(0, 0, 255)
            End If
        ElseIf Not IsEmpty(c.Value) Then
            Select Case VarType(c.Value)
                Case vbDouble, vbCurrency, vbDate, vbInteger, vbLong, vbSingle
                    c.Font.Color = RGB(0, 0, 255)
            End Select
        End If
    Next c
    Application.ScreenUpdating = True
End Sub

Private Function HasReference(re As Object, ByVal f As String) As Boolean
    Dim m As Object, w As String
    For Each m In re.Execute(f)
        w = UCase$(m.SubMatches(1))
        If w <> "TRUE" And w <> "FALSE" Then HasReference = True: Exit Function
    Next m
End Function
