Attribute VB_Name = "modFill"
Option Explicit

' =====================================================================================
' modFill - Ctrl+Shift+R (fill right) and Ctrl+Shift+D (fill down) for models.
'
' One cell (or one column / one row of cells) selected:
'   Fill right goes as far as the row ABOVE reaches (or the row below, if the row above has
'   nothing to the right). Fill down goes as far as the column to the LEFT reaches (or the
'   column to the right). So in a model you click the first year's formula, press the key,
'   and it fills across the whole timeline.
' Several columns (or rows) selected: fills just the selection, like Excel's Ctrl+R / Ctrl+D.
'
' Only formulas (and hard-coded values) are copied; the target cells keep their own number
' formats, colours and borders. References adjust exactly as with Excel's own fill.
' Blank starting cells are skipped, so they never wipe out what's next to them.
' Ctrl+Z right after the fill puts the old contents back.
' =====================================================================================

Private m_UndoRange As Range
Private m_UndoFormulas As Variant

Public Sub FillRightSmart(): SmartFill True: End Sub
Public Sub FillDownSmart(): SmartFill False: End Sub

Private Sub SmartFill(ByVal toRight As Boolean)
    If TypeName(Selection) <> "Range" Then Exit Sub
    Dim sel As Range: Set sel = Selection.Areas(1)
    Dim ws As Worksheet: Set ws = sel.Worksheet
    Dim src As Range, target As Range, lastPos As Long, i As Long

    On Error GoTo Fail
    If toRight Then
        If sel.Columns.Count > 1 Then
            Set src = sel.Columns(1)
            Set target = sel.Offset(0, 1).Resize(, sel.Columns.Count - 1)
        Else
            lastPos = NeighbourEnd(ws, sel, True)
            If lastPos <= sel.Column Then GoTo NothingToMatch
            Set src = sel
            Set target = ws.Range(sel.Cells(1, 1).Offset(0, 1), ws.Cells(sel.Row + sel.Rows.Count - 1, lastPos))
        End If
    Else
        If sel.Rows.Count > 1 Then
            Set src = sel.Rows(1)
            Set target = sel.Offset(1, 0).Resize(sel.Rows.Count - 1)
        Else
            lastPos = NeighbourEnd(ws, sel, False)
            If lastPos <= sel.Row Then GoTo NothingToMatch
            Set src = sel
            Set target = ws.Range(sel.Cells(1, 1).Offset(1, 0), ws.Cells(lastPos, sel.Column + sel.Columns.Count - 1))
        End If
    End If

    Set m_UndoRange = target
    m_UndoFormulas = GetFormulas(target)

    Application.ScreenUpdating = False
    For i = 1 To src.Cells.Count
        If src.Cells(i).Formula <> "" Then
            If toRight Then
                CopyFormula src.Cells(i), target.Rows(i)
            Else
                CopyFormula src.Cells(i), target.Columns(i)
            End If
        End If
    Next i
    Application.ScreenUpdating = True

    Application.OnUndo IIf(toRight, "Fill Right", "Fill Down"), "'" & ThisWorkbook.Name & "'!UndoFill"
    Exit Sub

NothingToMatch:
    MsgBox "Nothing to match: the " & IIf(toRight, "rows above and below are", "columns left and right are") & _
           " empty next to this cell." & vbLf & vbLf & _
           "Select the cells you want to fill (including this one) and press the shortcut again.", _
           vbInformation, "Trace Tool"
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    MsgBox "Couldn't fill: " & Err.Description, vbExclamation, "Trace Tool"
End Sub

' How far the neighbouring row (fill right) or column (fill down) reaches, as a column or row
' number. Tries above / left first, then below / right. Returns 0 when neither has anything
' directly past the selection.
Private Function NeighbourEnd(ByVal ws As Worksheet, ByVal sel As Range, ByVal toRight As Boolean) As Long
    Dim tries(1 To 2) As Long, k As Long, startCell As Range
    If toRight Then
        tries(1) = sel.Row - 1
        tries(2) = sel.Row + sel.Rows.Count
    Else
        tries(1) = sel.Column - 1
        tries(2) = sel.Column + sel.Columns.Count
    End If
    For k = 1 To 2
        If toRight Then
            If tries(k) >= 1 And tries(k) <= ws.Rows.Count And sel.Column < ws.Columns.Count Then
                Set startCell = ws.Cells(tries(k), sel.Column + 1)
                If startCell.Formula <> "" Then
                    If startCell.Column = ws.Columns.Count Then
                        NeighbourEnd = startCell.Column
                    ElseIf startCell.Offset(0, 1).Formula = "" Then
                        NeighbourEnd = startCell.Column
                    Else
                        NeighbourEnd = startCell.End(xlToRight).Column
                    End If
                    Exit Function
                End If
            End If
        Else
            If tries(k) >= 1 And tries(k) <= ws.Columns.Count And sel.Row < ws.Rows.Count Then
                Set startCell = ws.Cells(sel.Row + 1, tries(k))
                If startCell.Formula <> "" Then
                    If startCell.Row = ws.Rows.Count Then
                        NeighbourEnd = startCell.Row
                    ElseIf startCell.Offset(1, 0).Formula = "" Then
                        NeighbourEnd = startCell.Row
                    Else
                        NeighbourEnd = startCell.End(xlDown).Row
                    End If
                    Exit Function
                End If
            End If
        End If
    Next k
End Function

' Copies one cell's formula across a line of cells, adjusting references the way Excel's fill
' does (R1C1 form is position-independent). Uses Formula2R1C1 where it exists (Excel 365) so
' dynamic-array formulas aren't given an "@"; older Excel falls back to FormulaR1C1.
' Late-bound (As Object) so the code still compiles on Excel 2016, which lacks Formula2.
Private Sub CopyFormula(ByVal srcCell As Range, ByVal dst As Range)
    Dim s As Object, d As Object
    Set s = srcCell: Set d = dst
    On Error Resume Next
    d.Formula2R1C1 = s.Formula2R1C1
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        dst.FormulaR1C1 = srcCell.FormulaR1C1
    End If
End Sub

Private Function GetFormulas(ByVal rng As Range) As Variant
    Dim o As Object: Set o = rng
    On Error Resume Next
    GetFormulas = o.Formula2
    If Err.Number <> 0 Then Err.Clear: GetFormulas = rng.Formula
End Function

' Registered via Application.OnUndo - this is what Ctrl+Z calls right after a fill.
Public Sub UndoFill()
    If m_UndoRange Is Nothing Then Exit Sub
    Dim o As Object: Set o = m_UndoRange
    On Error Resume Next
    o.Formula2 = m_UndoFormulas
    If Err.Number <> 0 Then Err.Clear: m_UndoRange.Formula = m_UndoFormulas
    On Error GoTo 0
    Set m_UndoRange = Nothing
End Sub
