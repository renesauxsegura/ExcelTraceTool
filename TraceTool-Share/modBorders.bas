Attribute VB_Name = "modBorders"
Option Explicit

' =====================================================================================
' modBorders - border cycles, one unified cycle applied identically to every edge.
'
' Public entry points (bound to hotkeys in Module1.Auto_Open):
'   TopBorderCycle      - Ctrl+Alt+Shift+Up
'   BottomBorderCycle   - Ctrl+Alt+Shift+Down
'   LeftBorderCycle     - Ctrl+Alt+Shift+Left
'   RightBorderCycle    - Ctrl+Alt+Shift+Right
'   OutsideBorderCycle  - Ctrl+Alt+Shift+7
'   ClearAllBorders     - Ctrl+Alt+Shift+-   ("No Border")
'
' Every "Cycle" sub reads the active cell's CURRENT border on that edge, classifies which
' stage of the cycle that matches, and applies the next one - so it's not tracking state of
' its own; re-pressing after you've manually changed the border still cycles sensibly (an
' unrecognized border state is just treated as stage 0 and starts the cycle over).
'
'   All five: None -> Dotted -> Thin -> Thick -> Double -> None
' =====================================================================================

Public Sub TopBorderCycle()
    CycleBorder Array(xlEdgeTop)
End Sub

Public Sub BottomBorderCycle()
    CycleBorder Array(xlEdgeBottom)
End Sub

Public Sub LeftBorderCycle()
    CycleBorder Array(xlEdgeLeft)
End Sub

Public Sub RightBorderCycle()
    CycleBorder Array(xlEdgeRight)
End Sub

Public Sub OutsideBorderCycle()
    CycleBorder Array(xlEdgeLeft, xlEdgeRight, xlEdgeTop, xlEdgeBottom)
End Sub

' Shared None -> Dotted -> Thin -> Thick -> Double -> None cycle, applied to one or more
' edges together (the edges array lets OutsideBorderCycle drive all four perimeter edges
' as a single unit, classified from the first edge in the array).
Private Sub CycleBorder(ByVal edges As Variant)
    If TypeName(Selection) <> "Range" Then Exit Sub
    Dim curStage As Long
    curStage = ClassifyStage(ActiveCell.Borders(edges(LBound(edges))))

    Dim wasScreenUpdating As Boolean: wasScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo Cleanup

    Dim e As Variant
    For Each e In edges
        Select Case curStage
            Case 0 ' None -> Dotted
                With Selection.Borders(e)
                    .LineStyle = xlDot: .Weight = xlThin: .ColorIndex = xlAutomatic
                End With
            Case 1 ' Dotted -> Thin
                With Selection.Borders(e)
                    .LineStyle = xlContinuous: .Weight = xlThin: .ColorIndex = xlAutomatic
                End With
            Case 2 ' Thin -> Thick
                With Selection.Borders(e)
                    .LineStyle = xlContinuous: .Weight = xlThick: .ColorIndex = xlAutomatic
                End With
            Case 3 ' Thick -> Double
                With Selection.Borders(e)
                    .LineStyle = xlDouble: .Weight = xlThick: .ColorIndex = xlAutomatic
                End With
            Case Else ' Double (or anything unrecognized) -> None
                Selection.Borders(e).LineStyle = xlLineStyleNone
        End Select
    Next e

Cleanup:
    Application.ScreenUpdating = wasScreenUpdating
End Sub

Private Function ClassifyStage(ByVal b As Border) As Long
    Select Case b.LineStyle
        Case xlLineStyleNone
            ClassifyStage = 0
        Case xlDot
            ClassifyStage = 1
        Case xlContinuous
            If b.Weight = xlThin Then
                ClassifyStage = 2
            ElseIf b.Weight = xlThick Then
                ClassifyStage = 3
            Else
                ClassifyStage = 0 ' e.g. medium weight applied by hand - restart the cycle
            End If
        Case xlDouble
            ClassifyStage = 4
        Case Else
            ClassifyStage = 0 ' some other style (dash, dash-dot, ...) applied by hand - restart
    End Select
End Function

' Ctrl+Alt+Shift+- : clears every border (all four edges plus inside gridlines, for a
' multi-cell selection) regardless of which cycle put them there.
Public Sub ClearAllBorders()
    If TypeName(Selection) <> "Range" Then Exit Sub
    Dim wasScreenUpdating As Boolean: wasScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo Cleanup

    Dim edges As Variant
    edges = Array(xlEdgeLeft, xlEdgeRight, xlEdgeTop, xlEdgeBottom, xlInsideHorizontal, xlInsideVertical)
    Dim e As Variant
    For Each e In edges
        Selection.Borders(e).LineStyle = xlLineStyleNone
    Next e

Cleanup:
    Application.ScreenUpdating = wasScreenUpdating
End Sub
