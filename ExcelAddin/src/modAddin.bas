Attribute VB_Name = "modAddin"
Option Explicit

' =====================================================================================
' modAddin - only included in the add-in build (ExcelTracingTool.xlam), not in the
' PERSONAL.XLSB install. Holds the ribbon callbacks and the shortcut clean-up that runs
' when the add-in is closed or switched off, so un-ticking it leaves Excel's own
' shortcuts exactly as they were.
' =====================================================================================

' Every key Module1.Auto_Open binds - keep in sync with Module1.
Private Function BoundKeys() As Variant
    BoundKeys = Array("^%a", "^+1", "^+5", "^+8", "^,", "^.", "^{{}", "^{}}", _
                      "^%+7", "^%+{UP}", "^%+{DOWN}", "^%+{LEFT}", "^%+{RIGHT}", "^%+-", "^+r", "^+d")
End Function

' Application.OnKey with no procedure hands the key back to Excel's built-in behaviour.
Public Sub RemoveShortcuts()
    Dim k As Variant
    On Error Resume Next
    For Each k In BoundKeys()
        Application.OnKey CStr(k)
    Next k
End Sub

' One callback for every ribbon button: each button's tag holds the macro it runs.
Public Sub Ribbon_Run(control As IRibbonControl)
    On Error GoTo Fail
    Application.Run "'" & ThisWorkbook.Name & "'!" & control.Tag
    Exit Sub
Fail:
    MsgBox "Trace Tool: " & Err.Description, vbExclamation, "Trace Tool"
End Sub

Public Sub Ribbon_Shortcuts(control As IRibbonControl)
    MsgBox "Trace" & vbLf & _
           "   Ctrl+Shift+[        Trace precedents" & vbLf & _
           "   Ctrl+Shift+]        Trace dependents" & vbLf & vbLf & _
           "Formatting" & vbLf & _
           "   Ctrl+Alt+A           Colour-code inputs / formulas / links" & vbLf & _
           "   Ctrl+Shift+1         Number format" & vbLf & _
           "   Ctrl+Shift+5         Percent format" & vbLf & _
           "   Ctrl+Shift+8         Multiple format (0.0x)" & vbLf & _
           "   Ctrl+,  /  Ctrl+.    Add / remove a decimal" & vbLf & vbLf & _
           "Fill (formulas only, formats kept)" & vbLf & _
           "   Ctrl+Shift+R         Fill right as far as the row above" & vbLf & _
           "   Ctrl+Shift+D         Fill down as far as the column to the left" & vbLf & vbLf & _
           "Borders (Ctrl+Alt+Shift + ...)" & vbLf & _
           "   7                    Outside border cycle" & vbLf & _
           "   Arrow keys           Top / bottom / left / right cycle" & vbLf & _
           "   -                    Clear all borders" & vbLf & vbLf & _
           "In the trace pop-up: Up/Down move, Right drills in, Left goes back, " & _
           "Enter closes and stays, the X closes and returns to where you started.", _
           vbInformation, "Trace Tool shortcuts"
End Sub
