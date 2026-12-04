Attribute VB_Name = "modAddin"
Option Explicit

Private Const ADDIN_FILE As String = "ExcelTracingTool.xlam"
Private Const OLD_ADDIN_FILE As String = "TraceTool.xlam"
Public LastSetupError As String   ' read by the automated test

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

' ---- Setup from inside Excel ---------------------------------------------------------
' Opening ExcelTracingTool-Setup.xlam (the same file under another name) installs the add-in
' with Excel's own add-in manager: no .cmd, no PowerShell, no admin rights. That is the route
' for computers where scripts are blocked but macros are allowed.

Public Function IsSetupCopy() As Boolean
    IsSetupCopy = (LCase$(ThisWorkbook.Name) Like "*setup*")
End Function

Public Function SetupErrorText() As String
    SetupErrorText = LastSetupError
End Function

Public Sub SetupFromOpen()
    RunSetup
End Sub

' targetFolder / quiet exist only for automated tests; normally both are left out.
Public Sub RunSetup(Optional ByVal targetFolder As String = "", Optional ByVal quiet As Boolean = False)
    Dim folder As String, dest As String, a As AddIn, tmp As Workbook
    folder = targetFolder
    If folder = "" Then folder = Application.UserLibraryPath
    If Right$(folder, 1) <> "\" Then folder = folder & "\"
    dest = folder & ADDIN_FILE
    LastSetupError = ""

    If Not quiet Then
        If MsgBox("Install ExcelTracingTool?" & vbLf & vbLf & _
                  "This copies it into your personal Excel add-ins folder and turns it on, so the " & _
                  "Trace Tool tab and the shortcuts load every time Excel starts." & vbLf & _
                  "No administrator rights are needed.", _
                  vbQuestion + vbYesNo, "ExcelTracingTool setup") <> vbYes Then GoTo Done
    End If

    On Error GoTo Fail
    ' 1. Switch off any copy that's already loaded (this version or the older TraceTool name).
    '    (A test run with its own targetFolder only touches add-ins in that folder.)
    For Each a In Application.AddIns
        If (LCase$(a.Name) = LCase$(ADDIN_FILE) Or LCase$(a.Name) = LCase$(OLD_ADDIN_FILE)) And _
           (targetFolder = "" Or LCase$(a.Path & "\") = LCase$(folder)) Then
            If a.Installed Then a.Installed = False
        End If
    Next a
    On Error Resume Next
    If targetFolder = "" Then
        Workbooks(ADDIN_FILE).Close False
        Workbooks(OLD_ADDIN_FILE).Close False
    End If
    Kill folder & OLD_ADDIN_FILE
    Err.Clear
    On Error GoTo Fail

    ' 2. Copy this file into the add-ins folder under the real name, then 3. switch it on.
    If Dir(folder, vbDirectory) = "" Then MkDir folder
    ThisWorkbook.SaveCopyAs dest
    ' Excel refuses AddIns.Add when no workbook is open (e.g. Excel was started by double-clicking
    ' the setup file), so open a blank one for the moment.
    If ActiveWorkbook Is Nothing Then Set tmp = Workbooks.Add
    Set a = Application.AddIns.Add(dest)
    If LCase$(a.FullName) <> LCase$(dest) Then
        ' Excel already lists an add-in with this file name in another folder and handed back
        ' that entry instead. Bring that copy up to date too, so whichever one loads is current.
        If targetFolder <> "" Then
            LastSetupError = "registered elsewhere: " & a.FullName   ' test run: leave it alone
            GoTo Finish
        End If
        ThisWorkbook.SaveCopyAs a.FullName
    End If
    a.Installed = True
Finish:
    If Not tmp Is Nothing Then
        tmp.Close False
        Set tmp = Nothing
    End If

    If Not quiet Then
        MsgBox "ExcelTracingTool is installed." & vbLf & vbLf & _
               "Look for the Trace Tool tab on the ribbon. The shortcuts now work in every workbook " & _
               "(Ctrl+Shift+[ traces precedents)." & vbLf & vbLf & _
               "You can delete the setup file you downloaded.", vbInformation, "ExcelTracingTool setup"
    End If
Done:
    If Not quiet Then ThisWorkbook.Close False
    Exit Sub
Fail:
    LastSetupError = Err.Description
    If Not tmp Is Nothing Then
        tmp.Close False
        Set tmp = Nothing
    End If
    If quiet Then Resume Done
    MsgBox "Setup couldn't finish: " & LastSetupError & vbLf & vbLf & _
           "See 'READ ME FIRST.txt' for the other ways to install.", vbExclamation, "ExcelTracingTool setup"
    Resume Done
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
