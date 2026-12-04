' ThisWorkbook code for the add-in build (ExcelTracingTool.xlam). Added by Build-AddIn.ps1.
' Auto_Open does not always run for add-ins, so the shortcuts are also bound here.
'
' The same file is also shipped as ExcelTracingTool-Setup.xlam. Opened under that name it is
' the installer: it binds no shortcuts, installs a copy of itself as ExcelTracingTool.xlam
' (modAddin.RunSetup) and closes again.

Private Sub Workbook_Open()
    If modAddin.IsSetupCopy Then
        ' Run once opening has finished, so the setup copy can close itself cleanly.
        Application.OnTime Now, "'" & ThisWorkbook.Name & "'!modAddin.SetupFromOpen"
        Exit Sub
    End If
    Module1.Auto_Open
End Sub

Private Sub Workbook_AddinUninstall()
    If Not modAddin.IsSetupCopy Then modAddin.RemoveShortcuts
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    ' The setup copy never bound any keys, and by now the installed copy owns them.
    If Not modAddin.IsSetupCopy Then modAddin.RemoveShortcuts
End Sub
