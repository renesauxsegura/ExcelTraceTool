' ThisWorkbook code for the add-in build (ExcelTracingTool.xlam). Added by Build-AddIn.ps1.
' Auto_Open does not always run for add-ins, so the shortcuts are also bound here.

Private Sub Workbook_Open()
    Module1.Auto_Open
End Sub

Private Sub Workbook_AddinUninstall()
    modAddin.RemoveShortcuts
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    modAddin.RemoveShortcuts
End Sub
