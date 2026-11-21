VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmTrace 
   Caption         =   "Trace"
   ClientHeight    =   4640
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   9380.001
   OleObjectBlob   =   "frmTrace.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmTrace"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =====================================================================================
' frmTrace - modeless pop-up listing precedents/dependents, with live navigation.
' Up/Down (or mouse click)  : select a row, jump there immediately, focus stays here
'                             (selecting the row's FULL range if it's a multi-cell one)
' Enter                     : close, stay on the selected cell/range
' Esc                       : close, return to the cell the trace started from
' Right                     : drill in - trace the highlighted row's own precedents/dependents
' Left                      : drill back out to the previous view
' -------------------------------------------------------------------------------------
' Sizing: opens centered on the Excel window at a fixed size; cmdEnlarge toggles a larger
' fixed size (also re-centered). The choice persists for the rest of the session, since
' g_Form (in modTrace) is reused across hotkey presses rather than recreated each time.
' =====================================================================================

Private Const NORMAL_W As Long = 440
Private Const NORMAL_H As Long = 245
Private Const ENLARGED_W As Long = 780
Private Const ENLARGED_H As Long = 490

' Top/height of the formula-preview strip (lblFormulaPre/Hi/Post) and the fixed gap below
' it before the listbox starts - computed once here so ApplySize can place lstResults
' right after it regardless of whatever Top the Designer happened to save.
Private Const FORMULA_ROW_TOP As Long = 20
Private Const FORMULA_ROW_H As Long = 16
Private Const LIST_TOP As Long = FORMULA_ROW_TOP + FORMULA_ROW_H + 4

Private m_Mode As String
Private m_Workbook As Workbook
Private m_CurSheet As String
Private m_CurAddr As String
Private m_OriginalSheet As String
Private m_OriginalAddr As String
Private m_CurrentRows As Collection
Private m_History As Collection      ' stack of Array(mode, sheetName, address)
Private m_Suppress As Boolean        ' True while repopulating the list, to ignore Change events
Private m_Enlarged As Boolean        ' current size choice, remembered for the rest of the session

Private Sub UserForm_Initialize()
    ' Set fonts here (native VBA) rather than via COM automation at build time -
    ' MSForms Font objects do not marshal reliably through .NET's late-bound COM interop.
    Me.Font.Name = "Segoe UI": Me.Font.Size = 9
    lstResults.Font.Name = "Segoe UI": lstResults.Font.Size = 9
    lblHint.Font.Name = "Segoe UI": lblHint.Font.Size = 8
    lblMessage.Font.Name = "Segoe UI": lblMessage.Font.Size = 9
    cmdEnlarge.Font.Name = "Segoe UI": cmdEnlarge.Font.Size = 8

    lblFormulaPre.Font.Name = "Segoe UI": lblFormulaPre.Font.Size = 9
    lblFormulaHi.Font.Name = "Segoe UI": lblFormulaHi.Font.Size = 9: lblFormulaHi.Font.Bold = True
    lblFormulaPost.Font.Name = "Segoe UI": lblFormulaPost.Font.Size = 9
    lblFormulaPre.ForeColor = RGB(60, 60, 60)
    lblFormulaHi.ForeColor = RGB(21, 101, 192)
    lblFormulaPost.ForeColor = RGB(60, 60, 60)

    m_Enlarged = False
    ApplySize
End Sub

Public Sub ShowTrace(ByVal mode As String, ByVal targetCell As Range)
    Set m_Workbook = targetCell.Worksheet.Parent
    m_OriginalSheet = targetCell.Worksheet.Name
    m_OriginalAddr = targetCell.Address(False, False)
    Set m_History = New Collection

    RefreshFor mode, targetCell
    PositionCentered
    Me.Show vbModeless
End Sub

Private Sub CloseForm()
    Me.Hide
End Sub

' MSForms only delivers Esc to a button whose .Cancel property is True - never to a plain
' control's KeyDown (confirmed: Down/Enter fire KeyDown normally, Esc never does, even on a
' modeless form). cmdCancel is that button. It must stay Visible=True (an invisible control
' is dropped from the keyboard-accelerator table) - it's just parked off the visible form
' area instead, so nothing is actually seen.
Private Sub cmdCancel_Click()
    GoToOriginal
    CloseForm
End Sub

Private Sub cmdEnlarge_Click()
    m_Enlarged = Not m_Enlarged
    ApplySize
    lstResults.SetFocus
End Sub

' Applies the current fixed size (normal or enlarged), lays out the controls to fill it,
' and re-centers the window - called on first build and every time cmdEnlarge is clicked.
Private Sub ApplySize()
    Dim w As Long, h As Long
    If m_Enlarged Then
        w = ENLARGED_W: h = ENLARGED_H
    Else
        w = NORMAL_W: h = NORMAL_H
    End If
    Me.Width = w
    Me.Height = h

    lblHint.Width = w - 12
    cmdEnlarge.Left = w - cmdEnlarge.Width - 8
    cmdEnlarge.Caption = IIf(m_Enlarged, "Shrink", "Enlarge")

    lblFormulaPre.Top = FORMULA_ROW_TOP
    lblFormulaHi.Top = FORMULA_ROW_TOP
    lblFormulaPost.Top = FORMULA_ROW_TOP

    lstResults.Top = LIST_TOP
    lstResults.Width = w - 12
    lstResults.Height = h - lstResults.Top - 42   ' leaves room for the message line + margin below

    ' Address/Value stay a fixed, comfortable width; Formula (most likely to run long) gets
    ' whatever extra room enlarging opens up.
    Dim addrW As Long, valW As Long, formulaW As Long
    addrW = 110: valW = 90
    formulaW = lstResults.Width - addrW - valW - 15
    If formulaW < 150 Then formulaW = 150
    lstResults.ColumnWidths = addrW & ";" & valW & ";" & formulaW

    lblMessage.Top = lstResults.Top + lstResults.Height + 4
    lblMessage.Width = w - 12

    PositionCentered
    UpdateFormulaPreview   ' available width just changed (Enlarge/Shrink) - re-fit the truncation
End Sub

Private Sub RefreshFor(ByVal mode As String, ByVal targetCell As Range)
    m_Mode = mode
    m_CurSheet = targetCell.Worksheet.Name
    m_CurAddr = targetCell.Address(False, False)

    If mode = "Precedents" Then
        Set m_CurrentRows = modTrace.BuildPrecedentRows(targetCell)
    Else
        Set m_CurrentRows = modTrace.BuildDependentRows(targetCell)
    End If

    Me.Caption = mode & " of " & m_CurSheet & "!" & m_CurAddr

    m_Suppress = True
    lstResults.Clear
    Dim t As clsRefToken
    For Each t In m_CurrentRows
        lstResults.AddItem t.DisplayAddress
        lstResults.List(lstResults.ListCount - 1, 1) = t.DisplayValue
        lstResults.List(lstResults.ListCount - 1, 2) = t.DisplayFormula
    Next t

    ' The listbox always stays visible and focusable (it always has at least the SELF row) -
    ' that's what keeps Esc/Left/Enter/Right reachable via lstResults_KeyDown even when there
    ' are no real precedents/dependents. The message is shown *in addition*, not instead.
    lblMessage.Visible = (m_CurrentRows.Count <= 1)
    If lblMessage.Visible Then
        lblMessage.Caption = "No " & LCase$(mode) & " found for " & m_CurSheet & "!" & m_CurAddr & "."
    End If
    lstResults.ListIndex = 0
    lstResults.SetFocus
    m_Suppress = False
    UpdateFormulaPreview
End Sub

' Centers the popup on the Excel application window (not necessarily the whole physical
' screen, but whichever monitor Excel itself is on, which is what "center of the screen"
' means in practice and needs no DPI/pixel conversion since both are in points already).
Private Sub PositionCentered()
    On Error Resume Next
    Me.StartUpPosition = 0
    Me.Left = Application.Left + (Application.Width - Me.Width) / 2
    Me.Top = Application.Top + (Application.Height - Me.Height) / 2
    On Error GoTo 0
End Sub

Private Function GetRowAt(ByVal idx As Long) As clsRefToken
    Dim i As Long, t As clsRefToken
    i = 0
    For Each t In m_CurrentRows
        If i = idx Then
            Set GetRowAt = t
            Exit Function
        End If
        i = i + 1
    Next t
End Function

Private Sub lstResults_Change()
    If m_Suppress Then Exit Sub
    If lstResults.ListIndex < 0 Then Exit Sub
    Dim t As clsRefToken
    Set t = GetRowAt(lstResults.ListIndex)
    If t Is Nothing Then Exit Sub
    UpdateFormulaPreview
    If t.TargetRange Is Nothing Then Exit Sub
    On Error Resume Next
    ' Goto the FULL range, not just its top-left cell, so a multi-cell precedent/dependent
    ' (e.g. a SUM range) shows selected/highlighted in its entirety - matching how Excel's
    ' own precedent arrows and the Name Box select a whole range, not just one cell of it.
    Application.GoTo t.TargetRange, False
    On Error GoTo 0
End Sub

' Shows, just above the list, the formula whose piece the highlighted row corresponds to -
' with that piece picked out in bold/blue - so arrowing through rows visibly tracks movement
' through the formula, the way Macabacus's own trace popup does.
'
' Precedents: the formula is always the ORIGINAL cell's (row 0, "SELF") - it never changes as
'             you arrow through, only which piece is highlighted does, since RawOrder/DisplayText
'             on every precedent row are positions within THAT one formula.
' Dependents: each row is a DIFFERENT cell with its OWN formula, so the formula shown changes
'             per row; RawOrder/DisplayText on a dependent row are positions within ITS OWN
'             formula (set in BuildDependentRows via the matched token from TokensHitTarget).
Private Sub UpdateFormulaPreview()
    If lstResults.ListIndex < 0 Then Exit Sub
    Dim t As clsRefToken
    Set t = GetRowAt(lstResults.ListIndex)
    If t Is Nothing Then Exit Sub

    Dim baseFormula As String, hiStart As Long, hiText As String
    If m_Mode = "Precedents" Then
        baseFormula = GetRowAt(0).DisplayFormula
        If t.Kind <> "SELF" Then
            hiStart = t.RawOrder
            hiText = t.DisplayText
        End If
    Else
        baseFormula = t.DisplayFormula
        If t.Kind <> "SELF" And t.RawOrder > 0 Then
            hiStart = t.RawOrder
            hiText = t.DisplayText
        End If
    End If

    Dim hasHi As Boolean
    hasHi = (hiStart > 0 And Len(hiText) > 0 And hiStart + Len(hiText) - 1 <= Len(baseFormula))

    Dim avail As Single
    avail = lblHint.Width

    If Not hasHi Then
        lblFormulaHi.Caption = ""
        lblFormulaPost.Caption = ""
        TruncateKeepStart lblFormulaPre, baseFormula, avail
    Else
        Dim preText As String, postText As String
        preText = Left$(baseFormula, hiStart - 1)
        postText = Mid$(baseFormula, hiStart + Len(hiText))

        lblFormulaHi.Caption = hiText
        Dim remain As Single
        remain = avail - lblFormulaHi.Width
        If remain < 0 Then remain = 0

        TruncateKeepEnd lblFormulaPre, preText, remain / 2
        TruncateKeepStart lblFormulaPost, postText, remain - lblFormulaPre.Width
    End If

    lblFormulaPre.Left = 6
    lblFormulaHi.Left = lblFormulaPre.Left + lblFormulaPre.Width
    lblFormulaPost.Left = lblFormulaHi.Left + lblFormulaHi.Width
End Sub

' Trims fullText from the FRONT (keeping its tail, prefixing "...") until it fits maxW -
' used for the text immediately BEFORE the highlight, where the end nearest the highlight
' matters most, and for a too-long formula with no highlight at all (lbl holds the whole text).
Private Sub TruncateKeepEnd(ByVal lbl As MSForms.Label, ByVal fullText As String, ByVal maxW As Single)
    Dim s As String: s = fullText
    lbl.Caption = s
    Do While lbl.Width > maxW And Len(s) > 0
        s = Mid$(s, 2)
        lbl.Caption = "..." & s
    Loop
End Sub

' Trims fullText from the BACK (keeping its head, suffixing "...") until it fits maxW - used
' for the text immediately AFTER the highlight, where the start nearest the highlight matters most.
Private Sub TruncateKeepStart(ByVal lbl As MSForms.Label, ByVal fullText As String, ByVal maxW As Single)
    Dim s As String: s = fullText
    lbl.Caption = s
    Do While lbl.Width > maxW And Len(s) > 0
        s = Left$(s, Len(s) - 1)
        lbl.Caption = s & "..."
    Loop
End Sub

Private Sub lstResults_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Select Case KeyCode
        Case vbKeyReturn
            CloseForm
            KeyCode = 0
        Case vbKeyRight
            DrillIn
            KeyCode = 0
        Case vbKeyLeft
            DrillBack
            KeyCode = 0
    End Select
End Sub

Private Sub GoToOriginal()
    On Error Resume Next
    Dim sh As Worksheet
    Set sh = m_Workbook.Worksheets(m_OriginalSheet)
    If Not sh Is Nothing Then Application.GoTo sh.Range(m_OriginalAddr), False
    On Error GoTo 0
End Sub

Private Sub DrillIn()
    If lstResults.ListIndex < 0 Then Exit Sub
    Dim t As clsRefToken
    Set t = GetRowAt(lstResults.ListIndex)
    If t Is Nothing Then Exit Sub
    If t.TargetRange Is Nothing Then Exit Sub ' not navigable (e.g. external workbook closed) - nothing to drill into

    Dim h(0 To 2) As String
    h(0) = m_Mode: h(1) = m_CurSheet: h(2) = m_CurAddr
    m_History.Add h

    ' Drilling traces from a single cell (the row's top-left) even when the row itself is a
    ' multi-cell range - "precedents of a whole range" isn't well-defined the same way.
    RefreshFor m_Mode, t.TargetRange.Cells(1, 1)
End Sub

Private Sub DrillBack()
    If m_History.Count = 0 Then Exit Sub
    Dim h As Variant
    h = m_History.Item(m_History.Count)
    m_History.Remove m_History.Count

    On Error Resume Next
    Dim sh As Worksheet
    Set sh = m_Workbook.Worksheets(h(1))
    On Error GoTo 0
    If Not sh Is Nothing Then RefreshFor CStr(h(0)), sh.Range(CStr(h(2)))
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        GoToOriginal
        CloseForm
    End If
End Sub

