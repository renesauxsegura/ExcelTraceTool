Attribute VB_Name = "modTrace"
Option Explicit

' =====================================================================================
' modTrace - Macabacus-style Trace Precedents / Dependents for Excel
'
' Public entry points (bound to hotkeys in Module1.Auto_Open):
'   TracePrecedentsHotkey   - Ctrl+Shift+[
'   TraceDependentsHotkey   - Ctrl+Shift+]
'
' Pipeline:
'   TokenizeFormula      parses one formula's text into raw reference tokens (pure parsing,
'                        no workbook access - this is the well-tested, string-only function).
'   ResolveToken         turns a raw token into an actual Range (when possible), plus the
'                        text to display in the popup (Address / Value / Formula columns).
'   BuildPrecedentRows    tokenizes the active cell's formula and resolves every token.
'   BuildDependentRows    scans every formula cell in the workbook and keeps the ones whose
'                        tokens resolve to a cell that overlaps the target.
' =====================================================================================

Private Const MAXROWS As Long = 1048576
Private Const MAXCOLS As Long = 16384

' Regex objects are expensive to construct repeatedly, so they are built once per trace
' operation and reused for every formula cell scanned (this is what keeps the dependents
' scan fast on large workbooks).
Private g_ReMain As Object      ' master reference-token pattern
Private g_ReDynStart As Object  ' finds INDIRECT( / OFFSET( / INDEX( call starts
Private g_ReAddrTest As Object  ' anchored test: is this text a plain cell/range/row/col ref?
Private g_ReCellFull As Object  ' anchored: letters+digits -> captures column letters, row digits
Private g_ReColOnly As Object   ' anchored: letters only
Private g_ReRowOnly As Object   ' anchored: digits only

' The one modeless pop-up window, kept alive and reused across hotkey presses (see bottom
' of this module). Must be declared here, at the top, alongside the other module-level
' variables - VBA does not allow variable declarations to appear between procedures.
Private g_Form As frmTrace

' -------------------------------------------------------------------------------------
' Regex setup
' -------------------------------------------------------------------------------------

Private Sub InitRegexes()
    If Not g_ReMain Is Nothing Then Exit Sub ' already initialized for this trace operation

    Dim p As String
    ' Group 1 = boundary (start of string, or the non-identifier char right before the token)
    ' Group 2 = external workbook bracket, e.g. "[Book1.xlsx]"                 (optional)
    ' Group 3 = quoted sheet-qualifier text (without the surrounding quotes)    (optional)
    ' Group 4 = unquoted sheet-qualifier text, possibly "Sheet1:Sheet3" for 3D  (optional)
    ' Group 5 = the address / name / table-ref text itself
    p = "(^|[^A-Za-z0-9_.])" & _
        "(\[[^\[\]]+\])?" & _
        "(?:(?:'((?:[^']|'')*)'|([A-Za-z_][A-Za-z0-9_]*(?::[A-Za-z_][A-Za-z0-9_]*)?))!)?" & _
        "(\$?[A-Za-z]{1,3}\$?[0-9]{1,7}(?::\$?[A-Za-z]{1,3}\$?[0-9]{1,7})?#?" & _
        "|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}" & _
        "|\$?[0-9]{1,7}:\$?[0-9]{1,7}" & _
        "|[A-Za-z_][A-Za-z0-9_.]*\[[^\[\]]*(?:\[[^\[\]]*\][^\[\]]*)*\]" & _
        "|[A-Za-z_][A-Za-z0-9_.]*)" & _
        "(?=[^A-Za-z0-9_.(]|$)"

    Set g_ReMain = CreateObject("VBScript.RegExp")
    g_ReMain.Global = True
    g_ReMain.IgnoreCase = False
    g_ReMain.Pattern = p

    Set g_ReDynStart = CreateObject("VBScript.RegExp")
    g_ReDynStart.Global = True
    g_ReDynStart.IgnoreCase = True
    g_ReDynStart.Pattern = "(^|[^A-Za-z0-9_])(INDIRECT|OFFSET|INDEX)\s*\("

    Set g_ReAddrTest = CreateObject("VBScript.RegExp")
    g_ReAddrTest.Global = False
    g_ReAddrTest.Pattern = "^\$?[A-Za-z]{1,3}\$?[0-9]{1,7}(?::\$?[A-Za-z]{1,3}\$?[0-9]{1,7})?$" & _
                            "|^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}$" & _
                            "|^\$?[0-9]{1,7}:\$?[0-9]{1,7}$"

    Set g_ReCellFull = CreateObject("VBScript.RegExp")
    g_ReCellFull.Pattern = "^([A-Za-z]{1,3})([0-9]{1,7})$"

    Set g_ReColOnly = CreateObject("VBScript.RegExp")
    g_ReColOnly.Pattern = "^[A-Za-z]{1,3}$"

    Set g_ReRowOnly = CreateObject("VBScript.RegExp")
    g_ReRowOnly.Pattern = "^[0-9]{1,7}$"
End Sub

' Call this once a trace operation (precedents or dependents pass) is completely finished,
' so the next hotkey press rebuilds fresh regex objects rather than reusing stale ones.
Private Sub ReleaseRegexes()
    Set g_ReMain = Nothing
    Set g_ReDynStart = Nothing
    Set g_ReAddrTest = Nothing
    Set g_ReCellFull = Nothing
    Set g_ReColOnly = Nothing
    Set g_ReRowOnly = Nothing
End Sub

' -------------------------------------------------------------------------------------
' MaskStringLiterals - replaces the contents of every "..." string literal with spaces,
' so the tokenizer regex can never match text that is only part of a string constant.
' Quote characters themselves are left in place; "" (Excel's escaped quote) just toggles
' back into the same masked run, which is harmless since both sides get masked anyway.
' -------------------------------------------------------------------------------------

Public Function MaskStringLiterals(ByVal s As String) As String
    Dim sb As String
    Dim inQ As Boolean, i As Long, ch As String
    sb = s
    inQ = False
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = """" Then
            inQ = Not inQ
        ElseIf inQ Then
            Mid$(sb, i, 1) = " "
        End If
    Next i
    MaskStringLiterals = sb
End Function

' -------------------------------------------------------------------------------------
' TokenizeFormula - the well-tested, string-only parser.
' Takes a formula's text (starting with "="), returns an ordered, de-duplicated list of
' clsRefToken, each with only its STRUCTURAL fields filled in (Kind/SheetName/Address/...).
' No workbook/COM access happens here - see ResolveToken for turning these into real Ranges.
' -------------------------------------------------------------------------------------

Public Function TokenizeFormula(ByVal formulaText As String) As Collection
    Dim result As New Collection
    If Len(formulaText) = 0 Then GoTo Done
    If Left$(formulaText, 1) <> "=" Then GoTo Done

    InitRegexes
    Dim masked As String
    masked = MaskStringLiterals(formulaText)

    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")

    ' --- Pass 1: plain / qualified / named / table references ---
    Dim matches As Object, m As Object
    Set matches = g_ReMain.Execute(masked)

    For Each m In matches
        Dim boundaryTxt As String, extTxt As String, sq As String, su As String, tgt As String
        boundaryTxt = CStr(m.SubMatches(0))
        extTxt = NzStr(m.SubMatches(1))
        sq = NzStr(m.SubMatches(2))
        su = NzStr(m.SubMatches(3))
        tgt = CStr(m.SubMatches(4))

        Dim fullStart As Long, fullLen As Long
        fullStart = m.FirstIndex + Len(boundaryTxt) + 1   ' 1-based start of the real token
        fullLen = m.Length - Len(boundaryTxt)

        Dim tok As clsRefToken
        Set tok = New clsRefToken
        tok.RawOrder = fullStart
        tok.DisplayText = Mid$(formulaText, fullStart, fullLen)

        Dim sheetPart As String
        If Len(sq) > 0 Then
            sheetPart = Replace(sq, "''", "'")
        Else
            sheetPart = su
        End If

        ' When a sheet name needs quoting AND the reference is external, Excel puts the
        ' external-book bracket *inside* the quotes, e.g. '[Book1.xlsx]Sheet1'!A1 - split
        ' it back out here so ExternalBook is always populated consistently either way.
        If Len(sheetPart) > 0 And Left$(sheetPart, 1) = "[" Then
            Dim closeBr As Long
            closeBr = InStr(sheetPart, "]")
            If closeBr > 0 Then
                extTxt = Left$(sheetPart, closeBr)
                sheetPart = Mid$(sheetPart, closeBr + 1)
            End If
        End If

        If InStr(sheetPart, ":") > 0 Then
            Dim sp() As String
            sp = Split(sheetPart, ":")
            tok.SheetName = sp(0)
            tok.SheetName2 = sp(1)
        Else
            tok.SheetName = sheetPart
            tok.SheetName2 = ""
        End If

        If Len(extTxt) > 0 Then
            tok.IsExternal = True
            tok.ExternalBook = extTxt
        End If

        If Right$(tgt, 1) = "#" Then
            tok.IsSpill = True
            tok.Kind = "CELL"
            tok.Address = Left$(tgt, Len(tgt) - 1)
        ElseIf InStr(tgt, "[") > 0 Then
            tok.IsTable = True
            tok.Kind = "TABLE"
            tok.Address = tgt
        ElseIf g_ReAddrTest.Test(tgt) Then
            tok.Kind = "CELL"
            tok.Address = tgt
        Else
            ' TRUE / FALSE are formula keywords, not references - drop them silently
            If UCase$(tgt) = "TRUE" Or UCase$(tgt) = "FALSE" Then GoTo ContinueLoop
            tok.Kind = "NAME"
            tok.IsNamedRange = True
            tok.NamedRangeText = tgt
        End If

        Dim key As String
        key = BuildDedupeKey(tok)
        If Not seen.Exists(key) Then
            seen.Add key, True
            result.Add tok
        End If
ContinueLoop:
    Next m

    ' --- Pass 2: one DYNAMIC entry per INDIRECT(...)/OFFSET(...)/INDEX(...) call ---
    Dim spans As New Collection
    FindDynamicSpans masked, spans
    Dim spanArr As Variant
    For Each spanArr In spans
        Dim s As Long, e As Long
        s = spanArr(0): e = spanArr(1)
        Dim dtok As clsRefToken
        Set dtok = New clsRefToken
        dtok.RawOrder = s
        dtok.Kind = "DYNAMIC"
        dtok.IsDynamic = True
        dtok.DynamicRaw = Mid$(formulaText, s, e - s + 1)
        dtok.DisplayText = dtok.DynamicRaw
        Dim dkey As String
        dkey = "DYN:" & dtok.DynamicRaw & ":" & s
        If Not seen.Exists(dkey) Then
            seen.Add dkey, True
            result.Add dtok
        End If
    Next spanArr

Done:
    Set TokenizeFormula = SortTokensByOrder(result)
End Function

Private Function NzStr(ByVal v As Variant) As String
    If IsNull(v) Then
        NzStr = ""
    Else
        NzStr = CStr(v)
    End If
End Function

' Finds the full text span of each INDIRECT(...)/OFFSET(...)/INDEX(...) call, including
' nested parentheses, by counting paren depth on the (string-masked) formula text.
Private Sub FindDynamicSpans(ByVal masked As String, ByRef spans As Collection)
    Dim matches As Object, m As Object
    Set matches = g_ReDynStart.Execute(masked)
    For Each m In matches
        Dim boundaryTxt As String
        boundaryTxt = CStr(m.SubMatches(0))
        Dim nameStart As Long
        nameStart = m.FirstIndex + Len(boundaryTxt) + 1   ' 1-based start of the function name

        Dim i As Long, depth As Long, closePos As Long
        depth = 1
        i = m.FirstIndex + m.Length + 1   ' 1-based position right after the "(" just matched
        closePos = 0
        Do While i <= Len(masked)
            Dim ch As String
            ch = Mid$(masked, i, 1)
            If ch = "(" Then
                depth = depth + 1
            ElseIf ch = ")" Then
                depth = depth - 1
                If depth = 0 Then
                    closePos = i
                    Exit Do
                End If
            End If
            i = i + 1
        Loop

        If closePos > 0 Then
            Dim arr(0 To 1) As Long
            arr(0) = nameStart
            arr(1) = closePos
            spans.Add arr
        End If
    Next m
End Sub

Private Function BuildDedupeKey(ByVal tok As clsRefToken) As String
    If tok.IsNamedRange Then
        BuildDedupeKey = "NAME:" & UCase$(tok.SheetName) & "|" & UCase$(tok.NamedRangeText)
    Else
        BuildDedupeKey = "ADDR:" & UCase$(tok.ExternalBook) & "|" & UCase$(tok.SheetName) & _
                          "|" & UCase$(tok.SheetName2) & "|" & UCase$(tok.Address) & _
                          "|" & tok.Kind
    End If
End Function

Private Function SortTokensByOrder(ByVal src As Collection) As Collection
    Dim n As Long
    n = src.Count
    Dim arr() As Object
    If n = 0 Then
        Set SortTokensByOrder = New Collection
        Exit Function
    End If
    ReDim arr(1 To n)
    Dim i As Long
    i = 1
    Dim it As Variant
    For Each it In src
        Set arr(i) = it
        i = i + 1
    Next it

    ' simple insertion sort - token counts per formula are small, clarity over micro-perf
    Dim j As Long
    For i = 2 To n
        Dim cur As Object
        Set cur = arr(i)
        j = i - 1
        Do While j >= 1
            If arr(j).RawOrder <= cur.RawOrder Then Exit Do
            Set arr(j + 1) = arr(j)
            j = j - 1
        Loop
        Set arr(j + 1) = cur
    Next i

    Dim outp As New Collection
    For i = 1 To n
        outp.Add arr(i)
    Next i
    Set SortTokensByOrder = outp
End Function

' -------------------------------------------------------------------------------------
' Address-bounds helpers (pure arithmetic - no COM calls - used by the dependents scan
' to test whether a reference overlaps the target cell without building a Range object).
' -------------------------------------------------------------------------------------

Public Function ColLettersToNum(ByVal s As String) As Long
    Dim i As Long, v As Long
    s = UCase$(s)
    v = 0
    For i = 1 To Len(s)
        v = v * 26 + (Asc(Mid$(s, i, 1)) - Asc("A") + 1)
    Next i
    ColLettersToNum = v
End Function

' type: 1 = full cell (row+col), 2 = column-only, 3 = row-only, 0 = invalid
Private Function ClassifyRef(ByVal s As String, ByRef r As Long, ByRef c As Long) As Long
    If g_ReCellFull.Test(s) Then
        Dim m As Object
        Set m = g_ReCellFull.Execute(s).Item(0)
        c = ColLettersToNum(CStr(m.SubMatches(0)))
        r = CLng(CStr(m.SubMatches(1)))
        ClassifyRef = 1
    ElseIf g_ReColOnly.Test(s) Then
        c = ColLettersToNum(s)
        ClassifyRef = 2
    ElseIf g_ReRowOnly.Test(s) Then
        r = CLng(s)
        ClassifyRef = 3
    Else
        ClassifyRef = 0
    End If
End Function

Public Function ParseAddressBounds(ByVal addr As String, ByRef r1 As Long, ByRef r2 As Long, _
                                    ByRef c1 As Long, ByRef c2 As Long) As Boolean
    InitRegexes
    Dim a As String
    a = Replace(addr, "$", "")
    Dim parts() As String
    parts = Split(a, ":")
    Dim p1 As String, p2 As String
    p1 = parts(0)
    If UBound(parts) >= 1 Then p2 = parts(1) Else p2 = p1

    Dim t1 As Long, t2 As Long, rr1 As Long, cc1 As Long, rr2 As Long, cc2 As Long
    t1 = ClassifyRef(p1, rr1, cc1)
    t2 = ClassifyRef(p2, rr2, cc2)
    If t1 = 0 Or t2 = 0 Then
        ParseAddressBounds = False
        Exit Function
    End If

    Dim r1x As Long, r2x As Long, c1x As Long, c2x As Long
    r1x = IIf(t1 = 2, 1, rr1)
    c1x = IIf(t1 = 3, 1, cc1)
    r2x = IIf(t2 = 2, MAXROWS, rr2)
    c2x = IIf(t2 = 3, MAXCOLS, cc2)

    r1 = IIf(r1x <= r2x, r1x, r2x)
    r2 = IIf(r1x <= r2x, r2x, r1x)
    c1 = IIf(c1x <= c2x, c1x, c2x)
    c2 = IIf(c1x <= c2x, c2x, c1x)
    ParseAddressBounds = True
End Function

' True if the sheet whose tab index is testIndex lies between the two given sheet indexes
' (inclusive), regardless of which one is actually first in tab order.
Public Function IndexBetween(ByVal testIndex As Long, ByVal idxA As Long, ByVal idxB As Long) As Boolean
    Dim lo As Long, hi As Long
    lo = IIf(idxA <= idxB, idxA, idxB)
    hi = IIf(idxA <= idxB, idxB, idxA)
    IndexBetween = (testIndex >= lo And testIndex <= hi)
End Function


' -------------------------------------------------------------------------------------
' ResolveToken - turns a raw (structural) token into an actual Range where possible, and
' fills in the text shown in the popup's Address / Value / Formula columns.
' hostSheet = the sheet the token's formula actually lives on (used when SheetName is "").
' -------------------------------------------------------------------------------------

Public Sub ResolveToken(ByVal tok As clsRefToken, ByVal hostSheet As Worksheet, ByVal hostWorkbook As Workbook)
    On Error GoTo Fail

    Dim targetWb As Workbook
    Set targetWb = hostWorkbook

    If tok.IsExternal Then
        Dim bookName As String
        bookName = Mid$(tok.ExternalBook, 2, Len(tok.ExternalBook) - 2) ' strip [ ]
        Dim wbItem As Workbook, found As Workbook
        For Each wbItem In Application.Workbooks
            If StrComp(wbItem.Name, bookName, vbTextCompare) = 0 Then
                Set found = wbItem
                Exit For
            End If
        Next wbItem
        If found Is Nothing Then
            tok.ExternalOpen = False
            tok.Note = "external workbook not open"
            tok.DisplayAddress = tok.ExternalBook & IIf(Len(tok.SheetName) > 0, tok.SheetName & "!", "") & tok.Address
            tok.DisplayValue = "(not open)"
            tok.DisplayFormula = ""
            tok.Resolved = True
            Exit Sub
        End If
        tok.ExternalOpen = True
        Set targetWb = found
    End If

    Dim sheet1 As Worksheet
    If Len(tok.SheetName) = 0 Then
        Set sheet1 = hostSheet
    Else
        On Error Resume Next
        Set sheet1 = targetWb.Worksheets(tok.SheetName)
        On Error GoTo Fail
        If sheet1 Is Nothing Then
            tok.Note = "sheet not found: " & tok.SheetName
            tok.DisplayAddress = tok.SheetName & "!" & tok.Address
            tok.DisplayValue = "(sheet not found)"
            tok.Resolved = True
            Exit Sub
        End If
    End If

    Dim rng As Range

    Select Case tok.Kind
        Case "NAME"
            Dim nm As Name
            Set nm = Nothing
            On Error Resume Next
            If Len(tok.SheetName) > 0 Then Set nm = sheet1.Names(tok.NamedRangeText)
            If nm Is Nothing Then Set nm = targetWb.Names(tok.NamedRangeText)
            On Error GoTo Fail
            If nm Is Nothing Then
                tok.Note = "name not found"
                tok.DisplayAddress = tok.NamedRangeText & " (not found)"
                tok.DisplayValue = ""
                tok.Resolved = True
                Exit Sub
            End If
            On Error Resume Next
            Set rng = nm.RefersToRange
            On Error GoTo Fail
            If rng Is Nothing Then
                tok.Note = "name does not refer to a range"
                tok.DisplayAddress = tok.NamedRangeText & " = " & nm.RefersTo
                tok.DisplayValue = ""
                tok.Resolved = True
                Exit Sub
            End If
            Set sheet1 = rng.Worksheet

        Case "TABLE"
            On Error Resume Next
            Set rng = Application.Evaluate(tok.Address)
            On Error GoTo Fail
            If rng Is Nothing Then
                tok.Note = "could not resolve table reference"
                tok.DisplayAddress = tok.Address
                tok.DisplayValue = "(unresolved)"
                tok.Resolved = True
                Exit Sub
            End If
            Set sheet1 = rng.Worksheet

        Case "DYNAMIC"
            On Error Resume Next
            Set rng = hostSheet.Evaluate(tok.DynamicRaw)
            On Error GoTo Fail
            If rng Is Nothing Then
                tok.Note = "dynamic reference"
                tok.DisplayAddress = "(unresolved)"
                tok.DisplayValue = ""
                tok.DisplayFormula = tok.DynamicRaw
                tok.Resolved = True
                Exit Sub
            End If
            Set sheet1 = rng.Worksheet

        Case Else ' "CELL"
            On Error Resume Next
            Set rng = sheet1.Range(tok.Address)
            On Error GoTo Fail
            If rng Is Nothing Then
                tok.Note = "invalid address"
                tok.DisplayAddress = tok.Address
                tok.DisplayValue = "(invalid)"
                tok.Resolved = True
                Exit Sub
            End If
            If tok.IsSpill Then
                ' expand the anchor cell to the actual spilled range, when Excel exposes it
                On Error Resume Next
                If rng.HasSpill Then Set rng = rng.SpillingToRange
                On Error GoTo Fail
            End If
    End Select

    Set tok.TargetRange = rng

    Dim addrPrefix As String
    addrPrefix = ""
    If tok.IsExternal Then addrPrefix = tok.ExternalBook
    If sheet1.Name <> hostSheet.Name Or tok.IsExternal Then
        addrPrefix = addrPrefix & sheet1.Name
        If Len(tok.SheetName2) > 0 Then addrPrefix = addrPrefix & ":" & tok.SheetName2
        addrPrefix = addrPrefix & "!"
    End If

    If tok.Kind = "NAME" Then
        tok.DisplayAddress = tok.NamedRangeText & "  (" & addrPrefix & rng.Address(False, False) & ")"
    ElseIf tok.Kind = "DYNAMIC" Then
        tok.DisplayAddress = addrPrefix & rng.Address(False, False) & "  [dynamic]"
        tok.DisplayFormula = tok.DynamicRaw
    Else
        tok.DisplayAddress = addrPrefix & rng.Address(False, False)
    End If

    tok.DisplayValue = rng.Cells(1, 1).Text
    If rng.Cells.Count > 1 Then tok.DisplayValue = tok.DisplayValue & "  " & ChrW(8230) ' ellipsis
    If tok.Kind <> "DYNAMIC" Then tok.DisplayFormula = rng.Cells(1, 1).Formula

    tok.Resolved = True
    Exit Sub

Fail:
    tok.Note = "error: " & Err.Description
    tok.DisplayAddress = tok.Address
    tok.DisplayValue = "(error)"
    tok.Resolved = True
End Sub

' -------------------------------------------------------------------------------------
' BuildPrecedentRows - tokenizes the active cell's formula and resolves every token.
' Row 1 is always the original cell itself.
' -------------------------------------------------------------------------------------

Public Function BuildPrecedentRows(ByVal cell As Range) As Collection
    InitRegexes
    Dim rows As New Collection

    Dim selfTok As clsRefToken
    Set selfTok = New clsRefToken
    selfTok.Kind = "SELF"
    Set selfTok.TargetRange = cell
    selfTok.DisplayAddress = cell.Worksheet.Name & "!" & cell.Address(False, False)
    selfTok.DisplayValue = cell.Text
    selfTok.DisplayFormula = cell.Formula
    selfTok.Resolved = True
    rows.Add selfTok

    If cell.HasFormula Then
        Dim toks As Collection
        Set toks = TokenizeFormula(cell.Formula)
        Dim t As clsRefToken
        For Each t In toks
            ResolveToken t, cell.Worksheet, cell.Worksheet.Parent
            rows.Add t
        Next t
    End If

    Set BuildPrecedentRows = rows
    ReleaseRegexes
End Function

' -------------------------------------------------------------------------------------
' BuildDependentRows - scans every formula cell in the workbook (active sheet first, then
' tab order; hidden sheets included) and keeps the ones that reference the target cell.
' Formulas are bulk-read one sheet at a time (one COM call per sheet) and tokenized/tested
' entirely in memory, which is what keeps this fast on large models.
' -------------------------------------------------------------------------------------

Public Function BuildDependentRows(ByVal cell As Range) As Collection
    InitRegexes
    Dim rows As New Collection

    Dim selfTok As clsRefToken
    Set selfTok = New clsRefToken
    selfTok.Kind = "SELF"
    Set selfTok.TargetRange = cell
    selfTok.DisplayAddress = cell.Worksheet.Name & "!" & cell.Address(False, False)
    selfTok.DisplayValue = cell.Text
    selfTok.DisplayFormula = cell.Formula
    selfTok.Resolved = True
    rows.Add selfTok

    Dim targetSheetName As String, targetRow As Long, targetCol As Long, targetSheetIndex As Long
    targetSheetName = cell.Worksheet.Name
    targetRow = cell.Row
    targetCol = cell.Column
    targetSheetIndex = cell.Worksheet.Index

    Dim wb As Workbook
    Set wb = cell.Worksheet.Parent

    Dim orderedSheets As New Collection
    orderedSheets.Add cell.Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If ws.Name <> cell.Worksheet.Name Then orderedSheets.Add ws
    Next ws

    Dim wasScreenUpdating As Boolean, wasEnableEvents As Boolean
    wasScreenUpdating = Application.ScreenUpdating
    wasEnableEvents = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo Cleanup

    For Each ws In orderedSheets
        Dim used As Range
        Set used = ws.UsedRange
        If used.Cells.CountLarge > 0 Then
            Dim arr As Variant
            If used.Cells.CountLarge = 1 Then
                ReDim arr(1 To 1, 1 To 1)
                arr(1, 1) = used.Cells(1, 1).Formula
            Else
                arr = used.Formula
            End If
            Dim nR As Long, nC As Long
            nR = UBound(arr, 1)
            nC = UBound(arr, 2)
            Dim baseRow As Long, baseCol As Long
            baseRow = used.Row
            baseCol = used.Column

            Dim r As Long, c As Long
            For r = 1 To nR
                For c = 1 To nC
                    Dim ftxt As String
                    ftxt = CStr(arr(r, c))
                    If Len(ftxt) > 0 Then
                        If Left$(ftxt, 1) = "=" Then
                            Dim hitToks As Collection
                            Set hitToks = TokenizeFormula(ftxt)
                            Dim hitToken As clsRefToken
                            Set hitToken = Nothing
                            If TokensHitTarget(hitToks, ws, targetSheetName, targetSheetIndex, targetRow, targetCol, wb, hitToken) Then
                                Dim depCell As Range
                                Set depCell = ws.Cells(baseRow + r - 1, baseCol + c - 1)
                                ' skip the target cell referencing itself (circular formulas)
                                If Not (ws.Name = targetSheetName And depCell.Row = targetRow And depCell.Column = targetCol) Then
                                    Dim dtok As clsRefToken
                                    Set dtok = New clsRefToken
                                    dtok.Kind = "DEPENDENT"
                                    dtok.Resolved = True
                                    Set dtok.TargetRange = depCell
                                    dtok.DisplayAddress = ws.Name & "!" & depCell.Address(False, False)
                                    If ws.Visible <> xlSheetVisible Then dtok.DisplayAddress = dtok.DisplayAddress & "  [hidden]"
                                    dtok.DisplayValue = depCell.Text
                                    dtok.DisplayFormula = ftxt
                                    ' RawOrder/DisplayText: position of the matching reference within
                                    ' THIS dependent's own formula (ftxt) - lets the popup highlight it,
                                    ' same mechanism BuildPrecedentRows already uses against the original formula.
                                    If Not hitToken Is Nothing Then
                                        dtok.RawOrder = hitToken.RawOrder
                                        dtok.DisplayText = hitToken.DisplayText
                                    End If
                                    rows.Add dtok
                                End If
                            End If
                        End If
                    End If
                Next c
            Next r
        End If
    Next ws

Cleanup:
    Application.ScreenUpdating = wasScreenUpdating
    Application.EnableEvents = wasEnableEvents
    If Err.Number <> 0 Then
        Dim en As Long, ed As String
        en = Err.Number: ed = Err.Description
        ReleaseRegexes
        Err.Raise en, , ed
    End If

    Set BuildDependentRows = rows
    ReleaseRegexes
End Function

' ByRef hitToken returns the specific token that matched (its RawOrder/DisplayText are
' positions within THIS formula's own text) so the caller can later highlight exactly
' where in the dependent's own formula the reference to the target cell sits.
Private Function TokensHitTarget(ByVal toks As Collection, ByVal formulaSheet As Worksheet, _
                                  ByVal targetSheetName As String, ByVal targetSheetIndex As Long, _
                                  ByVal targetRow As Long, ByVal targetCol As Long, ByVal wb As Workbook, _
                                  ByRef hitToken As clsRefToken) As Boolean
    Dim t As clsRefToken
    For Each t In toks
        If t.IsExternal Then
            ' an external-pointing token can never resolve back into this workbook - skip
        ElseIf t.Kind = "NAME" Or t.Kind = "TABLE" Or t.Kind = "DYNAMIC" Then
            ' rare paths - resolve properly via COM/Evaluate even though it costs a call
            ResolveToken t, formulaSheet, wb
            If Not t.TargetRange Is Nothing Then
                If StrComp(t.TargetRange.Worksheet.Name, targetSheetName, vbTextCompare) = 0 Then
                    If targetRow >= t.TargetRange.Row And targetRow <= t.TargetRange.Row + t.TargetRange.rows.Count - 1 _
                       And targetCol >= t.TargetRange.Column And targetCol <= t.TargetRange.Column + t.TargetRange.Columns.Count - 1 Then
                        TokensHitTarget = True
                        Set hitToken = t
                        Exit Function
                    End If
                End If
            End If
        Else
            Dim sheetMatches As Boolean
            If Len(t.SheetName) = 0 Then
                sheetMatches = (StrComp(formulaSheet.Name, targetSheetName, vbTextCompare) = 0)
            ElseIf Len(t.SheetName2) > 0 Then
                Dim idxA As Long, idxB As Long
                idxA = 0: idxB = 0
                On Error Resume Next
                idxA = wb.Worksheets(t.SheetName).Index
                idxB = wb.Worksheets(t.SheetName2).Index
                On Error GoTo 0
                sheetMatches = (idxA > 0 And idxB > 0 And IndexBetween(targetSheetIndex, idxA, idxB))
            Else
                sheetMatches = (StrComp(t.SheetName, targetSheetName, vbTextCompare) = 0)
            End If

            If sheetMatches Then
                Dim r1 As Long, r2 As Long, c1 As Long, c2 As Long
                If ParseAddressBounds(t.Address, r1, r2, c1, c2) Then
                    If targetRow >= r1 And targetRow <= r2 And targetCol >= c1 And targetCol <= c2 Then
                        TokensHitTarget = True
                        Set hitToken = t
                        Exit Function
                    End If
                End If
            End If
        End If
    Next t
End Function

' -------------------------------------------------------------------------------------
' Hotkey entry points - bound to Ctrl+Shift+[ / Ctrl+Shift+] in Module1.Auto_Open.
' A single frmTrace instance is kept alive and reused across presses so the popup doesn't
' pile up new windows; Esc/Enter just Hide it, so it is ready to repopulate instantly.
' -------------------------------------------------------------------------------------

Public Sub TracePrecedentsHotkey()
    ShowTraceForm "Precedents"
End Sub

Public Sub TraceDependentsHotkey()
    ShowTraceForm "Dependents"
End Sub

Private Sub ShowTraceForm(ByVal mode As String)
    If TypeName(Selection) <> "Range" Then Exit Sub
    Dim cell As Range
    Set cell = ActiveCell

    On Error GoTo Handler
    If g_Form Is Nothing Then Set g_Form = New frmTrace
    g_Form.ShowTrace mode, cell
    Exit Sub

Handler:
    Set g_Form = Nothing
    MsgBox "Trace tool error: " & Err.Description, vbExclamation, "Trace " & mode
End Sub


