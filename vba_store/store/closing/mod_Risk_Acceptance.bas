Attribute VB_Name = "mod_Risk_Acceptance"
' @Title: 未關閉缺陷接受風險表
' @Covers: n300_vba_113
' @Summary: 為延後缺陷產生影響、臨時處理、負責人、修復日期同接受人欄位。
' @Category: closing
' @App: Excel
' @Macro: Add_To_Risk_Acceptance / Check_Risk_Acceptance
' @Tags: UAT, 匯報與簽收
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select deferred defects on the Defects sheet and run: they are added
' to the Risk Acceptance sheet with columns for impact, workaround,
' owner, fix date and the person who accepts the risk.
' Check_Risk_Acceptance shows which ones are incomplete or overdue.
'==============================================================

' ---- Settings ----
Private Const SHEET_DEFECTS As String = "Defects"
Private Const SHEET_RISK As String = "Risk Acceptance"

Private Const MOD_NAME As String = "mod_Risk_Acceptance"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Add_To_Risk_Acceptance()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Add_To_Risk_Acceptance

CleanExit:
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    If Err.Number = USER_STOP Then
        If Len(Err.Description) > 0 Then MsgBox Err.Description, vbExclamation, MOD_NAME
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, MOD_NAME
    End If
    Resume CleanExit
End Sub

Private Sub Run_Add_To_Risk_Acceptance()
    Dim ws As Worksheet, o As Worksheet, rows_ As Collection, have As Object, r As Variant, i As Long, k As Long, n As Long, skip As Long, id As String
    Set ws = Sh(SHEET_DEFECTS)
    Set rows_ = SelRows(ws)
    Set o = GetSh(SHEET_RISK, "Defect ID,Title,Severity,Impact,Workaround,Owner,Fix By,Accepted By,Accepted On,State")
    Set have = Dict()
    For i = 2 To LastRow(o)
        have(Txt(o.Cells(i, 1).Value)) = 1
    Next i
    k = LastRow(o)
    For Each r In rows_
        id = Txt(ws.Cells(r, Col(ws, "Defect ID")).Value)
        If Len(id) = 0 Or have.Exists(id) Or IsClosed(ws.Cells(r, Col(ws, "Status")).Value) Then
            skip = skip + 1
        Else
            k = k + 1
            PutRow o, k, id, Cel(ws, r, Col(ws, "Title", False)), Cel(ws, r, Col(ws, "Severity", False)), "", "", Cel(ws, r, Col(ws, "Owner", False)), Cel(ws, r, Col(ws, "Due", False))
            o.Cells(k, 4).Resize(1, 6).Interior.Color = 13431551
            have(id) = 1
            n = n + 1
        End If
    Next r
    o.Range("G:G,I:I").NumberFormat = "yyyy-mm-dd"
    o.Range("A:C,F:J").ColumnWidth = 16
    o.Range("D:E").ColumnWidth = 45
    o.Range("D:E").WrapText = True
    Say n & " defect(s) added, " & skip & " skipped (closed or already listed)."
End Sub

Public Sub Check_Risk_Acceptance()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Risk_Acceptance

CleanExit:
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    If Err.Number = USER_STOP Then
        If Len(Err.Description) > 0 Then MsgBox Err.Description, vbExclamation, MOD_NAME
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, MOD_NAME
    End If
    Resume CleanExit
End Sub

Private Sub Run_Check_Risk_Acceptance()
    Dim o As Worksheet, r As Long, c As Variant, s As String, n As Long, bad As Long
    Set o = Sh(SHEET_RISK)
    For r = 2 To LastRow(o)
        If Len(Txt(o.Cells(r, 1).Value)) > 0 Then
            n = n + 1
            s = ""
            For Each c In Array("Impact", "Workaround", "Owner", "Fix By", "Accepted By", "Accepted On")
                If Len(Txt(o.Cells(r, Col(o, c)).Value)) = 0 Then s = s & ", " & c
            Next c
            If Len(s) > 0 Then
                s = "Missing: " & Mid$(s, 3)
            ElseIf Not IsDate(o.Cells(r, Col(o, "Fix By")).Value) Then
                s = "Fix By is not a date"
            ElseIf o.Cells(r, Col(o, "Fix By")).Value < Date Then
                s = "Fix date has passed"
            Else
                s = "Accepted"
            End If
            o.Cells(r, Col(o, "State")).Value = s
            o.Cells(r, Col(o, "State")).Interior.Color = IIf(s = "Accepted", 13561798, 13551615)
            If s <> "Accepted" Then bad = bad + 1
        End If
    Next r
    Say n & " deferred defect(s), " & bad & " not fully accepted."
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim$(CStr(v))
End Function

Private Function Dict() As Object
    Set Dict = CreateObject("Scripting.Dictionary")
    Dict.CompareMode = vbTextCompare
End Function

Private Function HasSh(ByVal shName As String) As Boolean
    Dim w As Worksheet
    For Each w In ActiveWorkbook.Worksheets
        If StrComp(w.Name, shName, vbTextCompare) = 0 Then HasSh = True
    Next w
End Function

Private Function Sh(ByVal shName As String) As Worksheet
    If Not HasSh(shName) Then Fail "Sheet """ & shName & """ was not found. Change the name under Settings if yours is different."
    Set Sh = ActiveWorkbook.Worksheets(shName)
End Function

Private Function NewSh(ByVal shName As String) As Worksheet
    ' Always a new sheet: an existing one is never overwritten
    Dim k As Long, s As String
    s = Left$(shName, 31)
    k = 1
    Do While HasSh(s)
        k = k + 1
        s = Left$(shName, 26) & " (" & k & ")"
    Loop
    Set NewSh = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Sheets(ActiveWorkbook.Sheets.Count))
    NewSh.Name = s
End Function

Private Function GetSh(ByVal shName As String, ByVal heads As String) As Worksheet
    ' The existing sheet, or a new one with these headers
    If HasSh(shName) Then
        Set GetSh = ActiveWorkbook.Worksheets(shName)
    Else
        Set GetSh = NewSh(shName)
        Head GetSh, heads
    End If
End Function

Private Sub Head(ByVal ws As Worksheet, ByVal heads As String, Optional ByVal r As Long = 1)
    Dim a As Variant, i As Long
    a = Split(heads, ",")
    For i = 0 To UBound(a)
        ws.Cells(r, i + 1).Value = Trim$(a(i))
    Next i
    With ws.Cells(r, 1).Resize(1, UBound(a) + 1)
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = 7884319
        .VerticalAlignment = xlCenter
    End With
End Sub

Private Sub PutRow(ByVal ws As Worksheet, ByVal r As Long, ParamArray v() As Variant)
    ' Text that looks like a number, date or formula stays text
    Dim i As Long, x As Variant
    For i = 0 To UBound(v)
        x = v(i)
        If VarType(x) = vbString Then
            If Len(x) > 0 Then
                If IsNumeric(x) Or IsDate(x) Or InStr("=+-@'", Left$(x, 1)) > 0 Then x = "'" & x
            End If
        End If
        If Not IsEmpty(x) And Not IsNull(x) Then ws.Cells(r, i + 1).Value = x
    Next i
End Sub

Private Function LastRow(ByVal ws As Worksheet) As Long
    Dim c As Range
    Set c = ws.Cells.Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious)
    LastRow = 1
    If Not c Is Nothing Then LastRow = c.Row
End Function

Private Function LastCol(ByVal ws As Worksheet) As Long
    ' Counts hidden columns too, which End(xlToLeft) would skip
    Dim c As Range
    Set c = ws.Rows(1).Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByColumns, xlPrevious)
    LastCol = 1
    If Not c Is Nothing Then LastCol = c.Column
End Function

Private Function Col(ByVal ws As Worksheet, ByVal head As String, Optional ByVal must As Boolean = True) As Long
    ' Column number of a header in row 1 (0 when it is optional and missing)
    Dim c As Long
    For c = 1 To LastCol(ws)
        If StrComp(Txt(ws.Cells(1, c).Value), head, vbTextCompare) = 0 Then
            Col = c
            Exit Function
        End If
    Next c
    If must Then Fail "Sheet """ & ws.Name & """ has no column named """ & head & """ in row 1."
End Function

Private Function Cel(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    ' Cell value, or empty when the optional column is missing
    If c > 0 Then Cel = ws.Cells(r, c).Value
    If IsError(Cel) Then Cel = Empty
End Function

Private Function SelRows(ByVal ws As Worksheet) As Collection
    ' Visible data rows covered by the selection on this sheet
    Dim a As Range, r As Long, n As Long, seen As Object
    Set SelRows = New Collection
    If TypeName(Selection) <> "Range" Then Fail "Select one or more rows on sheet """ & ws.Name & """ first."
    If Not Selection.Worksheet Is ws Then Fail "Go to sheet """ & ws.Name & """ and select the rows first."
    Set seen = Dict()
    n = LastRow(ws)
    For Each a In Selection.Areas
        For r = a.Row To WorksheetFunction.Min(a.Row + a.Rows.Count - 1, n)
            If r > 1 And Not seen.Exists(r) Then
                If Not ws.Rows(r).Hidden Then SelRows.Add r
                seen(r) = 1
            End If
        Next r
    Next a
    If SelRows.Count = 0 Then Fail "No data row is selected on sheet """ & ws.Name & """."
End Function

Private Function IsClosed(ByVal v As Variant) As Boolean
    Select Case LCase$(Txt(v))
        Case "closed", "done", "completed", "complete", "resolved", "cancelled", "canceled", "rejected", ChrW(&H5DF2) & ChrW(&H95DC) & ChrW(&H9589), ChrW(&H95DC) & ChrW(&H9589), ChrW(&H5B8C) & ChrW(&H6210)
            IsClosed = True
    End Select
End Function
