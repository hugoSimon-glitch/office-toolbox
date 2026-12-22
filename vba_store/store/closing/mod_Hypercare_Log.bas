Attribute VB_Name = "mod_Hypercare_Log"
' @Title: Hypercare 問題登記與每日摘要
' @Covers: n300_vba_116
' @Summary: 上線後記錄問題、影響用戶同回應時間，按日產生新增、解決同未解決摘要。
' @Category: closing
' @App: Excel
' @Macro: Log_Hypercare_Issue / Mark_First_Response / Mark_Issue_Solved / Hypercare_Summary
' @Tags: UAT, 匯報與簽收
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' After go-live: Log_Hypercare_Issue records a problem. Select its row
' and run Mark_First_Response or Mark_Issue_Solved to stamp the time.
' Hypercare_Summary makes a table by day: new, solved, still open at
' the end of the day, and average hours to first response.
'==============================================================

' ---- Settings ----
Private Const SHEET_LOG As String = "Hypercare"
Private Const SUMMARY_DAYS As Long = 14

Private Const MOD_NAME As String = "mod_Hypercare_Log"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Log_Hypercare_Issue()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Log_Hypercare_Issue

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

Private Sub Run_Log_Hypercare_Issue()
    Dim ws As Worksheet, r As Long, m As String, t As String, u As String, s As String, o As String, no As String
    m = Ask("Module:")
    t = Ask("What is the problem?")
    If Len(t) = 0 Then Fail "A description is needed."
    u = Ask("How many users are affected?", "1")
    If Not IsNumeric(u) Then Fail "Please type a number of users. Nothing was saved."
    s = Ask("Severity (Critical, High, Medium, Low):", "Medium")
    o = Ask("Owner:")
    Set ws = GetSh(SHEET_LOG, "Issue ID,Reported On,Module,Problem,Affected Users,Severity,Owner,First Response,Solved On,Status")
    no = NextId(ws, 1, "HC-", 3)
    r = LastRow(ws) + 1
    PutRow ws, r, no, Now, m, t, CLng(u), s, o, Empty, Empty, "New"
    ws.Range("B:B,H:I").NumberFormat = "yyyy-mm-dd hh:mm"
    ws.Range("B:B,H:I").ColumnWidth = 17
    ws.Columns(4).ColumnWidth = 50
    Say no & " is recorded."
End Sub

Public Sub Mark_First_Response()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Mark_First_Response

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

Private Sub Run_Mark_First_Response()
    Stamp 8, "In Progress"
End Sub

Public Sub Mark_Issue_Solved()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Mark_Issue_Solved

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

Private Sub Run_Mark_Issue_Solved()
    Stamp 9, "Closed"
End Sub

Public Sub Hypercare_Summary()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Hypercare_Summary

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

Private Sub Run_Hypercare_Summary()
    Dim ws As Worksheet, o As Worksheet, r As Long, d As Double, k As Long, a As Long, b As Long, c As Long, h As Double, hn As Long, t As Double
    Set ws = Sh(SHEET_LOG)
    Set o = NewSh("Hypercare Summary")
    Head o, "Day,New,Solved,Open At End Of Day,Avg Hours To Response"
    k = 1
    For d = CDbl(Date) To CDbl(Date) - SUMMARY_DAYS + 1 Step -1
        a = 0
        b = 0
        c = 0
        h = 0
        hn = 0
        For r = 2 To LastRow(ws)
            t = Num(ws.Cells(r, 2).Value2)
            If t > 0 And t < d + 1 Then
                If Int(t) = d Then
                    a = a + 1
                    If Num(ws.Cells(r, 8).Value2) > 0 Then
                        h = h + (Num(ws.Cells(r, 8).Value2) - t) * 24
                        hn = hn + 1
                    End If
                End If
                If Int(Num(ws.Cells(r, 9).Value2)) = d Then b = b + 1
                If Num(ws.Cells(r, 9).Value2) = 0 Or Num(ws.Cells(r, 9).Value2) >= d + 1 Then c = c + 1
            End If
        Next r
        k = k + 1
        PutRow o, k, CDate(d), a, b, c, IIf(hn > 0, Round(h / IIf(hn = 0, 1, hn), 1), "")
    Next d
    o.Columns(1).NumberFormat = "yyyy-mm-dd"
    o.Columns.AutoFit
    Say "Today: " & o.Cells(2, 2).Value & " new, " & o.Cells(2, 3).Value & " solved, " & o.Cells(2, 4).Value & " still open."
End Sub

Private Sub Stamp(ByVal c As Long, ByVal st As String)
    Dim ws As Worksheet, r As Variant, n As Long
    Set ws = Sh(SHEET_LOG)
    For Each r In SelRows(ws)
        If Len(Txt(ws.Cells(r, c).Value)) = 0 Then
            ws.Cells(r, c).Value = Now
            If Not (c = 8 And IsClosed(ws.Cells(r, 10).Value)) Then ws.Cells(r, 10).Value = st
            If c = 9 And Len(Txt(ws.Cells(r, 8).Value)) = 0 Then ws.Cells(r, 8).Value = Now
            n = n + 1
        End If
    Next r
    Say n & " issue(s) updated."
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function Ask(ByVal msg As String, Optional ByVal def As String = "") As String
    ' Cancel stops the macro quietly
    Dim s As String
    s = InputBox(msg, MOD_NAME, def)
    If StrPtr(s) = 0 Then Fail ""
    Ask = Trim$(s)
End Function

Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim$(CStr(v))
End Function

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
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

Private Function NextId(ByVal ws As Worksheet, ByVal c As Long, ByVal prefix As String, Optional ByVal digits As Long = 3) As String
    ' Highest number already used with this prefix, plus one
    Dim r As Long, s As String, m As Double
    For r = 2 To LastRow(ws)
        s = Txt(ws.Cells(r, c).Value)
        If StrComp(Left$(s, Len(prefix)), prefix, vbTextCompare) = 0 Then
            s = Mid$(s, Len(prefix) + 1)
            If Len(s) > 0 And Len(s) < 10 And Not s Like "*[!0-9]*" Then
                If CDbl(s) > m Then m = CDbl(s)
            End If
        End If
    Next r
    NextId = prefix & Format$(m + 1, String$(digits, "0"))
End Function

Private Function IsClosed(ByVal v As Variant) As Boolean
    Select Case LCase$(Txt(v))
        Case "closed", "done", "completed", "complete", "resolved", "cancelled", "canceled", "rejected", ChrW(&H5DF2) & ChrW(&H95DC) & ChrW(&H9589), ChrW(&H95DC) & ChrW(&H9589), ChrW(&H5B8C) & ChrW(&H6210)
            IsClosed = True
    End Select
End Function
