Attribute VB_Name = "mod_Meeting_Drafts"
' @Title: Outlook 會議邀請由 Excel 建立草稿
' @Covers: n300_vba_149
' @Summary: 由會議表建立日期、時間、地點同議程草稿，逐個顯示俾用戶檢查，唔會自動寄出。
' @Category: export
' @App: Excel + Outlook
' @Macro: Draft_Meetings
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Makes one Outlook meeting draft per line of the Meetings sheet:
' Subject, Date, Start, Minutes, Location, Attendees (separate with ;),
' Agenda, State. Drafts are saved and shown one by one for you to check.
' This macro has no send command. Lines already done are skipped.
'==============================================================

' ---- Settings ----
Private Const SHEET_M As String = "Meetings"

Private Const MOD_NAME As String = "mod_Meeting_Drafts"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Draft_Meetings()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Draft_Meetings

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

Private Sub Run_Draft_Meetings()
    Dim ws As Worksheet, r As Long, m As Object, x As Variant, n As Long, bad As String, t As Double, ol As Object, cS As Long, w_ As String, todo As Collection
    If Not HasSh(SHEET_M) Then
        Set ws = GetSh(SHEET_M, "Subject,Date,Start,Minutes,Location,Attendees,Agenda,State")
        ws.Columns(2).NumberFormat = "yyyy-mm-dd"
        ws.Columns(3).NumberFormat = "hh:mm"
        ws.Columns.ColumnWidth = 18
        ws.Range("F:G").ColumnWidth = 45
        Fail "The sheet is ready. Fill in the meetings, then run again."
    End If
    Set ws = Sh(SHEET_M)
    cS = AddCol(ws, "State")
    Set todo = New Collection
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, Col(ws, "Subject")).Value)) > 0 And Len(Txt(ws.Cells(r, cS).Value)) = 0 Then
            w_ = ""
            If Not IsDate(ws.Cells(r, Col(ws, "Date")).Value) Then w_ = "date"
            If Clock(ws.Cells(r, Col(ws, "Start")).Value) < 0 Then w_ = w_ & " start time"
            If Num(ws.Cells(r, Col(ws, "Minutes")).Value) <= 0 Then w_ = w_ & " minutes"
            If Len(w_) = 0 Then
                If CDbl(CDate(ws.Cells(r, Col(ws, "Date")).Value)) + 1 < CDbl(Now) Then w_ = "date is in the past"
            End If
            If Len(w_) > 0 Then bad = bad & vbCrLf & "  Row " & r & ": check " & Trim$(w_) Else todo.Add r
        End If
    Next r
    If todo.Count > 0 Then
        If Not Yes("Make " & todo.Count & " meeting draft(s) in Outlook? Nothing will be sent.") Then Exit Sub
        Set ol = OutlookApp()
        For Each x In todo
            r = x
            Set m = ol.CreateItem(1)
            m.MeetingStatus = 1
            m.Subject = Txt(ws.Cells(r, Col(ws, "Subject")).Value)
            t = Int(CDbl(CDate(ws.Cells(r, Col(ws, "Date")).Value))) + Clock(ws.Cells(r, Col(ws, "Start")).Value)
            m.Start = CDate(t)
            m.Duration = CLng(Num(ws.Cells(r, Col(ws, "Minutes")).Value))
            m.Location = Txt(Cel(ws, r, Col(ws, "Location", False)))
            m.Body = Replace(Txt(Cel(ws, r, Col(ws, "Agenda", False))), vbLf, vbCrLf)
            Dim p As Variant
            For Each p In Split(Txt(Cel(ws, r, Col(ws, "Attendees", False))), ";")
                If Len(Trim$(p)) > 0 Then m.Recipients.Add Trim$(p)
            Next p
            m.Save
            m.Display
            ws.Cells(r, cS).Value = "Draft " & Format$(Now, "yyyy-mm-dd hh:nn")
            n = n + 1
        Next x
    End If
    Say n & " meeting draft(s) made. Check each one and press Send yourself." & IIf(Len(bad) > 0, vbCrLf & "Not made:" & bad, "")
End Sub

Private Function Clock(ByVal v As Variant) As Double
    ' Time of day as a fraction; -1 when it is not a time
    Clock = -1
    If IsEmpty(v) Or IsError(v) Then Exit Function
    If IsNumeric(v) Or VarType(v) = vbDate Then
        If CDbl(v) >= 0 Then Clock = CDbl(v) - Int(CDbl(v))
    ElseIf IsDate(v) Then
        Clock = CDbl(CDate(v)) - Int(CDbl(CDate(v)))
    End If
End Function

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function Yes(ByVal msg As String) As Boolean
    Yes = (MsgBox(msg, vbYesNo + vbQuestion, MOD_NAME) = vbYes)
End Function

Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim$(CStr(v))
End Function

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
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

Private Function AddCol(ByVal ws As Worksheet, ByVal head As String) As Long
    ' Like Col, but adds the header at the right when it is missing
    AddCol = Col(ws, head, False)
    If AddCol = 0 Then
        AddCol = LastCol(ws)
        If Len(Txt(ws.Cells(1, AddCol).Value)) > 0 Then AddCol = AddCol + 1
        ws.Cells(1, AddCol).Value = head
        ws.Cells(1, AddCol).Font.Bold = True
    End If
End Function

Private Function Cel(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    ' Cell value, or empty when the optional column is missing
    If c > 0 Then Cel = ws.Cells(r, c).Value
    If IsError(Cel) Then Cel = Empty
End Function

Private Function OutlookApp() As Object
    On Error Resume Next
    Set OutlookApp = CreateObject("Outlook.Application")
    On Error GoTo 0
    If OutlookApp Is Nothing Then Fail "Outlook (desktop version) could not be started."
End Function
