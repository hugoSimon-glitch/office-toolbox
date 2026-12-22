Attribute VB_Name = "mod_Cutover_Runbook"
' @Title: 上線當日逐分鐘 Runbook 控制表
' @Covers: n300_vba_114
' @Summary: 按計劃時間列出工作，按開始同完成即記時，延誤時推算後續工作時間。
' @Category: closing
' @App: Excel
' @Macro: Make_Runbook / Task_Start / Task_Finish / Refresh_Runbook
' @Tags: UAT, 匯報與簽收
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Make_Runbook creates the go-live sheet. Depends On: blank = waits for
' the line above, - = waits for nothing, or task numbers such as 3;5.
' Select a task and run Task_Start / Task_Finish to stamp the time.
' Every run works out new forecast times for the remaining tasks.
'==============================================================

' ---- Settings ----
Private Const SHEET_RUN As String = "Runbook"

Private Const MOD_NAME As String = "mod_Cutover_Runbook"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_Runbook()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Runbook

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

Private Sub Run_Make_Runbook()
    Dim ws As Worksheet
    Set ws = GetSh(SHEET_RUN, "No.,Task,Owner,Depends On,Planned Start,Minutes,Started,Finished,Forecast Start,Forecast End,Late (min),State")
    ws.Range("E:E,G:J").NumberFormat = "yyyy-mm-dd hh:mm"
    ws.Range("D:D").NumberFormat = "@"
    ws.Range("E:E,G:J").ColumnWidth = 17
    ws.Columns(2).ColumnWidth = 45
    Freeze ws, 1, 2
    Application.Goto ws.Range("A2")
End Sub

Public Sub Task_Start()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Task_Start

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

Private Sub Run_Task_Start()
    Dim ws As Worksheet, r As Long, d As Variant, i As Long, w_ As String
    Set ws = Sh(SHEET_RUN)
    r = SelRows(ws)(1)
    If Len(Txt(ws.Cells(r, 7).Value)) > 0 Then Fail "Task " & ws.Cells(r, 1).Value & " has already started."
    For Each d In Needs(ws, r)
        If Len(Txt(ws.Cells(d, 8).Value)) = 0 Then w_ = w_ & " " & ws.Cells(d, 1).Value
    Next d
    If Len(w_) > 0 Then
        If Not Yes("Not finished yet: task" & w_ & ". Start anyway?") Then Exit Sub
    End If
    ws.Cells(r, 7).Value = Now
    Plan ws
End Sub

Public Sub Task_Finish()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Task_Finish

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

Private Sub Run_Task_Finish()
    Dim ws As Worksheet, r As Long
    Set ws = Sh(SHEET_RUN)
    r = SelRows(ws)(1)
    If Len(Txt(ws.Cells(r, 7).Value)) = 0 Then Fail "Task " & ws.Cells(r, 1).Value & " has not started."
    If Len(Txt(ws.Cells(r, 8).Value)) > 0 Then Fail "Task " & ws.Cells(r, 1).Value & " is already finished."
    ws.Cells(r, 8).Value = Now
    Plan ws
End Sub

Public Sub Refresh_Runbook()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Refresh_Runbook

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

Private Sub Run_Refresh_Runbook()
    Dim ws As Worksheet, r As Long, e As Double, done As Long, n As Long
    Set ws = Sh(SHEET_RUN)
    Plan ws
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, 1).Value)) > 0 Then
            n = n + 1
            If Len(Txt(ws.Cells(r, 8).Value)) > 0 Then done = done + 1
            If Num(ws.Cells(r, 10).Value2) > e Then e = Num(ws.Cells(r, 10).Value2)
        End If
    Next r
    Say done & " of " & n & " task(s) finished. Expected end: " & Format$(e, "yyyy-mm-dd hh:nn")
End Sub

Private Function Needs(ByVal ws As Worksheet, ByVal r As Long) As Collection
    ' Row numbers of the tasks this row waits for
    Dim s As String, p As Variant, i As Long, ok As Boolean
    Set Needs = New Collection
    s = Txt(ws.Cells(r, 4).Value)
    If s = "-" Then Exit Function
    If Len(s) = 0 Then
        If r > 2 Then Needs.Add r - 1
        Exit Function
    End If
    For Each p In Split(Replace(s, ",", ";"), ";")
        ok = False
        For i = 2 To LastRow(ws)
            If Txt(ws.Cells(i, 1).Value) = Trim$(p) Then
                Needs.Add i
                ok = True
            End If
        Next i
        If Not ok Then Fail "Task " & ws.Cells(r, 1).Value & " depends on """ & Trim$(p) & """, which does not exist."
    Next p
End Function

Private Sub Plan(ByVal ws As Worksheet)
    Dim n As Long, r As Long, d As Variant, fs() As Double, fe() As Double, a As Double, b As Double, t As Double, chg As Boolean, pass_ As Long, nd() As Collection, late As Double, s As String
    n = LastRow(ws)
    If n < 2 Then Fail "The runbook is empty."
    ReDim fs(1 To n)
    ReDim fe(1 To n)
    ReDim nd(1 To n)
    t = CDbl(Now)
    For r = 2 To n
        If Not IsNumeric(ws.Cells(r, 5).Value2) Or IsEmpty(ws.Cells(r, 5).Value2) Then Fail "Row " & r & ": Planned Start is not a date and time."
        Set nd(r) = Needs(ws, r)
    Next r
    Do
        chg = False
        pass_ = pass_ + 1
        If pass_ > n + 2 Then Fail "Tasks wait for each other in a circle. Please check Depends On."
        For r = 2 To n
            b = Num(ws.Cells(r, 6).Value) / 1440
            If Len(Txt(ws.Cells(r, 7).Value)) > 0 Then
                a = ws.Cells(r, 7).Value2
                If Len(Txt(ws.Cells(r, 8).Value)) > 0 Then b = ws.Cells(r, 8).Value2 Else b = WorksheetFunction.Max(a + b, t)
            Else
                a = WorksheetFunction.Max(ws.Cells(r, 5).Value2, t)
                For Each d In nd(r)
                    If fe(d) > a Then a = fe(d)
                Next d
                b = a + b
            End If
            If Abs(a - fs(r)) > 0.000001 Or Abs(b - fe(r)) > 0.000001 Then chg = True
            fs(r) = a
            fe(r) = b
        Next r
    Loop While chg
    For r = 2 To n
        late = Round((fe(r) - ws.Cells(r, 5).Value2) * 1440 - Num(ws.Cells(r, 6).Value), 0)
        ws.Cells(r, 9).Value = CDate(fs(r))
        ws.Cells(r, 10).Value = CDate(fe(r))
        ws.Cells(r, 11).Value = WorksheetFunction.Max(0, late)
        s = IIf(Len(Txt(ws.Cells(r, 8).Value)) > 0, "Finished", IIf(Len(Txt(ws.Cells(r, 7).Value)) > 0, "Running", "Waiting"))
        ws.Cells(r, 12).Value = s
        ws.Cells(r, 12).Interior.Color = IIf(s = "Finished", 13561798, IIf(s = "Running", 16247773, 14277081))
        If late > 0 Then ws.Cells(r, 11).Interior.Color = 13551615 Else ws.Cells(r, 11).Interior.Pattern = xlNone
    Next r
End Sub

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

Private Function LastRow(ByVal ws As Worksheet) As Long
    Dim c As Range
    Set c = ws.Cells.Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious)
    LastRow = 1
    If Not c Is Nothing Then LastRow = c.Row
End Function

Private Sub Freeze(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long)
    ' Freezes the top rows / left columns; ignored when the window cannot do it
    If Not ActiveSheet Is ws Then Exit Sub
    On Error Resume Next
    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitRow = r
    ActiveWindow.SplitColumn = c
    ActiveWindow.FreezePanes = True
End Sub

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
