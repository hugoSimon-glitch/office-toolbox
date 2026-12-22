Attribute VB_Name = "mod_Gantt_Colour"
' @Title: 測試排程甘特圖自動上色
' @Covers: n300_vba_014
' @Summary: 按開始日、完成日同狀態為日期格上色，避開週末並標示今日同逾期工作。
' @Category: closing
' @App: Excel
' @Macro: Draw_Gantt
' @Tags: UAT, 計劃與個案
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Reads the Schedule sheet (Task, Start, End, Status, optional Owner)
' and draws a coloured day-by-day chart on a new sheet.
' Green = done, blue = planned, red = late, grey = weekend, amber
' column header = today. Run again after changes for a new chart.
'==============================================================

' ---- Settings ----
Private Const SHEET_PLAN As String = "Schedule"
Private Const MAX_DAYS As Long = 366

Private Const MOD_NAME As String = "mod_Gantt_Colour"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Draw_Gantt()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Draw_Gantt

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

Private Sub Run_Draw_Gantt()
    Dim ws As Worksheet, o As Worksheet, r As Long, d As Long, n As Long, cS As Long, cE As Long, d1 As Double, d2 As Double, late As Long, clr As Long, fin As Boolean, skip As Long, c As Long
    Set ws = Sh(SHEET_PLAN)
    cS = Col(ws, "Start")
    cE = Col(ws, "End")
    d1 = WorksheetFunction.Min(ws.Columns(cS))
    d2 = WorksheetFunction.Max(ws.Columns(cE))
    If d1 = 0 Or d2 < d1 Then Fail "Start and End need real dates."
    If d2 - d1 + 1 > MAX_DAYS Then Fail "The plan covers " & (d2 - d1 + 1) & " days. The limit is " & MAX_DAYS & "."
    Set o = NewSh("Gantt")
    Head o, "Task,Owner,Status"
    For d = 0 To d2 - d1
        With o.Cells(1, d + 4)
            .Value = CDate(d1 + d)
            .NumberFormat = "d/m"
            .Orientation = 90
            If d1 + d = CDbl(Date) Then .Interior.Color = 49407
        End With
    Next d
    o.Range(o.Columns(4), o.Columns(4 + d2 - d1)).ColumnWidth = 2.6
    n = 1
    For r = 2 To LastRow(ws)
        If IsDate(ws.Cells(r, cS).Value) And IsDate(ws.Cells(r, cE).Value) Then
            n = n + 1
            fin = IsClosed(Cel(ws, r, Col(ws, "Status", False)))
            PutRow o, n, ws.Cells(r, Col(ws, "Task")).Value, Cel(ws, r, Col(ws, "Owner", False)), Cel(ws, r, Col(ws, "Status", False))
            clr = IIf(fin, 5287936, 15773696)
            If Not fin And ws.Cells(r, cE).Value2 < CDbl(Date) Then
                clr = 192
                late = late + 1
                o.Cells(n, 1).Font.Color = 192
            End If
            For d = Int(ws.Cells(r, cS).Value2) - d1 To Int(ws.Cells(r, cE).Value2) - d1
                If d >= 0 And Weekday(d1 + d, vbMonday) < 6 Then o.Cells(n, d + 4).Interior.Color = clr
            Next d
        ElseIf Len(Txt(ws.Cells(r, Col(ws, "Task")).Value)) > 0 Then
            skip = skip + 1
        End If
    Next r
    For c = 0 To d2 - d1
        If Weekday(d1 + c, vbMonday) > 5 Then o.Cells(2, c + 4).Resize(WorksheetFunction.Max(n - 1, 1)).Interior.Color = 15132390
    Next c
    o.Range("A:C").EntireColumn.AutoFit
    Freeze o, 1, 1
    Say n - 1 & " task(s) drawn, " & late & " late, " & skip & " skipped because of missing dates."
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

Private Sub Freeze(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long)
    ' Freezes the top rows / left columns; ignored when the window cannot do it
    If Not ActiveSheet Is ws Then Exit Sub
    On Error Resume Next
    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitRow = r
    ActiveWindow.SplitColumn = c
    ActiveWindow.FreezePanes = True
End Sub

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

Private Function IsClosed(ByVal v As Variant) As Boolean
    Select Case LCase$(Txt(v))
        Case "closed", "done", "completed", "complete", "resolved", "cancelled", "canceled", "rejected", ChrW(&H5DF2) & ChrW(&H95DC) & ChrW(&H9589), ChrW(&H95DC) & ChrW(&H9589), ChrW(&H5B8C) & ChrW(&H6210)
            IsClosed = True
    End Select
End Function
